// Local, dependency-free Rust web service. No network connections or remote storage.
use std::{collections::HashMap, env, io::{self, Read, Write}, net::{TcpListener,TcpStream}, process::Command, thread, time::Duration};
use std::{fs, path::PathBuf, sync::OnceLock};
static HTML: OnceLock<String> = OnceLock::new();
static CATALOG: OnceLock<String> = OnceLock::new();
fn quote(catalog_text: &str, body: &str) -> Result<String, &'static str> {
    let catalog: HashMap<_,_> = catalog_text.lines().filter_map(|s| {
        let mut a=s.split('\t'); Some((a.next()?,(a.next()?.parse::<u64>().ok()?,a.next()?.parse::<u64>().ok()?)))
    }).collect();
    let (mut boxes,mut pairs,mut amount)=(0u64,0u64,0u64);
    let mut keys=HashMap::<&str,(u64,u64)>::new();
    for line in body.lines().filter(|l| !l.is_empty()) {
        let mut fields=line.split('\t');
        let key=fields.next().ok_or("Referencia")?;
        let (pack,default)=*catalog.get(key).ok_or("Referencia no disponible")?;
        let q=fields.next().and_then(|v|v.parse::<u64>().ok()).filter(|v|*v>0&&*v<=999999).ok_or("Cajas invalidas")?;
        let price=match fields.next(){Some(v)=>v.parse::<u64>().ok().filter(|n|*n<=100000000).ok_or("Precio invalido")?,None=>default};
        if fields.next().is_some(){return Err("Formato invalido")}
        let entry=keys.entry(key).or_insert((0,price));
        if entry.1!=price{return Err("Tarifa incoherente")}
        entry.0=entry.0.checked_add(q).filter(|v|*v<=999999).ok_or("Exceso de cajas")?;
        boxes=boxes.checked_add(q).ok_or("Desbordamiento")?;
        let count=q.checked_mul(pack).ok_or("Desbordamiento")?;
        pairs=pairs.checked_add(count).ok_or("Desbordamiento")?;
        amount=amount.checked_add(count.checked_mul(price).ok_or("Desbordamiento")?).ok_or("Desbordamiento")?;
    }
    Ok(format!("{{\"boxes\":{},\"pairs\":{},\"totalCents\":{},\"lines\":{}}}",boxes,pairs,amount,keys.len()))
}
fn reply(s:&mut TcpStream,status:&str,mime:&str,body:&[u8])->io::Result<()>{
    write!(s,"HTTP/1.1 {}\r\nContent-Type: {}\r\nContent-Length: {}\r\nConnection: close\r\nCache-Control: no-store\r\nX-Content-Type-Options: nosniff\r\n\r\n",status,mime,body.len())?;
    s.write_all(body)
}
fn handle(mut s:TcpStream)->io::Result<()> {
    s.set_read_timeout(Some(Duration::from_secs(8)))?;
    s.set_write_timeout(Some(Duration::from_secs(15)))?;
    let mut req=vec![]; let mut chunk=[0u8;8192];
    let end=loop {
        let n=s.read(&mut chunk)?;if n==0{return Ok(())} req.extend_from_slice(&chunk[..n]);
        if let Some(i)=req.windows(4).position(|w|w==b"\r\n\r\n"){break i+4}
        if req.len()>32768{return reply(&mut s,"413 Payload Too Large","text/plain",b"Request too large")}
    };
    let head=String::from_utf8_lossy(&req[..end]).to_string();
    let first=head.lines().next().unwrap_or("").split_whitespace().collect::<Vec<_>>();
    if first.len()<2{return reply(&mut s,"400 Bad Request","text/plain",b"Bad request")}
    match (first[0],first[1]) {
        ("GET","/")|("GET","/index.html")=>reply(&mut s,"200 OK","text/html; charset=utf-8",HTML.get().expect("resources loaded").as_bytes()),
        ("GET","/api/health")=>reply(&mut s,"200 OK","application/json",b"{\"rust\":true}"),
        ("POST","/api/quote")=>{
            let length=head.lines().find_map(|line|{let (k,v)=line.split_once(':')?; if k.eq_ignore_ascii_case("content-length"){v.trim().parse::<usize>().ok()}else{None}}).unwrap_or(0);
            if length>262144{return reply(&mut s,"413 Payload Too Large","text/plain",b"Request too large")}
            while req.len()<end+length {let n=s.read(&mut chunk)?; if n==0{break} req.extend_from_slice(&chunk[..n]);}
            if req.len()<end+length{return reply(&mut s,"400 Bad Request","text/plain",b"Incomplete body")}
            match std::str::from_utf8(&req[end..end+length]).map_err(|_|"UTF-8").and_then(|b|quote(CATALOG.get().expect("resources loaded"), b)){
                Ok(result)=>reply(&mut s,"200 OK","application/json",result.as_bytes()),
                Err(err)=>reply(&mut s,"400 Bad Request","text/plain; charset=utf-8",err.as_bytes())
            }
        },
        _=>reply(&mut s,"404 Not Found","text/plain",b"Not found")
    }
}
fn serve(listener:TcpListener){for stream in listener.incoming().flatten(){thread::spawn(move||{let _=handle(stream);});}}
fn main()->io::Result<()> {
    let args:Vec<String>=env::args().collect();
    if args.iter().any(|a| a=="--self-test") {
        assert_eq!(quote("JULIO|TEST\t12\t3750", "JULIO|TEST\t2\nJULIO|TEST\t3").unwrap(), "{\"boxes\":5,\"pairs\":60,\"totalCents\":225000,\"lines\":1}");
        assert!(quote("JULIO|TEST\t12\t3750","INVALID\t1").is_err());
        println!("Rust order engine self-test passed"); return Ok(());
    }
    let exe=env::current_exe()?;
    let resources:PathBuf=exe.parent().and_then(|p|p.parent()).ok_or_else(||io::Error::new(io::ErrorKind::NotFound,"Missing app bundle"))?.join("Resources");
    HTML.set(fs::read_to_string(resources.join("index.html"))?).map_err(|_|io::Error::new(io::ErrorKind::Other,"HTML already initialized"))?;
    CATALOG.set(fs::read_to_string(resources.join("catalog.tsv"))?).map_err(|_|io::Error::new(io::ErrorKind::Other,"Catalog already initialized"))?;
    let desktop=!args.iter().any(|a|a=="--serve");
    let listener=TcpListener::bind(if desktop{"127.0.0.1:0"}else{"127.0.0.1:8787"})?;
    let url=format!("http://{}",listener.local_addr()?);
    if desktop {
        thread::spawn(move||serve(listener));
        let status=Command::new("/usr/bin/osascript").arg("-l").arg("JavaScript").arg(resources.join("desktop.jxa")).arg(&url).status()?;
        if !status.success(){return Err(io::Error::new(io::ErrorKind::Other,"Desktop window exited with error"))}
    }else{
        println!("Order engine: {}",url); serve(listener);
    }
    Ok(())
}
