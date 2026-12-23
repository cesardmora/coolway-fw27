// Local, dependency-free Rust web service. No network connections or remote storage.
use std::{collections::HashMap, env, io::{self, Read, Write}, net::{TcpListener,TcpStream}, thread, time::Duration};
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
        #[cfg(target_os="macos")]
        native::run(&url);
        #[cfg(not(target_os="macos"))]
        return Err(io::Error::new(io::ErrorKind::Unsupported,"Desktop requires macOS"));

    }else{
        println!("Order engine: {}",url); serve(listener);
    }
    Ok(())
}

// Native Cocoa and WebKit window, called directly from compiled Rust.
// Uses only macOS frameworks and the Objective-C runtime.
#[cfg(target_os = "macos")]
mod native {
    use std::{ffi::{c_void, CStr, CString}, os::raw::c_char, ptr};
    type Id=*mut c_void;
    type Sel=*mut c_void;
    #[repr(C)] #[derive(Clone, Copy)] struct Point { x:f64,y:f64 }
    #[repr(C)] #[derive(Clone, Copy)] struct Size { w:f64,h:f64 }
    #[repr(C)] #[derive(Clone, Copy)] struct Rect { origin:Point,size:Size }
    #[link(name="Cocoa",kind="framework")] extern "C" {}
    #[link(name="WebKit",kind="framework")] extern "C" {}
    #[link(name="objc")] extern "C" {
        fn objc_getClass(name:*const c_char)->Id;
        fn sel_registerName(name:*const c_char)->Sel;
        fn objc_allocateClassPair(superclass:Id,name:*const c_char,extra:usize)->Id;
        fn objc_registerClassPair(class:Id);
        fn class_addMethod(class:Id,sel:Sel,imp:*const c_void,types:*const c_char)->i8;
        fn objc_msgSend();
    }
    unsafe fn class(name:&str)->Id { objc_getClass(CString::new(name).unwrap().as_ptr()) }
    unsafe fn sel(name:&str)->Sel { sel_registerName(CString::new(name).unwrap().as_ptr()) }
    macro_rules! msg {
        ($ret:ty,$obj:expr,$name:expr $(,$arg:expr => $ty:ty)*) => {{
            let f:unsafe extern "C" fn(Id,Sel $(,$ty)*) -> $ret=std::mem::transmute(objc_msgSend as *const ());
            f($obj,sel($name) $(,$arg)*)
        }}
    }
    unsafe fn string(s:&str)->Id{
        let text=CString::new(s.replace('\0',"")).unwrap();
        msg!(Id,class("NSString"),"stringWithUTF8String:",text.as_ptr() => *const c_char)
    }
    unsafe fn text(obj:Id)->String{
        if obj.is_null(){return String::new()}
        let s=msg!(*const c_char,obj,"UTF8String");
        if s.is_null(){String::new()}else{CStr::from_ptr(s).to_string_lossy().into_owned()}
    }
    unsafe fn add(class:Id,name:&str,imp:*const c_void,types:&str){
        assert!(class_addMethod(class,sel(name),imp,CString::new(types).unwrap().as_ptr())!=0);
    }
    fn js_string(s:&str)->String{
        let mut out=String::from("\"");
        for ch in s.chars(){
            match ch {'"'=>out.push_str("\\\""),'\\'=>out.push_str("\\\\"),c if c.is_control()||c=='\u{2028}'||c=='\u{2029}'=>out.push_str(&format!("\\u{:04x}",c as u32)),c=>out.push(c)}
        }out.push('"');out
    }
    unsafe extern "C" fn receive(_self:Id,_cmd:Sel,_controller:Id,message:Id){
        let name=text(msg!(Id,message,"name"));
        let body=msg!(Id,message,"body");
        if name=="saveState" {
            let defaults=msg!(Id,class("NSUserDefaults"),"standardUserDefaults");
            msg!((),defaults,"setObject:forKey:",body=>Id,string("coolwayOrderState")=>Id);
        } else if name=="saveFile" {
            let filename=msg!(Id,body,"objectForKey:",string("name")=>Id);
            let payload=msg!(Id,body,"objectForKey:",string("data")=>Id);
            let panel=msg!(Id,class("NSSavePanel"),"savePanel");
            msg!((),panel,"setNameFieldStringValue:",filename=>Id);
            if msg!(i64,panel,"runModal")==1 {
                let data=msg!(Id,msg!(Id,class("NSData"),"alloc"),"initWithBase64EncodedString:options:",payload=>Id,0usize=>usize);
                if !data.is_null(){
                    let url=msg!(Id,panel,"URL");
                    let ok=msg!(i8,data,"writeToURL:atomically:",url=>Id,1i8=>i8);
                    if ok==0 {
                        let alert=msg!(Id,msg!(Id,class("NSAlert"),"alloc"),"init");
                        msg!((),alert,"setMessageText:",string("No se pudo guardar el archivo")=>Id);
                        let _=msg!(i64,alert,"runModal");
                    }
                    msg!((),data,"release");
                }
            }
        }
    }
    unsafe extern "C" fn close(_self:Id,_cmd:Sel,_notification:Id){
        let app=msg!(Id,class("NSApplication"),"sharedApplication");
        msg!((),app,"terminate:",ptr::null_mut::<c_void>()=>Id);
    }
    // WKUIDelegate's open-file panel completion block is invoked synchronously
    // while the block is owned by WebKit. It receives NSArray<NSURL> or nil.
    #[repr(C)] struct Block { isa:Id,flags:i32,reserved:i32,invoke:unsafe extern "C" fn(Id,Id),descriptor:Id }
    unsafe extern "C" fn open_panel(_self:Id,_cmd:Sel,_web:Id,parameters:Id,_frame:Id,completion:Id) {
        let panel=msg!(Id,class("NSOpenPanel"),"openPanel");
        let multiple=msg!(i8,parameters,"allowsMultipleSelection");
        msg!((),panel,"setAllowsMultipleSelection:",multiple=>i8);
        msg!((),panel,"setCanChooseFiles:",1i8=>i8);
        msg!((),panel,"setCanChooseDirectories:",0i8=>i8);
        let urls=if msg!(i64,panel,"runModal")==1 {msg!(Id,panel,"URLs")}else{ptr::null_mut()};
        if !completion.is_null(){((*(completion as *const Block)).invoke)(completion,urls);}
    }
    pub fn run(url:&str){
        unsafe{
            let _pool=msg!(Id,class("NSAutoreleasePool"),"new");
            let app=msg!(Id,class("NSApplication"),"sharedApplication");
            let _=msg!(i8,app,"setActivationPolicy:",0i64=>i64);
            // Load WebKit explicitly in case the dynamic linker removes an unused framework.
            let wk=msg!(Id,class("NSBundle"),"bundleWithPath:",string("/System/Library/Frameworks/WebKit.framework")=>Id);
            let _=msg!(i8,wk,"load");
            let bridge_class=objc_allocateClassPair(class("NSObject"),CString::new("CoolwayRustBridge").unwrap().as_ptr(),0);
            add(bridge_class,"userContentController:didReceiveScriptMessage:",receive as *const c_void,"v@:@@");
            add(bridge_class,"windowWillClose:",close as *const c_void,"v@:@");
            add(bridge_class,"webView:runOpenPanelWithParameters:initiatedByFrame:completionHandler:",open_panel as *const c_void,"v@:@@@@");
            objc_registerClassPair(bridge_class);
            let bridge=msg!(Id,bridge_class,"new");
            let config=msg!(Id,class("WKWebViewConfiguration"),"new");
            let controller=msg!(Id,config,"userContentController");
            for name in ["saveState","saveFile"]{
                msg!((),controller,"addScriptMessageHandler:name:",bridge=>Id,string(name)=>Id);
            }
            let defaults=msg!(Id,class("NSUserDefaults"),"standardUserDefaults");
            let saved=text(msg!(Id,defaults,"stringForKey:",string("coolwayOrderState")=>Id));
            if !saved.is_empty(){
                let js=string(&format!("window.__NATIVE_SAVED_STATE__={};",js_string(&saved)));
                let script=msg!(Id,msg!(Id,class("WKUserScript"),"alloc"),"initWithSource:injectionTime:forMainFrameOnly:",js=>Id,0i64=>i64,1i8=>i8);
                msg!((),controller,"addUserScript:",script=>Id);
            }
            let rect=Rect{origin:Point{x:0.,y:0.},size:Size{w:1240.,h:820.}};
            let win=msg!(Id,msg!(Id,class("NSWindow"),"alloc"),"initWithContentRect:styleMask:backing:defer:",rect=>Rect,15usize=>usize,2usize=>usize,0i8=>i8);
            msg!((),win,"setTitle:",string("COOLWAY FW27 · Pedidos")=>Id);
            msg!((),win,"setDelegate:",bridge=>Id);
            msg!((),win,"setMinSize:",Size{w:680.,h:480.}=>Size);
            let web=msg!(Id,msg!(Id,class("WKWebView"),"alloc"),"initWithFrame:configuration:",rect=>Rect,config=>Id);
            msg!((),web,"setUIDelegate:",bridge=>Id);
            msg!((),win,"setContentView:",web=>Id);
            let url=msg!(Id,class("NSURL"),"URLWithString:",string(url)=>Id);
            let request=msg!(Id,class("NSURLRequest"),"requestWithURL:",url=>Id);
            let _=msg!(Id,web,"loadRequest:",request=>Id);
            msg!((),win,"center");
            msg!((),win,"makeKeyAndOrderFront:",ptr::null_mut::<c_void>()=>Id);
            msg!((),app,"activateIgnoringOtherApps:",1i8=>i8);
            msg!((),app,"run");
        }
    }
}
