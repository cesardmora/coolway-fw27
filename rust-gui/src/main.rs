use eframe::egui::{self, Color32, RichText, TextureHandle};
use serde::{Deserialize, Serialize};
use std::{collections::{BTreeMap, BTreeSet, HashMap}, env, fs, io::{Read, Write}, path::{Path, PathBuf}};
use regex::{Captures, Regex};
use zip::{write::FileOptions, CompressionMethod, ZipArchive, ZipWriter};
type Result<T> = std::result::Result<T, Box<dyn std::error::Error>>;
const GREEN:Color32=Color32::from_rgb(25,92,68);
#[derive(Clone,Debug,Deserialize,Serialize)]
struct Product {
    sheet:String,row:u32,model:String,color:String,pack:String,pairs:u32,price:f64,pvpr:f64,
    #[serde(rename="ref")] reference:String,
}
impl Product { fn key(&self)->String{format!("{}|{}",self.sheet,self.reference)} }
#[derive(Clone,Deserialize,Serialize)]
struct ColorRecord { model:String,color:String,delivery:String,photo:String }
#[derive(Clone,Deserialize,Serialize)]
struct Catalog {
    products:Vec<Product>, models:Vec<String>, tarifas:Vec<(String,f64,f64)>,
    packs:Vec<(String,u32,String,String,String)>, refs:Vec<(String,String,String,String,String)>, colors:Vec<ColorRecord>,
}
#[derive(Clone,Default,Deserialize,Serialize)]
#[serde(default)]
struct Order { shop:String,agent:String,lines:BTreeMap<String,u32>,tariffs:BTreeMap<String,[i64;2]> }
#[derive(Clone,Default,Debug,PartialEq,Eq)]
struct Total { boxes:u64,pairs:u64,cents:i64 }
fn cents(f:f64)->i64 { (f*100.).round() as i64 }
fn money(n:i64)->String{
    let s=n.to_string(); let n=n.unsigned_abs(); let whole=(n/100).to_string();
    let mut groups=Vec::new(); let bytes=whole.as_bytes();
    for chunk in bytes.rchunks(3){groups.push(std::str::from_utf8(chunk).unwrap())}
    groups.reverse(); format!("{}{},{} €",if s.starts_with('-'){"-"}else{""},groups.join("."),format!("{:02}",n%100))
}
fn price(o:&Order,p:&Product)->[i64;2]{o.tariffs.get(&p.model).copied().unwrap_or([cents(p.price),cents(p.pvpr)])}
fn totals(c:&Catalog,o:&Order,month:Option<&str>)->Total {
    let mut t=Total::default();
    for p in &c.products {
        if month.is_some() && month!=Some(p.sheet.as_str()){continue}
        let q=o.lines.get(&p.key()).copied().unwrap_or(0) as u64;
        let pairs=q*p.pairs as u64;
        t.boxes+=q;t.pairs+=pairs;t.cents+=pairs as i64*price(o,p)[0];
    }t
}
fn add(o:&mut Order,p:&Product,n:u32)->std::result::Result<(),String>{
    let old=o.lines.get(&p.key()).copied().unwrap_or(0);
    if n==0||n>999999||old>999999-n{return Err("Introduce una cantidad válida (máximo 999.999 cajas por referencia).".into())}
    o.lines.insert(p.key(),old+n);Ok(())
}
fn clean(c:&Catalog,o:&mut Order){
    let keys:BTreeSet<_>=c.products.iter().map(Product::key).collect();
    o.lines.retain(|k,q| keys.contains(k)&&*q>0&&*q<=999999);
    o.tariffs.retain(|m,a|c.models.contains(m)&&a.iter().all(|n|*n>=0&&*n<=100_000_000));
}
fn esc(s:&str)->String{
    s.chars().filter(|x|*x=='\t'||*x=='\n'||*x=='\r'||(!x.is_control()&&*x!='\u{fffe}'&&*x!='\u{ffff}')).collect::<String>().replace('&',"&amp;").replace('<',"&lt;").replace('>',"&gt;").replace('"',"&quot;").replace('\'',"&apos;")
}
enum Cell { Number(String),Text(String) }
fn dec(n:i64)->String{format!("{}.{:02}",n/100,n.unsigned_abs()%100)}
fn patch_sheet(xml:&str,c:&Catalog,o:&Order,month:&str)->Result<String>{
    let mut updates:BTreeMap<String,Cell>=BTreeMap::new();
    for p in c.products.iter().filter(|p|p.sheet==month) {
        let q=o.lines.get(&p.key()).copied().unwrap_or(0);
        let pairs=q as u64*p.pairs as u64;let [pr,pv]=price(o,p);
        for (col,v) in [("D",q.to_string()),("E",p.pairs.to_string()),("F",pairs.to_string()),("G",dec(pr)),("H",dec(pairs as i64*pr)),("I",dec(pv))] {
            updates.insert(format!("{}{}",col,p.row),Cell::Number(v));
        }
    }
    let t=totals(c,o,Some(month));let last=if month=="JULIO"{334}else{130};
    updates.insert(format!("F{last}"),Cell::Number(t.pairs.to_string()));
    updates.insert(format!("H{last}"),Cell::Number(dec(t.cents)));
    updates.insert("K2".into(),Cell::Text(o.shop.clone()));updates.insert("K3".into(),Cell::Text(o.agent.clone()));
    let cells=Regex::new(r"(?s)<c\b([^>]*?)(?:\s*/>|>(.*?)</c>)")?;
    let ref_re=Regex::new(r#"\br="([^"]+)""#)?;
    let type_re=Regex::new(r#"\s+t="[^"]*""#)?;
    let value_re=Regex::new(r"(?s)<v\b[^>]*>.*?</v>|<v\s*/>")?;
    let s=cells.replace_all(xml,|m:&Captures|{
        let attrs=&m[1];let Some(r)=ref_re.captures(attrs)else{return m[0].to_owned()};
        let Some(val)=updates.remove(&r[1])else{return m[0].to_owned()};
        let attrs=type_re.replace_all(attrs,"");
        match val{
          Cell::Text(v)=>format!("<c{} t=\"inlineStr\"><is><t xml:space=\"preserve\">{}</t></is></c>",attrs,esc(&v)),
          Cell::Number(v)=>{
            let inner=m.get(2).map(|s|s.as_str()).unwrap_or("");
            let inner=value_re.replace_all(inner,"");
            format!("<c{}>{}<v>{}</v></c>",attrs,inner,v)
          }
        }
    }).into_owned();
    if !updates.is_empty(){return Err(format!("La plantilla no contiene {} celdas requeridas ({}).",updates.len(),month).into())}Ok(s)
}
fn pedido_sheet(c:&Catalog,o:&Order)->String{
    let mut rows:Vec<Vec<Cell>>=vec![
        vec![Cell::Text("COOLWAY FW27 · PEDIDO".into())],
        vec![Cell::Text("Cliente / tienda".into()),Cell::Text(o.shop.clone()),Cell::Text("Agente".into()),Cell::Text(o.agent.clone())],
        ["Mod.","Color","Surtido","Cajas","Pares","Total Pares","Precio","Total","PVPR","Entrega","Ref."].iter().map(|s|Cell::Text((*s).into())).collect()
    ];
    let mut ps:Vec<&Product>=c.products.iter().filter(|p|o.lines.contains_key(&p.key())).collect();
    ps.sort_by(|a,b|(&a.sheet,&a.model,&a.color,&a.pack).cmp(&(&b.sheet,&b.model,&b.color,&b.pack)));
    for p in ps{
        let q=o.lines[&p.key()];let pairs=q as u64*p.pairs as u64;let [pr,pv]=price(o,p);
        rows.push(vec![Cell::Text(p.model.clone()),Cell::Text(p.color.clone()),Cell::Text(p.pack.clone()),Cell::Number(q.to_string()),Cell::Number(p.pairs.to_string()),Cell::Number(pairs.to_string()),Cell::Number(dec(pr)),Cell::Number(dec(pairs as i64*pr)),Cell::Number(dec(pv)),Cell::Text(p.sheet.clone()),Cell::Text(p.reference.clone())]);
    }
    let t=totals(c,o,None);
    rows.push(vec![Cell::Text("TOTAL".into()),Cell::Text("".into()),Cell::Text("".into()),Cell::Number(t.boxes.to_string()),Cell::Text("".into()),Cell::Number(t.pairs.to_string()),Cell::Text("".into()),Cell::Number(dec(t.cents))]);
    let mut x=String::from("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"3\" topLeftCell=\"A4\" activePane=\"bottomLeft\" state=\"frozen\"/></sheetView></sheetViews><cols><col min=\"1\" max=\"3\" width=\"18\" customWidth=\"1\"/><col min=\"4\" max=\"9\" width=\"14\" customWidth=\"1\"/><col min=\"10\" max=\"11\" width=\"22\" customWidth=\"1\"/></cols><sheetData>");
    for (i,row) in rows.iter().enumerate(){x.push_str(&format!("<row r=\"{}\">",i+1));for(j,v)in row.iter().enumerate(){
        let a=format!("{}{}",(b'A'+j as u8)as char,i+1);
        match v{Cell::Text(v)=>x.push_str(&format!("<c r=\"{a}\" t=\"inlineStr\"><is><t xml:space=\"preserve\">{}</t></is></c>",esc(v))),Cell::Number(v)=>x.push_str(&format!("<c r=\"{a}\"><v>{v}</v></c>"))}
    }x.push_str("</row>")}x.push_str("</sheetData></worksheet>");x
}
fn export_xlsx(template:&Path,out:&Path,c:&Catalog,o:&Order)->Result<()> {
    let mut z=ZipArchive::new(fs::File::open(template)?)?;
    // Prepare everything before writing destination, so an invalid template cannot leave a partial order.
    let mut entries=Vec::new();
    for i in 0..z.len(){let mut f=z.by_index(i)?;let name=f.name().to_owned();if f.is_dir()||name=="xl/worksheets/sheet3.xml"{continue}
        let mut bytes=Vec::new();f.read_to_end(&mut bytes)?;
        if name=="xl/worksheets/sheet1.xml"||name=="xl/worksheets/sheet2.xml"{
            let month=if name.ends_with("sheet1.xml"){"JULIO"}else{"SEPTIEMBRE"};
            bytes=patch_sheet(&String::from_utf8(bytes)?,c,o,month)?.into_bytes();
        }entries.push((name,bytes));
    }
    entries.push(("xl/worksheets/sheet3.xml".into(),pedido_sheet(c,o).into_bytes()));
    let temp=out.with_extension("xlsx.tmp");let mut w=ZipWriter::new(fs::File::create(&temp)?);
    let opt=FileOptions::default().compression_method(CompressionMethod::Deflated);
    for(name,bytes)in entries{w.start_file(name,opt)?;w.write_all(&bytes)?}
    w.finish()?.sync_all()?;fs::rename(temp,out)?;Ok(())
}
fn resource_dir()->Result<PathBuf>{
    if let Some(p)=env::var_os("COOLWAY_RESOURCES"){return Ok(p.into())}
    Ok(env::current_exe()?.parent().ok_or("Missing app path")?.parent().ok_or("Missing app bundle")?.join("Resources"))
}
fn state_file()->PathBuf{
    let mut p=env::var_os("HOME").map(PathBuf::from).unwrap_or_else(||PathBuf::from("."));
    p.push("Library/Application Support/COOLWAY FW27");p.push("pedido-rust-v2.json");p
}
fn save_order(path:&Path,o:&Order)->Result<()>{
    if let Some(p)=path.parent(){fs::create_dir_all(p)?;}
    let temp=path.with_extension("json.tmp");fs::write(&temp,serde_json::to_vec_pretty(o)?)?;fs::rename(temp,path)?;Ok(())
}
#[derive(Clone,Copy,PartialEq,Eq)]enum Page{Order,Catalog,July,September,Tariffs,Packs,References}
struct App {
    res:PathBuf,c:Catalog,o:Order,model:String,color:String,pack:String,quantity:u32,
    page:Page,search:String,delivery:String,notice:String,clear:bool,import:Option<Order>,dirty:bool,
    images:HashMap<String,TextureHandle>,
}
impl App{
    fn new(res:PathBuf,c:Catalog,ctx:&egui::Context)->Self{
        let mut o=fs::read(state_file()).ok().and_then(|b|serde_json::from_slice::<Order>(&b).ok()).unwrap_or_default();clean(&c,&mut o);
        let mut vis=egui::Visuals::light();vis.selection.bg_fill=Color32::from_rgb(206,233,220);
        vis.widgets.active.bg_fill=Color32::from_rgb(195,225,212);ctx.set_visuals(vis);
        let first=c.models.first().cloned().unwrap_or_default();
        let mut a=Self{res,c,o,model:first,color:String::new(),pack:String::new(),quantity:1,page:Page::Order,search:String::new(),delivery:"TODAS".into(),notice:String::new(),clear:false,import:None,dirty:false,images:HashMap::new()};a.fix();a
    }
    fn fix(&mut self){
        let colors=self.colors();if !colors.contains(&self.color){self.color=colors.first().cloned().unwrap_or_default()}
        let packs=self.packs();if !packs.contains(&self.pack){self.pack=packs.first().cloned().unwrap_or_default()}
    }
    fn colors(&self)->Vec<String>{self.c.products.iter().filter(|p|p.model==self.model).map(|p|p.color.clone()).collect::<BTreeSet<_>>().into_iter().collect()}
    fn packs(&self)->Vec<String>{self.c.products.iter().filter(|p|p.model==self.model&&p.color==self.color).map(|p|p.pack.clone()).collect::<BTreeSet<_>>().into_iter().collect()}
    fn current(&self)->Option<Product>{self.c.products.iter().find(|p|p.model==self.model&&p.color==self.color&&p.pack==self.pack).cloned()}
    fn save(&mut self){match save_order(&state_file(),&self.o){Ok(())=>self.notice="Pedido guardado en este Mac.".into(),Err(e)=>self.notice=format!("No se ha podido guardar: {e}")};self.dirty=false}
    fn image(&mut self,ui:&mut egui::Ui,model:&str,color:&str,width:f32,height:f32){
        let Some(rec)=self.c.colors.iter().find(|x|x.model==model&&x.color==color)else{ui.allocate_space(egui::vec2(width,height));return};
        let name=rec.photo.clone();
        if !self.images.contains_key(&name){
            if let Ok(img)=image::open(self.res.join("photos").join(&name)){
                let img=img.into_rgba8();let size=[img.width() as usize,img.height() as usize];let image=egui::ColorImage::from_rgba_unmultiplied(size,img.as_raw());
                self.images.insert(name.clone(),ui.ctx().load_texture(&name,image,egui::TextureOptions::LINEAR));
            }
        }
        if let Some(tex)=self.images.get(&name){
            let ratio=(width/tex.size_vec2().x).min(height/tex.size_vec2().y);
            ui.image((tex.id(),tex.size_vec2()*ratio));
        }else{ui.label("Sin imagen");}
    }
    fn combo(ui:&mut egui::Ui,id:&str,label:&str,value:&mut String,choices:&[String]){
        ui.vertical(|ui|{ui.label(RichText::new(label).small().color(Color32::DARK_GRAY));
            egui::ComboBox::from_id_source(id).width(138.).selected_text(value.as_str()).show_ui(ui,|ui|{
              for s in choices{ui.selectable_value(value,s.clone(),s);}
            });});
    }
    fn summary(&self,ui:&mut egui::Ui,month:Option<&str>){
        let t=totals(&self.c,&self.o,month);
        ui.horizontal_wrapped(|ui|{for(label,value)in[("CAJAS",t.boxes.to_string()),("PARES",t.pairs.to_string()),("IMPORTE NETO",money(t.cents))]{
           egui::Frame::group(ui.style()).fill(Color32::from_rgb(239,245,240)).show(ui,|ui|{ui.set_min_width(150.);ui.label(RichText::new(label).small());ui.label(RichText::new(value).size(24.).strong().color(GREEN));});
        }});
    }
    fn export(&mut self){
        let name=format!("COOLWAY_FW27_{}.xlsx",if self.o.shop.trim().is_empty(){"PEDIDO".to_owned()}else{self.o.shop.chars().map(|c|if c.is_alphanumeric(){c}else{'_'}).collect()});
        if let Some(path)=rfd::FileDialog::new().set_title("Exportar pedido Excel").set_file_name(&name).add_filter("Excel",&["xlsx"]).save_file(){
            match export_xlsx(&self.res.join("template.xlsx"),&path,&self.c,&self.o){Ok(())=>self.notice=format!("Excel guardado: {}",path.display()),Err(e)=>self.notice=format!("Error al exportar: {e}")}
        }
    }
    fn backup(&mut self){if let Some(path)=rfd::FileDialog::new().set_file_name("COOLWAY_FW27_copia.json").add_filter("Copia de pedido",&["json"]).save_file(){match save_order(&path,&self.o){Ok(())=>self.notice="Copia guardada.".into(),Err(e)=>self.notice=format!("Error: {e}")}}}
    fn restore(&mut self){if let Some(path)=rfd::FileDialog::new().add_filter("Copia de pedido",&["json"]).pick_file(){
        match fs::read(&path).map_err(|e|e.to_string()).and_then(|b|serde_json::from_slice::<Order>(&b).map_err(|e|e.to_string())){Ok(mut o)=>{clean(&self.c,&mut o);self.import=Some(o)},Err(e)=>self.notice=format!("No se pudo abrir la copia: {e}")}
    }}
    fn order_table(&mut self,ui:&mut egui::Ui,month:Option<&str>,editable:bool){
        let mut ps:Vec<Product>=self.c.products.iter().filter(|p|self.o.lines.contains_key(&p.key())&&(month.is_none()||month==Some(p.sheet.as_str()))).cloned().collect();
        ps.sort_by_key(|p|(p.sheet.clone(),p.model.clone(),p.color.clone(),p.pack.clone()));
        if ps.is_empty(){ui.label("Todavía no hay líneas en este pedido.");return}
        let mut delete=Vec::new();let mut change=Vec::new();
        egui::ScrollArea::horizontal().id_source(("table",month)).show(ui,|ui|{
          egui::Grid::new(("lines",month)).striped(true).spacing([12.,8.]).show(ui,|ui|{
           for l in ["Foto","Modelo","Color","Surtido","Cajas","Pares/caja","Total pares","Precio","Importe","PVPR","Entrega","Referencia",""]{ui.label(RichText::new(l).strong());}ui.end_row();
           for p in ps{
             let k=p.key();let q=self.o.lines[&k];let [pr,pv]=price(&self.o,&p);
             self.image(ui,&p.model,&p.color,68.,46.);ui.label(&p.model);ui.label(&p.color);ui.label(&p.pack);
             if editable{let mut n=q;if ui.add(egui::DragValue::new(&mut n).clamp_range(1..=999999)).changed(){change.push((k.clone(),n));}}else{ui.label(q.to_string());}
             ui.label(p.pairs.to_string());ui.label((q as u64*p.pairs as u64).to_string());ui.label(money(pr));ui.label(money(q as i64*p.pairs as i64*pr));ui.label(money(pv));ui.label(&p.sheet);ui.label(&p.reference);
             if editable&&ui.small_button("Eliminar").clicked(){delete.push(k);}ui.end_row();
           }
          });
        });
        if !delete.is_empty()||!change.is_empty(){for k in delete{self.o.lines.remove(&k);}for(k,n)in change{self.o.lines.insert(k,n);}self.dirty=true}
    }
    fn order_ui(&mut self,ui:&mut egui::Ui){
        ui.heading("Nuevo pedido");
        ui.horizontal_wrapped(|ui|{ui.label("Cliente / tienda");self.dirty|=ui.text_edit_singleline(&mut self.o.shop).changed();ui.label("Agente");self.dirty|=ui.text_edit_singleline(&mut self.o.agent).changed();});
        ui.separator();
        let choices=self.c.models.clone();let old=self.model.clone();
        ui.horizontal_wrapped(|ui|{
            Self::combo(ui,"model","MODELO",&mut self.model,&choices);
            if self.model!=old{self.fix();}
            let colors=self.colors();let old=self.color.clone();
            Self::combo(ui,"color","COLOR",&mut self.color,&colors);if self.color!=old{self.fix();}
            let packs=self.packs();Self::combo(ui,"pack","SURTIDO",&mut self.pack,&packs);
            ui.vertical(|ui|{ui.label("CAJAS");ui.add(egui::DragValue::new(&mut self.quantity).clamp_range(1..=999999));});
            if ui.add(egui::Button::new(RichText::new("Añadir al pedido").color(Color32::WHITE)).fill(GREEN)).clicked(){
                if let Some(p)=self.current(){match add(&mut self.o,&p,self.quantity){Ok(())=>{self.dirty=true;self.quantity=1;},Err(e)=>self.notice=e}}
            }
        });
        if let Some(p)=self.current(){let [pr,pv]=price(&self.o,&p);ui.horizontal(|ui|{
           self.image(ui,&p.model,&p.color,210.,128.);ui.vertical(|ui|{
             ui.label(RichText::new(format!("{} · {}",p.model,p.color)).strong().size(22.));
             ui.label(format!("{} pares por caja · {} · PVPR {}",p.pairs,money(pr),money(pv)));
             ui.label(format!("{} · {}",p.sheet,p.reference));
             ui.label(RichText::new(format!("{} pares · {}",p.pairs as u64*self.quantity as u64,money(p.pairs as i64*self.quantity as i64*pr))).color(GREEN).strong());
           });
        });}
        self.summary(ui,None);ui.separator();ui.heading(format!("Líneas del pedido ({})",self.o.lines.len()));self.order_table(ui,None,true)
    }
    fn catalog_ui(&mut self,ui:&mut egui::Ui){
        ui.heading("Catálogo FW27");
        ui.horizontal(|ui|{ui.label("Buscar");ui.text_edit_singleline(&mut self.search);Self::combo(ui,"del","ENTREGA",&mut self.delivery,&["TODAS".into(),"JULIO".into(),"SEPTIEMBRE".into()]);});
        let search=self.search.to_lowercase();let records=self.c.colors.iter().filter(|r|(self.delivery=="TODAS"||r.delivery==self.delivery)&&format!("{} {}",r.model,r.color).to_lowercase().contains(&search)).cloned().collect::<Vec<_>>();
        ui.label(format!("{} combinaciones",records.len()));
        let cols=((ui.available_width()/225.).floor() as usize).max(1);
        for group in records.chunks(cols){ui.horizontal_top(|ui|{for r in group{
            egui::Frame::group(ui.style()).show(ui,|ui|{ui.set_width(201.);ui.vertical(|ui|{
               self.image(ui,&r.model,&r.color,190.,115.);ui.label(RichText::new(format!("{} · {}",r.model,r.color)).strong());ui.label(&r.delivery);
               if let Some(p)=self.c.products.iter().find(|p|p.model==r.model&&p.color==r.color){ui.label(money(price(&self.o,p)[0]));}
               if ui.button("Seleccionar").clicked(){self.model=r.model.clone();self.color=r.color.clone();self.fix();self.page=Page::Order;}
            });});
        }});}
    }
    fn tariffs_ui(&mut self,ui:&mut egui::Ui){
        ui.heading("Tarifas por modelo");ui.label("Las tarifas editadas se aplican a todas las líneas.");
        egui::Grid::new("tariffs").striped(true).spacing([16.,10.]).show(ui,|ui|{
           for l in ["Modelo","Precio (€)","PVPR (€)"]{ui.strong(l);}ui.end_row();
           for (m,pr,pv) in self.c.tarifas.clone(){
              let mut a=self.o.tariffs.get(&m).copied().unwrap_or([cents(pr),cents(pv)]);
              ui.label(&m);let mut changed=false;
              for n in &mut a{let mut v=*n as f64/100.;if ui.add(egui::DragValue::new(&mut v).speed(0.1).fixed_decimals(2).clamp_range(0.0..=1_000_000.0)).changed(){*n=cents(v);changed=true}}
              if changed{self.o.tariffs.insert(m,a);self.dirty=true;}ui.end_row();
           }
        });
    }
}
impl eframe::App for App{
 fn update(&mut self,ctx:&egui::Context,_frame:&mut eframe::Frame){
   egui::TopBottomPanel::top("top").show(ctx,|ui|{
     ui.add_space(5.);ui.horizontal_wrapped(|ui|{
        ui.label(RichText::new("COOLWAY").size(26.).strong().color(GREEN));ui.label("FW27 · Pedidos");ui.separator();
        for (page,name) in [(Page::Order,"Pedido"),(Page::Catalog,"Catálogo"),(Page::July,"Julio"),(Page::September,"Septiembre"),(Page::Tariffs,"Tarifas"),(Page::Packs,"Surtidos"),(Page::References,"Referencias")]{ui.selectable_value(&mut self.page,page,name);}
     });ui.add_space(4.);
     ui.horizontal_wrapped(|ui|{
        if ui.add(egui::Button::new(RichText::new("Exportar Excel").color(Color32::WHITE)).fill(GREEN)).clicked(){self.export()}
        if ui.button("Guardar copia").clicked(){self.backup()}if ui.button("Abrir copia").clicked(){self.restore()}
        if ui.add(egui::Button::new(RichText::new("Borrar pedido").color(Color32::from_rgb(158,44,37)))).clicked(){self.clear=true}
     });ui.add_space(4.);
   });
   egui::TopBottomPanel::bottom("status").show(ctx,|ui|{ui.horizontal(|ui|{ui.small("Motor y gráficos Rust · Datos locales");ui.separator();ui.small(&self.notice);});});
   egui::CentralPanel::default().show(ctx,|ui|{
      egui::ScrollArea::vertical().id_source("main_scroll").show(ui,|ui|{
       match self.page{
        Page::Order=>self.order_ui(ui),Page::Catalog=>self.catalog_ui(ui),
        Page::July|Page::September=>{let m=if self.page==Page::July{"JULIO"}else{"SEPTIEMBRE"};ui.heading(format!("Entrega {m}"));self.summary(ui,Some(m));ui.separator();self.order_table(ui,Some(m),false)},
        Page::Tariffs=>self.tariffs_ui(ui),
        Page::Packs=>{ui.heading("Surtidos");egui::Grid::new("packs").striped(true).show(ui,|ui|{for s in ["PACK","Pares","Tipo","Sufijo","Disponibilidad"]{ui.strong(s);}ui.end_row();for (p,n,g,s,d) in &self.c.packs{ui.label(p);ui.label(n.to_string());ui.label(g);ui.label(s);ui.label(d);ui.end_row();}});},
        Page::References=>{ui.heading("Referencias base");egui::Grid::new("refs").striped(true).show(ui,|ui|{for s in ["Modelo","Color","Tipo","Referencia","Entrega"]{ui.strong(s);}ui.end_row();for (m,c,t,r,d) in &self.c.refs{ui.label(m);ui.label(c);ui.label(t);ui.label(r);ui.label(d);ui.end_row();}});}
       }
      });
   });
   if self.clear{
      egui::Window::new("¿Borrar todo el pedido?").collapsible(false).resizable(false).anchor(egui::Align2::CENTER_CENTER,[0.,0.]).show(ctx,|ui|{
        ui.label("Se eliminarán las líneas de julio y septiembre. Se conservan el catálogo, las tarifas y los datos del cliente.");
        ui.horizontal(|ui|{if ui.button("Cancelar").clicked(){self.clear=false}if ui.button("Borrar definitivamente").clicked(){self.o.lines.clear();self.clear=false;self.dirty=true;}});
      });
   }
   if self.import.is_some(){
      egui::Window::new("Abrir copia").collapsible(false).resizable(false).anchor(egui::Align2::CENTER_CENTER,[0.,0.]).show(ctx,|ui|{
        ui.label("La copia sustituirá el pedido actual.");
        ui.horizontal(|ui|{if ui.button("Cancelar").clicked(){self.import=None}if ui.button("Abrir copia").clicked(){if let Some(o)=self.import.take(){self.o=o;self.dirty=true;}}});
      });
   }
   if self.dirty{self.save()}
 }
}
fn self_test()->Result<()>{
    let p=Product {sheet:"JULIO".into(),row:75,model:"TEST".into(),color:"BGE".into(),pack:"TEST-W".into(),pairs:12,price:37.5,pvpr:90.,reference:"TEST000".into()};
    let c=Catalog{products:vec![p.clone()],models:vec!["TEST".into()],tarifas:vec![("TEST".into(),37.5,90.)],packs:vec![],refs:vec![],colors:vec![]};
    let mut o=Order::default();o.shop="Prueba & prueba".into();add(&mut o,&p,2)?;add(&mut o,&p,3)?;
    assert_eq!(totals(&c,&o,None),Total{boxes:5,pairs:60,cents:225000});
    let xml="<worksheet><sheetData><row><c r=\"K2\"/><c r=\"K3\"/><c r=\"D75\" s=\"35\"/><c r=\"E75\"><v>12</v></c><c r=\"F75\"><f>D75*E75</f><v>0</v></c><c r=\"G75\"/><c r=\"H75\"/><c r=\"I75\"/><c r=\"F334\"/><c r=\"H334\"/></row></sheetData></worksheet>";
    let x=patch_sheet(xml,&c,&o,"JULIO")?;
    assert!(x.contains("<c r=\"D75\" s=\"35\"><v>5</v></c>"));
    assert!(x.contains("<f>D75*E75</f><v>60</v>"));
    assert!(x.contains("Prueba &amp; prueba"));
    assert!(pedido_sheet(&c,&o).contains("<v>2250.00</v>"));
    let tmp=env::temp_dir().join(format!("coolway-test-{}",std::process::id()));fs::create_dir_all(&tmp)?;
    let template=tmp.join("template.xlsx");let out=tmp.join("pedido.xlsx");
    let mut zip=ZipWriter::new(fs::File::create(&template)?);
    zip.start_file("xl/worksheets/sheet1.xml",FileOptions::default())?;zip.write_all(xml.as_bytes())?;
    zip.start_file("xl/worksheets/sheet2.xml",FileOptions::default())?;zip.write_all(b"<worksheet><c r=\"K2\"/><c r=\"K3\"/><c r=\"F130\"/><c r=\"H130\"/></worksheet>")?;
    zip.start_file("xl/media/image1.png",FileOptions::default())?;zip.write_all(b"sample-original-bytes")?;zip.finish()?;
    export_xlsx(&template,&out,&c,&o)?;let mut z=ZipArchive::new(fs::File::open(&out)?)?;let mut data=String::new();
    z.by_name("xl/media/image1.png")?.read_to_string(&mut data)?;assert_eq!(data,"sample-original-bytes");
    data.clear();z.by_name("xl/worksheets/sheet3.xml")?.read_to_string(&mut data)?;assert!(data.contains("2250.00"));
    drop(z);fs::remove_dir_all(tmp)?;o.lines.clear();assert_eq!(totals(&c,&o,None),Total::default());
    println!("PASS Rust order aggregation, clear, XML patch, native XLSX ZIP export and original photo bytes.");Ok(())
}
fn main()->Result<()>{
    if env::args().any(|a|a=="--self-test"){return self_test()}
    let res=resource_dir()?;let c:Catalog=serde_json::from_slice(&fs::read(res.join("catalog.json"))?)?;
    let options=eframe::NativeOptions{viewport:egui::ViewportBuilder::default().with_inner_size([1250.,820.]).with_min_inner_size([760.,520.]),renderer:eframe::Renderer::Glow,..Default::default()};
    eframe::run_native("COOLWAY FW27 · Pedidos",options,Box::new(move|cc|Box::new(App::new(res,c,&cc.egui_ctx)))).map_err(|e|e.to_string().into())
}
