use eframe::egui::{self, Color32, RichText, TextureHandle};
use serde::{Deserialize, Serialize};
use std::{collections::{BTreeMap, BTreeSet, HashMap}, env, fs, io::{Read, Write}, path::{Path, PathBuf}};
use rust_xlsxwriter::{Workbook, Format, FormatAlign, Image};
type Result<T> = std::result::Result<T, Box<dyn std::error::Error>>;
const GREEN:Color32=Color32::from_rgb(23,45,34);
const CREAM:Color32=Color32::from_rgb(246,247,242);
const SAGE:Color32=Color32::from_rgb(232,237,223);
fn months()->Vec<String>{vec!["JULIO".into(),"SEPTIEMBRE".into()]}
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
    for p in ordered(c,o) {
        if month.is_some() && month!=Some(p.sheet.as_str()){continue}
        let q=o.lines.get(&p.key()).copied().unwrap_or(0) as u64;
        let pairs=q*p.pairs as u64;
        t.boxes+=q;t.pairs+=pairs;t.cents+=pairs as i64*price(o,&p)[0];
    }t
}
fn add(o:&mut Order,p:&Product,n:u32)->std::result::Result<(),String>{
    let old=o.lines.get(&p.key()).copied().unwrap_or(0);
    if n==0||n>999999||old>999999-n{return Err("Introduce una cantidad válida (máximo 999.999 cajas por referencia).".into())}
    o.lines.insert(p.key(),old+n);Ok(())
}
fn ordered(c:&Catalog,o:&Order)->Vec<Product>{
    let mut ps=Vec::new();
    for (key,n) in &o.lines {if *n==0{continue} if let Some((m,r))=key.split_once('|'){
        if let Some(p)=c.products.iter().find(|p|p.reference==r){let mut p=p.clone();p.sheet=m.into();ps.push(p);}
    }}
    ps.sort_by_key(|p|(p.sheet.clone(),p.model.clone(),p.color.clone(),p.pack.clone()));ps
}
fn move_line(o:&mut Order,p:&Product,month:&str)->std::result::Result<(),String>{
    if p.sheet==month{return Ok(())} let old=p.key();let n=o.lines.get(&old).copied().unwrap_or(0);
    let mut q=p.clone();q.sheet=month.into();add(o,&q,n)?;o.lines.remove(&old);Ok(())
}
fn clean(c:&Catalog,o:&mut Order){
    o.lines.retain(|k,q|k.split_once('|').map(|(m,r)|months().contains(&m.to_string())&&c.products.iter().any(|p|p.reference==r)).unwrap_or(false)&&*q>0&&*q<=999999);
    o.tariffs.retain(|m,a|c.models.contains(m)&&a.iter().all(|n|*n>=0&&*n<=100_000_000));
}
fn photo_path(res:&Path,name:&str)->PathBuf{
    let p=data_dir().join("photos").join(name);if p.is_file(){p}else{res.join("photos").join(name)}
}
fn export_xlsx(res:&Path,out:&Path,c:&Catalog,o:&Order)->Result<()> {
    let mut wb=Workbook::new();
    let head=Format::new().set_bold().set_font_color("#FFFFFF").set_background_color("#172D22");
    let title=Format::new().set_bold().set_font_size(20).set_font_color("#172D22");
    let regular=Format::new().set_align(FormatAlign::VerticalCenter);
    let currency=Format::new().set_num_format("#,##0.00").set_align(FormatAlign::VerticalCenter);
    for name in ["PEDIDO","JULIO","SEPTIEMBRE"] {
        let ws=wb.add_worksheet();ws.set_name(name)?;
        ws.write_string_with_format(0,0,format!("COOLWAY FW27 · {name}"),&title)?;
        ws.write_string(1,0,"Cliente / tienda")?;ws.write_string(1,1,&o.shop)?;ws.write_string(1,3,"Agente")?;ws.write_string(1,4,&o.agent)?;
        for (i,h) in ["Mod.","Color","Surtido","Cajas","Pares","Total Pares","Precio","Total","PVPR","Entrega","Ref.","Foto"].iter().enumerate(){ws.write_string_with_format(2,i as u16,*h,&head)?;}
        for (i,w) in [18.,13.,14.,12.,12.,15.,14.,15.,14.,19.,25.,25.].iter().enumerate(){ws.set_column_width(i as u16,*w)?;}
        ws.set_freeze_panes(3,0)?;
        let mut ps=ordered(c,o);
        if name!="PEDIDO" {
            ps.retain(|p|p.sheet==name);
            let mut keys:BTreeSet<_>=ps.iter().map(Product::key).collect();
            for p in &c.products {if p.sheet==name && !o.lines.keys().any(|k|k.split_once('|').map(|(_,r)|r==p.reference).unwrap_or(false)) && keys.insert(p.key()){ps.push(p.clone())}}
        }
        ps.sort_by_key(|p|(p.sheet.clone(),p.model.clone(),p.color.clone(),p.pack.clone()));
        let mut seen=BTreeSet::new();
        for (i,p) in ps.iter().enumerate(){
            let row=i as u32+3;let q=o.lines.get(&p.key()).copied().unwrap_or(0);let pairs=q as u64*p.pairs as u64;let [pr,pv]=price(o,p);
            for (col,s) in [(0,&p.model),(1,&p.color),(2,&p.pack),(9,&p.sheet),(10,&p.reference)]{ws.write_string_with_format(row,col,s,&regular)?;}
            for (col,n) in [(3,q as f64),(4,p.pairs as f64),(5,pairs as f64)]{ws.write_number_with_format(row,col,n,&regular)?;}
            for (col,n) in [(6,pr as f64/100.),(7,(pairs as i64*pr) as f64/100.),(8,pv as f64/100.)]{ws.write_number_with_format(row,col,n,&currency)?;}
            if seen.insert((p.model.clone(),p.color.clone())){
                if let Some(rec)=c.colors.iter().find(|r|r.model==p.model&&r.color==p.color){
                    let path=photo_path(res,&rec.photo);if path.is_file(){let (w,h)=image::image_dimensions(&path)?;let scale=(140./w as f64).min(76./h as f64);let im=Image::new(&path)?.set_scale_width(scale).set_scale_height(scale);ws.set_row_height(row,62.)?;ws.insert_image(row,11,&im)?;}
                }
            }
        }
        let row=ps.len() as u32+3;let t=totals(c,o,if name=="PEDIDO"{None}else{Some(name)});
        ws.write_string_with_format(row,0,"TOTAL",&head)?;ws.write_number_with_format(row,3,t.boxes as f64,&head)?;ws.write_number_with_format(row,5,t.pairs as f64,&head)?;ws.write_number_with_format(row,7,t.cents as f64/100.,&currency)?;
        if row>3{ws.autofilter(2,0,row-1,11)?;}
    }
    let temp=out.with_extension("tmp.xlsx");wb.save(&temp)?;fs::rename(temp,out)?;Ok(())
}
fn data_dir()->PathBuf{env::var_os("HOME").map(PathBuf::from).unwrap_or_else(||PathBuf::from(".")).join("Library/Application Support/COOLWAY FW27")}
fn save_catalog(c:&Catalog)->Result<()> {let p=data_dir();fs::create_dir_all(&p)?;let tmp=p.join("catalog-v3.tmp");fs::write(&tmp,serde_json::to_vec_pretty(c)?)?;fs::rename(tmp,p.join("catalog-v3.json"))?;Ok(())}
fn add_model(c:&mut Catalog,m:&str,pr:f64,pv:f64)->Result<()>{
    if m.trim().is_empty()||c.models.contains(&m.to_string()){return Err("Modelo vacío o duplicado".into())}
    c.models.push(m.into());c.models.sort();c.tarifas.push((m.into(),pr,pv));Ok(())
}
fn variant(c:&Catalog,m:&str,col:&str,base:&str,month:&str,pack:&(String,u32,String,String,String))->Result<Product>{
    let (_,pr,pv)=c.tarifas.iter().find(|t|t.0==m).ok_or("Falta tarifa")?;
    let reference=format!("{}{}",base,pack.3);
    if c.products.iter().any(|p|p.reference==reference){return Err(format!("Referencia duplicada: {reference}").into())}
    Ok(Product{sheet:month.into(),row:0,model:m.into(),color:col.into(),pack:pack.0.clone(),pairs:pack.1,price:*pr,pvpr:*pv,reference})
}
fn add_color(c:&mut Catalog,m:&str,col:&str,month:&str,w:&str,ma:&str)->Result<()>{
    if !c.models.contains(&m.to_string())||col.trim().is_empty()||c.colors.iter().any(|r|r.model==m&&r.color==col){return Err("Modelo no válido o color duplicado/vacío".into())}
    if w.is_empty()&&ma.is_empty(){return Err("Introduce una referencia base W o M, sin el sufijo de tres caracteres".into())}
    let mut trial=c.clone();
    for (kind,base) in [("W",w),("M",ma)]{if base.is_empty(){continue}
        trial.refs.push((m.into(),col.into(),kind.into(),base.into(),month.into()));
        for p in trial.packs.clone().iter().filter(|p|p.2==kind&&p.4=="FW27"){let v=variant(&trial,m,col,base,month,p)?;trial.products.push(v);}
    }
    trial.colors.push(ColorRecord{model:m.into(),color:col.into(),delivery:month.into(),photo:String::new()});*c=trial;Ok(())
}
fn add_pack(c:&mut Catalog,suffix:&str,kind:&str,n:u32)->Result<()>{
    if suffix.len()!=3||!suffix.chars().all(|x|x.is_ascii_alphanumeric())||n==0||n>999{return Err("Sufijo: tres letras/números; pares: entre 1 y 999".into())}
    let code=format!("{suffix}-{kind}");let mut trial=c.clone();
    if let Some(p)=trial.packs.iter_mut().find(|p|p.0==code){if p.4=="FW27"{return Err("El surtido ya existe".into())}p.1=n;p.4="FW27".into();}
    else{trial.packs.push((code.clone(),n,kind.into(),suffix.into(),"FW27".into()));}
    let p=trial.packs.iter().find(|p|p.0==code).unwrap().clone();
    for (m,col,k,b,d) in trial.refs.clone(){if k==kind{let v=variant(&trial,&m,&col,&b,&d,&p)?;trial.products.push(v);}}
    *c=trial;Ok(())
}
fn default_delivery(c:&mut Catalog,m:&str,col:&str,month:&str){
    for r in &mut c.colors{if r.model==m&&r.color==col{r.delivery=month.into();}}
    for r in &mut c.refs{if r.0==m&&r.1==col{r.4=month.into();}}
    for p in &mut c.products{if p.model==m&&p.color==col{p.sheet=month.into();}}
}
fn remove_data(c:&mut Catalog,m:&str,col:Option<&str>){
    let keep=|model:&str,color:&str|model!=m||col.map(|x|x!=color).unwrap_or(false);
    c.colors.retain(|r|keep(&r.model,&r.color));c.refs.retain(|r|keep(&r.0,&r.1));c.products.retain(|p|keep(&p.model,&p.color));
    if col.is_none(){c.models.retain(|x|x!=m);c.tarifas.retain(|x|x.0!=m);}
}
fn store_photo(bytes:&[u8])->Result<String>{
    if bytes.len()>15*1024*1024{return Err("Imagen superior a 15 MB".into())}
    let im=image::load_from_memory(bytes)?.thumbnail(1600,1600);
    let name=format!("custom-{}.png",std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH)?.as_nanos());
    let p=data_dir().join("photos");fs::create_dir_all(&p)?;im.save(p.join(&name))?;Ok(name)
}
fn download_photo(url:&str)->Result<String>{
    if !url.starts_with("https://")&&!url.starts_with("http://"){return Err("Usa una URL directa HTTP o HTTPS de una imagen JPG o PNG".into())}
    let response=ureq::AgentBuilder::new().timeout(std::time::Duration::from_secs(15)).build().get(url).call()?;
    let mut bytes=Vec::new();response.into_reader().take(15*1024*1024+1).read_to_end(&mut bytes)?;store_photo(&bytes)
}
fn resource_dir()->Result<PathBuf>{
    if let Some(p)=env::var_os("COOLWAY_RESOURCES"){return Ok(p.into())}
    Ok(env::current_exe()?.parent().ok_or("Missing app path")?.parent().ok_or("Missing app bundle")?.join("Resources"))
}
fn state_file()->PathBuf{
    let mut p=env::var_os("HOME").map(PathBuf::from).unwrap_or_else(||PathBuf::from("."));
    p.push("Library/Application Support/COOLWAY FW27");p.push("pedido-rust-v3.json");p
}
fn save_order(path:&Path,o:&Order)->Result<()>{
    if let Some(p)=path.parent(){fs::create_dir_all(p)?;}
    let temp=path.with_extension("json.tmp");fs::write(&temp,serde_json::to_vec_pretty(o)?)?;fs::rename(temp,path)?;Ok(())
}
#[derive(Clone,Copy,PartialEq,Eq)]enum Page{Order,Catalog,July,September,Tariffs,Packs,References,Models}
struct App {
    res:PathBuf,c:Catalog,o:Order,model:String,color:String,pack:String,quantity:u32,
    page:Page,search:String,delivery:String,notice:String,clear:bool,import:Option<Order>,dirty:bool,
    images:HashMap<String,TextureHandle>,
    order_month:String, master_model:String, new_model:String, new_price:f64, new_pvpr:f64,
    new_color:String, new_month:String, base_w:String, base_m:String, new_suffix:String, new_kind:String, new_pairs:u32,
    photo_url:String, photo_color:String, remove:Option<(String,Option<String>)>, smoke:u32,
}
impl App{
    fn new(res:PathBuf,c:Catalog,ctx:&egui::Context)->Self{
        let mut o=fs::read(state_file()).or_else(|_|fs::read(data_dir().join("pedido-rust-v2.json"))).ok().and_then(|b|serde_json::from_slice::<Order>(&b).ok()).unwrap_or_default();clean(&c,&mut o);
        let mut vis=egui::Visuals::light();vis.panel_fill=CREAM;vis.window_fill=Color32::WHITE;vis.widgets.inactive.rounding=egui::Rounding::same(6.);vis.selection.bg_fill=Color32::from_rgb(206,233,220);
        vis.widgets.active.bg_fill=Color32::from_rgb(195,225,212);ctx.set_visuals(vis);ctx.style_mut(|s|{s.spacing.item_spacing=egui::vec2(12.,10.);s.spacing.button_padding=egui::vec2(14.,8.);});
        let first=c.models.first().cloned().unwrap_or_default();
        let mut a=Self{res,c,o,model:first,color:String::new(),pack:String::new(),quantity:1,page:Page::Order,search:String::new(),delivery:"TODAS".into(),notice:String::new(),clear:false,import:None,dirty:false,images:HashMap::new(),order_month:"JULIO".into(),master_model: String::new(),new_model:String::new(),new_price:0.,new_pvpr:0.,new_color:String::new(),new_month:"JULIO".into(),base_w:String::new(),base_m:String::new(),new_suffix:String::new(),new_kind:"W".into(),new_pairs:12,photo_url:String::new(),photo_color:String::new(),remove:None,smoke:0};a.fix();a.sync_month();a
    }
    fn fix(&mut self){
        if !self.c.models.contains(&self.model){self.model=self.c.models.first().cloned().unwrap_or_default();}
        let colors=self.colors();if !colors.contains(&self.color){self.color=colors.first().cloned().unwrap_or_default()}
        let packs=self.packs();if !packs.contains(&self.pack){self.pack=packs.first().cloned().unwrap_or_default()}
    }
    fn colors(&self)->Vec<String>{self.c.colors.iter().filter(|p|p.model==self.model).map(|p|p.color.clone()).collect::<BTreeSet<_>>().into_iter().collect()}
    fn packs(&self)->Vec<String>{self.c.products.iter().filter(|p|p.model==self.model&&p.color==self.color).map(|p|p.pack.clone()).collect::<BTreeSet<_>>().into_iter().collect()}
    fn sync_month(&mut self){if let Some(r)=self.c.colors.iter().find(|r|r.model==self.model&&r.color==self.color){self.order_month=r.delivery.clone();}}
    fn current(&self)->Option<Product>{self.c.products.iter().find(|p|p.model==self.model&&p.color==self.color&&p.pack==self.pack).cloned().map(|mut p|{p.sheet=self.order_month.clone();p})}
    fn changed_catalog(&mut self){clean(&self.c,&mut self.o);self.fix();self.dirty=true;self.notice=match save_catalog(&self.c){Ok(())=>"Catálogo guardado en este Mac.".into(),Err(e)=>format!("Error al guardar catálogo: {e}")};}
    fn card(_ui:&egui::Ui)->egui::Frame{egui::Frame::none().fill(Color32::WHITE).stroke(egui::Stroke::new(1.,Color32::from_rgb(218,222,210))).rounding(egui::Rounding::same(10.)).inner_margin(egui::Margin::same(16.))}
    
    fn save(&mut self){match save_order(&state_file(),&self.o){Ok(())=>{if self.notice.is_empty(){self.notice="Pedido guardado en este Mac.".into()}},Err(e)=>self.notice=format!("No se ha podido guardar: {e}")};self.dirty=false}
    fn image(&mut self,ui:&mut egui::Ui,model:&str,color:&str,width:f32,height:f32){
        let Some(rec)=self.c.colors.iter().find(|x|x.model==model&&x.color==color)else{ui.allocate_space(egui::vec2(width,height));return};
        let name=rec.photo.clone();
        if !self.images.contains_key(&name){
            if let Ok(img)=image::open(photo_path(&self.res,&name)){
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
        let width=(ui.available_width()-24.)/3.;
        ui.horizontal(|ui|{for(label,value)in[("Cajas",t.boxes.to_string()),("Pares",t.pairs.to_string()),("Importe neto",money(t.cents))]{
           egui::Frame::none().fill(SAGE).rounding(egui::Rounding::same(10.)).inner_margin(egui::Margin::same(16.)).show(ui,|ui|{
              ui.set_width((width-32.).max(95.));ui.label(RichText::new(label).size(12.).color(GREEN));ui.label(RichText::new(value).size(28.).strong().color(GREEN));
           });
        }});
    }
    fn actions(&mut self,ui:&mut egui::Ui){
        if ui.button("Guardar copia").clicked(){self.backup()}
        if ui.button("Abrir copia").clicked(){self.restore()}
        if ui.add(egui::Button::new(RichText::new("Borrar pedido").color(Color32::from_rgb(167,53,44))).fill(Color32::from_rgb(248,234,230))).clicked(){self.clear=true}
        if ui.add(egui::Button::new(RichText::new("Exportar Excel").color(Color32::WHITE).strong()).fill(GREEN)).clicked(){self.export()}
    }
    fn export(&mut self){
        let name=format!("COOLWAY_FW27_{}.xlsx",if self.o.shop.trim().is_empty(){"PEDIDO".to_owned()}else{self.o.shop.chars().map(|c|if c.is_alphanumeric(){c}else{'_'}).collect()});
        if let Some(path)=rfd::FileDialog::new().set_title("Exportar pedido Excel").set_file_name(&name).add_filter("Excel",&["xlsx"]).save_file(){
            match export_xlsx(&self.res,&path,&self.c,&self.o){Ok(())=>self.notice=format!("Excel guardado: {}",path.display()),Err(e)=>self.notice=format!("Error al exportar: {e}")}
        }
    }
    fn backup(&mut self){if let Some(path)=rfd::FileDialog::new().set_file_name("COOLWAY_FW27_copia.json").add_filter("Copia de pedido",&["json"]).save_file(){match save_order(&path,&self.o){Ok(())=>self.notice="Copia guardada.".into(),Err(e)=>self.notice=format!("Error: {e}")}}}
    fn restore(&mut self){if let Some(path)=rfd::FileDialog::new().add_filter("Copia de pedido",&["json"]).pick_file(){
        match fs::read(&path).map_err(|e|e.to_string()).and_then(|b|serde_json::from_slice::<Order>(&b).map_err(|e|e.to_string())){Ok(mut o)=>{clean(&self.c,&mut o);self.import=Some(o)},Err(e)=>self.notice=format!("No se pudo abrir la copia: {e}")}
    }}
    fn order_table(&mut self,ui:&mut egui::Ui,month:Option<&str>,editable:bool){
        let mut ps:Vec<Product>=ordered(&self.c,&self.o).into_iter().filter(|p|month.is_none()||month==Some(p.sheet.as_str())).collect();
        ps.sort_by_key(|p|(p.sheet.clone(),p.model.clone(),p.color.clone(),p.pack.clone()));
        if ps.is_empty(){ui.label("Todavía no hay líneas en este pedido.");return}
        let mut delete=Vec::new();let mut change=Vec::new();let mut moves=Vec::new();
        egui::ScrollArea::horizontal().id_source(("table",month)).show(ui,|ui|{
          egui::Grid::new(("lines",month)).striped(true).spacing([12.,8.]).show(ui,|ui|{
           for l in ["Foto","Modelo","Color","Surtido","Cajas","Pares/caja","Total pares","Precio","Importe","PVPR","Entrega","Referencia",""]{ui.label(RichText::new(l).strong());}ui.end_row();
           for p in ps{
             let k=p.key();let q=self.o.lines[&k];let [pr,pv]=price(&self.o,&p);
             self.image(ui,&p.model,&p.color,68.,46.);ui.label(&p.model);ui.label(&p.color);ui.label(&p.pack);
             if editable{let mut n=q;if ui.add(egui::DragValue::new(&mut n).clamp_range(1..=999999)).changed(){change.push((k.clone(),n));}}else{ui.label(q.to_string());}
             ui.label(p.pairs.to_string());ui.label((q as u64*p.pairs as u64).to_string());ui.label(money(pr));ui.label(money(q as i64*p.pairs as i64*pr));ui.label(money(pv));if editable {let mut month=p.sheet.clone();egui::ComboBox::from_id_source(("month",&k)).selected_text(&month).show_ui(ui,|ui|{for m in months(){ui.selectable_value(&mut month,m.clone(),m);}});if month!=p.sheet{moves.push((p.clone(),month));}}else{ui.label(&p.sheet);}ui.label(&p.reference);
             if editable&&ui.small_button("Eliminar").clicked(){delete.push(k);}ui.end_row();
           }
          });
        });
        if !delete.is_empty()||!change.is_empty(){for k in delete{self.o.lines.remove(&k);}for(k,n)in change{self.o.lines.insert(k,n);}self.dirty=true}
        for (p,m) in moves{match move_line(&mut self.o,&p,&m){Ok(())=>self.dirty=true,Err(e)=>self.notice=e}}
    }
    fn order_ui(&mut self,ui:&mut egui::Ui){
        ui.horizontal_wrapped(|ui|{
            ui.vertical(|ui|{ui.label(RichText::new("Nuevo pedido").size(31.).strong().color(GREEN));ui.label(RichText::new("COOLWAY · Colección otoño/invierno 2027").color(Color32::DARK_GRAY));});
            self.actions(ui);
        });
        Self::card(ui).show(ui,|ui|{
            let w=(ui.available_width()-12.)/2.;
            ui.horizontal(|ui|{
                ui.vertical(|ui|{ui.label("Cliente / tienda");self.dirty|=ui.add(egui::TextEdit::singleline(&mut self.o.shop).desired_width(w-12.).hint_text("Nombre del cliente")).changed();});
                ui.vertical(|ui|{ui.label("Agente");self.dirty|=ui.add(egui::TextEdit::singleline(&mut self.o.agent).desired_width(w-12.).hint_text("Nombre del agente")).changed();});
            });
        });
        Self::card(ui).show(ui,|ui|{
            let preview=self.current();
            ui.horizontal_top(|ui|{
                ui.vertical(|ui|{
                    egui::Frame::none().fill(Color32::from_rgb(242,244,239)).rounding(egui::Rounding::same(8.)).inner_margin(egui::Margin::same(6.)).show(ui,|ui|{
                        ui.set_min_size(egui::vec2(210.,160.));ui.vertical_centered(|ui|{
                            if let Some(p)=&preview{self.image(ui,&p.model,&p.color,205.,150.)}else{ui.label("Sin imagen");}
                        });
                    });
                    if let Some(p)=&preview{ui.label(RichText::new(format!("{} · {}",p.model,p.color)).strong());}
                });
                ui.vertical(|ui|{
                    ui.label(RichText::new("Añadir calzado").size(20.).strong().color(GREEN));
                    let choices=self.c.models.clone();let old=self.model.clone();
                    ui.horizontal_wrapped(|ui|{
                        Self::combo(ui,"model","Modelo",&mut self.model,&choices);
                        if self.model!=old{self.fix();self.sync_month();}
                        let colors=self.colors();let old=self.color.clone();
                        Self::combo(ui,"color","Color",&mut self.color,&colors);if self.color!=old{self.fix();self.sync_month();}
                        let packs=self.packs();Self::combo(ui,"pack","Surtido",&mut self.pack,&packs);
                        Self::combo(ui,"order_month","Entrega",&mut self.order_month,&months());
                        ui.vertical(|ui|{ui.label("Cajas");ui.add(egui::DragValue::new(&mut self.quantity).clamp_range(1..=999999));});
                        if ui.add_enabled(self.current().is_some(),egui::Button::new(RichText::new("+ Añadir").color(Color32::WHITE).strong()).fill(GREEN)).clicked(){
                            if let Some(p)=self.current(){match add(&mut self.o,&p,self.quantity){Ok(())=>{self.dirty=true;self.quantity=1;},Err(e)=>self.notice=e}}
                        }
                    });
                    if let Some(p)=self.current(){let [pr,pv]=price(&self.o,&p);
                        ui.horizontal_wrapped(|ui|{for(label,value)in[("Pares/caja",p.pairs.to_string()),("Precio",money(pr)),("PVPR",money(pv)),("Entrega",p.sheet.clone()),("Referencia",p.reference.clone())]{
                            egui::Frame::none().fill(CREAM).rounding(egui::Rounding::same(8.)).inner_margin(egui::Margin::same(10.)).show(ui,|ui|{
                                ui.set_min_width(90.);ui.label(RichText::new(label).size(11.).color(Color32::DARK_GRAY));ui.label(RichText::new(value).size(16.).strong().color(GREEN));
                            });
                        }});
                        ui.label(RichText::new(format!("{} pares · {}",p.pairs as u64*self.quantity as u64,money(p.pairs as i64*self.quantity as i64*pr))).color(GREEN).strong());
                    }
                });
            });
        });
        self.summary(ui,None);
        Self::card(ui).show(ui,|ui|{ui.heading(format!("Líneas del pedido ({})",self.o.lines.len()));self.order_table(ui,None,true);});
    }
    fn catalog_ui(&mut self,ui:&mut egui::Ui){
        ui.heading("Catálogo FW27");
        ui.horizontal(|ui|{ui.label("Buscar");ui.text_edit_singleline(&mut self.search);Self::combo(ui,"del","ENTREGA",&mut self.delivery,&["TODAS".into(),"JULIO".into(),"SEPTIEMBRE".into()]);});
        let search=self.search.to_lowercase();let records=self.c.colors.iter().filter(|r|(self.delivery=="TODAS"||r.delivery==self.delivery)&&format!("{} {}",r.model,r.color).to_lowercase().contains(&search)).cloned().collect::<Vec<_>>();
        ui.label(format!("{} combinaciones",records.len()));
        let cols=((ui.available_width()/225.).floor() as usize).max(1);
        for group in records.chunks(cols){ui.horizontal_top(|ui|{for r in group{
            Self::card(ui).show(ui,|ui|{ui.set_width(201.);ui.vertical(|ui|{
               self.image(ui,&r.model,&r.color,190.,115.);ui.label(RichText::new(format!("{} · {}",r.model,r.color)).strong());ui.label(&r.delivery);
               if let Some(p)=self.c.products.iter().find(|p|p.model==r.model&&p.color==r.color){ui.label(money(price(&self.o,p)[0]));}
               if ui.button("Seleccionar").clicked(){self.model=r.model.clone();self.color=r.color.clone();self.fix();self.sync_month();self.page=Page::Order;}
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
    fn models_ui(&mut self,ui:&mut egui::Ui){
        ui.heading("Modelos y colores");
        Self::card(ui).show(ui,|ui|{
            ui.strong("Añadir modelo");ui.horizontal_wrapped(|ui|{
                ui.label("Modelo");ui.text_edit_singleline(&mut self.new_model);ui.label("Precio");ui.add(egui::DragValue::new(&mut self.new_price).fixed_decimals(2).clamp_range(0.0..=1000000.0));
                ui.label("PVPR");ui.add(egui::DragValue::new(&mut self.new_pvpr).fixed_decimals(2).clamp_range(0.0..=1000000.0));
                if ui.button("Crear modelo").clicked(){let m=self.new_model.trim().to_uppercase();match add_model(&mut self.c,&m,self.new_price,self.new_pvpr){Ok(())=>{self.master_model=m;self.new_model.clear();self.changed_catalog();},Err(e)=>self.notice=e.to_string()}}
            });
        });
        if !self.c.models.contains(&self.master_model){self.master_model=self.c.models.first().cloned().unwrap_or_default()}
        let models=self.c.models.clone();Self::card(ui).show(ui,|ui|{
            ui.horizontal(|ui|{Self::combo(ui,"mastermod","MODELO",&mut self.master_model,&models);if ui.button("Eliminar modelo").clicked()&&!self.master_model.is_empty(){self.remove=Some((self.master_model.clone(),None))}});
            ui.separator();ui.strong("Añadir color al modelo");ui.horizontal_wrapped(|ui|{
                ui.label("Color");ui.text_edit_singleline(&mut self.new_color);Self::combo(ui,"newmonth","ENTREGA",&mut self.new_month,&months());
                ui.label("Ref. base W");ui.text_edit_singleline(&mut self.base_w);ui.label("Ref. base M");ui.text_edit_singleline(&mut self.base_m);
                if ui.button("Crear color").clicked(){let col=self.new_color.trim().to_uppercase();let m=self.master_model.clone();
                    match add_color(&mut self.c,&m,&col,&self.new_month,self.base_w.trim(),self.base_m.trim()){Ok(())=>{self.photo_color=col;self.new_color.clear();self.base_w.clear();self.base_m.clear();self.changed_catalog()},Err(e)=>self.notice=e.to_string()}
                }
            });ui.small("Introduce las referencias base sin los tres caracteres del surtido. Deja W o M en blanco si no se utiliza.");
        });
        let records:Vec<_>=self.c.colors.iter().filter(|r|r.model==self.master_model).cloned().collect();
        let colors:Vec<_>=records.iter().map(|r|r.color.clone()).collect();if !colors.contains(&self.photo_color){self.photo_color=colors.first().cloned().unwrap_or_default();}
        Self::card(ui).show(ui,|ui|{
            ui.strong("Fotografía del color seleccionado");
            ui.horizontal_wrapped(|ui|{Self::combo(ui,"photocolor","COLOR",&mut self.photo_color,&colors);
                if ui.button("Subir JPG / PNG").clicked(){if let Some(path)=rfd::FileDialog::new().add_filter("Imagen",&["png","jpg","jpeg"]).pick_file(){let result=fs::read(path).map_err(|e|e.into()).and_then(|b|store_photo(&b));self.apply_photo(result)}}
                ui.add(egui::TextEdit::singleline(&mut self.photo_url).hint_text("https://…/imagen.jpg").desired_width(300.));
                if ui.button("Descargar imagen").clicked(){let r=download_photo(self.photo_url.trim());self.apply_photo(r)}
            });
        });
        egui::Grid::new("mastercolors").striped(true).spacing([20.,12.]).show(ui,|ui|{
            for h in ["Foto","Color","Entrega por defecto",""]{ui.strong(h);}ui.end_row();
            for r in records{self.image(ui,&r.model,&r.color,100.,65.);ui.strong(&r.color);
                let mut m=r.delivery.clone();egui::ComboBox::from_id_source(("default",&r.model,&r.color)).selected_text(&m).show_ui(ui,|ui|{for month in months(){ui.selectable_value(&mut m,month.clone(),month);}});
                if m!=r.delivery{default_delivery(&mut self.c,&r.model,&r.color,&m);self.changed_catalog();self.sync_month();}
                if ui.button("Eliminar color").clicked(){self.remove=Some((r.model.clone(),Some(r.color.clone())))}ui.end_row();
            }
        });
    }
    fn apply_photo(&mut self,r:Result<String>){
        match r{Ok(name)=>{if let Some(rec)=self.c.colors.iter_mut().find(|r|r.model==self.master_model&&r.color==self.photo_color){rec.photo=name;self.changed_catalog();}else{self.notice="Selecciona primero un modelo y color.".into()}},Err(e)=>self.notice=format!("No se pudo cargar la imagen: {e}")}
    }
    fn packs_ui(&mut self,ui:&mut egui::Ui){
        ui.heading("Surtidos");Self::card(ui).show(ui,|ui|{
            ui.strong("Añadir surtido");ui.horizontal_wrapped(|ui|{
                ui.label("Sufijo (3 caracteres)");ui.text_edit_singleline(&mut self.new_suffix);Self::combo(ui,"packkind","TIPO",&mut self.new_kind,&["W".into(),"M".into()]);
                ui.label("Pares por caja");ui.add(egui::DragValue::new(&mut self.new_pairs).clamp_range(1..=999));
                if ui.button("Crear surtido").clicked(){match add_pack(&mut self.c,&self.new_suffix.trim().to_uppercase(),&self.new_kind,self.new_pairs){Ok(())=>{self.new_suffix.clear();self.changed_catalog()},Err(e)=>self.notice=e.to_string()}}
            });ui.small("Se crearán las referencias de todos los modelos y colores compatibles con el tipo W o M.");
        });
        egui::Grid::new("packs").striped(true).show(ui,|ui|{for s in ["PACK","Pares","Tipo","Sufijo","Disponibilidad"]{ui.strong(s);}ui.end_row();for (p,n,g,s,d) in &self.c.packs{ui.label(p);ui.label(n.to_string());ui.label(g);ui.label(s);ui.label(d);ui.end_row();}});
    }

}
impl eframe::App for App{
 fn update(&mut self,ctx:&egui::Context,_frame:&mut eframe::Frame){
   if self.smoke>0{self.smoke+=1;if self.smoke>4{ctx.send_viewport_cmd(egui::ViewportCommand::Close);}else{ctx.request_repaint();}}
   egui::TopBottomPanel::top("header").frame(egui::Frame::none().fill(GREEN).inner_margin(egui::Margin::symmetric(20.,13.))).show(ctx,|ui|{
      ui.horizontal_wrapped(|ui|{
        ui.label(RichText::new("COOLWAY").size(30.).strong().color(Color32::WHITE));ui.label(RichText::new("FW27  /  Sistema de pedidos").color(SAGE).size(15.));
        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center),|ui|{ui.label(RichText::new("Escritorio · v3.0").color(SAGE).size(12.));});
      });
   });
   egui::TopBottomPanel::top("nav").frame(egui::Frame::none().fill(Color32::WHITE).inner_margin(egui::Margin::symmetric(20.,9.))).show(ctx,|ui|{
      ui.horizontal_wrapped(|ui|{
        for (name,target,active) in [("Pedido",Page::Order,self.page==Page::Order),("Catálogo",Page::Catalog,self.page==Page::Catalog),("Entregas",Page::July,matches!(self.page,Page::July|Page::September)),("Datos maestros",Page::Models,matches!(self.page,Page::Models|Page::Tariffs|Page::Packs|Page::References))]{
           if ui.add(egui::Button::new(RichText::new(name).size(16.).strong().color(GREEN)).fill(if active{SAGE}else{Color32::WHITE})).clicked(){self.page=target;}
        }
      });
      if matches!(self.page,Page::July|Page::September){ui.horizontal(|ui|{ui.selectable_value(&mut self.page,Page::July,"Julio");ui.selectable_value(&mut self.page,Page::September,"Septiembre");});}
      if matches!(self.page,Page::Models|Page::Tariffs|Page::Packs|Page::References){ui.horizontal(|ui|{for (p,n) in [(Page::Models,"Modelos y colores"),(Page::Tariffs,"Tarifas"),(Page::Packs,"Surtidos"),(Page::References,"Referencias")]{ui.selectable_value(&mut self.page,p,n);}});}
   });
   egui::TopBottomPanel::bottom("status").show(ctx,|ui|{ui.horizontal(|ui|{ui.small("Motor y gráficos Rust · Datos locales");ui.separator();ui.small(&self.notice);});});
   egui::CentralPanel::default().frame(egui::Frame::none().fill(CREAM).inner_margin(egui::Margin::same(22.))).show(ctx,|ui|{
      egui::ScrollArea::vertical().id_source("main_scroll").show(ui,|ui|{
       match self.page{
        Page::Order=>self.order_ui(ui),Page::Catalog=>self.catalog_ui(ui),
        Page::July|Page::September=>{let m=if self.page==Page::July{"JULIO"}else{"SEPTIEMBRE"};ui.horizontal(|ui|{ui.heading(format!("Entrega {m}"));if ui.button("Exportar Excel").clicked(){self.export()}});self.summary(ui,Some(m));ui.separator();self.order_table(ui,Some(m),false)},
        Page::Tariffs=>self.tariffs_ui(ui),
        Page::Models=>self.models_ui(ui),Page::Packs=>self.packs_ui(ui),
        Page::References=>{ui.heading("Referencias base");egui::Grid::new("refs").striped(true).show(ui,|ui|{for s in ["Modelo","Color","Tipo","Referencia","Entrega"]{ui.strong(s);}ui.end_row();for (m,c,t,r,d) in &self.c.refs{ui.label(m);ui.label(c);ui.label(t);ui.label(r);ui.label(d);ui.end_row();}});}
       }
      });
   });
   if let Some((m,col))=self.remove.clone(){
       egui::Window::new("Confirmar eliminación").collapsible(false).resizable(false).anchor(egui::Align2::CENTER_CENTER,[0.,0.]).show(ctx,|ui|{
           ui.label(format!("Eliminar {} {} y sus referencias. También se eliminarán las líneas correspondientes del pedido.",m,col.as_deref().unwrap_or("")));
           ui.horizontal(|ui|{if ui.button("Cancelar").clicked(){self.remove=None;}if ui.button("Eliminar definitivamente").clicked(){remove_data(&mut self.c,&m,col.as_deref());self.remove=None;self.changed_catalog();}});
       });
   }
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
fn fixture()->Catalog {Catalog{products:vec![],models:vec![],tarifas:vec![],packs:vec![],refs:vec![],colors:vec![]}}
fn self_test()->Result<()>{
    let mut c=fixture();let mut o=Order::default();o.shop="Prueba & prueba".into();
    add_model(&mut c,"TEST",37.5,90.)?;add_pack(&mut c,"00I","W",12)?;add_color(&mut c,"TEST","BGE","JULIO","TEST","")?;
    let p=c.products[0].clone();add(&mut o,&p,2)?;add(&mut o,&p,3)?;assert_eq!(totals(&c,&o,None),Total{boxes:5,pairs:60,cents:225000});
    move_line(&mut o,&p,"SEPTIEMBRE")?;assert_eq!(totals(&c,&o,Some("JULIO")),Total::default());assert_eq!(totals(&c,&o,Some("SEPTIEMBRE")).boxes,5);
    add_pack(&mut c,"123","W",8)?;add_color(&mut c,"TEST","GRAY","JULIO","GRAY","")?;assert_eq!(c.products.len(),4);
    let img=image::RgbaImage::from_pixel(32,20,image::Rgba([100,150,90,255]));let tmp=env::temp_dir().join(format!("coolway-test-{}",std::process::id()));fs::create_dir_all(tmp.join("photos"))?;img.save(tmp.join("photos/test.png"))?;c.colors[0].photo="test.png".into();
    let out=env::args().nth(2).map(PathBuf::from).unwrap_or(tmp.join("pedido.xlsx"));export_xlsx(&tmp,&out,&c,&o)?;
    assert!(fs::metadata(&out)?.len()>1000);remove_data(&mut c,"TEST",Some("GRAY"));assert_eq!(c.products.len(),2);remove_data(&mut c,"TEST",None);clean(&c,&mut o);assert!(o.lines.is_empty());println!("PASS Rust model/color/pack CRUD, quantity aggregation, delivery moves, image and native XLSX export");Ok(())
}
fn main()->Result<()>{
    if env::args().any(|a|a=="--self-test"){return self_test()}
    let smoke=env::args().any(|a|a=="--smoke-gui");
    let (res,c)=if smoke{let mut c=fixture();add_model(&mut c,"TEST",37.5,90.)?;add_pack(&mut c,"00I","W",12)?;add_color(&mut c,"TEST","BGE","JULIO","TEST","")?;(env::temp_dir(),c)}else{
        let res=resource_dir()?;let packaged=fs::read(res.join("catalog.json"))?;
        let bytes=fs::read(data_dir().join("catalog-v3.json")).unwrap_or(packaged);let c:Catalog=serde_json::from_slice(&bytes)?;(res,c)
    };
    let options=eframe::NativeOptions{viewport:egui::ViewportBuilder::default().with_inner_size([1250.,820.]).with_min_inner_size([760.,520.]),renderer:eframe::Renderer::Glow,..Default::default()};
    eframe::run_native("COOLWAY FW27 · Pedidos",options,Box::new(move|cc|{let mut app=App::new(res,c,&cc.egui_ctx);if smoke{app.smoke=1;}Box::new(app)})).map_err(|e|e.to_string().into())
}
