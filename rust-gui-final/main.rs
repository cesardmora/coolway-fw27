use eframe::egui::{self, Color32, RichText, TextureHandle};
use serde::{Deserialize, Serialize};
use std::{collections::{BTreeMap, BTreeSet, HashMap}, env, fs, io::Read, path::{Path, PathBuf}};
use rust_xlsxwriter::{Workbook, Format, FormatAlign, Image};
type Result<T> = std::result::Result<T, Box<dyn std::error::Error>>;
const GREEN:Color32=Color32::from_rgb(32,77,56);
const HEADER:Color32=Color32::from_rgb(23,45,34);
const INK:Color32=Color32::from_rgb(23,40,33);
const MUTED:Color32=Color32::from_rgb(107,117,109);
const LINE:Color32=Color32::from_rgb(225,228,220);
const BUTTON:Color32=Color32::from_rgb(232,236,228);
const METRIC:Color32=Color32::from_rgb(244,246,239);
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
// Rutas de datos del usuario: conservar pedidos y catálogo entre compilaciones.
fn data_dir()->PathBuf{
    if env::args().any(|a|a=="--ui-test"){return env::temp_dir().join(format!("coolway-ui-test-{}",std::process::id()));}
    if cfg!(target_os="windows"){
        env::var_os("LOCALAPPDATA").or_else(||env::var_os("APPDATA"))
            .or_else(||env::var_os("USERPROFILE")).map(PathBuf::from)
            .unwrap_or_else(||PathBuf::from(".")).join("COOLWAY FW27")
    }else if cfg!(target_os="macos"){
        env::var_os("HOME").map(PathBuf::from).unwrap_or_else(||PathBuf::from("."))
            .join("Library/Application Support/COOLWAY FW27")
    }else{
        env::var_os("XDG_DATA_HOME").map(PathBuf::from)
            .or_else(||env::var_os("HOME").map(|h|PathBuf::from(h).join(".local/share")))
            .unwrap_or_else(||PathBuf::from(".")).join("COOLWAY FW27")
    }
}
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
fn remove_pack(c:&mut Catalog,code:&str){
    c.packs.retain(|p|p.0!=code);
    c.products.retain(|p|p.pack!=code);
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
// Recursos tanto en el proyecto Cargo como en la distribución .app o .exe.
fn resource_dir()->Result<PathBuf>{
    let valid=|p:&Path|p.join("catalog.json").is_file()&&p.join("photos").is_dir();
    if let Some(p)=env::var_os("COOLWAY_RESOURCES"){
        let p=PathBuf::from(p);
        if valid(&p){return Ok(p)}
        return Err(format!("COOLWAY_RESOURCES no contiene el catálogo y fotos: {}",p.display()).into())
    }
    let exe=env::current_exe()?;
    let dir=exe.parent().ok_or("Ruta del ejecutable no disponible")?;
    let candidates=[
        dir.join("resources"), // Windows: junto al .exe
        dir.join("../Resources"), // macOS: dentro de la .app
        PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("resources"), // cargo run
        env::current_dir()?.join("resources"),
    ];
    for p in candidates{if valid(&p){return Ok(p)}}
    Err("No se encuentra resources/catalog.json y resources/photos. Mantén juntos los archivos del proyecto o de la distribución.".into())
}
fn state_file()->PathBuf{data_dir().join("pedido-rust-v3.json")}
fn save_order(path:&Path,o:&Order)->Result<()>{
    if let Some(p)=path.parent(){fs::create_dir_all(p)?;}
    let temp=path.with_extension("json.tmp");fs::write(&temp,serde_json::to_vec_pretty(o)?)?;fs::rename(temp,path)?;Ok(())
}
#[derive(Clone,Copy,PartialEq,Eq,Hash)]enum Page{Order,Catalog,Delivery,Tariffs,Packs,References,Models}
#[derive(Clone,Copy,PartialEq,Eq)]enum Editor{Model,Color,Photo,Pack}
#[derive(Default)]
struct UiQa { trigger:String, fired:bool, tiles:Vec<(egui::Rect,egui::Rect,egui::Rect)>, }
fn hit(response:egui::Response,qa:&mut Option<UiQa>,id:impl AsRef<str>)->bool{
    if let Some(q)=qa{if !q.fired&&q.trigger==id.as_ref()&&response.enabled(){q.fired=true;return true;}}
    response.clicked()
}
struct App {
    qa:Option<UiQa>,
    res:PathBuf,c:Catalog,o:Order,model:String,color:String,pack:String,quantity:u32,
    page:Page,search:String,delivery:String,notice:String,clear:bool,import:Option<Order>,dirty:bool,
    images:HashMap<String,TextureHandle>,
    order_month:String, master_model:String, new_model:String, new_price:f64, new_pvpr:f64,
    new_color:String, new_month:String, base_w:String, base_m:String, new_suffix:String, new_kind:String, new_pairs:u32,
    photo_url:String, photo_color:String, remove:Option<(String,Option<String>)>, remove_pack:Option<String>, editor:Option<Editor>, model_filter:String, smoke:u32,
}
impl App{
    fn new(res:PathBuf,c:Catalog,ctx:&egui::Context)->Self{
        let mut o=fs::read(state_file()).or_else(|_|fs::read(data_dir().join("pedido-rust-v2.json"))).ok().and_then(|b|serde_json::from_slice::<Order>(&b).ok()).unwrap_or_default();clean(&c,&mut o);
        let mut vis=egui::Visuals::light();
        vis.panel_fill=CREAM;vis.window_fill=Color32::WHITE;
        vis.extreme_bg_color=Color32::WHITE;
        vis.widgets.inactive.rounding=egui::Rounding::same(7.);
        vis.widgets.inactive.weak_bg_fill=Color32::WHITE;
        vis.widgets.inactive.bg_fill=Color32::WHITE;
        vis.widgets.inactive.bg_stroke=egui::Stroke::new(1.,LINE);
        vis.widgets.hovered.rounding=egui::Rounding::same(7.);
        vis.widgets.hovered.bg_fill=METRIC;vis.widgets.hovered.weak_bg_fill=METRIC;
        vis.widgets.hovered.bg_stroke=egui::Stroke::new(1.,Color32::from_rgb(145,173,121));
        vis.selection.bg_fill=Color32::from_rgb(206,233,220);
        vis.widgets.active.bg_fill=Color32::from_rgb(195,225,212);ctx.set_visuals(vis);
        ctx.style_mut(|s|{
            s.spacing.item_spacing=egui::vec2(10.,12.);
            s.spacing.button_padding=egui::vec2(10.,7.);
            s.spacing.interact_size.y=34.;
            s.text_styles.insert(egui::TextStyle::Body,egui::FontId::proportional(14.));
            s.text_styles.insert(egui::TextStyle::Button,egui::FontId::proportional(14.));
            s.text_styles.insert(egui::TextStyle::Small,egui::FontId::proportional(12.));
            s.text_styles.insert(egui::TextStyle::Heading,egui::FontId::proportional(20.));
        });
        let first=c.models.first().cloned().unwrap_or_default();
        let mut a=Self{qa:None,res,c,o,model:first,color:String::new(),pack:String::new(),quantity:1,page:Page::Order,search:String::new(),delivery:"TODAS".into(),notice:String::new(),clear:false,import:None,dirty:false,images:HashMap::new(),order_month:"JULIO".into(),master_model: String::new(),new_model:String::new(),new_price:0.,new_pvpr:0.,new_color:String::new(),new_month:"JULIO".into(),base_w:String::new(),base_m:String::new(),new_suffix:String::new(),new_kind:"W".into(),new_pairs:12,photo_url:String::new(),photo_color:String::new(),remove:None,remove_pack:None,editor:None,model_filter:"TODOS".into(),smoke:0};a.fix();a.sync_month();a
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
    fn changed_catalog(&mut self){clean(&self.c,&mut self.o);self.fix();self.dirty=true;self.notice=match save_catalog(&self.c){Ok(())=>"Catálogo guardado en este equipo.".into(),Err(e)=>format!("Error al guardar catálogo: {e}")};}
    fn card(_ui:&egui::Ui)->egui::Frame{egui::Frame::none().fill(Color32::WHITE).stroke(egui::Stroke::new(1.,LINE)).rounding(egui::Rounding::same(12.)).inner_margin(egui::Margin::same(18.))}
    
    fn save(&mut self){match save_order(&state_file(),&self.o){Ok(())=>{if self.notice.is_empty(){self.notice="Pedido guardado en este equipo.".into()}},Err(e)=>self.notice=format!("No se ha podido guardar: {e}")};self.dirty=false}
    fn texture_for(&mut self,ctx:&egui::Context,model:&str,color:&str)->Option<TextureHandle>{
        let name=self.c.colors.iter().find(|x|x.model==model&&x.color==color)?.photo.clone();
        if name.is_empty(){return None}
        if !self.images.contains_key(&name){
            if let Ok(img)=image::open(photo_path(&self.res,&name)){
                let img=img.into_rgba8();let size=[img.width() as usize,img.height() as usize];
                let image=egui::ColorImage::from_rgba_unmultiplied(size,img.as_raw());
                self.images.insert(name.clone(),ctx.load_texture(&name,image,egui::TextureOptions::LINEAR));
            }
        }
        self.images.get(&name).cloned()
    }
    fn image(&mut self,ui:&mut egui::Ui,model:&str,color:&str,width:f32,height:f32){
        let (rect,_)=ui.allocate_exact_size(egui::vec2(width,height),egui::Sense::hover());
        if let Some(tex)=self.texture_for(ui.ctx(),model,color){
            let ratio=(width/tex.size_vec2().x).min(height/tex.size_vec2().y);
            let fitted=egui::Rect::from_center_size(rect.center(),tex.size_vec2()*ratio);
            ui.painter().image(tex.id(),fitted,egui::Rect::from_min_max(egui::pos2(0.,0.),egui::pos2(1.,1.)),Color32::WHITE);
        }else{ui.painter().text(rect.center(),egui::Align2::CENTER_CENTER,"Sin imagen",egui::FontId::proportional(12.),MUTED);}
    }
    // Componentes visuales del diseño original, sin HTML ni JavaScript.
    fn label_field(ui:&mut egui::Ui,label:&str){ui.label(RichText::new(label).size(12.).color(MUTED).strong());}
    fn field_combo(ui:&mut egui::Ui,id:&str,label:&str,value:&mut String,choices:&[String],w:f32){
        ui.vertical(|ui|{ui.set_width(w);ui.spacing_mut().item_spacing.y=5.;Self::label_field(ui,label);
            egui::ComboBox::from_id_source(id).width((w-2.).max(60.)).selected_text(value.as_str()).show_ui(ui,|ui|{
              for s in choices{ui.selectable_value(value,s.clone(),s);}
            });
        });
    }
    fn primary(label:&str)->egui::Button<'_>{
        egui::Button::new(RichText::new(label).strong().color(Color32::WHITE)).fill(GREEN).stroke(egui::Stroke::NONE)
    }
    fn neutral(label:&str)->egui::Button<'_>{
        egui::Button::new(RichText::new(label).strong().color(INK)).fill(BUTTON).stroke(egui::Stroke::NONE)
    }
    fn danger(label:&str)->egui::Button<'_>{
        egui::Button::new(RichText::new(label).strong().color(Color32::from_rgb(167,53,44))).fill(Color32::from_rgb(248,234,230)).stroke(egui::Stroke::NONE)
    }
    fn page_title(ui:&mut egui::Ui,title:&str,subtitle:&str){
        ui.vertical(|ui|{ui.spacing_mut().item_spacing.y=4.;ui.label(RichText::new(title).size(31.).strong().color(INK));ui.label(RichText::new(subtitle).size(14.).color(MUTED));});
    }
    fn empty_table(ui:&mut egui::Ui){
        ui.allocate_ui_with_layout(egui::vec2(ui.available_width(),92.),egui::Layout::centered_and_justified(egui::Direction::TopDown),|ui|{ui.label(RichText::new("Todavía no hay líneas en este pedido.").color(MUTED));});
    }
    fn table_row(ui:&mut egui::Ui,width:f32,weights:&[f32],height:f32,mut f:impl FnMut(&mut egui::Ui,usize)){
        let sum:f32=weights.iter().sum();
        ui.horizontal(|ui|{
            ui.spacing_mut().item_spacing.x=0.;
            for (i,w) in weights.iter().enumerate(){
                let cell=(width*(*w)/sum).max(15.);
                ui.allocate_ui_with_layout(egui::vec2(cell,height),egui::Layout::left_to_right(egui::Align::Center),|ui|{
                    ui.set_min_size(egui::vec2(cell,height));ui.set_max_width(cell);ui.add_space(7.);f(ui,i);
                });
            }
        });
    }
    fn table_head(ui:&mut egui::Ui,width:f32,weights:&[f32],labels:&[&str]){
        egui::Frame::none().fill(Color32::from_rgb(241,243,237)).show(ui,|ui|{
            Self::table_row(ui,width,weights,31.,|ui,i|{ui.label(RichText::new(labels[i]).size(11.).strong().color(MUTED));});
        });
    }
    fn table_text(ui:&mut egui::Ui,value:impl Into<String>){ui.label(RichText::new(value.into()).size(13.).color(INK));}
    fn tag(ui:&mut egui::Ui,value:&str){
        egui::Frame::none().fill(SAGE).rounding(egui::Rounding::same(11.)).inner_margin(egui::Margin::symmetric(8.,3.)).show(ui,|ui|{ui.label(RichText::new(value).size(11.).strong().color(GREEN));});
    }
    fn summary(&self,ui:&mut egui::Ui,month:Option<&str>){
        let t=totals(&self.c,&self.o,month);
        let width=(ui.available_width()-2.*ui.spacing().item_spacing.x)/3.;
        ui.horizontal(|ui|{
            for(label,value)in[("Cajas",t.boxes.to_string()),("Pares",t.pairs.to_string()),("Importe neto",money(t.cents))]{
                egui::Frame::none().fill(SAGE).rounding(egui::Rounding::same(9.)).inner_margin(egui::Margin::symmetric(19.,12.)).show(ui,|ui|{ui.vertical(|ui|{
                    ui.set_width((width-38.).max(78.));ui.spacing_mut().item_spacing.y=5.;
                    ui.label(RichText::new(label).size(12.).color(GREEN));
                    ui.label(RichText::new(value).size(28.).strong().color(INK));
                });});
            }
        });
    }
    fn actions(&mut self,ui:&mut egui::Ui){
        // El llamador dispone los botones de derecha a izquierda.
        if hit(ui.add(egui::Button::new(RichText::new("Exportar Excel").color(Color32::WHITE).strong()).fill(GREEN).stroke(egui::Stroke::NONE)),&mut self.qa,"export"){self.export()}
        if hit(ui.add(egui::Button::new(RichText::new("Borrar pedido").color(Color32::from_rgb(167,53,44)).strong()).fill(Color32::from_rgb(248,234,230)).stroke(egui::Stroke::NONE)),&mut self.qa,"clear"){self.clear=true}
        if hit(ui.add(egui::Button::new(RichText::new("Abrir copia").color(INK).strong()).fill(BUTTON).stroke(egui::Stroke::NONE)),&mut self.qa,"restore"){self.restore()}
        if hit(ui.add(egui::Button::new(RichText::new("Guardar copia").color(INK).strong()).fill(BUTTON).stroke(egui::Stroke::NONE)),&mut self.qa,"backup"){self.backup()}
    }
    fn save_dialog(&self,name:&str,label:&str,ext:&str)->Option<PathBuf>{
        if self.qa.is_some(){return Some(data_dir().join(name))}
        rfd::FileDialog::new().set_file_name(name).add_filter(label,&[ext]).save_file()
    }
    fn open_dialog(&self,label:&str,extensions:&[&str],test_name:&str)->Option<PathBuf>{
        if self.qa.is_some(){return Some(data_dir().join(test_name))}
        rfd::FileDialog::new().add_filter(label,extensions).pick_file()
    }
    fn export_csv(&mut self){
        if let Some(path)=self.save_dialog("COOLWAY_FW27_PEDIDO.csv","CSV","csv"){
            fn cell(s:&str)->String{let mut s=s.to_string();if matches!(s.chars().next(),Some('='|'+'|'-'|'@')){s.insert(0,'\'');}format!("\"{}\"",s.replace('"',"\"\""))}
            let mut out="\u{feff}Mod.;Color;Surtido;Cajas;Pares;Total Pares;Precio;Total;PVPR;Entrega;Ref.\r\n".to_string();
            for p in ordered(&self.c,&self.o){let q=self.o.lines[&p.key()];let [pr,pv]=price(&self.o,&p);let pairs=q as u64*p.pairs as u64;
                let dec=|n:i64|format!("{:.2}",n as f64/100.).replace('.',",");
                out.push_str(&format!("{};{};{};{};{};{};{};{};{};{};{}\r\n",cell(&p.model),cell(&p.color),cell(&p.pack),q,p.pairs,pairs,dec(pr),dec(pairs as i64*pr),dec(pv),cell(&p.sheet),cell(&p.reference)));
            }
            self.notice=match fs::write(&path,out){Ok(())=>format!("CSV guardado: {}",path.display()),Err(e)=>format!("Error al exportar CSV: {e}")};
        }
    }
    fn export(&mut self){
        let name=format!("COOLWAY_FW27_{}.xlsx",if self.o.shop.trim().is_empty(){"PEDIDO".to_owned()}else{self.o.shop.chars().map(|c|if c.is_alphanumeric(){c}else{'_'}).collect()});
        if let Some(path)=self.save_dialog(&name,"Excel","xlsx"){
            match export_xlsx(&self.res,&path,&self.c,&self.o){Ok(())=>self.notice=format!("Excel guardado: {}",path.display()),Err(e)=>self.notice=format!("Error al exportar: {e}")}
        }
    }
    fn backup(&mut self){if let Some(path)=self.save_dialog("COOLWAY_FW27_copia.json","Copia de pedido","json"){match save_order(&path,&self.o){Ok(())=>self.notice="Copia guardada.".into(),Err(e)=>self.notice=format!("Error: {e}")}}}
    fn restore(&mut self){if let Some(path)=self.open_dialog("Copia de pedido",&["json"],"COOLWAY_FW27_copia.json"){
        match fs::read(&path).map_err(|e|e.to_string()).and_then(|b|serde_json::from_slice::<Order>(&b).map_err(|e|e.to_string())){Ok(mut o)=>{clean(&self.c,&mut o);self.import=Some(o)},Err(e)=>self.notice=format!("No se pudo abrir la copia: {e}")}
    }}
    fn order_table(&mut self,ui:&mut egui::Ui,month:Option<&str>,editable:bool){
        let ps:Vec<Product>=ordered(&self.c,&self.o).into_iter().filter(|p|month.is_none()||month==Some(p.sheet.as_str())).collect();
        if ps.is_empty(){Self::empty_table(ui);return}
        let mut delete=Vec::new();let mut change=Vec::new();let mut moves=Vec::new();
        let width=ui.available_width().max(1120.);
        let weights=[82.,90.,64.,75.,68.,88.,90.,84.,95.,82.,108.,136.,44.];
        let labels=["","MODELO","COLOR","SURTIDO","CAJAS","PARES/CAJA","TOTAL PARES","PRECIO","TOTAL","PVPR","ENTREGA","REF.",""];
        egui::ScrollArea::horizontal().id_source(("table",month)).show(ui,|ui|{
            ui.spacing_mut().item_spacing.y=3.;
            Self::table_head(ui,width,&weights,&labels);
            for p in ps{
                ui.push_id(p.key(),|ui|{
                    let k=p.key();let q=self.o.lines[&k];let [pr,pv]=price(&self.o,&p);
                    Self::table_row(ui,width,&weights,49.,|ui,i|{
                        match i{
                            0=>self.image(ui,&p.model,&p.color,58.,38.),
                            1=>{ui.label(RichText::new(&p.model).size(13.).strong());},
                            2=>Self::table_text(ui,p.color.clone()),3=>Self::table_text(ui,p.pack.clone()),
                            4=>{if editable{let mut n=q;if ui.add_sized([48.,29.],egui::DragValue::new(&mut n).clamp_range(1..=999999)).changed(){change.push((k.clone(),n));}}else{Self::table_text(ui,q.to_string());}},
                            5=>Self::table_text(ui,p.pairs.to_string()),6=>Self::table_text(ui,(q as u64*p.pairs as u64).to_string()),
                            7=>Self::table_text(ui,money(pr)),
                            8=>{ui.label(RichText::new(money(q as i64*p.pairs as i64*pr)).size(13.).strong());},
                            9=>Self::table_text(ui,money(pv)),
                            10=>{if editable{let mut m=p.sheet.clone();ui.spacing_mut().interact_size.y=26.;egui::ComboBox::from_id_source(("month",&k)).width(85.).selected_text(RichText::new(&m).size(11.).color(GREEN).strong()).show_ui(ui,|ui|{for v in months(){ui.selectable_value(&mut m,v.clone(),v);}});if m!=p.sheet{moves.push((p.clone(),m));}}else{Self::tag(ui,&p.sheet);}},
                            11=>{ui.label(RichText::new(&p.reference).size(12.));},
                            12=>{if editable&&hit(ui.add(Self::danger("×")).on_hover_text("Eliminar línea"),&mut self.qa,"line-delete"){delete.push(k.clone());}},
                            _=>{}
                        }
                    });
                    ui.separator();
                });
            }
        });
        if !delete.is_empty()||!change.is_empty(){for k in delete{self.o.lines.remove(&k);}for(k,n)in change{self.o.lines.insert(k,n);}self.dirty=true}
        for (p,m) in moves{match move_line(&mut self.o,&p,&m){Ok(())=>self.dirty=true,Err(e)=>self.notice=e}}
    }
    fn order_ui(&mut self,ui:&mut egui::Ui){
        let total_width=ui.available_width();
        // Cabecera de página: título a la izquierda y acciones a la derecha.
        ui.horizontal_top(|ui|{
            ui.vertical(|ui|{
                ui.spacing_mut().item_spacing.y=4.;
                ui.label(RichText::new("Nuevo pedido").size(31.).strong().color(INK));
                ui.label(RichText::new("COOLWAY · Colección otoño/invierno 2027").size(14.).color(MUTED));
            });
            if total_width>=830.{
                ui.allocate_ui_with_layout(egui::vec2(ui.available_width(),45.),egui::Layout::right_to_left(egui::Align::Center),|ui|self.actions(ui));
            }
        });
        if total_width<830.{
            ui.allocate_ui_with_layout(egui::vec2(total_width,36.),egui::Layout::right_to_left(egui::Align::Center),|ui|self.actions(ui));
        }
        // Cliente y agente en columnas de igual tamaño.
        Self::card(ui).show(ui,|ui|{
            ui.set_width(total_width-38.);
            ui.columns(2,|cols|{
                cols[0].spacing_mut().item_spacing.y=5.;
                Self::label_field(&mut cols[0],"Cliente / tienda");
                let w=cols[0].available_width();
                self.dirty|=cols[0].add_sized([w,35.],egui::TextEdit::singleline(&mut self.o.shop).hint_text("Nombre del cliente")).changed();
                cols[1].spacing_mut().item_spacing.y=5.;
                Self::label_field(&mut cols[1],"Agente");
                let w=cols[1].available_width();
                self.dirty|=cols[1].add_sized([w,35.],egui::TextEdit::singleline(&mut self.o.agent).hint_text("Nombre del agente")).changed();
            });
        });

        // Ficha del producto: fotografía, selectores y cinco indicadores.
        Self::card(ui).show(ui,|ui|{
            ui.set_width(total_width-38.);
            let preview=self.current();
            let photo_w=if total_width>=950.{218.}else{170.};
            ui.horizontal_top(|ui|{
                ui.allocate_ui_with_layout(egui::vec2(photo_w,0.),egui::Layout::top_down(egui::Align::Min),|ui|{
                    ui.set_width(photo_w);
                    egui::Frame::none().fill(Color32::from_rgb(242,244,239)).rounding(egui::Rounding::same(9.)).show(ui,|ui|{
                        ui.set_width(photo_w);ui.set_min_height(155.);
                        ui.vertical_centered(|ui|{
                            ui.add_space(6.);
                            if let Some(p)=&preview{self.image(ui,&p.model,&p.color,photo_w-10.,143.)}else{ui.label("Sin imagen");}
                        });
                    });
                    if let Some(p)=&preview{ui.label(RichText::new(format!("{} · {}",p.model,p.color)).color(MUTED));}
                });
                ui.add_space(8.);
                let right_w=(total_width-38.-photo_w-28.).max(290.);
                ui.allocate_ui_with_layout(egui::vec2(right_w,0.),egui::Layout::top_down(egui::Align::Min),|ui|{
                    ui.set_width(right_w);
                    ui.label(RichText::new("Añadir calzado").size(20.).strong().color(INK));
                    let choices=self.c.models.clone();let old=self.model.clone();
                    let gap=ui.spacing().item_spacing.x;
                    let field_w=if right_w>=680.{((right_w-88.-100.-4.*gap-18.)/3.).max(90.)}else{((right_w-2.*gap)/3.).max(88.)};
                    ui.horizontal_wrapped(|ui|{
                        Self::field_combo(ui,"model","Modelo",&mut self.model,&choices,field_w);
                        if self.model!=old{self.fix();self.sync_month();}
                        let colors=self.colors();let old=self.color.clone();
                        Self::field_combo(ui,"color","Color",&mut self.color,&colors,field_w);
                        if self.color!=old{self.fix();self.sync_month();}
                        let packs=self.packs();
                        Self::field_combo(ui,"pack","Surtido",&mut self.pack,&packs,field_w);
                        ui.vertical(|ui|{ui.set_width(88.);ui.spacing_mut().item_spacing.y=5.;Self::label_field(ui,"Cajas");ui.add_sized([88.,34.],egui::DragValue::new(&mut self.quantity).clamp_range(1..=999999));});
                        ui.vertical(|ui|{
                            ui.spacing_mut().item_spacing.y=5.;ui.label(RichText::new(" ").size(12.));
                            if hit(ui.add_enabled(self.current().is_some(),egui::Button::new(RichText::new("+ Añadir").color(Color32::WHITE).strong()).fill(GREEN).stroke(egui::Stroke::NONE).min_size(egui::vec2(100.,34.))),&mut self.qa,"line-add"){
                                if let Some(p)=self.current(){match add(&mut self.o,&p,self.quantity){Ok(())=>{self.dirty=true;self.quantity=1;},Err(e)=>self.notice=e}}
                            }
                        });
                    });
                    if let Some(p)=self.current(){let [pr,pv]=price(&self.o,&p);
                        let mw=if right_w>=810.{(right_w-4.*gap)/5.}else{(right_w-2.*gap)/3.};
                        ui.horizontal_wrapped(|ui|{
                            for(label,value)in[("Pares/caja",p.pairs.to_string()),("Precio",money(pr)),("PVPR",money(pv)),("Entrega",p.sheet.clone()),("Referencia",p.reference.clone())]{
                                egui::Frame::none().fill(METRIC).rounding(egui::Rounding::same(7.)).inner_margin(egui::Margin::same(11.)).show(ui,|ui|{ui.vertical(|ui|{
                                    ui.set_width((mw-24.).max(60.));ui.set_min_height(48.);ui.spacing_mut().item_spacing.y=3.;
                                    ui.label(RichText::new(label).size(11.).color(MUTED));
                                    if label=="Entrega"{
                                        // En el diseño original la entrega es una tarjeta; ahora es editable.
                                        ui.spacing_mut().interact_size.y=24.;egui::ComboBox::from_id_source("order_month").width((mw-30.).max(60.)).selected_text(RichText::new(&self.order_month).size(15.).strong().color(INK)).show_ui(ui,|ui|{for m in months(){ui.selectable_value(&mut self.order_month,m.clone(),m);}});
                                    }else{
                                        ui.label(RichText::new(value).size(if label=="Referencia"{14.}else{19.}).strong().color(INK));
                                    }
                                });});
                            }
                        });
                        ui.label(RichText::new(format!("{} pares · {}",p.pairs as u64*self.quantity as u64,money(p.pairs as i64*self.quantity as i64*pr))).size(14.).color(MUTED));
                    }else{ui.label("Selecciona un modelo, color y surtido disponibles.");}
                });
            });
        });
        self.summary(ui,None);
        Self::card(ui).show(ui,|ui|{
            ui.set_width(total_width-38.);
            ui.horizontal(|ui|{
                ui.label(RichText::new(format!("Líneas del pedido ({})",self.o.lines.len())).size(19.).strong().color(INK));
                ui.allocate_ui_with_layout(egui::vec2(ui.available_width(),34.),egui::Layout::right_to_left(egui::Align::Center),|ui|{
                    if hit(ui.add(egui::Button::new(RichText::new("CSV").strong().color(INK)).fill(BUTTON).stroke(egui::Stroke::NONE)),&mut self.qa,"csv"){self.export_csv();}
                });
            });
            if self.o.lines.is_empty(){
                ui.allocate_ui_with_layout(egui::vec2(ui.available_width(),100.),egui::Layout::centered_and_justified(egui::Direction::TopDown),|ui|{
                    ui.label(RichText::new("Todavía no hay líneas en este pedido.").color(MUTED));
                });
            }else{self.order_table(ui,None,true);}
        });
    }
    fn catalog_ui(&mut self,ui:&mut egui::Ui){
        let width=ui.available_width();
        let search=self.search.to_lowercase();
        let records=self.c.colors.iter().filter(|r|(self.delivery=="TODAS"||r.delivery==self.delivery)&&format!("{} {}",r.model,r.color).to_lowercase().contains(&search)).cloned().collect::<Vec<_>>();
        Self::page_title(ui,"Catálogo FW27",&format!("{} combinaciones de modelo y color",records.len()));
        Self::card(ui).show(ui,|ui|{
            ui.set_width(width-38.);
            ui.columns(2,|cols|{
                cols[0].spacing_mut().item_spacing.y=5.;
                Self::label_field(&mut cols[0],"Buscar modelo o color");
                let w=cols[0].available_width();cols[0].add_sized([w,35.],egui::TextEdit::singleline(&mut self.search).hint_text("Buscar"));
                cols[1].spacing_mut().item_spacing.y=5.;
                Self::label_field(&mut cols[1],"Entrega");
                let w=cols[1].available_width();egui::ComboBox::from_id_source("catalog_month").width(w-2.).selected_text(&self.delivery).show_ui(&mut cols[1],|ui|{for s in ["TODAS","JULIO","SEPTIEMBRE"]{ui.selectable_value(&mut self.delivery,s.into(),s);}});
            });
        });
        if records.is_empty(){ui.label(RichText::new("No hay resultados para esta búsqueda.").color(MUTED));return}
        // Fichas de tamaño acotado: una fila nunca puede ensanchar el catálogo.
        let width=width.min(1246.);
        let gap=14.;
        let cols=((width+gap)/190.).floor().clamp(1.,6.) as usize;
        let tile=((width-(cols-1) as f32*gap)/cols as f32).floor();
        for group in records.chunks(cols){ui.horizontal_top(|ui|{
            ui.spacing_mut().item_spacing.x=gap;
            for r in group{
                ui.push_id((&r.model,&r.color),|ui|{
                    let (rect,_)=ui.allocate_exact_size(egui::vec2(tile,262.),egui::Sense::hover());
                    let mut tile_ui=ui.child_ui(rect,egui::Layout::top_down(egui::Align::Min));
                    tile_ui.set_clip_rect(tile_ui.clip_rect().intersect(rect));
                    let painter=tile_ui.painter().clone();
                    painter.rect_filled(rect,10.,Color32::WHITE);
                    let photo=egui::Rect::from_min_size(rect.min+egui::vec2(1.,1.),egui::vec2(tile-2.,121.));
                    painter.rect_filled(photo,egui::Rounding{nw:9.,ne:9.,sw:0.,se:0.},Color32::from_rgb(240,243,237));
                    if let Some(tex)=self.texture_for(ui.ctx(),&r.model,&r.color){
                        let area=photo.shrink(5.);
                        let ratio=(area.width()/tex.size_vec2().x).min(area.height()/tex.size_vec2().y);
                        let fitted=egui::Rect::from_center_size(area.center(),tex.size_vec2()*ratio);
                        painter.image(tex.id(),fitted,egui::Rect::from_min_max(egui::pos2(0.,0.),egui::pos2(1.,1.)),Color32::WHITE);
                    }else{painter.text(photo.center(),egui::Align2::CENTER_CENTER,"Sin imagen",egui::FontId::proportional(12.),MUTED);}
                    let x=rect.left()+13.;
                    let title=egui::Rect::from_min_size(egui::pos2(x,rect.top()+132.),egui::vec2(tile-26.,24.));
                    tile_ui.put(title,egui::Label::new(RichText::new(format!("{} · {}",r.model,r.color)).size(16.).strong().color(INK)).wrap(false));
                    let pill=egui::Rect::from_min_size(egui::pos2(x,rect.top()+160.),egui::vec2(if r.delivery=="JULIO"{46.}else{91.},20.));
                    painter.rect_filled(pill,10.,SAGE);
                    painter.text(pill.center(),egui::Align2::CENTER_CENTER,&r.delivery,egui::FontId::proportional(11.),GREEN);
                    let amount=self.c.products.iter().find(|p|p.model==r.model&&p.color==r.color).map(|p|money(price(&self.o,p)[0])).unwrap_or_else(||"Sin surtido disponible".into());
                    painter.text(egui::pos2(x,rect.top()+190.),egui::Align2::LEFT_CENTER,amount,egui::FontId::proportional(13.),MUTED);
                    let button=egui::Rect::from_min_size(egui::pos2(x,rect.top()+214.),egui::vec2(tile-26.,35.));
                    if hit(tile_ui.put(button,Self::neutral("Seleccionar")),&mut self.qa,format!("select:{}:{}",r.model,r.color)){self.model=r.model.clone();self.color=r.color.clone();self.fix();self.sync_month();self.page=Page::Order;}
                    painter.rect_stroke(rect,10.,egui::Stroke::new(1.,LINE));
                    if let Some(q)=&mut self.qa{q.tiles.push((rect,photo,button));}
                });
            }
        });}
    }
    fn delivery_ui(&mut self,ui:&mut egui::Ui){
        let width=ui.available_width();
        ui.horizontal_top(|ui|{
            ui.vertical(|ui|Self::page_title(ui,"Entregas","Referencias agrupadas por mes de entrega."));
            ui.allocate_ui_with_layout(egui::vec2(ui.available_width(),45.),egui::Layout::right_to_left(egui::Align::Center),|ui|{if hit(ui.add(Self::primary("Exportar Excel")),&mut self.qa,"delivery-export"){self.export();}});
        });
        for m in ["JULIO","SEPTIEMBRE"]{
            ui.label(RichText::new(m).size(19.).strong().color(INK));self.summary(ui,Some(m));
            Self::card(ui).show(ui,|ui|{ui.set_width(width-38.);self.order_table(ui,Some(m),false);});
        }
    }
    fn tariffs_ui(&mut self,ui:&mut egui::Ui){
        let width=ui.available_width();
        Self::card(ui).show(ui,|ui|{
            ui.set_width(width-38.);let w=ui.available_width();
            ui.label(RichText::new("Las modificaciones se aplican automáticamente a todas las líneas.").color(MUTED));
            let weights=[35.,33.,32.];Self::table_head(ui,w,&weights,&["MODELO","PRECIO (€)","PVPR (€)"]);
            for (m,pr,pv) in self.c.tarifas.clone(){
                ui.push_id(&m,|ui|{
                    let mut a=self.o.tariffs.get(&m).copied().unwrap_or([cents(pr),cents(pv)]);
                    let mut changed=false;
                    Self::table_row(ui,w,&weights,40.,|ui,i|{
                        if i==0{Self::table_text(ui,m.clone());}else{let mut v=a[i-1] as f64/100.;
                            if ui.add_sized([85.,30.],egui::DragValue::new(&mut v).speed(0.1).fixed_decimals(2).clamp_range(0.0..=1_000_000.0)).changed(){a[i-1]=cents(v);changed=true}
                        }
                    });
                    if changed{self.o.tariffs.insert(m.clone(),a);self.dirty=true;}
                    ui.separator();
                });
            }
        });
    }
    fn models_ui(&mut self,ui:&mut egui::Ui){
        let width=ui.available_width();
        let mut filters=vec!["TODOS".to_owned()];filters.extend(self.c.models.clone());
        if !filters.contains(&self.model_filter){self.model_filter="TODOS".into()}
        Self::card(ui).show(ui,|ui|{
            ui.set_width(width-38.);
            ui.horizontal_wrapped(|ui|{
                if hit(ui.add(Self::primary("+ Añadir modelo")),&mut self.qa,"model-open"){self.editor=Some(Editor::Model);}
                if hit(ui.add_enabled(!self.c.models.is_empty(),Self::primary("+ Añadir color")),&mut self.qa,"color-open"){
                    self.master_model=if self.model_filter!="TODOS"{self.model_filter.clone()}else{self.c.models.first().cloned().unwrap_or_default()};
                    self.editor=Some(Editor::Color);
                }
                egui::ComboBox::from_id_source("model_filter").width(185.).selected_text(&self.model_filter).show_ui(ui,|ui|{for m in &filters{ui.selectable_value(&mut self.model_filter,m.clone(),m);}});
                if hit(ui.add_enabled(self.model_filter!="TODOS",Self::danger("Eliminar modelo")),&mut self.qa,"model-remove"){self.remove=Some((self.model_filter.clone(),None));}
            });
            ui.label(RichText::new("Selecciona un modelo para eliminarlo completo o usa las acciones de cada color.").size(12.).color(MUTED));
        });
        let records:Vec<_>=self.c.colors.iter().filter(|r|self.model_filter=="TODOS"||r.model==self.model_filter).cloned().collect();
        Self::card(ui).show(ui,|ui|{
            ui.set_width(width-38.);let w=ui.available_width();let weights=[23.,13.,20.,16.,28.];
            Self::table_head(ui,w,&weights,&["MODELO","COLOR","ENTREGA","FOTO","ACCIONES"]);
            if records.is_empty(){ui.label(RichText::new("Todavía no hay colores en esta selección.").color(MUTED));}
            for r in records{
                ui.push_id((&r.model,&r.color),|ui|{
                    let mut m=r.delivery.clone();
                    Self::table_row(ui,w,&weights,50.,|ui,i|{
                        match i{
                            0=>Self::table_text(ui,r.model.clone()),1=>Self::table_text(ui,r.color.clone()),
                            2=>{egui::ComboBox::from_id_source(("default",&r.model,&r.color)).width(130.).selected_text(&m).show_ui(ui,|ui|{for month in months(){ui.selectable_value(&mut m,month.clone(),month);}});},
                            3=>self.image(ui,&r.model,&r.color,65.,40.),
                            4=>{if hit(ui.add(Self::neutral("Editar foto")),&mut self.qa,format!("photo-open:{}:{}",r.model,r.color)){self.master_model=r.model.clone();self.photo_color=r.color.clone();self.photo_url.clear();self.editor=Some(Editor::Photo);}
                                if hit(ui.add(Self::danger("Eliminar")),&mut self.qa,format!("color-remove:{}:{}",r.model,r.color)){self.remove=Some((r.model.clone(),Some(r.color.clone())));}},
                            _=>{}
                        }
                    });
                    if m!=r.delivery{default_delivery(&mut self.c,&r.model,&r.color,&m);self.changed_catalog();if self.model==r.model&&self.color==r.color{self.sync_month();}}
                    ui.separator();
                });
            }
        });
    }
    fn apply_photo(&mut self,r:Result<String>){
        match r{Ok(name)=>{if let Some(rec)=self.c.colors.iter_mut().find(|r|r.model==self.master_model&&r.color==self.photo_color){rec.photo=name;self.changed_catalog();}else{self.notice="Selecciona primero un modelo y color.".into()}},Err(e)=>self.notice=format!("No se pudo cargar la imagen: {e}")}
    }
    fn packs_ui(&mut self,ui:&mut egui::Ui){
        let width=ui.available_width();
        Self::card(ui).show(ui,|ui|{
            ui.set_width(width-38.);let w=ui.available_width();
            ui.horizontal(|ui|{
                if hit(ui.add(Self::primary("+ Añadir surtido")),&mut self.qa,"pack-open"){self.editor=Some(Editor::Pack);}
                if self.c.packs.iter().any(|p|p.0=="GZR-W"&&p.4!="FW27"){ui.label(RichText::new("GZR-W figura en los datos maestros, pero no está disponible en FW27.").size(12.).color(Color32::from_rgb(139,85,47)));}
            });
            let weights=[18.,13.,11.,13.,30.,15.];
            Self::table_head(ui,w,&weights,&["SURTIDO","PARES","TIPO","SUFIJO","DISPONIBILIDAD","ACCIONES"]);
            for (p,n,g,s,d) in self.c.packs.clone(){
                ui.push_id(&p,|ui|{
                    Self::table_row(ui,w,&weights,39.,|ui,i|{match i{
                        0=>Self::table_text(ui,p.clone()),1=>Self::table_text(ui,n.to_string()),2=>Self::table_text(ui,g.clone()),3=>Self::table_text(ui,s.clone()),4=>Self::table_text(ui,d.clone()),
                        5=>{if hit(ui.add(Self::danger("Eliminar")),&mut self.qa,format!("pack-remove:{}",p)){self.remove_pack=Some(p.clone());}},_=>{}
                    }});
                    ui.separator();
                });
            }
        });
    }
    fn refs_ui(&mut self,ui:&mut egui::Ui){
        let width=ui.available_width();
        Self::card(ui).show(ui,|ui|{
            ui.set_width(width-38.);let w=ui.available_width();let weights=[24.,15.,12.,31.,18.];
            Self::table_head(ui,w,&weights,&["MODELO","COLOR","TIPO","REFERENCIA BASE","ENTREGA"]);
            for (m,c,t,r,d) in &self.c.refs{
                Self::table_row(ui,w,&weights,35.,|ui,i|{
                    let v=match i{0=>m,1=>c,2=>t,3=>r,_=>d};Self::table_text(ui,v.clone());
                });ui.separator();
            }
        });
    }
    fn editor_ui(&mut self,ctx:&egui::Context){
        let Some(editor)=self.editor else{return};
        let title=match editor{Editor::Model=>"Añadir modelo",Editor::Color=>"Añadir color",Editor::Photo=>"Editar fotografía",Editor::Pack=>"Añadir surtido"};
        egui::Window::new(title).collapsible(false).resizable(false).default_width(430.).anchor(egui::Align2::CENTER_CENTER,[0.,0.]).show(ctx,|ui|{
            ui.set_min_width(400.);
            match editor{
                Editor::Model=>{
                    Self::label_field(ui,"Nombre del modelo");ui.add(egui::TextEdit::singleline(&mut self.new_model).desired_width(390.).hint_text("Ej. BLAKE"));
                    ui.horizontal(|ui|{
                        ui.vertical(|ui|{Self::label_field(ui,"Precio (€)");ui.add(egui::DragValue::new(&mut self.new_price).fixed_decimals(2).clamp_range(0.0..=1000000.0));});
                        ui.vertical(|ui|{Self::label_field(ui,"PVPR (€)");ui.add(egui::DragValue::new(&mut self.new_pvpr).fixed_decimals(2).clamp_range(0.0..=1000000.0));});
                    });
                    ui.horizontal(|ui|{
                        if hit(ui.add(Self::neutral("Cancelar")),&mut self.qa,"editor-cancel"){self.editor=None;}
                        if hit(ui.add(Self::primary("Añadir modelo")),&mut self.qa,"model-add"){let m=self.new_model.trim().to_uppercase();match add_model(&mut self.c,&m,self.new_price,self.new_pvpr){Ok(())=>{self.master_model=m.clone();self.model_filter=m;self.new_model.clear();self.changed_catalog();self.editor=None;},Err(e)=>self.notice=e.to_string()}}
                    });
                },
                Editor::Color=>{
                    let models=self.c.models.clone();Self::field_combo(ui,"edit_model","Modelo",&mut self.master_model,&models,390.);
                    Self::label_field(ui,"Color");ui.add(egui::TextEdit::singleline(&mut self.new_color).desired_width(390.).hint_text("Ej. GRY"));
                    Self::field_combo(ui,"edit_month","Entrega",&mut self.new_month,&months(),390.);
                    Self::label_field(ui,"Referencia base W");ui.add(egui::TextEdit::singleline(&mut self.base_w).desired_width(390.));
                    Self::label_field(ui,"Referencia base M");ui.add(egui::TextEdit::singleline(&mut self.base_m).desired_width(390.));
                    ui.label(RichText::new("Introduce las referencias sin los tres últimos caracteres del surtido. Deja W o M en blanco si no se utiliza.").size(12.).color(MUTED));
                    ui.horizontal(|ui|{
                        if hit(ui.add(Self::neutral("Cancelar")),&mut self.qa,"editor-cancel"){self.editor=None;}
                        if hit(ui.add(Self::primary("Añadir color")),&mut self.qa,"color-add"){let col=self.new_color.trim().to_uppercase();let m=self.master_model.clone();
                            match add_color(&mut self.c,&m,&col,&self.new_month,self.base_w.trim(),self.base_m.trim()){Ok(())=>{self.photo_color=col;self.new_color.clear();self.base_w.clear();self.base_m.clear();self.model_filter=m;self.changed_catalog();self.photo_url.clear();self.editor=Some(Editor::Photo);},Err(e)=>self.notice=e.to_string()}
                        }
                    });
                },
                Editor::Photo=>{
                    let m=self.master_model.clone();let col=self.photo_color.clone();
                    ui.label(RichText::new(format!("{m} · {col}")).strong());
                    self.image(ui,&m,&col,240.,145.);
                    if hit(ui.add(Self::primary("Subir imagen JPG / PNG")),&mut self.qa,"photo-upload"){if let Some(path)=self.open_dialog("Imagen",&["png","jpg","jpeg"],"qa.png"){let r=fs::read(path).map_err(|e|e.into()).and_then(|b|store_photo(&b));self.apply_photo(r);}}
                    Self::label_field(ui,"Opción web · URL directa de la imagen");
                    ui.add(egui::TextEdit::singleline(&mut self.photo_url).desired_width(390.).hint_text("https://…/imagen.jpg"));
                    ui.horizontal(|ui|{
                        if hit(ui.add(Self::primary("Descargar imagen")),&mut self.qa,"photo-download"){let r=download_photo(self.photo_url.trim());self.apply_photo(r);}
                        if hit(ui.add(Self::neutral("Quitar foto")),&mut self.qa,"photo-remove"){if let Some(r)=self.c.colors.iter_mut().find(|r|r.model==m&&r.color==col){r.photo.clear();self.changed_catalog();}}
                        if hit(ui.add(Self::neutral("Cerrar")),&mut self.qa,"photo-close"){self.editor=None;}
                    });
                },
                Editor::Pack=>{
                    Self::label_field(ui,"Sufijo (3 letras o números)");ui.add(egui::TextEdit::singleline(&mut self.new_suffix).desired_width(390.).hint_text("Ej. 123"));
                    Self::field_combo(ui,"edit_kind","Tipo",&mut self.new_kind,&["W".into(),"M".into()],390.);
                    Self::label_field(ui,"Pares por caja");ui.add(egui::DragValue::new(&mut self.new_pairs).clamp_range(1..=999));
                    ui.label(RichText::new("Se crearán las referencias de todos los modelos y colores compatibles con el tipo W o M.").size(12.).color(MUTED));
                    ui.horizontal(|ui|{
                        if hit(ui.add(Self::neutral("Cancelar")),&mut self.qa,"editor-cancel"){self.editor=None;}
                        if hit(ui.add(Self::primary("Añadir surtido")),&mut self.qa,"pack-add"){match add_pack(&mut self.c,&self.new_suffix.trim().to_uppercase(),&self.new_kind,self.new_pairs){Ok(())=>{self.new_suffix.clear();self.changed_catalog();self.editor=None;},Err(e)=>self.notice=e.to_string()}}
                    });
                }
            }
            if !self.notice.is_empty(){ui.label(RichText::new(&self.notice).size(12.).color(MUTED));}
        });
    }

}
impl App{
 fn render(&mut self,ctx:&egui::Context){
   if self.smoke>0{self.smoke+=1;if self.smoke>4{ctx.send_viewport_cmd(egui::ViewportCommand::Close);}else{ctx.request_repaint();}}
   // Barra superior verde y pestañas blancas con subrayado, como la captura.
   egui::TopBottomPanel::top("header").frame(egui::Frame::none().fill(HEADER).inner_margin(egui::Margin::symmetric(26.,10.))).show(ctx,|ui|{
        ui.horizontal(|ui|{
            ui.label(RichText::new("C O O L W A Y").size(22.).strong().color(Color32::WHITE));
            ui.label(RichText::new("FW27 · Pedidos comerciales").size(12.).color(SAGE));
            ui.allocate_ui_with_layout(egui::vec2(ui.available_width(),36.),egui::Layout::right_to_left(egui::Align::Center),|ui|{
                ui.label(RichText::new("Guardado local · Rust").color(Color32::WHITE).size(13.));
            });
        });
   });
   egui::TopBottomPanel::top("nav").frame(egui::Frame::none().fill(Color32::WHITE).inner_margin(egui::Margin::symmetric(25.,0.)).stroke(egui::Stroke::new(1.,LINE))).show(ctx,|ui|{
      ui.horizontal(|ui|{
        ui.spacing_mut().item_spacing.x=24.;
        for (name,target,active) in [("Pedido",Page::Order,self.page==Page::Order),("Catálogo",Page::Catalog,self.page==Page::Catalog),("Entregas",Page::Delivery,matches!(self.page,Page::Delivery)),("Datos maestros",Page::Tariffs,matches!(self.page,Page::Models|Page::Tariffs|Page::Packs|Page::References))]{
            let r=ui.add_sized([if name=="Datos maestros"{118.}else{65.},46.],egui::Button::new(RichText::new(name).size(14.).strong().color(if active{GREEN}else{MUTED})).frame(false));
            if active{ui.painter().line_segment([r.rect.left_bottom(),r.rect.right_bottom()],egui::Stroke::new(3.,GREEN));}
            if hit(r,&mut self.qa,name){self.page=target;}
        }
      });
   });
   if !self.notice.is_empty(){egui::TopBottomPanel::bottom("status").frame(egui::Frame::none().fill(CREAM).inner_margin(egui::Margin::symmetric(22.,6.))).show(ctx,|ui|{ui.label(RichText::new(&self.notice).size(12.).color(MUTED));});}
   egui::CentralPanel::default().frame(egui::Frame::none().fill(CREAM).inner_margin(egui::Margin::symmetric(24.,24.))).show(ctx,|ui|{
      egui::ScrollArea::vertical().id_source(("main_scroll",self.page)).auto_shrink([false,false]).show(ui,|ui|{
        // El contenido tiene un máximo: al ampliar la ventana se queda centrado.
        let available=ui.available_width();let width=available.min(1246.);
        ui.horizontal_top(|ui|{
          ui.spacing_mut().item_spacing.x=0.;
          ui.add_space(((available-width)/2.).max(0.));
          ui.allocate_ui_with_layout(egui::vec2(width,0.),egui::Layout::top_down(egui::Align::Min),|ui|{
            ui.set_width(width);ui.spacing_mut().item_spacing=egui::vec2(10.,15.);
            if matches!(self.page,Page::Models|Page::Tariffs|Page::Packs|Page::References){
              Self::page_title(ui,"Datos maestros","Catálogo de referencia y tarifas editables.");
              ui.horizontal_wrapped(|ui|{
                for (p,n) in [(Page::Tariffs,"Tarifas"),(Page::Packs,"Surtidos"),(Page::Models,"Modelos y colores"),(Page::References,"Referencias")]{
                    if hit(ui.add(if self.page==p{Self::primary(n)}else{Self::neutral(n)}),&mut self.qa,n){self.page=p;}
                }
              });
            }
            match self.page{
              Page::Order=>self.order_ui(ui),Page::Catalog=>self.catalog_ui(ui),
              Page::Delivery=>self.delivery_ui(ui),
              Page::Tariffs=>self.tariffs_ui(ui),
              Page::Models=>self.models_ui(ui),Page::Packs=>self.packs_ui(ui),
              Page::References=>self.refs_ui(ui),
            }
          });
        });
      });
   });
   self.editor_ui(ctx);
   if let Some(code)=self.remove_pack.clone(){
       egui::Window::new("Eliminar surtido").collapsible(false).resizable(false).anchor(egui::Align2::CENTER_CENTER,[0.,0.]).show(ctx,|ui|{
           let affected=ordered(&self.c,&self.o).iter().filter(|p|p.pack==code).count();
           ui.label(format!("¿Eliminar {code} y todas sus combinaciones? Se borrarán también {affected} líneas de pedido vinculadas a este surtido."));
           ui.horizontal(|ui|{if hit(ui.add(Self::neutral("Cancelar")),&mut self.qa,"pack-cancel"){self.remove_pack=None;}if hit(ui.add(Self::danger("Eliminar definitivamente")),&mut self.qa,"pack-confirm"){remove_pack(&mut self.c,&code);self.remove_pack=None;self.changed_catalog();}});
       });
   }
   if let Some((m,col))=self.remove.clone(){
       egui::Window::new("Confirmar eliminación").collapsible(false).resizable(false).anchor(egui::Align2::CENTER_CENTER,[0.,0.]).show(ctx,|ui|{
           let affected=ordered(&self.c,&self.o).iter().filter(|p|p.model==m&&col.as_deref().map(|x|x==p.color).unwrap_or(true)).count();
           ui.label(format!("¿Eliminar {} {} y sus referencias? Se eliminarán también {} líneas del pedido.",m,col.as_deref().unwrap_or(""),affected));
           ui.horizontal(|ui|{if hit(ui.add(Self::neutral("Cancelar")),&mut self.qa,"remove-cancel"){self.remove=None;}if hit(ui.add(Self::danger("Eliminar definitivamente")),&mut self.qa,"remove-confirm"){remove_data(&mut self.c,&m,col.as_deref());self.remove=None;self.changed_catalog();}});
       });
   }
   if self.clear{
      egui::Window::new("¿Borrar todo el pedido?").collapsible(false).resizable(false).anchor(egui::Align2::CENTER_CENTER,[0.,0.]).show(ctx,|ui|{
        ui.label("Se eliminarán las líneas de julio y septiembre. Se conservan el catálogo, las tarifas y los datos del cliente.");
        ui.horizontal(|ui|{if hit(ui.add(Self::neutral("Cancelar")),&mut self.qa,"clear-cancel"){self.clear=false}if hit(ui.add(Self::danger("Borrar definitivamente")),&mut self.qa,"clear-confirm"){self.o.lines.clear();self.clear=false;self.dirty=true;}});
      });
   }
   if self.import.is_some(){
      egui::Window::new("Abrir copia").collapsible(false).resizable(false).anchor(egui::Align2::CENTER_CENTER,[0.,0.]).show(ctx,|ui|{
        ui.label("La copia sustituirá el pedido actual.");
        ui.horizontal(|ui|{if hit(ui.add(Self::neutral("Cancelar")),&mut self.qa,"restore-cancel"){self.import=None}if hit(ui.add(Self::primary("Abrir copia")),&mut self.qa,"restore-confirm"){if let Some(o)=self.import.take(){self.o=o;self.dirty=true;}}});
      });
   }
   if self.dirty{self.save()}
 }
}
impl eframe::App for App{fn update(&mut self,ctx:&egui::Context,_frame:&mut eframe::Frame){self.render(ctx);}}
fn fixture()->Catalog {Catalog{products:vec![],models:vec![],tarifas:vec![],packs:vec![],refs:vec![],colors:vec![]}}
fn self_test()->Result<()>{
    let mut c=fixture();let mut o=Order::default();o.shop="Prueba & prueba".into();
    add_model(&mut c,"TEST",37.5,90.)?;add_pack(&mut c,"00I","W",12)?;add_color(&mut c,"TEST","BGE","JULIO","TEST","")?;
    let p=c.products[0].clone();add(&mut o,&p,2)?;add(&mut o,&p,3)?;assert_eq!(totals(&c,&o,None),Total{boxes:5,pairs:60,cents:225000});
    move_line(&mut o,&p,"SEPTIEMBRE")?;assert_eq!(totals(&c,&o,Some("JULIO")),Total::default());assert_eq!(totals(&c,&o,Some("SEPTIEMBRE")).boxes,5);
    add_pack(&mut c,"123","W",8)?;add_color(&mut c,"TEST","GRAY","JULIO","GRAY","")?;assert_eq!(c.products.len(),4);
    let img=image::RgbaImage::from_pixel(32,20,image::Rgba([100,150,90,255]));let tmp=env::temp_dir().join(format!("coolway-test-{}",std::process::id()));fs::create_dir_all(tmp.join("photos"))?;img.save(tmp.join("photos/test.png"))?;c.colors[0].photo="test.png".into();
    let out=env::args().nth(2).map(PathBuf::from).unwrap_or(tmp.join("pedido.xlsx"));export_xlsx(&tmp,&out,&c,&o)?;
    assert!(fs::metadata(&out)?.len()>1000);let extra=c.products.iter().find(|p|p.pack=="123-W").unwrap().clone();add(&mut o,&extra,2)?;assert_eq!(totals(&c,&o,None).boxes,7);remove_pack(&mut c,"123-W");assert_eq!(c.products.len(),2);assert!(!c.packs.iter().any(|p|p.0=="123-W"));clean(&c,&mut o);assert_eq!(totals(&c,&o,None).boxes,5);remove_data(&mut c,"TEST",Some("GRAY"));assert_eq!(c.products.len(),1);remove_data(&mut c,"TEST",None);clean(&c,&mut o);assert!(o.lines.is_empty());println!("PASS Rust model/color/pack CRUD, quantity aggregation, delivery moves, image and native XLSX export");Ok(())
}
fn ui_test()->Result<()>{
    let root=data_dir();fs::create_dir_all(&root)?;
    let mut c=fixture();add_model(&mut c,"TEST",37.5,90.)?;add_pack(&mut c,"00I","W",12)?;
    for (i,col) in ["BGE","BRZ","BUR","DBR","KAK","MOS","PWT","SIL"].iter().enumerate(){
        add_color(&mut c,"TEST",col,"JULIO",&format!("TEST{i}"),"")?;
    }
    image::RgbaImage::from_pixel(32,20,image::Rgba([100,150,90,255])).save(root.join("qa.png"))?;
    fs::create_dir_all(root.join("photos"))?;fs::copy(root.join("qa.png"),root.join("photos/qa.png"))?;
    c.colors[0].photo="qa.png".into();
    let ctx=egui::Context::default();let mut app=App::new(root.clone(),c,&ctx);app.o=Order::default();app.qa=Some(UiQa::default());
    fn frame(a:&mut App,ctx:&egui::Context,width:f32,trigger:&str){
        // Una ventana nueva de egui puede tener un primer fotograma invisible
        // para medir su contenido. Dejar que se asiente antes de activar el botón.
        for _ in 0..3{
            let q=a.qa.as_mut().unwrap();q.trigger.clear();q.fired=false;q.tiles.clear();
            let _=ctx.run(egui::RawInput{screen_rect:Some(egui::Rect::from_min_size(egui::Pos2::ZERO,egui::vec2(width,1350.))),..Default::default()},|ctx|a.render(ctx));
        }
        if !trigger.is_empty(){
            for _ in 0..5{
                let q=a.qa.as_mut().unwrap();q.trigger=trigger.into();q.fired=false;q.tiles.clear();
                let _=ctx.run(egui::RawInput{screen_rect:Some(egui::Rect::from_min_size(egui::Pos2::ZERO,egui::vec2(width,1350.))),..Default::default()},|ctx|a.render(ctx));
                if a.qa.as_ref().unwrap().fired{break;}
            }
            assert!(a.qa.as_ref().unwrap().fired,"Botón no activado: {trigger}; estado: {}",a.notice);
            println!("PASS button: {trigger}");
        }
    }
    macro_rules! click{($id:expr)=>{frame(&mut app,&ctx,1760.,$id)}}
    click!("Catálogo");assert!(app.page==Page::Catalog);
    for (width,expected) in [(1760.,6),(2048.,6),(1024.,5),(760.,3)]{
        frame(&mut app,&ctx,width,"");let tiles=&app.qa.as_ref().unwrap().tiles;
        assert_eq!(tiles.len(),8);
        let y=tiles[0].0.top();assert_eq!(tiles.iter().filter(|(r,_,_)|(r.top()-y).abs()<2.).count(),expected);
        for (r,photo,button) in tiles{
            assert!(r.left()>=0.&&r.right()<=width+1.);assert!(r.contains_rect(*photo)&&r.contains_rect(*button));assert!(photo.bottom()<button.top());
        }
        println!("PASS catalogue layout at {width}");
    }
    click!("select:TEST:BGE");assert!(app.page==Page::Order&&app.color=="BGE");
    app.quantity=2;click!("line-add");app.quantity=3;click!("line-add");assert_eq!(totals(&app.c,&app.o,None),Total{boxes:5,pairs:60,cents:225000});
    click!("csv");assert!(fs::read_to_string(root.join("COOLWAY_FW27_PEDIDO.csv"))?.contains("5;12;60;"));
    click!("export");assert!(fs::metadata(root.join("COOLWAY_FW27_PEDIDO.xlsx"))?.len()>1000);
    click!("backup");assert!(root.join("COOLWAY_FW27_copia.json").is_file());
    click!("Entregas");assert!(app.page==Page::Delivery);click!("delivery-export");
    click!("Pedido");click!("line-delete");assert!(app.o.lines.is_empty());
    click!("restore");click!("restore-cancel");assert!(app.o.lines.is_empty());
    click!("restore");click!("restore-confirm");assert_eq!(totals(&app.c,&app.o,None).boxes,5);
    click!("clear");click!("clear-cancel");assert_eq!(totals(&app.c,&app.o,None).boxes,5);
    click!("clear");click!("clear-confirm");assert!(app.o.lines.is_empty());
    click!("Datos maestros");click!("Tarifas");assert!(app.page==Page::Tariffs);
    click!("Surtidos");click!("pack-open");click!("editor-cancel");click!("pack-open");app.new_suffix="123".into();app.new_pairs=8;click!("pack-add");assert!(app.c.packs.iter().any(|p|p.0=="123-W"));
    click!("pack-remove:123-W");click!("pack-cancel");click!("pack-remove:123-W");click!("pack-confirm");assert!(!app.c.packs.iter().any(|p|p.0=="123-W"));
    click!("Modelos y colores");click!("model-open");click!("editor-cancel");click!("model-open");app.new_model="NEW".into();app.new_price=35.;app.new_pvpr=85.;click!("model-add");assert!(app.c.models.contains(&"NEW".into()));
    click!("color-open");click!("editor-cancel");click!("color-open");app.new_color="BLK".into();app.base_w="NEW01".into();click!("color-add");assert!(app.c.colors.iter().any(|r|r.model=="NEW"&&r.color=="BLK"));
    click!("photo-upload");assert!(app.c.colors.iter().any(|r|r.model=="NEW"&&!r.photo.is_empty()));
    // Serve a genuine PNG over loopback HTTP; no external service or catalogue data.
    let listener=std::net::TcpListener::bind("127.0.0.1:0")?;
    let addr=listener.local_addr()?;let bytes=fs::read(root.join("qa.png"))?;
    let server=std::thread::spawn(move||->std::io::Result<()>{
        use std::io::Write;
        listener.set_nonblocking(true)?;
        let deadline=std::time::Instant::now()+std::time::Duration::from_secs(10);
        let mut stream=loop{match listener.accept(){Ok((s,_))=>break s,Err(e) if e.kind()==std::io::ErrorKind::WouldBlock&&std::time::Instant::now()<deadline=>std::thread::sleep(std::time::Duration::from_millis(10)),Err(e)=>return Err(e)}};
        stream.set_read_timeout(Some(std::time::Duration::from_secs(5)))?;
        let mut request=[0;4096];let _=stream.read(&mut request)?;
        write!(stream,"HTTP/1.1 200 OK\r\nContent-Type: image/png\r\nContent-Length: {}\r\nConnection: close\r\n\r\n",bytes.len())?;stream.write_all(&bytes)
    });
    let old=app.c.colors.iter().find(|r|r.model=="NEW").unwrap().photo.clone();
    app.photo_url=format!("http://{addr}/qa.png");click!("photo-download");server.join().map_err(|_|"HTTP test panicked")??;
    assert_ne!(app.c.colors.iter().find(|r|r.model=="NEW").unwrap().photo,old);
    click!("photo-remove");assert!(app.c.colors.iter().find(|r|r.model=="NEW").unwrap().photo.is_empty());click!("photo-close");
    click!("photo-open:NEW:BLK");click!("photo-close");
    click!("color-remove:NEW:BLK");click!("remove-cancel");click!("color-remove:NEW:BLK");click!("remove-confirm");assert!(!app.c.colors.iter().any(|r|r.model=="NEW"));
    click!("model-remove");click!("remove-cancel");click!("model-remove");click!("remove-confirm");assert!(!app.c.models.contains(&"NEW".into()));
    click!("Referencias");assert!(app.page==Page::References);
    println!("PASS All button handlers, catalogue geometry, images, CSV, Excel and backup");
    fs::remove_dir_all(root)?;Ok(())
}
fn main()->Result<()>{
    if env::args().any(|a|a=="--ui-test"){return ui_test()}
    if env::args().any(|a|a=="--self-test"){return self_test()}
    let smoke=env::args().any(|a|a=="--smoke-gui");
    let (res,c)=if smoke{let mut c=fixture();add_model(&mut c,"TEST",37.5,90.)?;add_pack(&mut c,"00I","W",12)?;add_color(&mut c,"TEST","BGE","JULIO","TEST","")?;(env::temp_dir(),c)}else{
        let res=resource_dir()?;let packaged=fs::read(res.join("catalog.json"))?;
        let bytes=fs::read(data_dir().join("catalog-v3.json")).unwrap_or(packaged);let c:Catalog=serde_json::from_slice(&bytes)?;(res,c)
    };
    let options=eframe::NativeOptions{viewport:egui::ViewportBuilder::default().with_inner_size([1250.,820.]).with_min_inner_size([760.,520.]),renderer:eframe::Renderer::Glow,..Default::default()};
    eframe::run_native("COOLWAY FW27 · Pedidos",options,Box::new(move|cc|{let mut app=App::new(res,c,&cc.egui_ctx);if smoke{app.smoke=1;}Box::new(app)})).map_err(|e|e.to_string().into())
}
