const $=id=>document.getElementById(id), val=id=>$(id).value.trim();
const topics=['Betriebliche Tätigkeiten, ggf. Fehlzeiten','Unterweisungen, Lehrgespräche, sonstige Schulungen, ggf. Fehlzeiten','Themen des Berufsschulunterrichts, ggf. Fehlzeiten'];
topics.forEach((topic,i)=>{
 $('entries').insertAdjacentHTML('beforeend','<article><label>'+topic+'<textarea id="t'+i+'"></textarea></label><label>Stunden<input type="number" inputmode="decimal" min="0" max="168" step="any" id="h'+i+'"></label></article>');
});
const profile=['person','job','start','first','dept','end','week'],fields=['t0','h0','t1','h1','t2','h2'];
const day=86400000,iso=d=>new Date(d).toISOString().slice(0,10),de=d=>iso(d).split('-').reverse().join('.');
const monday=d=>+d-((new Date(d).getUTCDay()+6)%7)*day;
const now=new Date();
$('week').value=iso(+now-now.getTimezoneOffset()*60000);
function storageWarning(){$('save').textContent='Speicherung fehlgeschlagen. Bitte die Woche vor dem Wechsel exportieren.'}
function load(key,keys){
 try{let obj=JSON.parse(localStorage.getItem('bege:'+key)||'{}');keys.forEach(k=>$(k).value=obj[k]??(key==='profile'?$(k).value:''))}catch{storageWarning()}
}
function save(key,keys){
 try{localStorage.setItem('bege:'+key,JSON.stringify(Object.fromEntries(keys.map(k=>[k,$(k).value]))))}catch{storageWarning()}
}
load('profile',profile);
let current,filename,data;
function update(){
 data=null;
 const w=monday(Date.parse(val('week')));
 if(!isFinite(w)){$('status').textContent='Woche wählen';return}
 if(current!==w){current=w;load(iso(w),fields)}
 save('profile',profile);save(iso(w),fields);
 const sum=[0,1,2].reduce((n,i)=>n+Number(val('h'+i)),0);
 $('total').value=sum.toLocaleString('de-DE')+' h';
 const start=Date.parse(val('start')),end=w+Number(val('end'))*day;
 if(!isFinite(start)||end<start||!$('first').checkValidity()||!val('first')){$('status').textContent='Ausbildungsbeginn, Nummer und Woche prüfen';return}
 const nr=+val('first')+(w-monday(start))/(7*day);
 const kw=1+(w-monday(Date.UTC(new Date(w+3*day).getUTCFullYear(),0,4)))/(7*day);
 const yr=new Date(end).getUTCFullYear()-new Date(start).getUTCFullYear()+(iso(end).slice(5)>=iso(start).slice(5)?1:0);
 filename='Berichtsheft_'+nr+'_KW'+String(kw).padStart(2,'0');
 data=[String(nr),val('person'),val('job'),String(yr),de(Math.max(start,w)),de(end),val('dept'),...fields.map(k=>k.startsWith('h')?val(k).replace('.',','):val(k))];
 $('status').textContent='Nr. '+nr+' · KW '+kw+' · '+yr+'. Ausbildungsjahr · '+data[4]+' – '+data[5];
 if(sum>168||document.querySelector('input:invalid'))data=null;
}
document.addEventListener('input',update);
for(const [id,n] of [['prev',-7],['next',7]])$(id).onclick=()=>{$('week').value=iso(current+n*day);update()};
update();
async function word(d){
 const file=$('file').files[0];
 if(!file)throw Error('Bitte die leere Word-Vorlage auswählen.');
 const zip=await JSZip.loadAsync(await file.arrayBuffer());
 const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
 for(const key of ['word/document.xml','word/settings.xml']){
 const xml=new DOMParser().parseFromString(await zip.file(key).async('string'),'application/xml');
 const find=(node,tag)=>Array.from(node.getElementsByTagNameNS(ns,tag));
 find(xml,'documentProtection').forEach(e=>e.remove());
 if(key.endsWith('document.xml')){
 const ps=find(xml,'p').filter(p=>find(p,'ffData').length);
 if(ps.length!==13)throw Error('Bitte die passende Vorlage mit 13 Formularfeldern wählen.');
 ps.forEach((p,i)=>{
 const add=(parent,tag)=>parent.appendChild(xml.createElementNS(ns,'w:'+tag));
 const style=find(p,'rPr')[0]?.cloneNode(true);
 Array.from(p.children).forEach(e=>{if(e.localName!=='pPr')e.remove()});
 const r=add(p,'r');if(style)r.appendChild(style);
 d[i].split('\n').forEach((line,j)=>{if(j)add(r,'br');add(r,'t').textContent=line});
 });
 }
 zip.file(key,new XMLSerializer().serializeToString(xml));
 }
 return zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
}
async function pdf(d){
 const doc=await PDFLib.PDFDocument.create(),p=doc.addPage([595,842]);
 const font=await doc.embedFont('Helvetica'),bold=await doc.embedFont('Helvetica-Bold');
 function text(t,x,y,width,size=10,f=font){
 while(f.widthOfTextAtSize(t,size)>width&&size>8)size-=.25;
 if(f.widthOfTextAtSize(t,size)>width)throw Error('Bitte kürzen: '+t.slice(0,32));
 p.drawText(t,{x,y:842-y,size,font:f});
 }
 function line(x,y,a,b=y){p.drawLine({start:{x,y:842-y},end:{x:a,y:842-b},thickness:.7})}
 text('Ausbildungsnachweis (wöchentlich)',46,54,350,11,bold);
 text('Nummer: '+d[0],435,54,110);
 text('Name des/der Auszubildenden: '+d[1],46,80,499);
 text('Ausbildungsberuf: '+d[2],46,105,352);text('Ausbildungsjahr: '+d[3],423,105,122);
 text('Ausbildungswoche vom '+d[4]+' bis '+d[5],46,130,270);text('Abteilung: '+d[6],320,130,225);
 topics.forEach((topic,i)=>{
 const top=151+173*i;
 line(42,top,545);line(42,top+20,545);
 text(topic,46,top+14,436,10,bold);text('Stunden',492,top+14,50,10,bold);
 text(d[8+2*i],492,top+34,48);
 let y=top+34;
 function row(s){if(y>top+168)throw Error('Zu viele Zeilen im Abschnitt '+(i+1));text(s,46,y,436);y+=12}
 for(const para of d[7+2*i].split('\n')){
 let s='';
 for(const part of para.split(/\s+/)){
 const trial=s?s+' '+part:part;
 if(font.widthOfTextAtSize(trial,10)>436){row(s);s=part}else s=trial;
 }row(s);
 }
 });
 [42,488,545].forEach(x=>line(x,151,x,670));line(42,670,545);
 text('Durch die nachfolgenden Unterschriften wird die Richtigkeit und Vollständigkeit der obigen Angaben bestätigt.',46,690,500,9);
 ['Datum, Unterschrift Auszubildende/r','Datum, Unterschrift des Ausbilders/der Ausbilderin','Datum, Unterschrift gesetzlicher Vertreter','Datum, ggf. weitere Sichtvermerke'].forEach((s,i)=>{
 const x=i%2?306:46,y=i<2?730:779;line(x,y,x+235);text(s,x,y+11,235,8);
 });
 return new Blob([await doc.save()],{type:'application/pdf'});
}
for(const [id,fn,ext] of [['pdf',pdf,'.pdf'],['word',word,'.docx']])$(id).onclick=async()=>{
 $('error').textContent='';
 try{
 update();if(!data||!data[1]||!data[2])throw Error('Bitte Name, Beruf, Beginn, Woche, Nummer und Stunden prüfen.');
 const a=document.createElement('a');a.download=filename+ext;a.href=URL.createObjectURL(await fn(data));
 document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),60000);
 }catch(e){$('error').textContent=e.message}
};

