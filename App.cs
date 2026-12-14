using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using System.Drawing;
using System.Windows.Forms;
using System.Globalization;
class App:Form {
 static XNamespace w="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
 static void Export(string path,string[] data){
 using(var buffer=new MemoryStream()){
 using(var s=typeof(App).Assembly.GetManifestResourceStream("form")??File.OpenRead(Path.Combine(Application.StartupPath,"form.docx")))s.CopyTo(buffer);
 buffer.Position=0;
 using(var zip=new ZipArchive(buffer,ZipArchiveMode.Update,true)){
 foreach(string file in new[]{"word/document.xml","word/settings.xml"}){
 var entry=zip.GetEntry(file); XDocument doc;
 using(var s=entry.Open())doc=XDocument.Load(s);
 doc.Descendants(w+"documentProtection").Remove();
 if(file.EndsWith("document.xml")){
 var fields=doc.Descendants(w+"p").Where(p=>p.Descendants(w+"ffData").Any()).ToArray();
 if(fields.Length!=13)throw new Exception("Vorlage unvollständig");
 for(int i=0;i<13;i++){
 var p=fields[i]; var style=p.Element(w+"pPr");
 p.Elements().Where(e=>e!=style).Remove();
 var r=new XElement(w+"r",new XElement(w+"rPr",new XElement(w+"rFonts",new XAttribute(w+"ascii","Arial"),new XAttribute(w+"hAnsi","Arial")),new XElement(w+"b",new XAttribute(w+"val","0")),new XElement(w+"sz",new XAttribute(w+"val",i==2||i==4||i==5||i==6?18:20))));
 foreach(var line in data[i].Replace("\r","").Split('\n')){
 if(r.Elements(w+"t").Any())r.Add(new XElement(w+"br"));
 r.Add(new XElement(w+"t",new XAttribute(XNamespace.Xml+"space","preserve"),line));}
 p.Add(r);
 }}
 using(var s=entry.Open()){s.SetLength(0);doc.Save(s);}
 }}
 File.WriteAllBytes(path,buffer.ToArray());}}
 static DateTime Monday(DateTime d){return d.Date.AddDays(-(((int)d.DayOfWeek+6)%7));}
 static string date(DateTime d){return d.ToString("dd.MM.yyyy");}
 string dir=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"FiSiBerichtsheft");
 TextBox name,job,dept; TextBox[] items=new TextBox[6];
 DateTimePicker start,week;NumericUpDown first;ComboBox end;
 Label status,total; DateTime current;bool ready;
 T Put<T>(T c,int x,int y,int width,int h,string t)where T:Control{
 c.SetBounds(x,y,width,h);c.Text=t;Controls.Add(c);return c;}
 Label L(int x,int y,int width,string t){return Put(new Label(),x,y,width,24,t);}
 Button B(int x,int y,int width,string t,Action act){
 var b=Put(new Button(),x,y,width,36,t);b.FlatStyle=FlatStyle.Flat;b.FlatAppearance.BorderSize=0;b.BackColor=Color.FromArgb(15,102,105);b.ForeColor=Color.White;b.Click+=(o,e)=>Safe(act);return b;}
 void Safe(Action a){try{a();}catch(Exception e){MessageBox.Show(e.Message,"Berichtsheft");}}
 string FileFor(DateTime d){return Path.Combine(dir,d.ToString("yyyyMMdd")+".xml");}
 void SaveDraft(){if(!ready)return;
 new XElement("Woche",items.Select(t=>new XElement("Feld",t.Text))).Save(FileFor(current));
 new XElement("Profil",new[]{name.Text,job.Text,dept.Text,start.Value.ToString("yyyy-MM-dd"),first.Value.ToString(),end.SelectedIndex.ToString(),current.ToString("yyyy-MM-dd")}.Select(v=>new XElement("Wert",v))).Save(Path.Combine(dir,"profil.xml"));}
 void Change(){
 if(!ready)return;
 var next=Monday(week.Value);
 if(next!=current){SaveDraft();var f=FileFor(next);var values=File.Exists(f)?XElement.Load(f).Elements().Select(a=>a.Value).ToArray():new string[6];
 current=next;for(int i=0;i<6;i++)items[i].Text=values[i];}
 UpdateInfo();}
 string[] Data(){
 var begin=start.Value.Date;var from=current<begin?begin:current;var until=current.AddDays(4+end.SelectedIndex);
 int yr=until.Year-begin.Year;if(begin.AddYears(yr)>until)yr--;
 return new[]{((int)first.Value+(current-Monday(begin)).Days/7).ToString(),name.Text.Trim(),job.Text.Trim(),(yr+1).ToString(),date(from),date(until),dept.Text.Trim()}.Concat(items.Select(t=>t.Text.Trim())).ToArray();}
 bool Valid(){return current.AddDays(4+end.SelectedIndex)>=start.Value.Date;}
 void UpdateInfo(){if(!ready)return;var d=Data();status.Text=Valid()?"Nr. "+d[0]+"     |     "+d[4]+" – "+d[5]+"     |     "+d[3]+". Ausbildungsjahr":"Die Woche endet vor Ausbildungsbeginn.";}
 bool Sum(){decimal sum=0;
 for(int i=1;i<6;i+=2){decimal v;var t=items[i].Text.Trim();if(t=="")continue;
 if(!decimal.TryParse(t.Replace(',','.'),NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out v)||v>168){total.Text="Stunden prüfen";return false;}sum+=v;}
 total.Text="Gesamt   "+sum+" h";return sum<=168;}
  static string Filename(string nr,DateTime monday,bool pdf){
 int kw=CultureInfo.InvariantCulture.Calendar.GetWeekOfYear(monday.AddDays(3),CalendarWeekRule.FirstFourDayWeek,DayOfWeek.Monday);
 return "Berichtsheft_"+nr+"_KW"+kw.ToString("00")+(pdf?".pdf":".docx");}
 static void Pdf(string destination,string[] data){
 string folder=Directory.CreateDirectory(Path.Combine(Path.GetDirectoryName(destination),"FiSi-"+Guid.NewGuid().ToString("N"))).FullName;
 string input=Path.Combine(folder,"Bericht.docx"),result=Path.Combine(folder,"Bericht.pdf");
 try{
 Export(input,data);
 var office=new[]{"ProgramW6432","ProgramFiles","ProgramFiles(x86)","LOCALAPPDATA"}.Select(k=>Environment.GetEnvironmentVariable(k)).Where(k=>!String.IsNullOrEmpty(k)).SelectMany(k=>new[]{Path.Combine(k,@"LibreOffice\program\soffice.com"),Path.Combine(k,@"Programs\LibreOffice\program\soffice.com")}).FirstOrDefault(File.Exists);
 if(office!=null){
 var info=new System.Diagnostics.ProcessStartInfo(office,"\"-env:UserInstallation="+new Uri(Path.Combine(folder,"profile")).AbsoluteUri+"\" --headless --convert-to pdf --outdir \""+folder+"\" \""+input+"\""){UseShellExecute=false,CreateNoWindow=true};
 using(var proc=System.Diagnostics.Process.Start(info)){
 if(!proc.WaitForExit(90000))throw new Exception("Die PDF-Erstellung dauert zu lange. Bitte LibreOffice prüfen.");}
 }else{
 var type=Type.GetTypeFromProgID("Word.Application");
 if(type==null)throw new Exception("Für den PDF-Export bitte LibreOffice oder Microsoft Word auf diesem PC installieren.");
 dynamic word=Activator.CreateInstance(type);
 try{word.Visible=false;word.DisplayAlerts=0;dynamic doc=word.Documents.Open(input,ReadOnly:true,AddToRecentFiles:false);
 try{doc.ExportAsFixedFormat(result,17);}finally{doc.Close(0);}
 }finally{word.Quit(0);}
 }
 if(!File.Exists(result)||new FileInfo(result).Length<100)throw new Exception("Es wurde keine PDF erstellt. Bitte die Office-Installation prüfen.");
 File.Copy(result,destination,true);
 }finally{try{Directory.Delete(folder,true);}catch(IOException){}catch(UnauthorizedAccessException){}}}
 void Output(bool pdf){
 if(!Valid()||name.Text.Trim()==""||job.Text.Trim()==""||!Sum())throw new Exception("Bitte Zeitraum, Name, Beruf und Stunden prüfen.");
 SaveDraft();var d=Data();
 using(var dlg=new SaveFileDialog{Filter=pdf?"PDF-Datei (*.pdf)|*.pdf":"Word-Dokument (*.docx)|*.docx",FileName=Filename(d[0],current,pdf)}){
 if(dlg.ShowDialog()==DialogResult.OK){UseWaitCursor=true;try{if(pdf)Pdf(dlg.FileName,d);else Export(dlg.FileName,d);}finally{UseWaitCursor=false;}MessageBox.Show("Gespeichert unter "+dlg.FileName+"\nBitte vor dem Drucken prüfen, ob alle Texte in die festen Felder passen.",pdf?"PDF-Export":"Word-Export");}}}
 App(){
 Icon=Icon.ExtractAssociatedIcon(Application.ExecutablePath);Text="BeGe  |  Berichtsheftgenerator";Font=new Font("Segoe UI",10);BackColor=Color.FromArgb(243,247,249);ForeColor=Color.FromArgb(25,49,68);
 AutoScaleMode=AutoScaleMode.Dpi;AutoScroll=true;ClientSize=new Size(780,745);StartPosition=FormStartPosition.CenterScreen;
 Directory.CreateDirectory(dir);
 Put(new Label(),24,12,710,38,"BeGe   ·   Ausbildungsnachweis").Font=new Font("Segoe UI",17,FontStyle.Bold);
 L(24,58,170,"Name");L(210,58,350,"Ausbildungsberuf");L(578,58,177,"Abteilung (optional)");
 name=Put(new TextBox(),24,81,174,26,"");job=Put(new TextBox(),210,81,356,26,"Fachinformatiker für Systemintegration");dept=Put(new TextBox(),578,81,178,26,"");
 L(24,120,165,"Ausbildungsbeginn");L(210,120,118,"Erste Nr.");L(340,120,120,"Woche bis");L(478,120,245,"Datum in der Berichtswoche");
 start=Put(new DateTimePicker{Format=DateTimePickerFormat.Short},24,143,174,26,"");start.Value=new DateTime(DateTime.Today.Year,8,1).AddYears(DateTime.Today.Month<8?-1:0);
 first=Put(new NumericUpDown{Maximum=9999,Minimum=1},210,143,108,26,"1");
 end=Put(new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList},340,143,124,26,"");end.Items.AddRange(new[]{"Freitag","Samstag","Sonntag"});end.SelectedIndex=0;
 week=Put(new DateTimePicker{Format=DateTimePickerFormat.Short},478,143,164,26,"");
 B(652,138,48,"‹",()=>week.Value=week.Value.AddDays(-7));B(708,138,48,"›",()=>week.Value=week.Value.AddDays(7));
 status=Put(new Label(),24,189,732,40,"");status.TextAlign=ContentAlignment.MiddleCenter;status.BackColor=Color.FromArgb(214,237,235);status.Font=new Font(Font,FontStyle.Bold);
 for(int i=0;i<3;i++){int y=244+i*130;
 L(24,y,610,new[]{"Betriebliche Tätigkeiten und Fehlzeiten","Unterweisungen, Lehrgespräche und Schulungen","Berufsschulunterricht und Fehlzeiten"}[i]);L(664,y,92,"Stunden");
 items[2*i]=Put(new TextBox{Multiline=true,ScrollBars=ScrollBars.Vertical,AcceptsReturn=true},24,y+24,625,94,"");
 items[2*i+1]=Put(new TextBox(),664,y+24,92,26,"");items[2*i+1].TextChanged+=(o,e)=>Sum();}
 total=L(24,640,220,"");L(228,640,530,"Entwürfe werden beim Wochenwechsel und Schließen gespeichert.");
 B(24,681,148,"Diese Woche",()=>week.Value=DateTime.Today);B(184,681,184,"Entwurf speichern",()=>{SaveDraft();MessageBox.Show("Entwurf lokal gespeichert.");});B(392,681,176,"Word erstellen",()=>Output(false));B(580,681,176,"PDF erstellen",()=>Output(true));
 var f=Path.Combine(dir,"profil.xml");
 if(File.Exists(f)){var v=XElement.Load(f).Elements().Select(a=>a.Value).ToArray();name.Text=v[0];job.Text=v[1];dept.Text=v[2];start.Value=DateTime.Parse(v[3],CultureInfo.InvariantCulture);first.Value=decimal.Parse(v[4]);end.SelectedIndex=int.Parse(v[5]);week.Value=DateTime.Parse(v[6],CultureInfo.InvariantCulture);}
 week.ValueChanged+=(o,e)=>Safe(Change);start.ValueChanged+=(o,e)=>UpdateInfo();first.ValueChanged+=(o,e)=>UpdateInfo();end.SelectedIndexChanged+=(o,e)=>UpdateInfo();
 FormClosing+=(o,e)=>Safe(SaveDraft);
 current=Monday(week.Value);if(File.Exists(FileFor(current))){int n=0;foreach(var a in XElement.Load(FileFor(current)).Elements())items[n++].Text=a.Value;}
 ready=true;UpdateInfo();Sum();
 if(!File.Exists(f))Shown+=(o,e)=>MessageBox.Show("Bitte zuerst den vollständigen Namen und den tatsächlichen Ausbildungsbeginn eintragen. Der 1. August ist ein Beispiel. Die erste Nummer gilt für die Woche des Ausbildungsbeginns.","Profil einrichten");}
 [STAThread]static void Main(){Application.EnableVisualStyles();
 Application.Run(new App());}
}





