using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Linq;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Input;
using System.Windows.Threading;
using Microsoft.Win32;
using System.Xml.Linq;
using System.Net;
using Path=System.IO.Path;
class MyWord:Window{
 TabControl tabs=new TabControl();
 TextBlock status=new TextBlock();
 WrapPanel bar=new WrapPanel(),tools=new WrapPanel();
 MenuItem recent=new MenuItem{Header="الأخيرة"};
 static string dir=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"MyWord");
 static string history=Path.Combine(dir,"recent.txt");
 static string filters="Word (*.docx)|*.docx|Rich Text (*.rtf)|*.rtf|UTF-8 (*.txt)|*.txt";
 bool dark;
 int number;
 class Sheet:TabItem{
 public RichTextBox e=new RichTextBox{AcceptsTab=true,Padding=new Thickness(32),VerticalScrollBarVisibility=ScrollBarVisibility.Auto,BorderThickness=new Thickness(0),MaxWidth=940};
 public string path,name,sourcePath,backup=Path.Combine(dir,"Recovery",Guid.NewGuid()+".recovery");
 public string legacyBackup;
 public long sourceTimestamp;
 public bool dirty;
 public void Label(){Header=(dirty?"●  ":"")+(path==null?name:Path.GetFileName(path));}
 }
 Sheet S{get{return (Sheet)tabs.SelectedItem;}}
 RichTextBox E{get{return S.e;}}
 static TextRange Range(FlowDocument d){return new TextRange(d.ContentStart,d.ContentEnd);}
 static SolidColorBrush BrushOf(string s){return (SolidColorBrush)new BrushConverter().ConvertFromString(s);}
 static void Try(Action a){try{a();}catch(Exception ex){MessageBox.Show(ex.Message,"MyWord");}}
 void Btn(Panel panel,string label,Action action){
 var b=new Button{Content=label,Background=BrushOf(panel==bar?"#15496C":"#236677"),Foreground=Brushes.White,Padding=new Thickness(10,6,10,6),BorderThickness=new Thickness(0),Margin=new Thickness(2),Focusable=false};
 b.Click+=delegate{Try(action);};panel.Children.Add(b);}
 void KeyBind(Key k,Action a,ModifierKeys mod=ModifierKeys.Control){
 PreviewKeyDown+=(o,x)=>{if(x.Key==k&&Keyboard.Modifiers==mod){x.Handled=true;Try(a);}};}
 public MyWord(){
 Title="MyWord   |   محرر النصوص"; Width=1120;Height=780;MinWidth=680;MinHeight=460;WindowStartupLocation=WindowStartupLocation.CenterScreen;FlowDirection=FlowDirection.RightToLeft;FontFamily=new FontFamily("Segoe UI");FontSize=15;
 Directory.CreateDirectory(Path.Combine(dir,"Recovery"));
 var layout=new DockPanel{Margin=new Thickness(10)};Content=layout;
 foreach(var p in new[]{bar,tools}){DockPanel.SetDock(p,Dock.Top);layout.Children.Add(p);}
 status.Margin=new Thickness(10);DockPanel.SetDock(status,Dock.Bottom);layout.Children.Add(status);layout.Children.Add(tabs);
 bar.Children.Add(new TextBlock{Text="MyWord",FontSize=22,FontWeight=FontWeights.Bold,Foreground=BrushOf("#1EA6A1"),Margin=new Thickness(12,0,12,0)});
 Btn(bar,"جديد",()=>New());Btn(bar,"فتح",()=>Open(null));var m=new Menu{Margin=new Thickness(2),VerticalAlignment=VerticalAlignment.Center};m.Items.Add(recent);bar.Children.Add(m);Recent(null);
 Btn(bar,"حفظ",()=>Save(false));Btn(bar,"حفظ باسم",()=>Save(true));Btn(bar,"تصدير PDF",()=>Export(true));Btn(bar,"تصدير HTML",()=>Export(false));
 Btn(bar,"بحث واستبدال",Find);Btn(bar,"المظهر",Theme);Btn(bar,"إغلاق التبويب",CloseTab);
 Btn(tools,"تراجع",()=>E.Undo());Btn(tools,"إعادة",()=>E.Redo());
 Pick(new[]{"Arial","Traditional Arabic","Tahoma","Times New Roman","Segoe UI"},v=>E.Selection.ApplyPropertyValue(TextElement.FontFamilyProperty,new FontFamily(v)));
 Pick(new[]{"18","14","16","20","24","28","32","40","48"},v=>E.Selection.ApplyPropertyValue(TextElement.FontSizeProperty,double.Parse(v)));
 Btn(tools,"عريض",()=>EditingCommands.ToggleBold.Execute(null,E));Btn(tools,"مائل",()=>EditingCommands.ToggleItalic.Execute(null,E));Btn(tools,"تسطير",()=>EditingCommands.ToggleUnderline.Execute(null,E));
 Pick(new[]{"تلقائي","أزرق","أخضر","أحمر","بنفسجي"},v=>E.Selection.ApplyPropertyValue(TextElement.ForegroundProperty,v=="أزرق"?Brushes.RoyalBlue:v=="أخضر"?Brushes.SeaGreen:v=="أحمر"?Brushes.Crimson:v=="بنفسجي"?Brushes.MediumPurple:dark?Brushes.White:Brushes.Black));
 Btn(tools,"تمييز",()=>E.Selection.ApplyPropertyValue(TextElement.BackgroundProperty,Brushes.Gold));Btn(tools,"يمين",()=>EditingCommands.AlignRight.Execute(null,E));Btn(tools,"وسط",()=>EditingCommands.AlignCenter.Execute(null,E));Btn(tools,"يسار",()=>EditingCommands.AlignLeft.Execute(null,E));
 Btn(tools,"عربي",()=>E.Selection.ApplyPropertyValue(Block.FlowDirectionProperty,FlowDirection.RightToLeft));Btn(tools,"English",()=>E.Selection.ApplyPropertyValue(Block.FlowDirectionProperty,FlowDirection.LeftToRight));
 Btn(tools,"صورة",Picture);Btn(tools,"جدول",()=>InsertTable(3,3));
 KeyBind(Key.N,()=>New());KeyBind(Key.O,()=>Open(null));KeyBind(Key.S,()=>Save(false));KeyBind(Key.S,()=>Save(true),ModifierKeys.Control|ModifierKeys.Shift);KeyBind(Key.W,CloseTab);KeyBind(Key.F,Find);KeyBind(Key.H,Find);
 tabs.SelectionChanged+=delegate{if(S!=null)Count();};New();dark=true;Theme();
 var timer=new DispatcherTimer{Interval=TimeSpan.FromSeconds(60)};timer.Tick+=delegate{Auto();};timer.Start();
 Closing+=(o,x)=>{foreach(Sheet s in tabs.Items){tabs.SelectedItem=s;if(!Confirm()){x.Cancel=true;return;}}foreach(Sheet s in tabs.Items)Clean(s);};
 }
 void Pick(string[] options,Action<string> a){var c=new ComboBox{ItemsSource=options,SelectedIndex=0,Margin=new Thickness(3),MinWidth=65};c.DropDownClosed+=delegate{Try(()=>{E.Focus();a((string)c.SelectedItem);});};tools.Children.Add(c);}
 void Paint(Sheet s){s.e.Background=dark?BrushOf("#172739"):Brushes.White;s.e.Foreground=dark?BrushOf("#EDF5FF"):Brushes.Black;}
 void Theme(){dark=!dark;Background=dark?BrushOf("#0C1929"):BrushOf("#E9F3F9");tabs.Background=Background;status.Foreground=dark?Brushes.White:BrushOf("#15496C");foreach(Sheet s in tabs.Items)Paint(s);}
 void New(FlowDocument d=null,string path=null){
 var s=new Sheet{path=path,name="مستند "+(++number)};s.Content=s.e;Paint(s);
 s.e.Document=d??new FlowDocument(new Paragraph());var doc=s.e.Document;doc.FlowDirection=FlowDirection.RightToLeft;doc.FontFamily=new FontFamily("Arial");doc.FontSize=18;doc.LineHeight=double.NaN;doc.PagePadding=new Thickness(12);
 s.Label();s.e.TextChanged+=delegate{s.dirty=true;s.Label();if(S==s)Count();};tabs.Items.Add(s);tabs.SelectedItem=s;s.e.Focus();}
 void Count(){var t=Range(E.Document).Text.TrimEnd('\r','\n');status.Text="الكلمات   "+t.Split((char[])null,StringSplitOptions.RemoveEmptyEntries).Length+"      |      الأحرف   "+t.Length+"      |      "+(S.path??"مستند جديد");}
 void Recent(string path){
 try{var list=(File.Exists(history)?File.ReadAllLines(history):new string[0]).Where(File.Exists).ToList();if(path!=null){list.Insert(0,path);list=list.Distinct(StringComparer.OrdinalIgnoreCase).Take(5).ToList();File.WriteAllLines(history,list);}
 recent.Items.Clear();foreach(string p in list){var item=new MenuItem{Header=Path.GetFileName(p),ToolTip=p};item.Click+=delegate{Try(()=>Open(p));};recent.Items.Add(item);}recent.IsEnabled=list.Count>0;}catch(IOException){}}
 void Open(string p){
 if(p==null){var f=new OpenFileDialog{Filter="المستندات|*.docx;*.rtf;*.txt|"+filters};if(f.ShowDialog()!=true)return;p=f.FileName;}
 foreach(Sheet s in tabs.Items)if(string.Equals(s.path,p,StringComparison.OrdinalIgnoreCase)){tabs.SelectedItem=s;return;}
 var d=new FlowDocument();string ext=Path.GetExtension(p).ToLowerInvariant();
 if(ext==".docx")d=ReadDoc(p);else if(ext==".rtf"){using(var f=File.OpenRead(p))Range(d).Load(f,DataFormats.Rtf);}else d.Blocks.Add(new Paragraph(new Run(File.ReadAllText(p,new UTF8Encoding(false,true)))));
 New(d,ext==".txt"?p:null);S.sourcePath=p;S.sourceTimestamp=Timestamp(p);if(S.path==null){S.name=Path.GetFileName(p)+" (نسخة)";S.Label();}Recent(p);}
 static void Write(string path, Action<string> write)
 {
     string pending = Path.Combine(Path.GetDirectoryName(path), Guid.NewGuid() + ".tmp");
     try
     {
         write(pending);
         using (var stream = new FileStream(pending, FileMode.Open, FileAccess.Write))
             stream.Flush(true);
         if (File.Exists(path))
             File.Replace(pending, path, null);
         else
             File.Move(pending, path);
     }
     finally { DeleteTemporary(pending); }
 }

 static void DeleteTemporary(string path)
 {
     try { File.Delete(path); }
     catch (IOException) { }
     catch (UnauthorizedAccessException) { }
 }

 static long Timestamp(string path)
 {
     return path != null && File.Exists(path) ? File.GetLastWriteTimeUtc(path).Ticks : 0;
 }

 bool Save(bool ask){
 string p=S.path;if(ask||p==null){var f=new SaveFileDialog{Filter=filters,FileName=S.path==null?"":Path.GetFileName(S.path),AddExtension=true};if(f.ShowDialog()!=true)return false;p=f.FileName;}
 try{var d=E.Document;var ext=Path.GetExtension(p).ToLowerInvariant();
 Write(p,t=>{if(ext==".docx")Doc(d,t);else if(ext==".rtf"){using(var f=File.Create(t))Range(d).Save(f,DataFormats.Rtf);}else if(ext==".txt"){string str=Range(d).Text;File.WriteAllText(t,str.EndsWith("\r\n")?str.Substring(0,str.Length-2):str);}else throw new Exception("اختر DOCX أو TXT أو RTF");});
 S.path=p;S.sourcePath=p;S.sourceTimestamp=Timestamp(p);S.dirty=false;S.Label();Clean(S);Recent(p);Count();return true;}catch(Exception ex){MessageBox.Show(ex.Message);return false;}}
 static string Digest(byte[] data)
 {
     using (var sha = System.Security.Cryptography.SHA256.Create())
         return Convert.ToBase64String(sha.ComputeHash(data));
 }

 void Auto()
 {
     foreach (Sheet sheet in tabs.Items)
     {
         if (!sheet.dirty) continue;
         try
         {
             WriteRecovery(sheet);
             if (S == sheet) status.Text = "حُفظت نسخة استرداد  " + DateTime.Now.ToShortTimeString();
         }
         catch (Exception ex) { status.Text = "تعذر تحديث نسخة الاسترداد. " + ex.Message; }
     }
 }

 static void WriteRecovery(Sheet sheet)
 {
     string staging = Path.Combine(Path.GetDirectoryName(sheet.backup), Guid.NewGuid() + ".tmp");
     try
     {
         Doc(sheet.e.Document, staging);
         if (new FileInfo(staging).Length > ArchiveLimit)
             throw new InvalidDataException("تجاوز المستند حد حجم الاسترداد.");
         byte[] payload = File.ReadAllBytes(staging);
         var record = new XElement("recovery",
             new XAttribute("sha256", Digest(payload)),
             new XAttribute("savedUtc", DateTime.UtcNow.Ticks),
             new XAttribute("originalUtc", sheet.sourceTimestamp),
             new XElement("original", sheet.sourcePath ?? ""));
         Write(sheet.backup, path =>
         {
             using (var archive = ZipFile.Open(path, ZipArchiveMode.Create))
             {
                 Put(archive, "recovery.xml", record);
                 using (var stream = archive.CreateEntry("document.docx", CompressionLevel.NoCompression).Open())
                     stream.Write(payload, 0, payload.Length);
             }
         });
         if (sheet.legacyBackup != null)
         {
             DeleteTemporary(sheet.legacyBackup);
             if (!File.Exists(sheet.legacyBackup)) sheet.legacyBackup = null;
         }
     }
     finally { DeleteTemporary(staging); }
 }

 class RecoveryDocument
 {
     public string OriginalPath;
     public long OriginalTimestamp;
     public DateTime Saved;
     public FlowDocument Document;
 }

 static RecoveryDocument ReadRecovery(string path)
 {
     using (var archive = ZipFile.OpenRead(path))
     {
         ValidateArchive(archive, 2, ArchiveLimit + 65536);
         var record = Xml(archive, "recovery.xml");
         byte[] payload = Bytes(archive, "document.docx", ArchiveLimit);
         if (record.Name != "recovery" || (string)record.Attribute("sha256") != Digest(payload))
             throw new InvalidDataException("بصمة نسخة الاسترداد غير مطابقة.");
         using (var stream = new MemoryStream(payload))
         using (var doc = new ZipArchive(stream, ZipArchiveMode.Read))
             return new RecoveryDocument
             {
                 OriginalPath = (string)record.Element("original"),
                 OriginalTimestamp = (long)record.Attribute("originalUtc"),
                 Saved = new DateTime((long)record.Attribute("savedUtc"), DateTimeKind.Utc).ToLocalTime(),
                 Document = ReadDoc(doc)
             };
     }
 }

 void Recover()
 {
     string folder = Path.Combine(dir, "Recovery");
     var current = Directory.GetFiles(folder, "*.recovery");
     var legacy = Directory.GetFiles(dir, "*.docx").Where(p =>
     {
         Guid id;
         return Guid.TryParseExact(Path.GetFileNameWithoutExtension(p), "D", out id);
     });
     foreach (string path in current.Concat(legacy))
     {
         try
         {
             bool old = Path.GetExtension(path) == ".docx";
             var record = old
                 ? new RecoveryDocument { Saved = File.GetLastWriteTime(path), Document = ReadDoc(path) }
                 : ReadRecovery(path);
             string name = string.IsNullOrEmpty(record.OriginalPath)
                 ? "مستند غير محفوظ" : Path.GetFileName(record.OriginalPath);
             string message = name + "\nوقت الحفظ: " + record.Saved.ToString("g");
             if (!string.IsNullOrEmpty(record.OriginalPath) && Timestamp(record.OriginalPath) != record.OriginalTimestamp)
                 message += "\nتغيّر الملف الأصلي منذ فتحه.";
             message += "\nنعم: فتح نسخة مستقلة. لا: حذف نسخة الاسترداد. إلغاء: إبقاؤها لوقت لاحق.";
             var response = MessageBox.Show(message, "استرداد MyWord", MessageBoxButton.YesNoCancel);
             if (response == MessageBoxResult.No) { File.Delete(path); continue; }
             if (response != MessageBoxResult.Yes) continue;
             New(record.Document);
             S.name = "استرداد " + name;
             S.sourcePath = record.OriginalPath;
             S.sourceTimestamp = record.OriginalTimestamp;
             if (old) S.legacyBackup = path; else S.backup = path;
             S.dirty = true;
             S.Label();
         }
         catch (Exception ex) { MessageBox.Show(Path.GetFileName(path) + "\n" + ex.Message, "استرداد MyWord"); }
     }
 }

 void Clean(Sheet sheet)
 {
     try
     {
         File.Delete(sheet.backup);
         if (sheet.legacyBackup != null) File.Delete(sheet.legacyBackup);
     }
     catch (IOException ex) { MessageBox.Show(ex.Message, "تعذر حذف نسخة الاسترداد"); }
     catch (UnauthorizedAccessException ex) { MessageBox.Show(ex.Message, "تعذر حذف نسخة الاسترداد"); }
 }
 bool Confirm(){if(!S.dirty)return true;var r=MessageBox.Show("هل تريد حفظ التغييرات؟",S.Header.ToString(),MessageBoxButton.YesNoCancel);return r==MessageBoxResult.No||r==MessageBoxResult.Yes&&Save(false);}
 void CloseTab(){if(Confirm()){Clean(S);tabs.Items.Remove(S);if(tabs.Items.Count==0)New();}}
 void Export(bool pdf){var f=new SaveFileDialog{Filter=pdf?"PDF|*.pdf":"HTML|*.html"};if(f.ShowDialog()==true){Write(f.FileName,p=>{if(pdf)Pdf(E.Document,p);else File.WriteAllText(p,Html(E.Document),Encoding.UTF8);});status.Text="تم التصدير  "+f.FileName;}}
 void Picture(){var f=new OpenFileDialog{Filter="صور|*.png;*.jpg;*.jpeg;*.bmp"};if(f.ShowDialog()==true)new InlineUIContainer(Img(File.ReadAllBytes(f.FileName)),E.CaretPosition);}
 static Image Img(byte[] data){var b=new BitmapImage();using(var ms=new MemoryStream(data)){b.BeginInit();b.CacheOption=BitmapCacheOption.OnLoad;b.StreamSource=ms;b.EndInit();b.Freeze();}return new Image{Source=b,Width=Math.Min(500,b.Width),Stretch=Stretch.Uniform};}
 static Table GridTable(int rows,int cols){var t=new Table{CellSpacing=0};var g=new TableRowGroup();t.RowGroups.Add(g);for(int i=0;i<rows;i++){var r=new TableRow();g.Rows.Add(r);for(int j=0;j<cols;j++)r.Cells.Add(Cell(new Paragraph()));}return t;}
 static TableCell Cell(Paragraph p){return new TableCell(p){BorderThickness=new Thickness(.6),BorderBrush=Brushes.SlateGray,Padding=new Thickness(6)};}
 void InsertTable(int r,int c){var t=GridTable(r,c);var a=E.CaretPosition.Paragraph;if(a!=null&&a.Parent==E.Document)E.Document.Blocks.InsertAfter(a,t);else E.Document.Blocks.Add(t);E.Document.Blocks.InsertAfter(t,new Paragraph());E.CaretPosition=t.ContentStart.GetNextInsertionPosition(LogicalDirection.Forward);}
 void Find(){
 var w=new Window{Title="بحث واستبدال",Owner=this,FlowDirection=FlowDirection.RightToLeft,Width=350,Height=230,WindowStartupLocation=WindowStartupLocation.CenterOwner};
 var p=new StackPanel{Margin=new Thickness(14)};w.Content=p;var a=new TextBox();var b=new TextBox();p.Children.Add(new TextBlock{Text="بحث عن"});p.Children.Add(a);p.Children.Add(new TextBlock{Text="استبدال بـ"});p.Children.Add(b);
 Btn(p,"البحث عن التالي",()=>{if(a.Text.Length==0)return;var cur=E.Selection.End;for(int i=0;i<2;i++){while(cur!=null){string t=cur.GetTextInRun(LogicalDirection.Forward);int index=t.IndexOf(a.Text,StringComparison.OrdinalIgnoreCase);if(index>=0){var q=cur.GetPositionAtOffset(index);E.Selection.Select(q,q.GetPositionAtOffset(a.Text.Length));E.Focus();w.Close();return;}cur=cur.GetNextContextPosition(LogicalDirection.Forward);}cur=E.Document.ContentStart;}MessageBox.Show("لم يُعثر على النص");});
 Btn(p,"استبدال الكل",()=>{if(a.Text.Length==0)return;var ptr=E.Document.ContentStart;var runs=new HashSet<Run>();while(ptr!=null){if(ptr.Parent is Run)runs.Add((Run)ptr.Parent);ptr=ptr.GetNextContextPosition(LogicalDirection.Forward);}foreach(var r in runs)if(r.Text.Contains(a.Text))r.Text=r.Text.Replace(a.Text,b.Text);w.Close();});a.Focus();w.ShowDialog();}

 static XNamespace W="http://schemas.openxmlformats.org/wordprocessingml/2006/main",R="http://schemas.openxmlformats.org/officeDocument/2006/relationships",A="http://schemas.openxmlformats.org/drawingml/2006/main",WP="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",P="http://schemas.openxmlformats.org/drawingml/2006/picture",Rel="http://schemas.openxmlformats.org/package/2006/relationships";
 static XElement X(string n,params object[] v){return new XElement(W+n,v);}
 static XElement Val(string n,object v){return X(n,new XAttribute(W+"val",v));}
 static string V(XElement el,string name,string fallback){return el==null?fallback:(string)el.Elements(W+name).Attributes(W+"val").FirstOrDefault()??fallback;}
 static IEnumerable<Inline> Parts(Paragraph p){return Flatten(p.Inlines);}
 static IEnumerable<Inline> Flatten(InlineCollection list){foreach(var i in list){if(i is Span){foreach(var sub in Flatten(((Span)i).Inlines))yield return sub;}else yield return i;}}
 static byte[] PNG(Image img){var enc=new PngBitmapEncoder();enc.Frames.Add(BitmapFrame.Create((BitmapSource)img.Source));using(var ms=new MemoryStream()){enc.Save(ms);return ms.ToArray();}}
 static string ColorOf(Inline i){var b=i.Foreground as SolidColorBrush;return b==null||b.Color==Colors.White||b.Color==Color.FromRgb(237,245,255)?"000000":b.Color.ToString().Substring(3);}
 static bool Under(Inline i){return i.TextDecorations!=null&&i.TextDecorations.Any(t=>t.Location==TextDecorationLocation.Underline);}
 static XElement Drawing(Image im,int id){
 long cx=(long)(im.Width*9525),cy=(long)(cx*im.Source.Height/im.Source.Width);
 var pic=new XElement(P+"pic",new XElement(P+"nvPicPr",new XElement(P+"cNvPr",new XAttribute("id",id),new XAttribute("name","image"+id)),new XElement(P+"cNvPicPr")),new XElement(P+"blipFill",new XElement(A+"blip",new XAttribute(R+"embed","im"+id)),new XElement(A+"stretch",new XElement(A+"fillRect"))),new XElement(P+"spPr",new XElement(A+"xfrm",new XElement(A+"off",new XAttribute("x",0),new XAttribute("y",0)),new XElement(A+"ext",new XAttribute("cx",cx),new XAttribute("cy",cy))),new XElement(A+"prstGeom",new XAttribute("prst","rect"),new XElement(A+"avLst"))));
 return X("drawing",new XElement(WP+"inline",new XElement(WP+"extent",new XAttribute("cx",cx),new XAttribute("cy",cy)),new XElement(WP+"docPr",new XAttribute("id",id),new XAttribute("name","Image "+id)),new XElement(A+"graphic",new XElement(A+"graphicData",new XAttribute("uri",P.NamespaceName),pic))));}
 static IEnumerable<XElement> Blocks(BlockCollection blocks,List<byte[]> images){
 foreach(var b in blocks){
 if(b is Paragraph){
 var p=(Paragraph)b;bool rtl=p.FlowDirection==FlowDirection.RightToLeft;
 var el=X("p",X("pPr",rtl?X("bidi"):Val("bidi",0),Val("jc",p.TextAlignment==TextAlignment.Center?"center":p.TextAlignment==TextAlignment.Right?"right":"left")));
 foreach(var i in Parts(p)){
 if(i is Run){
 string face=i.FontFamily.Source;int size=(int)Math.Round(i.FontSize*1.5);
 var style=X("rPr",X("rFonts",new XAttribute(W+"ascii",face),new XAttribute(W+"hAnsi",face),new XAttribute(W+"cs",face)),i.FontWeight==FontWeights.Bold?new[]{X("b"),X("bCs")}:null,i.FontStyle==FontStyles.Italic?new[]{X("i"),X("iCs")}:null,Val("color",ColorOf(i)),i.Background==Brushes.Gold?Val("highlight","yellow"):null,Val("sz",size),Val("szCs",size),Under(i)?Val("u","single"):null);
 var rr=X("r",style);foreach(string l in ((Run)i).Text.Replace("\r\n","\n").Split('\n')){if(rr.Elements(W+"t").Any())rr.Add(X("br"));bool first=true;foreach(var z in l.Split('\t')){if(!first)rr.Add(X("tab"));first=false;rr.Add(X("t",new XAttribute(XNamespace.Xml+"space","preserve"),z));}}el.Add(rr);}
 else if(i is LineBreak)el.Add(X("r",X("br")));
 else if(i is InlineUIContainer&&((InlineUIContainer)i).Child is Image){var img=(Image)((InlineUIContainer)i).Child;images.Add(PNG(img));el.Add(X("r",Drawing(img,images.Count)));}}
 yield return el;}
 else if(b is Table){var borders=X("tblBorders");foreach(var side in "top left bottom right insideH insideV".Split(' '))borders.Add(Val(side,"single"));var t=X("tbl",X("tblPr",X("bidiVisual"),borders));foreach(var group in ((Table)b).RowGroups)foreach(var row in group.Rows)t.Add(X("tr",row.Cells.Select(c=>X("tc",Blocks(c.Blocks,images)))));yield return t;}
 else if(b is Section){foreach(var sub in Blocks(((Section)b).Blocks,images))yield return sub;}
 else if(b is System.Windows.Documents.List){foreach(var li in ((System.Windows.Documents.List)b).ListItems)foreach(var sub in Blocks(li.Blocks,images))yield return sub;}
 else yield return X("p",X("r",X("t",new TextRange(b.ContentStart,b.ContentEnd).Text)));
 }}
 static void Put(ZipArchive z,string name,XElement el){using(var stream=z.CreateEntry(name).Open())el.Save(stream,SaveOptions.DisableFormatting);}
 static void Doc(FlowDocument d,string path){
 var images=new List<byte[]>();var document=X("document",new XAttribute(XNamespace.Xmlns+"w",W.NamespaceName),X("body",Blocks(d.Blocks,images)));
 using(var z=ZipFile.Open(path,ZipArchiveMode.Create)){
 Put(z,"[Content_Types].xml",XElement.Parse("<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Default Extension='png' ContentType='image/png'/><Override PartName='/word/document.xml' ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'/></Types>"));
 Put(z,"_rels/.rels",new XElement(Rel+"Relationships",new XElement(Rel+"Relationship",new XAttribute("Id","doc"),new XAttribute("Type",R.NamespaceName+"/officeDocument"),new XAttribute("Target","word/document.xml"))));
 Put(z,"word/document.xml",document);var links=new XElement(Rel+"Relationships");int n=0;
 foreach(var data in images){string name="media/image"+(++n)+".png";using(var st=z.CreateEntry("word/"+name).Open())st.Write(data,0,data.Length);links.Add(new XElement(Rel+"Relationship",new XAttribute("Id","im"+n),new XAttribute("Type",R.NamespaceName+"/image"),new XAttribute("Target",name)));}
 Put(z,"word/_rels/document.xml.rels",links);}}
 const int ArchiveLimit = 96 * 1024 * 1024;
 static void ValidateArchive(ZipArchive archive, int maxEntries, long limit)
 {
     if (archive.Entries.Count > maxEntries)
         throw new InvalidDataException("عدد عناصر المستند يتجاوز الحد المسموح.");
     foreach (var entry in archive.Entries)
     {
         if (entry.Length < 0 || entry.Length > limit)
             throw new InvalidDataException("يتجاوز حجم المستند الحد المسموح.");
         limit -= entry.Length;
     }
 }

 static byte[] Bytes(ZipArchive archive, string name, int limit = 32000000)
 {
     var entry = archive.GetEntry(name);
     if (entry == null || entry.Length < 0 || entry.Length > limit)
         throw new InvalidDataException(name);
     using (var result = new MemoryStream())
     using (var stream = entry.Open())
     {
         var buffer = new byte[65536];
         int read;
         while ((read = stream.Read(buffer, 0, buffer.Length)) > 0)
         {
             if (result.Length + read > entry.Length)
                 throw new InvalidDataException(name);
             result.Write(buffer, 0, read);
         }
         if (result.Length != entry.Length) throw new InvalidDataException(name);
         return result.ToArray();
     }
 }
 static XElement Xml(ZipArchive z,string name){using(var m=new MemoryStream(Bytes(z,name)))using(var x=System.Xml.XmlReader.Create(m,new System.Xml.XmlReaderSettings{DtdProcessing=System.Xml.DtdProcessing.Prohibit,XmlResolver=null}))return XElement.Load(x);}
 static Paragraph Para(XElement el,ZipArchive z,XElement links){
 var p=new Paragraph();var pr=el.Element(W+"pPr");string jc=V(pr,"jc","right");p.TextAlignment=jc=="center"?TextAlignment.Center:jc=="left"?TextAlignment.Left:TextAlignment.Right;
 p.FlowDirection=V(pr,"bidi","")=="0"||(pr!=null&&pr.Element(W+"bidi")==null&&jc=="left")?FlowDirection.LeftToRight:FlowDirection.RightToLeft;
 foreach(var r in el.Descendants(W+"r"))foreach(var node in r.Elements()){
 if(node.Name==W+"br"||node.Name==W+"cr")p.Inlines.Add(new LineBreak());
 if(node.Name==W+"t"||node.Name==W+"tab"){var run=new Run(node.Name==W+"tab"?"\t":node.Value);var props=r.Element(W+"rPr");
 if(props!=null){if(props.Element(W+"b")!=null||props.Element(W+"bCs")!=null)run.FontWeight=FontWeights.Bold;if(props.Element(W+"i")!=null||props.Element(W+"iCs")!=null)run.FontStyle=FontStyles.Italic;if(props.Element(W+"u")!=null)run.TextDecorations=TextDecorations.Underline;
 if(V(props,"highlight","")=="yellow")run.Background=Brushes.Gold;int size;if(int.TryParse(V(props,"sz",""),out size)&&size>0&&size<900)run.FontSize=size/1.5;
 string color=V(props,"color","");if(color.Length==6&&color!="000000"&&color.All(Uri.IsHexDigit))run.Foreground=BrushOf("#"+color);
 var face=(string)props.Elements(W+"rFonts").Attributes(W+"ascii").FirstOrDefault();if(face!=null&&face.All(c=>char.IsLetterOrDigit(c)||c==' '))run.FontFamily=new FontFamily(face);}
 p.Inlines.Add(run);}
 if(node.Name==W+"drawing"){string id=(string)node.Descendants(A+"blip").Attributes(R+"embed").FirstOrDefault();var rel=links.Elements().FirstOrDefault(a=>(string)a.Attribute("Id")==id);if(rel!=null){string target=(string)rel.Attribute("Target");if(target!=null&&target.StartsWith("media/")){try{p.Inlines.Add(new InlineUIContainer(Img(Bytes(z,"word/"+target))));}catch{p.Inlines.Add(new Run("[صورة غير مدعومة]"));}}}}}
 return p;}
 static FlowDocument ReadDoc(string path){
 using(var z=ZipFile.OpenRead(path)) return ReadDoc(z);}
 static FlowDocument ReadDoc(ZipArchive z){
 ValidateArchive(z,1024,ArchiveLimit);var body=Xml(z,"word/document.xml").Element(W+"body");string file="word/_rels/document.xml.rels";var links=z.GetEntry(file)==null?new XElement("links"):Xml(z,file);
 var d=new FlowDocument();foreach(var el in body.Elements()){
 if(el.Name==W+"p")d.Blocks.Add(Para(el,z,links));
 if(el.Name==W+"tbl"){var t=GridTable(0,0);foreach(var tr in el.Elements(W+"tr")){var row=new TableRow();foreach(var tc in tr.Elements(W+"tc")){var c=Cell(new Paragraph());c.Blocks.Clear();foreach(var p in tc.Elements(W+"p"))c.Blocks.Add(Para(p,z,links));if(c.Blocks.Count==0)c.Blocks.Add(new Paragraph());row.Cells.Add(c);}t.RowGroups[0].Rows.Add(row);}d.Blocks.Add(t);}}
 return d;}
 static string Html(FlowDocument d){
 var images=new List<byte[]>();var body=X("body",Blocks(d.Blocks,images));int n=0;var h=new StringBuilder("<!doctype html><html lang='ar' dir='rtl'><meta charset='utf-8'><title>MyWord</title><style>body{font:18px/1.8 Arial;max-width:850px;margin:3em auto;padding:1em}p{white-space:pre-wrap}table{border-collapse:collapse;width:100%}td{border:1px solid #789;padding:6px}img{max-width:100%}</style><body>");
 foreach(var el in body.Elements()){bool table=el.Name==W+"tbl";if(table)h.Append("<table>");foreach(var row in table?el.Elements(W+"tr"):new[]{el}){if(table)h.Append("<tr>");foreach(var cell in table?row.Elements(W+"tc"):new[]{row}){if(table)h.Append("<td>");foreach(var p in cell.DescendantsAndSelf(W+"p")){var pr=p.Element(W+"pPr");h.Append("<p dir='"+(V(pr,"bidi","1")=="0"?"ltr":"rtl")+"' style='text-align:"+V(pr,"jc","right")+"'>");
 foreach(var r in p.Elements(W+"r")){var a=r.Element(W+"rPr");if(a!=null)h.Append("<span style='color:#"+V(a,"color","000000")+";font-size:"+int.Parse(V(a,"sz","27"))*2/3+"px;"+(a.Element(W+"highlight")!=null?"background:gold;":"")+(a.Element(W+"b")!=null?"font-weight:bold;":"")+(a.Element(W+"i")!=null?"font-style:italic;":"")+(a.Element(W+"u")!=null?"text-decoration:underline;":"")+"'>");
 foreach(var node in r.Elements()){if(node.Name==W+"t")h.Append(WebUtility.HtmlEncode(node.Value));if(node.Name==W+"br")h.Append("<br>");if(node.Name==W+"tab")h.Append("\t");if(node.Name==W+"drawing")h.Append("<img alt='' src='data:image/png;base64,"+Convert.ToBase64String(images[n++])+"'>");}if(a!=null)h.Append("</span>");}h.Append("</p>");}if(table)h.Append("</td>");}if(table)h.Append("</tr>");}if(table)h.Append("</table>");}return h.Append("</body></html>").ToString();}

 static void Pdf(FlowDocument source,string path){
 string temp=Path.Combine(dir,Guid.NewGuid()+".tmp");FlowDocument d;
 try{Doc(source,temp);d=ReadDoc(temp);}finally{File.Delete(temp);}
 d.FontFamily=new FontFamily("Arial");d.FontSize=18;d.FlowDirection=FlowDirection.RightToLeft;d.ColumnWidth=794;d.PageWidth=794;d.PageHeight=1123;d.PagePadding=new Thickness(60);d.Background=Brushes.White;
 var pg=((IDocumentPaginatorSource)d).DocumentPaginator;pg.PageSize=new Size(794,1123);pg.ComputePageCount();
 using(var f=File.Create(path)){
 var offs=new List<long>();Action<string> put=s=>{var b=Encoding.ASCII.GetBytes(s);f.Write(b,0,b.Length);};Action<string> obj=s=>{offs.Add(f.Position);put(offs.Count+" 0 obj\n"+s+"\n");};
 put("%PDF-1.4\n");obj("<< /Type /Catalog /Pages 2 0 R >>\nendobj");obj("<< /Type /Pages /Count "+pg.PageCount+" /Kids ["+string.Join(" ",Enumerable.Range(0,pg.PageCount).Select(i=>(3+i*3)+" 0 R"))+"] >>\nendobj");
 for(int i=0;i<pg.PageCount;i++){
 var page=pg.GetPage(i);var vis=new DrawingVisual();using(var ctx=vis.RenderOpen()){var rect=new Rect(0,0,794,1123);ctx.DrawRectangle(Brushes.White,null,rect);var vb=new VisualBrush(page.Visual){ViewboxUnits=BrushMappingMode.Absolute,Viewbox=rect};ctx.DrawRectangle(vb,null,rect);}
 var bm=new RenderTargetBitmap(1588,2246,192,192,PixelFormats.Pbgra32);bm.Render(vis);var jpeg=new JpegBitmapEncoder{QualityLevel=93};jpeg.Frames.Add(BitmapFrame.Create(bm));
 obj("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /XObject << /Im "+(5+i*3)+" 0 R >> >> /Contents "+(4+i*3)+" 0 R >>\nendobj");string cm="q 595 0 0 842 0 0 cm /Im Do Q\n";obj("<< /Length "+cm.Length+" >>\nstream\n"+cm+"endstream\nendobj");
 using(var ms=new MemoryStream()){jpeg.Save(ms);obj("<< /Type /XObject /Subtype /Image /Width 1588 /Height 2246 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length "+ms.Length+" >>\nstream");ms.WriteTo(f);put("\nendstream\nendobj");}page.Dispose();}
 long x=f.Position;put("xref\n0 "+(offs.Count+1)+"\n0000000000 65535 f \n");foreach(long off in offs)put(off.ToString("D10")+" 00000 n \n");put("trailer\n<< /Size "+(offs.Count+1)+" /Root 1 0 R >>\nstartxref\n"+x+"\n%%EOF\n");}}
 void Test(){
 Show();UpdateLayout();var d=E.Document;d.Blocks.Clear();var p=new Paragraph(new Run("كتابة عربية <test> & MyWord"){FontWeight=FontWeights.Bold});d.Blocks.Add(p);
 var image=Img(File.ReadAllBytes("test.png"));p.Inlines.Add(new InlineUIContainer(image));var t=GridTable(3,3);((Paragraph)t.RowGroups[0].Rows[0].Cells[0].Blocks.FirstBlock).Inlines.Add("جدول");d.Blocks.Add(t);
 for(int i=0;i<75;i++)d.Blocks.Add(new Paragraph(new Run("السطر رقم "+i)));
 S.dirty=true;Auto();if(!File.Exists(S.backup))throw new Exception(status.Text);var recovered=ReadRecovery(S.backup);
 if(!Range(recovered.Document).Text.Contains("كتابة عربية"))throw new Exception("Recovery content");
 if(recovered.Saved==DateTime.MinValue)throw new Exception("Recovery timestamp");
 string corrupt=Path.Combine(dir,"Recovery","corrupt.recovery");
 File.Copy(S.backup,corrupt,true);
 XElement record; using(var initial=ZipFile.OpenRead(corrupt))record=Xml(initial,"recovery.xml"); using(var archive=ZipFile.Open(corrupt,ZipArchiveMode.Update)){
     record.SetAttributeValue("sha256","wrong");
     archive.GetEntry("recovery.xml").Delete();
     Put(archive,"recovery.xml",record);
 }
 try{ReadRecovery(corrupt);throw new Exception("Invalid recovery hash accepted");}
 catch(InvalidDataException ex){if(!ex.Message.Contains("بصمة"))throw;}
 DeleteTemporary(corrupt);
 string atomic=Path.Combine(dir,"atomic.txt");
 File.WriteAllText(atomic,"original");
 try{
     Write(atomic,x=>{File.WriteAllText(x,"partial");throw new InvalidOperationException("simulated");});
     throw new Exception("Write failure was swallowed");
 } catch(InvalidOperationException ex){if(ex.Message!="simulated")throw;}
 if(File.ReadAllText(atomic)!="original")throw new Exception("Failed staging modified original");
 try{
     Write(atomic,x=>File.WriteAllText(x,"updated"));
     if(File.ReadAllText(atomic)!="updated")throw new Exception("Overwrite did not update original");
     File.WriteAllText("overwrite-result.txt","REPLACED");
 }catch(UnauthorizedAccessException){
     if(File.ReadAllText(atomic)!="original")throw new Exception("Denied replacement modified original");
     File.WriteAllText("overwrite-result.txt","DENIED; ORIGINAL INTACT");
 }

 Clean(S);
 string file=Path.GetFullPath("sample.docx");Write(file,x=>Doc(d,x));var copy=ReadDoc(file);string html=Html(copy);if(!html.Contains("&lt;test&gt;")||!html.Contains("image/png")||!html.Contains("جدول")||!html.Contains("font-weight:bold"))throw new Exception("round trip");File.WriteAllText("sample.html",html);Pdf(copy,"sample.pdf");New(copy);Theme();Theme();if(tabs.Items.Count!=2)throw new Exception("tabs");S.path=Path.GetFullPath("sample.rtf");if(!Save(false))throw new Exception("rtf");S.path=Path.GetFullPath("sample.txt");if(!Save(false))throw new Exception("txt");if(!File.ReadAllText(S.path).Contains("كتابة عربية"))throw new Exception("txt content");File.WriteAllText("result.txt","PASS");}
 static int RecoveryProbe(string mode, string folder)
 {
     dir = Path.GetFullPath(folder);
     history = Path.Combine(dir, "recent.txt");
     string recoveryFolder = Path.Combine(dir, "Recovery");
     Directory.CreateDirectory(recoveryFolder);
     var app = new Application();
     var window = new MyWord();
     if (mode == "--test-recovery-write")
     {
         window.E.Document.Blocks.Add(new Paragraph(new Run("مسودة الاختبار")));
         window.S.dirty = true;
         WriteRecovery(window.S);
         window.E.Document.Blocks.Add(new Paragraph(new Run("فقرة بعد الحفظ")));
         File.WriteAllText(Path.Combine(dir, "ready"), "ready");
         System.Threading.Thread.Sleep(System.Threading.Timeout.Infinite);
         return 1;
     }

     var snapshot = ReadRecovery(Directory.GetFiles(recoveryFolder, "*.recovery").Single());
     var text = Range(snapshot.Document).Text;
     if (!text.Contains("مسودة الاختبار") || text.Contains("فقرة بعد الحفظ"))
         throw new InvalidDataException("Unexpected recovered contents.");
     return 0;
 }

 [STAThread]static int Main(string[] args){
 if(args.Length==2&&(args[0]=="--test-recovery-write"||args[0]=="--test-recovery-read"))
 {
     try { return RecoveryProbe(args[0],args[1]); }
     catch(Exception ex)
     {
         if(Directory.Exists(args[1])) File.WriteAllText(Path.Combine(args[1],"error.txt"),ex.ToString());
         return 1;
     }
 }
 bool test=args.Length>0&&args[0]=="--test";
 try{if(test)dir=Path.GetFullPath("testdata");history=Path.Combine(dir,"recent.txt");var app=new Application();var w=new MyWord();if(test){w.Test();return 0;}
 w.Loaded+=delegate{Try(w.Recover);Try(()=>{if(args.Length>0&&File.Exists(args[0]))w.Open(Path.GetFullPath(args[0]));});};
 return app.Run(w);}catch(Exception ex){if(test)File.WriteAllText("result.txt",ex.ToString());else MessageBox.Show(ex.Message);return 1;}}
}





