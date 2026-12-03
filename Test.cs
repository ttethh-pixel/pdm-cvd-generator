using System;using System.IO;using System.Linq;using System.IO.Compression;using System.Xml.Serialization;using System.Diagnostics;using System.Text;
class Test{
 static void Add(ZipArchive z,string name,string xml){using(var w=new StreamWriter(z.CreateEntry(name).Open()))w.Write(xml);}
 static void Check(bool b){if(!b)throw new Exception("test failed");}
 [STAThread]static void Main(){
 string dir=Path.GetFullPath("work\\test"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(dir);
 string x=dir+"\\t.xlsx",ns=" xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'";
 using(var z=ZipFile.Open(x,ZipArchiveMode.Create)){
 Add(z,"xl/workbook.xml","<workbook"+ns+"><sheets><sheet id='1' name='Тест'/></sheets></workbook>");
 Add(z,"xl/_rels/workbook.xml.rels","<Relationships><Relationship Id='1' Target='worksheets/sheet1.xml'/></Relationships>");
 var b=new StringBuilder("<worksheet"+ns+"><sheetData>");
 for(int n=1;n<=1501;n++){b.Append("<row r='"+n+"'>");for(char c='A';c<='H';c++) b.Append("<c r='"+c+n+"' t='inlineStr'><is><t>"+(n==1?"Поле "+c:c=='A'?"АВБГ.001345."+(121+n):"00"+n+c)+"</t></is></c>");b.Append("</row>");}
 Add(z,"xl/worksheets/sheet1.xml",b+"</sheetData></worksheet>");}
 var j=Table.Load(x,"product");Check(j.Rows.Count==1500&&j.Headers.Length==7&&j.Rows[0].Name=="АВБГ.001345.123.product.cvd"&&j.Rows.Last().Values.Last()=="001501H");
 j=Table.Load(x,"part",true);Check(j.Rows[0].Name.EndsWith(".123.part.cvd"));j.Mode="local";j.Folder=dir;
 for(int k=0;k<2;k++){
 string root=dir+"\\run"+k;using(var s=File.Create(root+".xml"))new XmlSerializer(typeof(Job)).Serialize(s,j);
 var p=Process.Start(new ProcessStartInfo("work\\CvdImport.exe","--worker \""+root+"\""){UseShellExecute=false,RedirectStandardOutput=true,StandardOutputEncoding=Encoding.UTF8});
 var output=p.StandardOutput.ReadToEnd();p.WaitForExit();Check(p.ExitCode==0&&output.Contains("АВБГ")&&output.Split('\n').Count(l=>l.Contains(k==0?"\tOK\t":"\tSKIP\t"))==1500);
 Check(Directory.GetFiles(dir,"*.cvd").Length==1500);if(k==0){Check(Directory.GetFiles(dir,"*.cvd").All(f=>new FileInfo(f).Length==0));File.WriteAllText(Path.Combine(dir,j.Rows[0].Name),"keep");}
 }
 Check(File.ReadAllText(Path.Combine(dir,j.Rows[0].Name))=="keep");
 Console.WriteLine("PASS 1500x8, suffix, UTF8, create, skip, preserve");
 var a=System.Reflection.Assembly.LoadFrom("work\\CvdImport.exe").GetType("App");
 using(var f=(System.Windows.Forms.Form)Activator.CreateInstance(a,true)){
 f.ShowInTaskbar=false;f.StartPosition=System.Windows.Forms.FormStartPosition.Manual;f.Location=new System.Drawing.Point(-8000,-8000);f.Show();
 var prev=Directory.GetCurrentDirectory();Directory.SetCurrentDirectory(dir);
 File.Copy(x,"Номенклатура.xlsx");
 ((System.Windows.Forms.TextBox)a.GetField("excel",(System.Reflection.BindingFlags)36).GetValue(f)).Text="Номенклатура.xlsx";
 ((System.Windows.Forms.TextBox)a.GetField("folder",(System.Reflection.BindingFlags)36).GetValue(f)).Text=@"C:\PDM\Изделия";
 ((System.Windows.Forms.ComboBox)a.GetField("mode",(System.Reflection.BindingFlags)36).GetValue(f)).SelectedIndex=2;
 a.GetMethod("Preview",(System.Reflection.BindingFlags)36).Invoke(f,null);
 Directory.SetCurrentDirectory(prev);
 using(var bmp=new System.Drawing.Bitmap(f.Width,f.Height)){f.DrawToBitmap(bmp,new System.Drawing.Rectangle(0,0,f.Width,f.Height));bmp.Save("work\\ui.png",System.Drawing.Imaging.ImageFormat.Png);}
 }
 }}

