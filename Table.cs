using System;
using System.Linq;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using System.Text.RegularExpressions;

[Serializable] public class Row {
 public int N;
 public string Name;
 public string[] Values;
}
public class Job {
 public string Folder, Ext, Mode, Sheet, Dll;
 public int Batch, Pause;
 public bool Verify, Mine;
 public string[] Headers;
 public List<Row> Rows=new List<Row>();
}
static class Table {
 static XNamespace x="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
 static XElement Read(ZipArchive z,string path){
  var e=z.GetEntry(path);
  if(e==null)throw new Exception("Нет раздела XLSX "+path);
  using(var s=e.Open())using(var reader=XmlReader.Create(s,new XmlReaderSettings{MaxCharactersInDocument=50000000,DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null}))
   return XElement.Load(reader,LoadOptions.PreserveWhitespace);
 }
 static string Rich(XElement a){
  return a==null?"":string.Concat(a.Descendants(x+"t").Where(t=>t.Parent.Name!=x+"rPh").Select(t=>t.Value));
 }
 public static Job Load(string path,string ext,bool local=false){
  if(!Regex.IsMatch(ext,@"^[a-zA-Z0-9_-]{1,32}$")||ext.Equals("cvd",StringComparison.OrdinalIgnoreCase))throw new Exception("Введите расширение карточки без точки.");
  Job j=new Job{Ext=ext};
  using(var z=ZipFile.OpenRead(path)){
   var book=Read(z,"xl/workbook.xml");
   var sheet=book.Descendants(x+"sheet").FirstOrDefault(t=>((string)t.Attribute("state")??"visible")=="visible");
   if(sheet==null)throw new Exception("Нет видимого листа. Сохраните книгу в обычном формате XLSX.");
   j.Sheet=(string)sheet.Attribute("name");
   string id=sheet.Attributes().First(t=>t.Name.LocalName=="id").Value;
   string target=(string)Read(z,"xl/_rels/workbook.xml.rels").Elements().First(t=>(string)t.Attribute("Id")==id).Attribute("Target");
   var data=Read(z,target.StartsWith("/")?target.Substring(1):"xl/"+target);
   if(!local&&data.Descendants(x+"mergeCell").Any())throw new Exception("Уберите объединение ячеек.");
   if(local)j.Headers=new string[0];
   var shared=z.GetEntry("xl/sharedStrings.xml")==null?new string[0]:Read(z,"xl/sharedStrings.xml").Elements(x+"si").Select(Rich).ToArray();
   var styles=z.GetEntry("xl/styles.xml")==null?null:Read(z,"xl/styles.xml").Element(x+"cellXfs");
   var formats=styles==null?new int[]{0}:styles.Elements(x+"xf").Select(t=>(int?)t.Attribute("numFmtId")??0).ToArray();
   var names=new Dictionary<string,int>(StringComparer.OrdinalIgnoreCase);
   int prev=0;
   foreach(var r in data.Descendants(x+"row")){
    int n=(int)r.Attribute("r");
    if(n<=prev)throw new Exception("Неверный порядок строк."); prev=n;
    var cells=new Dictionary<int,string>();
    foreach(var c in r.Elements(x+"c")){
     string addr=(string)c.Attribute("r"),type=(string)c.Attribute("t")??"n";
     if(addr=="A1"||(local&&(n==1||addr!="A"+n)))continue;
     if(c.Element(x+"f")!=null||type=="e")throw new Exception(addr+" — исправьте ошибку или замените формулу значением.");
     string v=(string)c.Element(x+"v")??"";
     if(type=="s")v=shared[int.Parse(v)];
     if(type=="inlineStr")v=Rich(c.Element(x+"is"));
     if(string.IsNullOrWhiteSpace(v))continue;
     if(type=="n" && !new[]{0,1,49}.Contains(formats[(int?)c.Attribute("s")??0]))throw new Exception(addr+" — число с форматированием или дата. Сохраните нужное отображение как текст.");
     if(Regex.IsMatch(v,@"_x[0-9a-fA-F]{4}_"))throw new Exception(addr+" — специальный код Excel. Проверьте текст.");
     int k=0; foreach(char a in addr.TakeWhile(char.IsLetter)) k=k*26+a-'A'+1;
     if(k<1||k>256)throw new Exception("Проверьте столбец "+addr);
     cells.Add(k,v);
    }
    if(cells.Count==0)continue;
    int last=cells.Keys.Max();
    if(n==1){
     if(last<2)throw new Exception("Нужны имена переменных начиная с B1.");
     j.Headers=Enumerable.Range(2,last-1).Select(i=>cells.ContainsKey(i)?cells[i].Trim():"").ToArray();
     if(j.Headers.Contains("")||j.Headers.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=last-1)throw new Exception("Пустой или повторный заголовок.");
     continue;
    }
    if(j.Headers==null||last>j.Headers.Length+1||!cells.ContainsKey(1))throw new Exception("Строка "+n+" — нет имени или заголовка столбца.");
    string b=cells[1], suffix="."+ext+".cvd";
    if(b.EndsWith(suffix,StringComparison.OrdinalIgnoreCase)) b=b.Substring(0,b.Length-suffix.Length);
    else if(b.EndsWith("."+ext,StringComparison.OrdinalIgnoreCase)) b=b.Substring(0,b.Length-ext.Length-1);
    if(b.Length==0||b!=b.Trim()||b.EndsWith(".")||b.EndsWith(".cvd",StringComparison.OrdinalIgnoreCase)||b.IndexOfAny(Path.GetInvalidFileNameChars())>=0||Regex.IsMatch(b,@"^(CON|PRN|AUX|NUL|COM[0-9¹²³]|LPT[0-9¹²³]|CONIN\$|CONOUT\$) *(\.|$)",RegexOptions.IgnoreCase))
     throw new Exception("Недопустимое имя в A"+n);
    string name=b+suffix;
    if(names.ContainsKey(name))throw new Exception("Повтор имени в строках "+names[name]+" и "+n);
    names.Add(name,n);
    j.Rows.Add(new Row{N=n,Name=name,Values=Enumerable.Range(2,j.Headers.Length).Select(i=>cells.ContainsKey(i)?cells[i]:null).ToArray()});
   }
  }
  if(j.Rows.Count==0)throw new Exception("Нет строк данных.");
  return j;
 }
}
