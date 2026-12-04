using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Diagnostics;
using System.Text;
using System.Drawing;
using System.Windows.Forms;
using System.Xml.Serialization;
using System.Collections.Generic;
using System.Collections.Concurrent;

partial class App:Form {
 static string root;
 static StreamWriter journal,pipe;
 public static bool Stop{get{return File.Exists(root+".stop");}}
 public static void Log(Row r,string state,string msg){
  string s=DateTime.Now.ToString("HH:mm:ss.fff")+"\t"+(r==null?0:r.N)+"\t"+state+"\t"+(r==null?"":r.Name)+"\t"+msg.Replace('\n',' ').Replace('\r',' ').Replace('\t',' ');
  journal.WriteLine(s);if(pipe!=null)pipe.WriteLine("CVD\t"+s);
 }
 static void Local(Job j){
  foreach(var r in j.Rows){
   if(Stop)break;
   string path=Path.Combine(j.Folder,r.Name);
   if(File.Exists(path)||Directory.Exists(path)){Log(r,"SKIP","Имя занято");continue;}
   Log(r,"RUN","Создание");
   using(var f=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None)){}
   Log(r,"OK","Создан локально · 0 байт");
  }
 }
 [STAThread] static int Main(string[] args){
  Application.EnableVisualStyles();
  if(args.Length==0){Application.Run(new App());return 0;}
  if(args.Length!=2||args[0]!="--worker")return 2;
  root=args[1];
  try{
   pipe=new StreamWriter(Console.OpenStandardOutput(),new UTF8Encoding(false)){AutoFlush=true};
   using(journal=new StreamWriter(new FileStream(root+".log",FileMode.CreateNew,FileAccess.Write,FileShare.Read),Encoding.UTF8){AutoFlush=true}){
    try{
     Job j;
     using(var s=File.OpenRead(root+".xml"))j=(Job)new XmlSerializer(typeof(Job)).Deserialize(s);
     File.Delete(root+".xml");
     Log(null,"START",j.Mode+" · "+j.Folder+" · "+j.Rows.Count);
     if(j.Mode=="local")Local(j);
     else if(j.Mode=="sql")SqlUpdate.Run(j);
     else{
      AppDomain.CurrentDomain.AssemblyResolve+=(o,e)=>new AssemblyName(e.Name).Name=="EPDM.Interop.epdm"?Assembly.LoadFrom(j.Dll):null;
      Pdm.Run(j);
     }
     Log(null,"END",Stop?"Остановлено":"Завершено");return 0;
    }catch(OperationCanceledException){Log(null,"END","Отменено");return 0;}
    catch(Exception e){Log(null,"FAIL","0x"+e.HResult.ToString("X8")+" "+e.Message);return 1;}
   }
  }catch{return 2;}
 }
 TextBox excel=new TextBox(),folder=new TextBox(),ext=new TextBox{Text="product"};
 ComboBox mode=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList};
 NumericUpDown batch=new NumericUpDown{Minimum=1,Maximum=100,Value=10},pause=new NumericUpDown{Maximum=10000,Increment=100};
 CheckBox verify=new CheckBox{Text="Сверять после сдачи",Checked=true};
 CheckBox sql=new CheckBox{Text="Обновление через БД",Checked=true};
 CheckBox mine=new CheckBox{Text="Сдать и мои извлечённые"};
 Panel inputs=new Panel{Dock=DockStyle.Top,Height=195};
 Panel stats=new Panel{Dock=DockStyle.Top};
 Label info=new Label{Dock=DockStyle.Bottom,Height=52,AutoEllipsis=true};
 ProgressBar bar=new ProgressBar{Dock=DockStyle.Top,Height=8};
 Button stop=new Pill{Text="Остановить",Dock=DockStyle.Right,Width=135,Enabled=false};
 Button log=new Pill{Text="Журнал",Dock=DockStyle.Right,Width=105,Enabled=false};
 DataGridView grid=new DataGridView{Dock=DockStyle.Fill,ReadOnly=true,AllowUserToAddRows=false,AllowUserToDeleteRows=false,RowHeadersVisible=false,VirtualMode=true,BackgroundColor=Color.White,AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.None};
 Job job;
 Dictionary<int,int> index;
 string[] state,detail;
 string run,dll,error,ending;
 int ok,skip,bad;
 Process process;
 ConcurrentQueue<string> queue=new ConcurrentQueue<string>();
 Timer timer=new Timer{Interval=300};
 void Put(Control c,int x,int y,int w,int h){inputs.Controls.Add(c);c.SetBounds(x,y,w,h);}
 void LabelAt(string text,int x,int y,int w){Put(new Label{Text=text},x,y+4,w,26);}
 Button Btn(string text,int x,int y,int w,Action action){
  var b=new Pill{Text=text};Put(b,x,y,w,32);
  b.Click+=(o,e)=>{try{action();}catch(Exception ex){MessageBox.Show(this,ex.Message,"Проверьте данные");}};
  return b;
 }
 App(){
  Text="Импорт виртуальных документов  |  Excel → PDM";ClientSize=new Size(1020,660);MinimumSize=new Size(1040,520);
  Font=new Font("Segoe UI",10);Padding=new Padding(14);StartPosition=FormStartPosition.CenterScreen;
  var footer=new Panel{Dock=DockStyle.Bottom,Height=36};footer.Controls.Add(stop);footer.Controls.Add(log);
  Controls.AddRange(new Control[]{grid,bar,stats,inputs,info,footer});
  LabelAt("Таблица Excel",0,6,140);Put(excel,150,6,680,30);
  Btn("Выбрать XLSX",842,3,145,()=>{using(var d=new OpenFileDialog{Filter="Excel|*.xlsx"})if(d.ShowDialog()==DialogResult.OK)excel.Text=d.FileName;});
  var folderLabel=new Label();Put(folderLabel,0,47,148,26);Put(folder,150,43,680,30);
  Btn("Выбрать папку",842,40,145,()=>{using(var d=new FolderBrowserDialog{Description="Выберите папку для текущего режима"})if(d.ShowDialog()==DialogResult.OK)folder.Text=d.SelectedPath;});
  mode.Items.AddRange(new[]{"Локально · только пустые файлы","PDM · создать и сдать","PDM · обновить существующие"});
  var actions=new Pill[3];
  for(int i=0;i<3;i++){
   int k=i;
   actions[i]=(Pill)Btn(new[]{"Локально","Создать в PDM","Обновить переменные"}[i],new[]{0,134,312}[i],77,new[]{130,174,223}[i],()=>mode.SelectedIndex=k);
  }
  mode.SelectedIndexChanged+=(o,e)=>{
   folderLabel.Text=mode.SelectedIndex==0?"Локальная папка":"Папка PDM";
   for(int i=0;i<3;i++){
    bool active=i==mode.SelectedIndex;
    actions[i].Fill=active?navy:Color.FromArgb(228,236,246);
    actions[i].Ink=active?Color.White:navy;actions[i].Invalidate();
   }
  };
  LabelAt("Расширение карточки",560,81,172);Put(ext,732,81,105,30);LabelAt(".cvd",837,81,65);
  LabelAt("Файлов в партии",0,117,148);Put(batch,150,117,78,30);
  LabelAt("Пауза, мс",255,117,100);Put(pause,355,117,95,30);Put(verify,520,117,245,29);
  Btn("Проверить Excel",0,155,190,Preview);
  Btn("Проба · 1 запись",204,155,230,()=>Start(true));
  Btn("Запустить все",448,155,180,()=>Start(false));
  Put(sql,0,194,360,31);
  var lib=Btn("Библиотека PDM…",760,155,225,PickDll);
  verify.Width=205;Put(mine,732,117,250,29);
  Action refresh=()=>{bool update=mode.SelectedIndex==2,db=update&&sql.Checked;
   sql.Visible=update;inputs.Height=update?252:212;mine.Visible=update&&!db;if(!mine.Visible)mine.Checked=false;
   batch.Enabled=pause.Enabled=verify.Enabled=lib.Enabled=mode.SelectedIndex!=0&&!db;Clear();};
  mode.SelectedIndexChanged+=(o,e)=>refresh();sql.CheckedChanged+=(o,e)=>refresh();
  excel.TextChanged+=(o,e)=>Clear();folder.TextChanged+=(o,e)=>Clear();
  ext.TextChanged+=(o,e)=>Clear();
  ext.Leave+=(o,e)=>{if(job==null&&File.Exists(excel.Text))try{Preview();}catch(Exception ex){info.Text=ex.Message;}};
  grid.CellValueNeeded+=(o,e)=>{
   if(job==null||e.RowIndex>=job.Rows.Count)return;
   var r=job.Rows[e.RowIndex];int k=e.ColumnIndex;
   e.Value=k==0?r.N.ToString():k==1?r.Name:k==2?detail[e.RowIndex]:r.Values[k-3];
  };
  stop.Click+=(o,e)=>{try{File.WriteAllText(run+".stop","");stop.Enabled=false;info.Text="Остановка после завершения начатых операций…";}catch(Exception ex){MessageBox.Show(ex.Message);}};
  log.Click+=(o,e)=>{if(File.Exists(run+".log"))Process.Start("notepad.exe","\""+run+".log\"");};
  FormClosing+=(o,e)=>{if(process!=null){e.Cancel=true;stop.PerformClick();}};
  timer.Tick+=(o,e)=>TickRun();Style();mode.SelectedIndex=0;
 }
 void Clear(){
  grid.RowCount=0;grid.Columns.Clear();job=null;Meters(0,0);bar.Value=0;
  info.Text=mode.SelectedIndex==2&&sql.Checked?"SQL Server · прямая запись без PDM API. Сначала выполните пробу на копии базы.":mode.SelectedIndex==0?"Локально создаются файлы нулевой длины. Данные карточек не записываются.":"При запуске откроется вход в хранилище выбранной папки. Пустые значения будут пропущены.";
 }
 void Col(string h,int w){grid.Columns.Add(new DataGridViewTextBoxColumn{HeaderText=h,Width=w,SortMode=DataGridViewColumnSortMode.NotSortable});}
 void Preview(){
  Clear();var j=Table.Load(excel.Text.Trim(),ext.Text.Trim(),mode.SelectedIndex==0);
  j.Mode=mode.SelectedIndex==2&&sql.Checked?"sql":new[]{"local","create","update"}[mode.SelectedIndex];
  j.Folder=folder.Text.Trim();
  if(j.Folder!="")j.Folder=Path.GetFullPath(j.Folder);
  if(j.Rows.Any(r=>Path.Combine(j.Folder,r.Name).Length>=260||r.Name.Length>255))throw new Exception("Слишком длинное имя или путь.");
  index=new Dictionary<int,int>();foreach(var r in j.Rows)index.Add(r.N,index.Count);
  state=new string[index.Count];detail=Enumerable.Repeat("Ожидает",index.Count).ToArray();
  Col("Строка",70);Col("Полное имя",325);Col("Результат / этап",340);
  foreach(string h in j.Headers)Col(h,170);
  if(j.Mode=="local")grid.Columns[2].AutoSizeMode=DataGridViewAutoSizeColumnMode.Fill;job=j;grid.RowCount=index.Count;bar.Maximum=index.Count;ok=skip=bad=0;Counts();
  info.Text="Лист «"+j.Sheet+"» · "+info.Text;
 }
 void Counts(){
  int done=ok+skip+bad;bar.Value=done;
  Meters(index.Count,done);
 }
 void PickDll(){
  using(var d=new OpenFileDialog{Title="Выберите библиотеку установленного клиента PDM",Filter="PDM|EPDM.Interop.epdm.dll"})
   if(d.ShowDialog()==DialogResult.OK)dll=d.FileName;
 }
 void Start(bool one){
  if(job==null)Preview();
  if(!Directory.Exists(job.Folder))throw new Exception("Выберите существующую папку назначения.");
  if(job.Mode!="sql"&&job.Mode!="local"&&!File.Exists(dll)){
   foreach(string dir in new[]{"SOLIDWORKS Corp\\SOLIDWORKS PDM","SOLIDWORKS PDM","SOLIDWORKS Enterprise PDM"}){
    dll=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),dir,"EPDM.Interop.epdm.dll");
    if(File.Exists(dll))break;
   }
   if(!File.Exists(dll))PickDll();if(!File.Exists(dll))return;
  }
  var rows=one?job.Rows.Take(1).ToList():job.Rows;
  if(mine.Checked&&MessageBox.Show(this,"В сдачу войдут и ваши прежние изменения извлечённых файлов из списка. Продолжить?","Извлечённые файлы",MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
  string warning=job.Mode=="sql"?"Прямая запись в БД без PDM API. Далее откроется подключение и предварительный просмотр SQL-изменений.":job.Mode=="update"?"Непустые значения заменят данные карточек. Возможны новые версии.":job.Mode=="local"?"Файлы будут пустыми. Регистрация в PDM не выполняется.":"Новые документы будут добавлены и сданы в PDM.";
  if(MessageBox.Show(this,mode.Text+(job.Mode=="sql"?" · через БД":"")+"\n"+job.Folder+"\nЛист «"+job.Sheet+"» · строк "+rows.Count+"\nСтрока Excel "+rows[0].N+" · "+rows[0].Name+"\n\n"+warning+"\nПродолжить?","Запуск",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
  string dirLog=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"CvdImport");
  Directory.CreateDirectory(dirLog);run=Path.Combine(dirLog,DateTime.Now.ToString("yyyyMMdd-HHmmss")+"-"+Guid.NewGuid().ToString("N"));
  var task=new Job{Rows=rows,Headers=job.Headers,Mode=job.Mode,Ext=job.Ext,Folder=job.Folder,Dll=dll,Batch=(int)batch.Value,Pause=(int)pause.Value,Verify=one||verify.Checked};
  task.Mine=mine.Checked;
  using(var s=File.Create(run+".xml"))new XmlSerializer(typeof(Job)).Serialize(s,task);
  error=ending=null;ok=skip=bad=0;Array.Clear(state,0,state.Length);
  detail=Enumerable.Repeat("Ожидает",index.Count).ToArray();Counts();grid.Invalidate();
  var proc=new Process{StartInfo=new ProcessStartInfo(Application.ExecutablePath,"--worker \""+run+"\""){UseShellExecute=false,RedirectStandardOutput=true,StandardOutputEncoding=Encoding.UTF8}};
  proc.OutputDataReceived+=(o,e)=>{if(e.Data!=null&&e.Data.StartsWith("CVD\t"))queue.Enqueue(e.Data);};
  try{proc.Start();}catch{File.Delete(run+".xml");throw;}
  process=proc;proc.BeginOutputReadLine();inputs.Enabled=false;stop.Enabled=log.Enabled=true;
  info.Text="Запуск…";timer.Start();
 }
 void TickRun(){
  bool end=process.HasExited;if(end)process.WaitForExit();
  string line;bool changed=false;
  while(queue.TryDequeue(out line)){
   var a=line.Split('\t');if(a.Length!=6)continue;
   int n=int.Parse(a[2]);string code=a[3],msg=a[5];
   if(n==0){if(code=="FAIL")error=msg;if(code=="END")ending=msg;info.Text=msg;continue;}
   int i=index[n];state[i]=code;detail[i]=(code=="SKIP"?"Пропуск · ":"")+msg;
   if(code=="OK")ok++;if(code=="SKIP")skip++;
   if(stop.Enabled)info.Text=a[4]+" · "+msg;changed=true;
  }
  if(changed){Counts();grid.Invalidate();}
  if(!end)return;
  timer.Stop();
  if(error==null&&(process.ExitCode!=0||ending==null))error="Процесс завершился неожиданно · 0x"+process.ExitCode.ToString("X8");
  process.Dispose();process=null;inputs.Enabled=true;stop.Enabled=false;
  try{File.Delete(run+".xml");File.Delete(run+".stop");}catch{}
  if(error!=null){
   for(int i=0;i<state.Length;i++)if(state[i]=="RUN"){bad++;detail[i]="Проверить · "+detail[i];}
   try{File.AppendAllText(run+".log","\r\nОстановка · "+error+"\r\n",Encoding.UTF8);}catch{}
   Counts();grid.Invalidate();info.Text=error;
   MessageBox.Show(this,error+"\nПроверьте незавершённые строки в папке и журнале перед повтором.","Остановка");
  }else info.Text=ending+" · "+run+".log";
 }
}

