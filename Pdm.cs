using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using EPDM.Interop.epdm;

static class Pdm {
 delegate bool Visit(IntPtr w,IntPtr p);
 [DllImport("user32")] static extern bool EnumWindows(Visit f,IntPtr p);
 [DllImport("user32")] static extern uint GetWindowThreadProcessId(IntPtr w,out uint p);
 [DllImport("user32")] static extern bool IsWindowVisible(IntPtr w);
 [DllImport("user32",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr w,System.Text.StringBuilder b,int n);
 static volatile bool dialog;
 static void Watch(){
  int pid=System.Diagnostics.Process.GetCurrentProcess().Id;
  while(!dialog){
   EnumWindows((w,p)=>{
    uint id;GetWindowThreadProcessId(w,out id);
    if(id==pid&&IsWindowVisible(w)){
     var b=new System.Text.StringBuilder(256); GetClassName(w,b,256);
     if(b.ToString()=="#32770")dialog=true;
    }
    return true;
   },IntPtr.Zero);
   System.Threading.Thread.Sleep(120);
  }
 }
 static void Guard(){if(dialog)throw new Exception("Замечен диалог PDM. Проверьте результат последнего вызова.");}
 static void Login(IEdmVault13 v,Job j){
  string name=v.GetVaultNameFromPath(j.Folder);
  if(string.IsNullOrEmpty(name))throw new Exception("Выберите папку в локальном виде хранилища.");
  using(var f=new Form{Text="Вход в SOLIDWORKS PDM",ClientSize=new System.Drawing.Size(430,190),StartPosition=FormStartPosition.CenterScreen,FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false}){
   var u=new TextBox{Left=120,Top=44,Width=285};
   var p=new TextBox{Left=120,Top=76,Width=285,UseSystemPasswordChar=true};
   var auto=new CheckBox{Text="Использовать текущий сеанс PDM",Left=120,Top=105,Width=290};
   auto.CheckedChanged+=(o,e)=>{u.Enabled=p.Enabled=!auto.Checked;p.Clear();};
   var ok=new Button{Text="Войти",Left=305,Top=145,Width=100,DialogResult=DialogResult.OK};
   f.Controls.AddRange(new Control[]{new Label{Left=15,Top=16,Width=400,Text="Хранилище   "+name,AutoEllipsis=true},new Label{Left=15,Top=48,Text="Логин"},new Label{Left=15,Top=80,Text="Пароль"},u,p,auto,ok});
   f.AcceptButton=ok; f.Shown+=(o,e)=>{f.Activate();u.Focus();};
   if(f.ShowDialog()!=DialogResult.OK)throw new OperationCanceledException();
   if(!auto.Checked&&u.Text.Trim()=="")throw new Exception("Укажите логин.");
   try{
    if(auto.Checked)v.LoginAuto(name,0);
    else v.LoginEx(u.Text.Trim(),p.Text,name,0);
   }catch(Exception ex){throw new Exception("Ошибка входа 0x"+ex.HResult.ToString("X8"));}
   finally{p.Clear();}
   if(!v.IsLoggedIn)throw new Exception("Вход не выполнен.");
  }
 }
 public static void Run(Job j){
  var v=(IEdmVault13)new EdmVault5();
  Login(v,j);
  var folder=(IEdmFolder8)v.GetFolderFromPath(j.Folder);
  if(folder==null)throw new Exception("Папка не найдена.");
  var card=folder.GetCard(j.Ext);
  if(card==null)throw new Exception("Нет карточки для ."+j.Ext);
  var ids=new HashSet<int>();
  var pos=card.GetFirstControlPosition();
  while(pos!=null&&!pos.IsNull) ids.Add(card.GetNextControl(pos).VariableID);
  var mgr=(IEdmVariableMgr5)v.CreateUtility(EdmUtility.EdmUtil_VariableMgr);
  int[] vars=j.Headers.Select(h=>{
   object key=h; var variable=mgr.GetVariable(ref key);
   if(variable==null||!ids.Contains(variable.ID))throw new Exception("Нет переменной на карточке — "+h);
   return variable.ID;
  }).ToArray();
  int user=((IEdmUserMgr5)v.CreateUtility(EdmUtility.EdmUtil_UserMgr)).GetLoggedInUser().ID;
  bool create=j.Mode=="create";
  var found=new Dictionary<string,int>(StringComparer.OrdinalIgnoreCase);
  if(!create){
   App.Log(null,"SCAN","Чтение списка документов PDM");
   var p=folder.GetFirstFilePosition();
   while(p!=null&&!p.IsNull){
    if(App.Stop)return;
    var f=folder.GetNextFile(p);
    if(f.Name.EndsWith("."+j.Ext+".cvd",StringComparison.OrdinalIgnoreCase))found.Add(f.Name,f.ID);
   }
   int matches=j.Rows.Count(r=>found.ContainsKey(r.Name));
   string result="В папке документов ."+j.Ext+".cvd — "+found.Count+"\nСовпало со строками запуска — "+matches+" из "+j.Rows.Count;
   App.Log(null,"SCAN",result);
   if(matches>0&&MessageBox.Show(result+"\nОбновить совпавшие карточки и сдать файлы?","Папка PDM",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)throw new OperationCanceledException();
  }
  new System.Threading.Thread(Watch){IsBackground=true}.Start();
  for(int offset=0;offset<j.Rows.Count;offset+=j.Batch){
   if(App.Stop)return;
   var files=new Dictionary<Row,IEdmFile5>();
   foreach(var r in j.Rows.Skip(offset).Take(j.Batch)){
    if(App.Stop)break;
    App.Log(r,"RUN","Поиск"); Guard();
    if(!create&&!found.ContainsKey(r.Name)){App.Log(r,"SKIP","Нет в папке PDM");continue;}
    var file=folder.GetFile(r.Name);
    if(!create&&file!=null&&file.ID!=found[r.Name])throw new Exception("Файл заменён после чтения папки.");
    string path=Path.Combine(j.Folder,r.Name);
    if(create){
     if(file!=null||File.Exists(path)||Directory.Exists(path)){App.Log(r,"SKIP","Имя занято");continue;}
     App.Log(r,"RUN","Добавление"); Guard();
     int err,id=folder.AddFile2(0,"",out err,r.Name,0);
     App.Log(r,"RUN","Добавление ID "+id+" код 0x"+err.ToString("X8"));
     Guard();
     if(err!=0||id<=0)throw new Exception("AddFile2 — проверьте результат в папке.");
     file=(IEdmFile5)v.GetObject(EdmObjectType.EdmObject_File,id);
     if(!string.Equals(file.Name,r.Name,StringComparison.OrdinalIgnoreCase))throw new Exception("PDM назначил имя "+file.Name);
    }else{
     if(file==null||r.Values.All(t=>t==null)){App.Log(r,"SKIP",file==null?"Не найден":"Нет значений");continue;}
     file.Refresh();
     bool locked=file.IsLocked;
     if(locked&&(!j.Mine||file.LockedByUserID!=user||file.LockedInFolderID!=folder.ID||!string.Equals(file.LockedOnComputer,Environment.MachineName,StringComparison.OrdinalIgnoreCase))){
      App.Log(r,"SKIP","Уже извлечён");continue;
     }
     var fp=file.GetFirstFolderPosition();file.GetNextFolder(fp);
     if(!fp.IsNull){App.Log(r,"SKIP","Общий файл нескольких папок");continue;}
     if(!locked){App.Log(r,"RUN","Извлечение ID "+file.ID);Guard();file.LockFile(folder.ID,0,0);Guard();}
    }
    file.Refresh();
    if(!file.IsLocked||file.LockedByUserID!=user||file.LockedInFolderID!=folder.ID)throw new Exception("Извлечение не подтверждено.");
    files.Add(r,file);
   }
   if(files.Count==0)continue;
   var update=(IEdmBatchUpdate2)v.CreateUtility(EdmUtility.EdmUtil_BatchUpdate);
   bool write=false;
   foreach(var t in files){
    App.Log(t.Key,"RUN","Запись карточки ID "+t.Value.ID);
    for(int k=0;k<vars.Length;k++){
     object val=t.Key.Values[k];if(val==null)continue;
     update.SetVar(t.Value.ID,vars[k],ref val,"",0);write=true;
    }
   }
   if(write){
    EdmBatchError2[] errors;Guard();
    int count=update.CommitUpdate(out errors,null);
    if(count!=0)throw new Exception("Ошибки карточек "+count+" "+string.Join(" / ",(errors??new EdmBatchError2[0]).Select(e=>"ID "+e.mlFileID+" переменная "+e.mlVariableID+" код 0x"+e.mlErrorCode.ToString("X8"))));
    Guard();
   }
   const string comment="Импорт карточек из Excel";
   if(create){
    foreach(var t in files)App.Log(t.Key,"RUN","Сдача ID "+t.Value.ID);
    var unlock=(IEdmBatchUnlock)v.CreateUtility(EdmUtility.EdmUtil_BatchUnlock);
    var sel=files.Values.Select(f=>new EdmSelItem{mlDocID=f.ID,mlProjID=folder.ID}).ToArray();
    unlock.AddSelection((EdmVault5)v,ref sel);
    if(!unlock.CreateTree(0,(int)EdmUnlockBuildTreeFlags.Eubtf_MayUnlock,null))throw new Exception("Не удалось подготовить сдачу.");
    var list=unlock.GetFileList((int)EdmUnlockFileListFlag.Euflf_GetUnlocked);
    var expected=new HashSet<int>(files.Values.Select(f=>f.ID));
    var cursor=list.GetHeadPosition();
    while(cursor!=null&&!cursor.IsNull){
     string item;int doc,proj;list.GetNext(cursor,out item,out doc,out proj);
     if(proj!=folder.ID||!expected.Remove(doc))throw new Exception("Неожиданный документ в списке сдачи.");
    }
    if(expected.Count!=0)throw new Exception("PDM исключил документы из списка сдачи.");
    unlock.Comment=comment;Guard();unlock.UnlockFiles(0,null);Guard();
   }
   foreach(var t in files){
    var f=t.Value;
    if(!create){App.Log(t.Key,"RUN","Сдача ID "+f.ID);Guard();f.UnlockFile(0,comment,0,null);Guard();}
    f.Refresh();
    if(f.IsLocked||f.CurrentVersion<1)throw new Exception("Не подтверждена сдача "+f.Name);
    if(j.Verify){
     App.Log(t.Key,"RUN","Сдан ID "+f.ID+" · сверка");
     var ev=(IEdmEnumeratorVariable8)f.GetEnumeratorVariable("");
     try{
      for(int k=0;k<vars.Length;k++){
       if(t.Key.Values[k]==null)continue;
       object actual;
       if(!ev.GetVarFromDb(j.Headers[k],"",out actual)||Convert.ToString(actual)!=t.Key.Values[k])
        throw new Exception(f.Name+" сдан, расходится значение «"+j.Headers[k]+"».");
      }
     }finally{ev.CloseFile(false);}
    }
    Guard();App.Log(t.Key,"OK","Сдан ID "+f.ID+" · версия "+f.CurrentVersion);
   }
   if(offset+j.Batch<j.Rows.Count)System.Threading.Thread.Sleep(j.Pause);
  }
 }
}
