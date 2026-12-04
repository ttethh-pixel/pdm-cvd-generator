using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

static class SqlUpdate {
 const string Setup=@"SET XACT_ABORT ON; SET LOCK_TIMEOUT 15000;
 CREATE TABLE #i(N int, Name nvarchar(255) COLLATE DATABASE_DEFAULT, Var nvarchar(255) COLLATE DATABASE_DEFAULT, Val nvarchar(max), Cache nvarchar(256));";
 // Only the whitelisted variable dictionary name is substituted. All user input is parameterized.
 const string Query=@"
 SELECT i.N,i.Name,i.Var,i.Val,i.Cache,d.DocumentID,d.LatestRevisionNo Rev,
 v.VariableID,c.ConfigurationID,cv.ConfigurationName,
 vv.DocumentID ExistingDoc,vv.ProjectID OldProject,CONVERT(nvarchar(max),vv.ValueText) OldVal,
 (SELECT COUNT(DISTINCT p2.ProjectID) FROM dbo.DocumentsInProjects p2 WHERE p2.DocumentID=d.DocumentID) Links
 FROM #i i
 LEFT JOIN (SELECT DISTINCT d.DocumentID,d.Filename,d.LatestRevisionNo,d.ExtensionID FROM dbo.Documents d
 JOIN dbo.DocumentsInProjects dp ON dp.DocumentID=d.DocumentID JOIN dbo.Projects p ON p.ProjectID=dp.ProjectID
 WHERE d.Deleted=0 AND d.DocTypeID IS NOT NULL AND
 (p.Path=@folder OR p.Path=@trailing)) d ON d.Filename=i.Name
 LEFT JOIN dbo.FileExtension e ON e.ExtensionID=d.ExtensionID
 LEFT JOIN dbo.{VARS} v ON v.VariableName=i.Var
 OUTER APPLY (SELECT TOP(1) dc.ConfigurationID FROM dbo.DocumentRevisionConfiguration r
 JOIN dbo.DocumentConfiguration dc ON dc.ConfigurationID=r.ConfigurationID
 WHERE r.DocumentID=d.DocumentID AND e.ExtensionID IS NOT NULL AND dc.ConfigurationName=CASE LOWER(e.Extension)
 WHEN 'slddrw' THEN '@' WHEN 'dwg' THEN 'Model' WHEN 'sldprt' THEN N'По умолчанию' WHEN 'sldasm' THEN N'По умолчанию' ELSE '' END
 ORDER BY dc.ConfigurationID) pref
 OUTER APPLY (SELECT MIN(x.ConfigurationID) ConfigurationID FROM
 (SELECT a.ConfigurationID FROM dbo.DocumentRevisionConfiguration a WHERE a.DocumentID=d.DocumentID UNION ALL
 SELECT b.ConfigurationID FROM dbo.VariableValue b WHERE b.DocumentID=d.DocumentID) x WHERE pref.ConfigurationID IS NULL) fallback
 CROSS APPLY (SELECT COALESCE(pref.ConfigurationID,fallback.ConfigurationID) ConfigurationID) c
 LEFT JOIN dbo.DocumentConfiguration cv ON cv.ConfigurationID=c.ConfigurationID
 LEFT JOIN dbo.VariableValue vv ON vv.DocumentID=d.DocumentID AND vv.ConfigurationID=c.ConfigurationID AND vv.VariableID=v.VariableID AND vv.RevisionNo=d.LatestRevisionNo
 ORDER BY i.N,i.Var";
 const string Apply=@"
 SET ANSI_WARNINGS ON;
 UPDATE vv SET ValueText=w.Val, ValueCache=w.Cache FROM dbo.VariableValue vv JOIN #w w ON
 vv.DocumentID=w.Doc AND vv.ConfigurationID=w.Cfg AND vv.VariableID=w.VarID AND vv.RevisionNo=w.Rev WHERE w.Ins=0;
 IF @@ROWCOUNT<>(SELECT COUNT(*) FROM #w WHERE Ins=0) THROW 50001,'UPDATE count mismatch',1;
 INSERT INTO dbo.VariableValue(DocumentID,ConfigurationID,VariableID,RevisionNo,ProjectID,ValueText,ValueCache,ValueDate,IsLongText)
 SELECT Doc,Cfg,VarID,Rev,@project,Val,Cache,CONVERT(datetime,'19000101',112),0 FROM #w WHERE Ins=1;
 IF @@ROWCOUNT<>(SELECT COUNT(*) FROM #w WHERE Ins=1) THROW 50002,'INSERT count mismatch',1;
 IF EXISTS(SELECT 1 FROM #w w WHERE (SELECT COUNT(*) FROM dbo.VariableValue vv WHERE
 vv.DocumentID=w.Doc AND vv.ConfigurationID=w.Cfg AND vv.VariableID=w.VarID AND vv.RevisionNo=w.Rev AND
 CONVERT(varbinary(max),CONVERT(nvarchar(max),vv.ValueText))=CONVERT(varbinary(max),w.Val) AND DATALENGTH(CONVERT(nvarchar(max),vv.ValueText))=DATALENGTH(w.Val)
 AND CONVERT(varbinary(max),CONVERT(nvarchar(max),vv.ValueCache))=CONVERT(varbinary(max),w.Cache) AND DATALENGTH(CONVERT(nvarchar(max),vv.ValueCache))=DATALENGTH(w.Cache))<>1)
 THROW 50003,'Verification failed',1;";
 static string Cache(string s){int i=0;for(int n=0;i<s.Length&&n<64;n++){i+=char.IsSurrogatePair(s,i)?2:1;}return s.Substring(0,i);}
 static SqlCommand Cmd(SqlConnection db,SqlTransaction tx,string q){return new SqlCommand(q,db,tx){CommandTimeout=180};}
 static void Bulk(SqlConnection db,SqlTransaction tx,DataTable t,string name){using(var b=new SqlBulkCopy(db,SqlBulkCopyOptions.Default,tx)){b.DestinationTableName=name;b.BulkCopyTimeout=180;b.WriteToServer(t);}}
 static DataTable Read(SqlConnection db,SqlTransaction tx,string table,string folder){
 using(var c=Cmd(db,tx,Query.Replace("{VARS}",table))){
 c.Parameters.Add("@folder",SqlDbType.NVarChar,2048).Value=folder;c.Parameters.Add("@trailing",SqlDbType.NVarChar,2048).Value=folder.TrimEnd('\\')+"\\";
 var t=new DataTable();using(var r=c.ExecuteReader()){for(int i=0;i<r.FieldCount;i++)t.Columns.Add(r.GetName(i),r.GetFieldType(i));
 while(r.Read()){var a=new object[r.FieldCount];r.GetValues(a);t.Rows.Add(a);}}return t;}
 }
 static DataTable Changes(DataTable t){
 var w=new DataTable();foreach(var name in new[]{"Doc","Cfg","VarID","Rev"})w.Columns.Add(name,typeof(int));w.Columns.Add("Val");w.Columns.Add("Cache");w.Columns.Add("Ins",typeof(bool));
 var seen=new HashSet<Tuple<int,string>>();var keys=new HashSet<Tuple<int,int,int,int>>();
 foreach(DataRow r in t.Rows){
 string at="Строка "+r["N"]+" · "+r["Name"]+" · "+r["Var"];
 if(!seen.Add(Tuple.Create(Convert.ToInt32(r["N"]),(string)r["Var"])))throw new Exception(at+" — неоднозначное совпадение.");
 foreach(string k in new[]{"DocumentID","Rev","ConfigurationID","VariableID"})if(r.IsNull(k))throw new Exception(at+" — не найден "+k+". Запись заблокирована.");
 if(Convert.ToInt32(r["Links"])!=1||Convert.ToInt32(r["Rev"])<1)throw new Exception(at+" — общий файл или нет зарегистрированной версии.");
 int d=Convert.ToInt32(r["DocumentID"]),c=Convert.ToInt32(r["ConfigurationID"]),v=Convert.ToInt32(r["VariableID"]),rev=Convert.ToInt32(r["Rev"]);
 if(!keys.Add(Tuple.Create(d,c,v,rev)))throw new Exception(at+" — повтор целевой записи.");
 if(!r.IsNull("ExistingDoc")&&Convert.ToString(r["OldVal"])==(string)r["Val"])continue;
 w.Rows.Add(d,c,v,rev,r["Val"],r["Cache"],r.IsNull("ExistingDoc"));
 }return w;}
 static bool Same(DataTable a,DataTable b){return a.Rows.Count==b.Rows.Count&&a.Rows.Cast<DataRow>().Zip(b.Rows.Cast<DataRow>(),(x,y)=>x.ItemArray.SequenceEqual(y.ItemArray)).All(v=>v);}
 static void Confirm(DataTable t,DataTable w,string target){
 using(var f=new Form{Text="Проверка перед записью через БД",Width=990,Height=530,StartPosition=FormStartPosition.CenterScreen}){
 var grid=new DataGridView{Dock=DockStyle.Fill,ReadOnly=true,AllowUserToAddRows=false,DataSource=t};
 var btn=new Button{Text=w.Rows.Count==0?"Закрыть · изменений нет":"Записать · "+w.Rows.Count,Dock=DockStyle.Bottom,Height=36,DialogResult=DialogResult.OK};
 f.Controls.Add(grid);f.Controls.Add(new Label{Text=target+"   |   Изменений: "+w.Rows.Count+"   |   Сверьте документ, ревизию и конфигурацию.",Dock=DockStyle.Top,Height=48});f.Controls.Add(btn);
 grid.DataBindingComplete+=(o,e)=>{foreach(string k in new[]{"Cache","Links","OldProject","ExistingDoc"})grid.Columns[k].Visible=false;};
 if(f.ShowDialog()!=DialogResult.OK)throw new OperationCanceledException();
 }}
 public static void Run(Job j){
 var input=new DataTable();input.Columns.Add("N",typeof(int));foreach(var h in new[]{"Name","Var","Val","Cache"})input.Columns.Add(h);
 foreach(var r in j.Rows)for(int k=0;k<j.Headers.Length;k++){var val=r.Values[k];if(string.IsNullOrWhiteSpace(val))continue;if(j.Headers[k].Length>255)throw new Exception("Слишком длинное имя переменной");input.Rows.Add(r.N,r.Name,j.Headers[k],val,Cache(val));}
 if(input.Rows.Count==0){foreach(var r in j.Rows)App.Log(r,"SKIP","Нет значений");return;}
 string folder;int project;string cs=Login(j.Folder,out folder,out project);
 using(var db=new SqlConnection(cs)){db.Open();
 string table;using(var c=Cmd(db,null,"SELECT CASE WHEN OBJECT_ID(N'dbo.Variable',N'U') IS NOT NULL THEN '[Variable]' WHEN OBJECT_ID(N'dbo.Variables',N'U') IS NOT NULL THEN '[Variables]' END"))table=Convert.ToString(c.ExecuteScalar());
 if(table=="")throw new Exception("Не найден справочник переменных dbo.Variable или dbo.Variables.");
 using(var c=Cmd(db,null,Setup))c.ExecuteNonQuery();Bulk(db,null,input,"#i");
 var first=Read(db,null,table,folder);var w=Changes(first);
 string target=db.DataSource+" / "+db.Database+" / "+folder+" · ProjectID для INSERT "+project;
 App.Log(null,"PLAN",target+" · изменений "+w.Rows.Count);Confirm(first,w,target);
 if(w.Rows.Count!=0){
 if(App.Stop)throw new OperationCanceledException();
 foreach(var r in j.Rows)App.Log(r,"RUN","Запись и сверка в транзакции SQL");
 using(var tx=db.BeginTransaction(IsolationLevel.Serializable)){
 var current=Read(db,tx,table,folder);if(!Same(first,current))throw new Exception("Данные изменились после просмотра. Повторите проверку.");
 using(var c=Cmd(db,tx,"CREATE TABLE #w(Doc int,Cfg int,VarID int,Rev int,Val nvarchar(max),Cache nvarchar(256),Ins bit,PRIMARY KEY(Doc,Cfg,VarID,Rev));"))c.ExecuteNonQuery();
 Bulk(db,tx,w,"#w");using(var c=Cmd(db,tx,Apply)){c.Parameters.Add("@project",SqlDbType.Int).Value=project;c.ExecuteNonQuery();}
 if(App.Stop){tx.Rollback();foreach(var r in j.Rows)App.Log(r,"SKIP","Остановлено до фиксации");throw new OperationCanceledException();}tx.Commit();
 }}
 var updated=new HashSet<int>(first.Rows.Cast<DataRow>().Where(r=>r.IsNull("ExistingDoc")||Convert.ToString(r["OldVal"])!=(string)r["Val"]).Select(r=>Convert.ToInt32(r["N"])));
 foreach(var r in j.Rows)App.Log(r,updated.Contains(r.N)?"OK":"SKIP",updated.Contains(r.N)?"Записано и сверено в БД":"Нет изменений");
 }}
 static string Login(string local,out string folder,out int project){
 using(var f=new Form{Text="Подключение к базе PDM",ClientSize=new Size(590,335),StartPosition=FormStartPosition.CenterScreen,FormBorderStyle=FormBorderStyle.FixedDialog}){
 var v=new List<TextBox>();string[] labels={"SQL Server","Имя базы хранилища","SQL-логин","Пароль","Папка в базе от корня","ProjectID для INSERT"};
 for(int i=0;i<labels.Length;i++){f.Controls.Add(new Label{Left=12,Top=18+33*i,Width=175,Text=labels[i]});var t=new TextBox{Left=195,Top=14+33*i,Width=375,UseSystemPasswordChar=i==3};f.Controls.Add(t);v.Add(t);}
 v[5].Text="2";var trust=new CheckBox{Left=12,Top=216,Width=550,Text="Доверять сертификату SQL Server без проверки (только по согласованию)"};f.Controls.Add(trust);
 f.Controls.Add(new Label{Left=12,Top=247,Width=560,Height=40,Text="Локальная папка: "+local+"\nУкажите соответствующий путь в базе, например \\Проекты\\Изделия."});
 var go=new Button{Left=350,Top=292,Width=220,Text="Подготовить изменения",DialogResult=DialogResult.OK};f.Controls.Add(go);
 if(f.ShowDialog()!=DialogResult.OK)throw new OperationCanceledException();
 folder=v[4].Text.Trim().TrimEnd('\\');if(folder==""&&v[4].Text.Trim()=="\\")folder="\\";
 if(!folder.StartsWith("\\")||folder.StartsWith("\\\\")||(folder!="\\"&&!local.TrimEnd('\\').EndsWith(folder,StringComparison.OrdinalIgnoreCase)))throw new Exception("Укажите точный путь от корня хранилища, соответствующий локальной папке.");
 if(!int.TryParse(v[5].Text,out project)||project<1||v.Take(3).Any(x=>x.Text.Trim()==""))throw new Exception("Проверьте сервер, базу, логин и ProjectID.");
 return new SqlConnectionStringBuilder{DataSource=v[0].Text.Trim(),InitialCatalog=v[1].Text.Trim(),UserID=v[2].Text.Trim(),Password=v[3].Text,Encrypt=true,TrustServerCertificate=trust.Checked,ApplicationName="CvdImport",Pooling=false}.ConnectionString;
 }}
}
