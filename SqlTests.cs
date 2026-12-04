using System;using System.Data;using System.Reflection;using System.Linq;
class SqlTests{
 static object Call(string m,params object[] a){return typeof(SqlUpdate).GetMethod(m,BindingFlags.Static|BindingFlags.NonPublic).Invoke(null,a);}
 static void Check(bool b){if(!b)throw new Exception("assertion failed");}
 static void Reject(DataTable t){try{Call("Changes",t);}catch(TargetInvocationException){return;}throw new Exception("unsafe plan accepted");}
 static void Main(){
 var t=new DataTable();foreach(var c in "N Name Var Val Cache DocumentID Rev VariableID ConfigurationID ExistingDoc OldProject OldVal Links".Split(' '))t.Columns.Add(c);
 t.Rows.Add("2","abc.product.cvd","Материал","001","001",4,3,7,1,null,null,null,1);
 var w=(DataTable)Call("Changes",t);Check(w.Rows.Count==1&&(bool)w.Rows[0]["Ins"]&&(int)w.Rows[0]["Cfg"]==1);
 t.Rows[0]["ConfigurationID"]=37;t.Rows[0]["ExistingDoc"]=4;t.Rows[0]["OldProject"]=2;t.Rows[0]["OldVal"]="001";
 Check(((DataTable)Call("Changes",t)).Rows.Count==0);t.Rows[0]["OldVal"]="x";
 w=(DataTable)Call("Changes",t);Check(!(bool)w.Rows[0]["Ins"]&&(int)w.Rows[0]["Cfg"]==37);
 var b=t.Copy();Check((bool)Call("Same",t,b));b.Rows[0]["Rev"]=4;Check(!(bool)Call("Same",t,b));
 b=t.Copy();b.ImportRow(t.Rows[0]);Reject(b);
 foreach(var key in new[]{"DocumentID","Rev","ConfigurationID","VariableID"}){b=t.Copy();b.Rows[0][key]=DBNull.Value;Reject(b);}
 b=t.Copy();b.Rows[0]["Links"]=2;Reject(b);
 Check((string)Call("Cache",new string('а',63)+"😀Z")==new string('а',63)+"😀");
 Console.WriteLine("PASS insert/update/noop, config 1/37, stale plan, duplicates, missing keys, shared files, Unicode cache");
 }}
