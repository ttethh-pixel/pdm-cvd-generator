using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using System.Runtime.InteropServices;

class Pill:Button{
 public Color Fill=Color.FromArgb(228,236,246),Ink=Color.FromArgb(26,55,89);
 public Pill(){FlatStyle=FlatStyle.Flat;FlatAppearance.BorderSize=0;Cursor=Cursors.Hand;DoubleBuffered=true;}
 protected override void OnPaint(PaintEventArgs e){
  var g=e.Graphics;g.Clear(Parent.BackColor);g.SmoothingMode=SmoothingMode.AntiAlias;
  int w=Width-2,h=Height-2,d=Math.Min(20,h);
  if(w<d||d<2)return;
  bool hot=ClientRectangle.Contains(PointToClient(Cursor.Position));
  var color=!Enabled?Color.FromArgb(238,241,245):hot?ControlPaint.Dark(Fill,0.08f):Fill;
  using(var p=new GraphicsPath())using(var brush=new SolidBrush(color)){
   p.AddArc(1,1,d,d,180,90);p.AddArc(w-d,1,d,d,270,90);
   p.AddArc(w-d,h-d,d,d,0,90);p.AddArc(1,h-d,d,d,90,90);p.CloseFigure();g.FillPath(brush,p);
   if(Focused&&ShowFocusCues)g.DrawPath(Pens.DodgerBlue,p);
  }
  TextRenderer.DrawText(g,Text,Font,ClientRectangle,Enabled?Ink:Color.SlateGray,TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter|TextFormatFlags.EndEllipsis);
 }
}
partial class App {
 static Color navy=Color.FromArgb(22,44,69),blue=Color.FromArgb(32,91,202),mint=Color.FromArgb(8,112,95);
 Label[] meters=new Label[6];
 [DllImport("user32")]static extern bool ReleaseCapture();
 [DllImport("user32")]static extern IntPtr SendMessage(IntPtr h,int msg,IntPtr w,IntPtr l);
 void Max(){MaximizedBounds=Screen.FromControl(this).WorkingArea;WindowState=WindowState==FormWindowState.Maximized?FormWindowState.Normal:FormWindowState.Maximized;}
 protected override void WndProc(ref Message m){
  base.WndProc(ref m);
  if(m.Msg==0x84&&WindowState==FormWindowState.Normal){
   var p=PointToClient(Cursor.Position);bool l=p.X<7,r=p.X>=Width-7,t=p.Y<7,b=p.Y>=Height-7;
   int h=t?(l?13:r?14:12):b?(l?16:r?17:15):l?10:r?11:0;
   if(h!=0)m.Result=(IntPtr)h;
  }
 }
 void Style(){
  FormBorderStyle=FormBorderStyle.None;BackColor=Color.FromArgb(244,247,251);ForeColor=navy;
  ClientSize=new Size(1040,710);MinimumSize=new Size(1040,550);
  var top=new Panel{Height=57,Dock=DockStyle.Top};
  var title=new Label{Dock=DockStyle.Fill,Text="Импорт виртуальных документов",Font=new Font("Segoe UI Semibold",16),TextAlign=ContentAlignment.MiddleLeft};
  title.MouseDown+=(o,e)=>{if(e.Button==MouseButtons.Left){if(e.Clicks==2)Max();else{ReleaseCapture();SendMessage(Handle,0xA1,(IntPtr)2,IntPtr.Zero);}}};
  top.Controls.Add(title);
  var badge=new Label{Dock=DockStyle.Left,Width=72,Text="CVD",Font=new Font("Segoe UI",15,FontStyle.Bold),ForeColor=blue,TextAlign=ContentAlignment.MiddleCenter};top.Controls.Add(badge);
  var right=new Panel{Dock=DockStyle.Right,Width=144};
  int i=0;
  foreach(string symbol in new[]{"−","□","×"}){
   int k=i++;var b=new Pill{Text=symbol,Left=k*48,Top=9,Width=44,Height=35,Font=new Font("Segoe UI",15),AccessibleName=new[]{"Свернуть","Развернуть","Закрыть"}[k]};
   b.Click+=(o,e)=>{if(k==0)WindowState=FormWindowState.Minimized;else if(k==1)Max();else Close();};right.Controls.Add(b);
  }
  top.Controls.Add(right);Controls.Add(top);top.SendToBack();
  inputs.BackColor=Color.White;inputs.Height=212;
  foreach(Control c in inputs.Controls){
   c.Left+=12;c.Top+=7;
   if(c is Pill){
    var b=(Pill)c;
    if(b.Text=="Запустить все"){b.Fill=blue;b.Ink=Color.White;}
    if(b.Text.StartsWith("Проба")){b.Fill=mint;b.Ink=Color.White;}
    if(b.Top>=155)b.Height=37;
   }
   if(c.Left>=850||c.Text=="Библиотека PDM…")c.Anchor=AnchorStyles.Top|AnchorStyles.Right;
  }
  excel.Anchor=folder.Anchor=AnchorStyles.Top|AnchorStyles.Left|AnchorStyles.Right;
  stats.Height=62;
  var strip=new TableLayoutPanel{Dock=DockStyle.Fill,RowCount=1,ColumnCount=6,Padding=new Padding(0,8,0,8)};
  for(int k=0;k<6;k++){
   strip.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100f/6));
   meters[k]=new Label{Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleCenter,Font=new Font("Segoe UI Semibold",10),BackColor=Color.White,ForeColor=new[]{navy,blue,navy,mint,Color.DarkGoldenrod,Color.Firebrick}[k]};
   strip.Controls.Add(meters[k],k,0);
  }
  stats.Controls.Add(strip);
  bar.Height=5;grid.BorderStyle=BorderStyle.None;grid.CellBorderStyle=DataGridViewCellBorderStyle.SingleHorizontal;
  grid.EnableHeadersVisualStyles=false;grid.ColumnHeadersBorderStyle=DataGridViewHeaderBorderStyle.None;
  grid.ColumnHeadersDefaultCellStyle.BackColor=navy;grid.ColumnHeadersDefaultCellStyle.ForeColor=Color.White;
  grid.ColumnHeadersDefaultCellStyle.SelectionBackColor=navy;grid.ColumnHeadersHeight=36;
  grid.DefaultCellStyle.Padding=new Padding(6,0,0,0);grid.RowTemplate.Height=30;
  grid.GridColor=BackColor;grid.AlternatingRowsDefaultCellStyle.BackColor=BackColor;
  grid.DefaultCellStyle.SelectionBackColor=Color.FromArgb(216,232,255);grid.DefaultCellStyle.SelectionForeColor=navy;
  grid.SelectionMode=DataGridViewSelectionMode.FullRowSelect;
  grid.CellFormatting+=(o,e)=>{if(e.ColumnIndex==2&&state!=null&&e.RowIndex>=0&&e.RowIndex<state.Length){
   string s=state[e.RowIndex];e.CellStyle.ForeColor=s=="OK"?mint:s=="SKIP"?Color.DarkGoldenrod:s=="RUN"?(error==null?blue:Color.Firebrick):Color.SlateGray;
  }};
  info.TextAlign=ContentAlignment.MiddleLeft;
  ((Pill)stop).Fill=Color.FromArgb(250,223,221);((Pill)stop).Ink=Color.Firebrick;
 }
 void Meters(int total,int done){
  string[] labels={"Всего","Обработано","Осталось",mode.SelectedIndex==0?"Создано":mode.SelectedIndex==2&&sql.Checked?"Обновлено":"Сдано","Пропущено","Ошибки"};
  int[] values={total,done,total-done,ok,skip,bad};
  for(int i=0;i<6;i++)meters[i].Text=labels[i]+"   "+(total==0?"—":values[i].ToString());
 }
}

