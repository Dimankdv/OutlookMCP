using System;
using System.Linq;
using System.Collections.Generic;
using System.IO;
using System.Drawing;
using System.Windows.Forms;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;

class Wizard:Form {
#if REMOVE
 static readonly bool remove=true;
#else
 static readonly bool remove=false;
#endif
 static readonly Color Ink=Color.FromArgb(21,37,62), Muted=Color.FromArgb(74,94,119),
  Blue=Color.FromArgb(21,94,214), Edge=Color.FromArgb(215,225,238), Pale=Color.FromArgb(239,245,255),
  Code=Color.FromArgb(19,34,55), Green=Color.FromArgb(5,119,88);
 static Font Face(float size,bool bold=false){return new Font(bold?"Segoe UI Semibold":"Segoe UI",size);}
 static void Round(Graphics g,Rectangle bounds,Color fill,Color border,int radius){
  using(var path=new System.Drawing.Drawing2D.GraphicsPath()){
   int d=radius*2,x=bounds.Left,y=bounds.Top,r=bounds.Right-1,b=bounds.Bottom-1;
   path.AddArc(x,y,d,d,180,90);path.AddArc(r-d,y,d,d,270,90);
   path.AddArc(r-d,b-d,d,d,0,90);path.AddArc(x,b-d,d,d,90,90);path.CloseFigure();
   g.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
   using(var brush=new SolidBrush(fill))g.FillPath(brush,path);
   using(var pen=new Pen(border))g.DrawPath(pen,path);
  }
 }
 class ActionButton:Button{
  internal bool primary,active;
  bool hover;
  internal ActionButton(){
   FlatStyle=FlatStyle.Flat;FlatAppearance.BorderSize=0;Cursor=Cursors.Hand;DoubleBuffered=true;
   Font=Face(10,true);
  }
  protected override void OnMouseEnter(EventArgs e){base.OnMouseEnter(e);hover=true;Invalidate();}
  protected override void OnMouseLeave(EventArgs e){base.OnMouseLeave(e);hover=false;Invalidate();}
  protected override void OnPaint(PaintEventArgs e){
   var g=e.Graphics;g.Clear(Parent.BackColor);
   Color bg=primary?(hover?Color.FromArgb(12,75,182):Blue):active||hover?Pale:Color.White;
   if(!Enabled)bg=Edge;
   Round(g,ClientRectangle,bg,primary?bg:active?Blue:Edge,8);
   TextRenderer.DrawText(g,Text,Font,ClientRectangle,!Enabled?Muted:primary?Color.White:active?Blue:Ink,
    TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter|TextFormatFlags.NoPrefix);
   if(Focused && ShowFocusCues)ControlPaint.DrawFocusRectangle(g,Rectangle.Inflate(ClientRectangle,-5,-5));
  }
 }
 class Choice:CheckBox{
  internal Choice(){DoubleBuffered=true;Cursor=Cursors.Hand;AutoSize=false;Font=Face(10,true);}
  protected override void OnCheckedChanged(EventArgs e){base.OnCheckedChanged(e);Invalidate();}
  protected override void OnPaint(PaintEventArgs e){
   var g=e.Graphics;g.Clear(Parent.BackColor);
   Round(g,ClientRectangle,Checked?Pale:Color.White,Checked||Focused?Blue:Edge,8);
   int y=(Height-18)/2;
   Round(g,new Rectangle(14,y,18,18),Checked?Blue:Color.White,Checked?Blue:Color.FromArgb(142,161,185),4);
   if(Checked)using(var pen=new Pen(Color.White,2))g.DrawLines(pen,new[]{new Point(18,y+9),new Point(22,y+13),new Point(28,y+5)});
   TextRenderer.DrawText(g,Text,Font,new Rectangle(42,0,Width-50,Height),Enabled?Ink:Muted,
    TextFormatFlags.Left|TextFormatFlags.VerticalCenter|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix|TextFormatFlags.SingleLine);
   if(Focused && ShowFocusCues)ControlPaint.DrawFocusRectangle(g,Rectangle.Inflate(ClientRectangle,-5,-5));
  }
 }
 static T Put<T>(Control parent,T c,int x,int y,int w,int h,string text="") where T:Control{
  c.Bounds=new Rectangle(x,y,w,h);c.Text=text;parent.Controls.Add(c);return c;
 }
 static Label Caption(Control parent,int x,int y,int w,int h,string text,float size,Color color,bool bold=false){
  return Put(parent,new Label{Font=Face(size,bold),ForeColor=color,UseMnemonic=false,TextAlign=ContentAlignment.MiddleLeft},x,y,w,h,text);
 }
 Panel setup,finish,link,phase;
 Label note,headline,sub,step,hint;
 TextBox preview;
 ActionButton start,cancel,copy;
 List<ActionButton> tabs=new List<ActionButton>();
 ProgressBar progress=new ProgressBar();
 bool busy,done;
 int mode;
 Wizard(){
  SuspendLayout();
  Font=Face(10);AutoScaleMode=AutoScaleMode.Dpi;AutoScaleDimensions=new SizeF(96,96);
  Icon=Icon.ExtractAssociatedIcon(Application.ExecutablePath);
  FormBorderStyle=FormBorderStyle.FixedSingle;MaximizeBox=false;StartPosition=FormStartPosition.CenterScreen;
  ClientSize=new Size(700,606);BackColor=Color.White;Text="OutlookMCP  •  "+(remove?"Удаление":"Установка");
  Put(this,new PictureBox{Image=Icon.ToBitmap(),SizeMode=PictureBoxSizeMode.Zoom},32,18,36,36);
  Caption(this,77,14,170,42,"OutlookMCP",15,Ink,true);
  var badge=Caption(this,219,21,116,30,Engine.Version+"   •   "+Engine.Arch,9.5f,Blue,true);
  badge.TextAlign=ContentAlignment.MiddleCenter;badge.BackColor=Pale;
  step=Caption(this,425,18,243,36,remove?"Удаление":"Шаг 1 из 2     •     Установка",10,Blue,true);
  step.TextAlign=ContentAlignment.MiddleRight;
  Put(this,new Panel{BackColor=Edge},0,72,700,2);
  phase=Put(this,new Panel{BackColor=Blue},0,72,remove?700:350,2);phase.BringToFront();
  headline=Caption(this,30,85,640,45,remove?"Удалить OutlookMCP?":"Настройка OutlookMCP",20,Ink,true);
  sub=Caption(this,32,131,640,30,remove?"Закройте Outlook и клиенты MCP перед удалением.":"Обнаружен классический Outlook "+(Engine.Arch=="x86"?"32 бита":"64 бита")+". Перед установкой закройте Outlook.",10,Muted);
  setup=Put(this,new Panel(),0,170,700,351);
  Caption(setup,32,1,630,25,"Папка установки",10,Ink,true);
  var folder=Put(setup,new Panel{BackColor=Pale},34,32,632,40);
  Put(folder,new TextBox{ReadOnly=true,TabStop=false,BorderStyle=BorderStyle.None,ForeColor=Ink,BackColor=Pale,AccessibleName="Папка установки"},12,10,608,22,Engine.Root);
  if(!remove){
   Caption(setup,32,86,360,29,"Подключить к клиентам",12,Ink,true);
   var count=Caption(setup,428,86,240,29,"Необязательно",10,Muted);
   count.TextAlign=ContentAlignment.MiddleRight;
   link=Put(setup,new Panel{AutoScroll=true},34,126,632,154);
   var clients=Client.Detect().ToArray();
   int width=clients.Length>6?300:310;
   for(int i=0;i<clients.Length;i++){
    var c=Put(link,new Choice{Tag=clients[i]},i%2*(width+12),i/2*52,width,44,clients[i].Name);
    c.CheckedChanged+=delegate{
     int n=link.Controls.OfType<Choice>().Count(x=>x.Checked);
     count.Text=n==0?"Необязательно":"Выбрано  "+n+" из "+clients.Length;
    };
   }
   if(clients.Length==0)Caption(link,0,0,620,72,"Поддерживаемые клиенты не найдены. После установки скопируйте готовый JSON для ручного подключения.",11,Muted);
  }else{
   link=new Panel();
   Caption(setup,32,100,620,116,"Мастер удалит надстройку, сервер и модуль чтения документов. Письма и сохранённые вложения останутся на диске.",12,Ink);
  }
  note=Caption(setup,32,284,635,62,remove?"Проверьте настройки подключённых клиентов после удаления.":"Закройте выбранные клиенты. Их агентам будут доступны чтение почты и сохранение вложений. На следующем шаге можно скопировать JSON.",10,Muted);
  Put(this,new Panel{BackColor=Edge},0,523,700,1);
  Put(this,progress,0,519,700,5);progress.Visible=false;
  start=Put(this,new ActionButton{primary=true},500,543,166,43,remove?"Удалить":"Установить");
  cancel=Put(this,new ActionButton(),362,543,126,43,"Отмена");
  cancel.Click+=delegate{Close();};start.Click+=Perform;
  CancelButton=cancel;AcceptButton=start;
  FormClosing+=delegate(object sender,FormClosingEventArgs a){a.Cancel=busy;};
  BuildConnection();
  ActiveControl=start;
  ResumeLayout(true);
  if(Height>Screen.FromControl(this).WorkingArea.Height){
   AutoScroll=true;AutoScrollMinSize=ClientSize;
   Size=new Size(Width+SystemInformation.VerticalScrollBarWidth,Screen.FromControl(this).WorkingArea.Height);
  }
 }
 void BuildConnection(){
  finish=Put(this,new Panel{Visible=false},0,170,700,351);
  string[] names={"mcpServers","servers","Путь к EXE","Codex CLI"};
  int[] widths={176,134,144,148};
  int x=34;
  for(int i=0;i<names.Length;i++){
   int index=i;
   var tab=Put(finish,new ActionButton(),x,4,widths[i],36,names[i]);
   tabs.Add(tab);tab.Click+=delegate{SelectFormat(index);};x+=widths[i]+10;
  }
  hint=Caption(finish,32,44,640,33,"",9.75f,Muted);
  var block=Put(finish,new Panel(),34,81,632,210);
  block.Paint+=delegate(object sender,PaintEventArgs e){Round(e.Graphics,block.ClientRectangle,Code,Code,10);};
  preview=Put(block,new TextBox{ReadOnly=true,Multiline=true,WordWrap=true,ScrollBars=ScrollBars.Vertical,
   BorderStyle=BorderStyle.None,BackColor=Code,ForeColor=Color.FromArgb(203,233,255),Font=new Font("Consolas",10.5f),
   AccessibleName="Конфигурация подключения OutlookMCP"},16,13,600,184);
  preview.KeyDown+=delegate(object sender,KeyEventArgs e){if(e.Control && e.KeyCode==Keys.A){preview.SelectAll();e.SuppressKeyPress=true;}};
  var folder=Put(this,new ActionButton{Visible=false},34,543,164,43,"Открыть папку");
  folder.Click+=delegate{Process.Start(new ProcessStartInfo(Engine.Root){UseShellExecute=true});};
  finish.VisibleChanged+=delegate{folder.Visible=finish.Visible;};
  copy=Put(this,new ActionButton{primary=true,Visible=false},442,543,224,43,"Скопировать JSON");
  copy.Click+=delegate{
   try{Clipboard.SetText(Connection.Value(mode));copy.Text="Скопировано ✓";copy.Invalidate();}
   catch(Exception){preview.Focus();preview.SelectAll();MessageBox.Show(this,"Нажмите Ctrl+C, чтобы скопировать выделенный текст.");}
  };
  Caption(finish,32,297,638,48,"Если уже есть другие серверы, добавьте только запись outlook. Откройте Outlook и перезапустите клиент после настройки.",9.75f,Muted);
 }
 void SelectFormat(int index){
  mode=new[]{1,2,0,3}[index];
  hint.Text=new[]{"JSON для Claude Desktop, Cursor и клиентов с разделом mcpServers",
   "JSON для VS Code и Kodik с разделом servers","Для stdio укажите этот путь без аргументов.","Команда для подключения через Codex CLI"}[index];
  preview.ScrollBars=ScrollBars.None;
  preview.Text=Connection.Value(mode);
  if((preview.GetLineFromCharIndex(preview.TextLength)+1)*preview.Font.Height>preview.ClientSize.Height-3)
   preview.ScrollBars=ScrollBars.Vertical;
  preview.Select(0,0);preview.ScrollToCaret();
  copy.Text=index<2?"Скопировать JSON":index==2?"Скопировать путь":"Скопировать команду";
  for(int i=0;i<tabs.Count;i++){
   tabs[i].active=i==index;tabs[i].AccessibleDescription=i==index?"Выбрано":"";tabs[i].Invalidate();
  }
  copy.Invalidate();
 }
 void Complete(int connected){
  step.Text="Шаг 2 из 2     •     Готово";step.ForeColor=Green;phase.Width=finish.Width;phase.BackColor=Green;
  headline.Text="OutlookMCP установлен";
  sub.Text=connected==0?"Скопируйте настройки подключения для своего клиента MCP.":"Настроено клиентов — "+connected+". Для других клиентов скопируйте настройки ниже.";
  setup.Visible=false;finish.Visible=true;copy.Visible=true;
  start.primary=false;start.Bounds=cancel.Bounds;start.Left=copy.Left-start.Width-(finish.Width-copy.Right)/3;start.Invalidate();
  CancelButton=start;AcceptButton=copy;SelectFormat(0);copy.Focus();
 }

 async void Perform(object sender,EventArgs args){
  if(busy)return;
  if(done){Close();return;}
  var selected=link.Controls.OfType<Choice>().Where(c=>c.Checked).Select(c=>(Client)c.Tag).ToArray();
  bool connect=selected.Any(c=>c.Kind=="codex");
  busy=true;start.Enabled=cancel.Enabled=link.Enabled=false;
  note.Text=remove?"Удаление компонентов…":"Проверка компонентов и регистрация надстройки…";
  progress.Style=ProgressBarStyle.Marquee;progress.Visible=true;
  try {
   bool register=connect;
   if(connect && !remove){
    string state=await Task.Run(()=>Engine.CheckCodex());
    if(state=="same")register=false;
    if(state=="conflict" && MessageBox.Show(this,"В Codex уже настроен другой MCP-сервер с именем outlook. Заменить эту запись? Выберите «Нет», чтобы оставить настройки без изменений и продолжить установку.","Подключение к Codex",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes){
     register=false;connect=false;
    }
   }
   await Task.Run(delegate{
    if(remove){
     if(Process.GetProcessesByName("OUTLOOK").Length>0)throw new Exception("Сначала закройте Outlook.");
     Engine.Remove();
    }else{Engine.CheckOffice();Engine.Install(register);}
   });
   done=true;
   cancel.Visible=false;
   start.Text="Готово";
   if(remove){
    headline.Text="OutlookMCP удалён";sub.Text="Сохранённые вложения не изменены.";setup.Visible=false;CancelButton=start;
    note.Text="Сохранённые вложения не изменены.";
   }else{
    var failed=new List<string>();
    var connected=new List<string>();
    if(connect)connected.Add("Codex");
    foreach(var client in selected.Where(c=>c.Kind!="codex")){
     try{await Task.Run(()=>client.Connect());connected.Add(client.Name);}
     catch(Exception){failed.Add(client.Name);}
    }
    Complete(connected.Count);
    if(failed.Count>0)MessageBox.Show(this,"OutlookMCP установлен. Не удалось добавить сервер в "+String.Join(", ",failed)+". Проверьте существующую запись outlook, формат и права на файл. Используйте ручное подключение.","Подключение MCP",MessageBoxButtons.OK,MessageBoxIcon.Warning);
   }
  }catch(Exception e){
   note.Text="Проверьте, что Outlook и приложения, использующие MCP, закрыты. Затем повторите попытку.";
   MessageBox.Show(this,e.Message,Text,MessageBoxButtons.OK,MessageBoxIcon.Warning);
  }finally{busy=false;progress.Visible=false;start.Enabled=cancel.Enabled=true;link.Enabled=true;}
 }
 [STAThread]static int Main(string[] args){
  Application.EnableVisualStyles();
  try{
#if REMOVE
   if(args.Length==0){
    var temp=Path.Combine(Path.GetTempPath(),"OutlookMCP-Remove-"+Guid.NewGuid().ToString("N")+".exe");
    File.Copy(Application.ExecutablePath,temp,false);
    Process.Start(new ProcessStartInfo(temp,"/remove"){WorkingDirectory=Path.GetTempPath(),UseShellExecute=false});
    return 0;
   }
#else
   if(args.Length==1 && args[0]=="/verify"){
    foreach(var arch in Environment.Is64BitOperatingSystem?new[]{"x86","x64"}:new[]{"x86"}){
    Engine.Arch=arch;
    var temp=Path.Combine(Path.GetTempPath(),"OutlookMCP-check-"+Guid.NewGuid().ToString("N"));
    try{Engine.Unpack(temp);}finally{Engine.Clean(temp);}
    }
    return 0;
   }
#endif
   Engine.Arch=remove?(IntPtr.Size==4?"x86":"x64"):OutlookDetector.Detect();
   bool first;
   using(var mutex=new Mutex(true,@"Local\OutlookMCP.Install",out first)){
    if(!first)throw new Exception("Установка уже запущена.");
    using(var form=new Wizard()){Application.Run(form);return form.done?0:1;}
   }
  }catch(Exception e){if(args.Length!=1||args[0]!="/verify")MessageBox.Show(e.Message,"OutlookMCP");return 2;}
 }
}
