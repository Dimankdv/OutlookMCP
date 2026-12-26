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
 TextBox location=new TextBox {ReadOnly=true,BorderStyle=BorderStyle.FixedSingle};
 Label description=new Label(), note=new Label();
 CheckedListBox link=new CheckedListBox{CheckOnClick=true,IntegralHeight=false,HorizontalScrollbar=true};
 Label prompt=new Label();
 Button start=new Button(), cancel=new Button();
 ProgressBar progress=new ProgressBar();
 bool busy=false,done=false;
 void Place(Control c,int x,int y,int w,int h,string text){
  c.Bounds=new Rectangle(x,y,w,h);c.Text=text;Controls.Add(c);
 }
 Wizard(){
  Font=new Font("Segoe UI",10);AutoScaleMode=AutoScaleMode.Dpi;AutoScaleDimensions=new SizeF(96,96);
  Icon=Icon.ExtractAssociatedIcon(Application.ExecutablePath);
  FormBorderStyle=FormBorderStyle.FixedDialog;MaximizeBox=false;MinimizeBox=false;StartPosition=FormStartPosition.CenterScreen;
  ClientSize=new Size(552,422);BackColor=Color.White;Text="OutlookMCP  •  "+(remove?"Удаление":"Установка");
  var header=new Label {BackColor=Color.FromArgb(21,54,93),ForeColor=Color.White,Font=new Font("Segoe UI",19,FontStyle.Bold),TextAlign=ContentAlignment.MiddleLeft};
  Place(header,0,0,552,74,"           OutlookMCP");
  var badge=new PictureBox {BackColor=header.BackColor,Image=Icon.ToBitmap(),SizeMode=PictureBoxSizeMode.Zoom};
  Place(badge,26,17,40,40,"");badge.BringToFront();
  var version=new Label {BackColor=header.BackColor,ForeColor=Color.White,TextAlign=ContentAlignment.MiddleRight};
  Place(version,393,18,129,38,Engine.Version+"   /   "+Engine.Arch);version.BringToFront();
  Place(description,26,95,502,64,remove?"Удалить надстройку, сервер и локальную среду чтения документов? Письма и сохранённые вложения останутся на диске.":"Обнаружен классический Outlook "+(Engine.Arch=="x86"?"32 бита":"64 бита")+". Мастер установит подходящую надстройку, MCP-сервер и модуль чтения документов. Перед установкой закройте Outlook.");
  Place(location,27,168,498,30,Engine.Root);
  if(!remove)foreach(var client in Client.Detect())link.Items.Add(client,false);
  int extra=link.Items.Count==0?0:Math.Min(6,link.Items.Count)*link.ItemHeight+12;
  ClientSize=new Size(552,422+extra);
  Place(prompt,27,206,498,26,"Подключить OutlookMCP к выбранным клиентам");
  Place(link,27,233,498,extra,"");
  prompt.Visible=link.Visible=extra>0;
  Place(note,27,246+extra,495,72,remove?"Закройте Outlook и клиенты MCP перед удалением. Вручную добавленные записи удалите в самих клиентах.":"Выбор необязателен. Закройте выбранные клиенты. Их агентам будут доступны чтение почты и сохранение вложений. Настройки можно скопировать и после установки.");
  note.ForeColor=Color.FromArgb(65,84,108);
  Place(progress,27,324+extra,498,6,"");progress.Visible=false;
  Place(start,249,353+extra,162,41,remove?"Удалить":"Установить");
  start.BackColor=Color.FromArgb(15,91,178);start.ForeColor=Color.White;start.FlatStyle=FlatStyle.Flat;start.FlatAppearance.BorderSize=0;
  Place(cancel,421,353+extra,105,41,"Отмена");
  cancel.Click+=delegate{Close();};start.Click+=Perform;
  CancelButton=cancel;AcceptButton=start;
  FormClosing+=delegate(object sender,FormClosingEventArgs a){a.Cancel=busy;};
 }
 void ShowConnection(bool connected){
  description.Text=(connected?"Codex подключён. ":"Установка завершена. ")+"Откройте Outlook. Для подключения клиента MCP выберите stdio и укажите программу без аргументов или скопируйте JSON.";
  location.Text=Engine.Host;
  var formats=new ComboBox {DropDownStyle=ComboBoxStyle.DropDownList};
  Place(formats,27,209,272,32,"");
  formats.Items.AddRange(Connection.Names);formats.SelectedIndex=0;
  var copy=new Button();
  Place(copy,312,206,213,34,"Скопировать");
  copy.Click+=delegate{
   try{Clipboard.SetText(Connection.Value(formats.SelectedIndex));copy.Text="Скопировано";}
   catch(Exception){MessageBox.Show("Откройте Connection.txt в папке установки.");}
  };
  formats.SelectedIndexChanged+=delegate{copy.Text="Скопировать";};
  note.Text="Справка и два примера JSON сохранены в папке установки. Если в клиенте уже есть серверы, добавьте только запись outlook.";
  var folder=new Button();
  Place(folder,27,start.Top,195,41,"Открыть папку");
  folder.Click+=delegate{Process.Start(new ProcessStartInfo(Engine.Root){UseShellExecute=true});};
  start.Left=363;
 }
 async void Perform(object sender,EventArgs args){
  if(busy)return;
  if(done){Close();return;}
  var selected=link.CheckedItems.Cast<Client>().ToArray();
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
   prompt.Visible=link.Visible=cancel.Visible=false;
   ClientSize=new Size(552,422);note.Top=246;progress.Top=324;start.Top=353;
   start.Text="Готово";
   if(remove){
    description.Text="OutlookMCP удалён.";
    note.Text="Сохранённые вложения не изменены.";
   }else{
    var failed=new List<string>();
    var connected=new List<string>();
    if(connect)connected.Add("Codex");
    foreach(var client in selected.Where(c=>c.Kind!="codex")){
     try{await Task.Run(()=>client.Connect());connected.Add(client.Name);}
     catch(Exception){failed.Add(client.Name);}
    }
    ShowConnection(connect);
    if(connected.Count>0)note.Text="Настроены клиенты — "+String.Join(", ",connected)+". Перезапустите их.";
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
