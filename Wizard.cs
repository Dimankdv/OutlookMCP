using System;
using System.Linq;
using System.Collections.Generic;
using System.IO;
using System.Drawing;
using System.Windows.Forms;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;

class Wizard:OutlookMCP.ThemedWindow {
#if REMOVE
 static readonly bool remove=true;
#else
 static readonly bool remove=false;
#endif
 Panel setup,finish,link;
 ActionButton personal,shared;
 TextBox path;
 Label details;
 Label note,hint;
 TextBox preview;
 ActionButton start,cancel,copy,folder;
 List<ActionButton> tabs=new List<ActionButton>();
 ProgressBar progress=new ProgressBar();
 bool busy,done;
 int mode;
 Wizard():base(700,remove?360:578,"v"+Engine.Version+"  /  Outlook "+Engine.Arch,remove?"Удаление":"Шаг   1 / 2"){
  Text="OutlookMCP  •  "+(remove?"Удаление":"Установка");
  Icon=Icon.ExtractAssociatedIcon(Application.ExecutablePath);
  setup=Put(this,new Panel(),0,87,700,remove?194:410);
  var location=Card(setup,24,0,652,remove?194:104);
  if(remove)Caption(location,16,6,620,36,Engine.Machine?"Удалить для всех пользователей?":"Удалить OutlookMCP?",13.5f,"Violet",true);
  details=Caption(location,16,43,620,23,remove?"Закройте Outlook и клиенты MCP. Письма и сохранённые вложения останутся.":"Закройте Outlook и выбранные клиенты перед установкой.",10.5f);
  path=Put(location,new TextBox{ReadOnly=true,BorderStyle=BorderStyle.None,TabStop=false,
   AccessibleName="Папка установки",Font=new Font("Consolas",10.5f)},18,73,610,22,Engine.Root);
  Colors(path,"Surface","Muted");
  if(!remove){
   personal=ButtonAt(location,16,8,303,34,"Только для меня");
   shared=ButtonAt(location,331,8,304,34,"Для всех пользователей");
   personal.Click+=delegate{SelectScope(false);};
   shared.Click+=delegate{SelectScope(true);};
   var clients=Client.Detect().ToArray();
   var box=Card(setup,24,114,652,196);
   Caption(box,16,5,369,39,"Подключение клиентов",13.5f,"Violet",true);
   var count=Caption(box,395,6,240,37,"Необязательно",10,"Muted");
   count.TextAlign=ContentAlignment.MiddleRight;
   Rule(box,47,652);
   link=Put(box,new Panel{AutoScroll=true},15,51,623,136);
   Colors(link,"Surface");
   for(int i=0;i<clients.Length;i++){
    var c=Option(link,i%2*306,i/2*45,294,43,clients[i].Name);
    c.Tag=clients[i];
    c.CheckedChanged+=delegate{
     int n=link.Controls.OfType<Choice>().Count(x=>x.Checked);
     count.Text=n==0?"Необязательно":"Выбрано   "+n+" / "+clients.Length;
    };
   }
   if(clients.Length==0)Caption(link,0,8,590,70,"Поддерживаемые клиенты не найдены. Готовый JSON для ручного подключения будет доступен после установки.",11,"Muted");
   var info=Card(setup,24,320,652,88);
   Caption(info,16,5,614,31,"Доступ к почте",11,"Amber",true);
   Caption(info,16,35,619,45,"Подключения настраиваются только в вашем профиле. Выбранные клиенты смогут читать письма и сохранять вложения.",10.5f,"Muted");
   BuildConnection();
  }else{
   link=new Panel();
   Caption(location,16,100,620,72,"Будут удалены надстройка, локальный сервер и модуль чтения документов. Проверьте записи в настройках клиентов после удаления.",10,"Muted");
  }
  int foot=remove?303:520;
  note=Caption(this,24,foot-8,322,54,remove?(Engine.Machine?"Удаление для всех пользователей.":"Изменения затронут текущий профиль."):"На следующем шаге можно скопировать JSON.",9.75f,"Muted");
  Put(this,progress,24,foot-13,652,4);progress.Visible=false;
  start=ButtonAt(this,504,foot,172,38,remove?"Удалить":"Установить",true);
  cancel=ButtonAt(this,367,foot,125,38,"Отмена");
  cancel.Click+=delegate{Close();};start.Click+=Perform;
  CancelButton=cancel;AcceptButton=start;ActiveControl=start;
  FormClosing+=delegate(object sender,FormClosingEventArgs a){a.Cancel=busy;};
  if(!remove)SelectScope(Engine.Machine);
  Ready();
 }
 void SelectScope(bool machine){
  Engine.Machine=machine;
  personal.Active=!machine;shared.Active=machine;
  personal.AccessibleDescription=machine?"":"Выбрано";
  shared.AccessibleDescription=machine?"Выбрано":"";
  personal.Invalidate();shared.Invalidate();
  path.Text=Engine.Root;
  path.SelectionStart=path.TextLength;path.ScrollToCaret();
  details.Text=machine?"Нужны права администратора. Закройте Outlook во всех сеансах.":"Закройте Outlook и выбранные клиенты перед установкой.";
  note.Text=machine?"Windows запросит права администратора.":"На следующем шаге можно скопировать JSON.";
 }
 void BuildConnection(){
  finish=Put(this,new Panel{Visible=false},0,87,700,410);
  var box=Card(finish,24,0,652,410);
  Caption(box,16,6,618,37,"Настройки подключения",13.5f,"Violet",true);
  hint=Caption(box,16,42,621,29,"",10.5f,"Muted");
  string[] names={"mcpServers","servers","Путь к EXE","Codex CLI"};
  for(int i=0;i<names.Length;i++){
   int index=i;
   var tab=ButtonAt(box,16+157*i,81,149,35,names[i]);
   tabs.Add(tab);tab.Click+=delegate{SelectFormat(index);};
  }
  var block=Card(box,16,130,620,212,"Base");
  preview=Put(block,new TextBox{ReadOnly=true,Multiline=true,WordWrap=true,BorderStyle=BorderStyle.None,
   Font=new Font("Consolas",10.5f),AccessibleName="Конфигурация подключения OutlookMCP"},14,13,592,186);
  Colors(preview,"Base","Ink");
  preview.KeyDown+=delegate(object sender,KeyEventArgs e){if(e.Control && e.KeyCode==Keys.A){preview.SelectAll();e.SuppressKeyPress=true;}};
  Caption(box,16,347,620,57,"Если уже есть другие серверы, добавьте только запись outlook. Откройте Outlook и перезапустите клиент после настройки.",10,"Muted");
  folder=ButtonAt(this,24,520,164,38,"Открыть папку");folder.Visible=false;
  folder.Click+=delegate{Process.Start(new ProcessStartInfo(Engine.Root){UseShellExecute=true});};
  copy=ButtonAt(this,450,520,226,38,"Скопировать JSON",true);copy.Visible=false;
  copy.Click+=delegate{
   try{Clipboard.SetText(Connection.Value(mode));copy.Text="Скопировано ✓";copy.Invalidate();}
   catch(Exception){preview.Focus();preview.SelectAll();MessageBox.Show(this,"Нажмите Ctrl+C, чтобы скопировать выделенный текст.");}
  };
 }
 void SelectFormat(int index){
  mode=new[]{1,2,0,3}[index];
  hint.Text=new[]{"Claude Desktop, Cursor и GitHub Copilot • mcpServers",
   "JSON для VS Code и Kodik с разделом servers","Для stdio укажите этот путь без аргументов.","Команда для подключения через Codex CLI"}[index];
  preview.ScrollBars=ScrollBars.None;preview.Text=Connection.Value(mode);
  if((preview.GetLineFromCharIndex(preview.TextLength)+1)*preview.Font.Height>preview.ClientSize.Height-3)
   preview.ScrollBars=ScrollBars.Vertical;
  preview.Select(0,0);preview.ScrollToCaret();
  copy.Text=index<2?"Скопировать JSON":index==2?"Скопировать путь":"Скопировать команду";
  for(int i=0;i<tabs.Count;i++){
   tabs[i].Active=i==index;tabs[i].AccessibleDescription=i==index?"Выбрано":"";tabs[i].Invalidate();
  }
  copy.Invalidate();
 }
 void Complete(int connected){
  State.Text="✓   Установлено";Text="OutlookMCP  •  Шаг 2 из 2";
  setup.Visible=note.Visible=false;finish.Visible=folder.Visible=copy.Visible=true;
  start.Primary=false;start.Bounds=cancel.Bounds;start.Left=copy.Left-start.Width-12;start.Invalidate();
  CancelButton=start;AcceptButton=copy;SelectFormat(0);copy.Focus();
  if(connected>0)Caption(this,folder.Right+4,folder.Top,start.Left-folder.Right-8,folder.Height,"Подключено   "+connected,10,"Accent",true).TextAlign=ContentAlignment.MiddleCenter;
 }

 async void Perform(object sender,EventArgs args){
  if(busy)return;
  if(done){Close();return;}
  var selected=link.Controls.OfType<Choice>().Where(c=>c.Checked).Select(c=>(Client)c.Tag).ToArray();
  bool connect=selected.Any(c=>c.Kind=="codex");
  if(!remove)personal.Enabled=shared.Enabled=false;
  busy=true;start.Enabled=cancel.Enabled=link.Enabled=false;
  note.Text=remove?"Удаление компонентов…":"Проверка компонентов и регистрация надстройки…";
  progress.Style=ProgressBarStyle.Marquee;progress.Visible=true;
  try {
   if(!remove)Engine.CheckScope();
   bool register=connect,migrate=false;
   if(!remove && (connect || Client.MayHaveLegacyCodex())){
    string state;
    try{state=await Task.Run(()=>Engine.CheckCodex());}
    catch{if(connect)throw;state="unknown";}
    if(state=="legacy"){
     migrate=MessageBox.Show(this,"Codex использует старый OutlookMCP из папки bin. Обновить путь к серверу в вашем профиле? Мастер сохранит резервную копию config.toml. Изменения вступят в силу для новых подключений.","Обновление подключения Codex",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)==DialogResult.Yes;
     connect=migrate;register=false;
    }
    if(state=="same")register=false;
    if(connect && state=="conflict" && MessageBox.Show(this,"В Codex уже настроен другой MCP-сервер с именем outlook. Заменить эту запись? Выберите «Нет», чтобы оставить настройки без изменений и продолжить установку.","Подключение к Codex",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes){
     register=false;connect=false;
    }
   }
   await Task.Run(delegate{
    if(remove){
     if(Process.GetProcessesByName("OUTLOOK").Any(p=>Engine.Machine||p.SessionId==Process.GetCurrentProcess().SessionId))
      throw new Exception(Engine.Machine?"Закройте Outlook во всех сеансах Windows.":"Сначала закройте Outlook.");
     if(Engine.Machine)Engine.Elevate(true);else Engine.Remove();
    }else{
     Engine.CheckOffice();
     if(Engine.Machine)Engine.Elevate(false);else Engine.Install(register);
    }
   });
   done=true;
   cancel.Visible=false;
   start.Text="Готово";
   if(remove){
    State.Text="Удалено";setup.Visible=false;CancelButton=start;
    Caption(this,24,90,620,92,"OutlookMCP удалён",16,"Ink",true);
    note.Text="Сохранённые вложения не изменены.";
   }else{
    var failed=new List<string>();
    var connected=new List<string>();
    if(connect){
     try{
      if(migrate)await Task.Run(()=>Client.MigrateCodex());
      if(register && Engine.Machine)await Task.Run(()=>Engine.Run(Engine.Cli,"mcp add outlook -- \""+Engine.Host+"\""));
      connected.Add("Codex");
     }catch{failed.Add("Codex");}
    }
    foreach(var client in selected.Where(c=>c.Kind!="codex")){
     if(!client.Ready()){failed.Add(client.Name+" (нужен @deepseek-ai/dsh-mcp-client)");continue;}
     try{await Task.Run(()=>client.Connect());connected.Add(client.Name);}
     catch(Exception){failed.Add(client.Name);}
    }
    Complete(connected.Count);
    if(failed.Count>0)MessageBox.Show(this,"OutlookMCP установлен. Не удалось добавить сервер в "+String.Join(", ",failed)+". Проверьте существующую запись outlook, формат и права на файл. Используйте ручное подключение.","Подключение MCP",MessageBoxButtons.OK,MessageBoxIcon.Warning);
   }
  }catch(Exception e){
   note.Text="Проверьте, что Outlook и приложения, использующие MCP, закрыты. Затем повторите попытку.";
   MessageBox.Show(this,e.Message,Text,MessageBoxButtons.OK,MessageBoxIcon.Warning);
  }finally{busy=false;progress.Visible=false;start.Enabled=cancel.Enabled=true;link.Enabled=true;if(!remove)personal.Enabled=shared.Enabled=true;}
 }
 // Non-interactive mode configures only a single explicitly requested client.
 static int InstallFor(string[] args){
  if(args.Length>2)return 3;
  Engine.Machine=args[0]=="/install-all";
  Engine.CheckScope();
  Client selected=null;
  bool register=false,migrate=false;
  if(args.Length==2){
   selected=Client.Detect().SingleOrDefault(c=>String.Equals(c.Id,args[1],StringComparison.OrdinalIgnoreCase));
   if(selected==null || !selected.Ready())return 3;
   if(selected.Kind=="codex"){
    string state=Engine.CheckCodex();
    if(state=="conflict")return 4;
    register=state=="new";
    migrate=state=="legacy";
   }
  }
  Engine.CheckOffice();
  if(Engine.Machine){
   Engine.Elevate(false);
   if(register){
    try{Engine.Run(Engine.Cli,"mcp add outlook -- \""+Engine.Host+"\"");}catch{return 5;}
   }
  }else Engine.Install(register);
  if(migrate){try{Client.MigrateCodex();}catch{return 5;}}
  if(selected!=null && selected.Kind!="codex"){
   try{selected.Connect();}catch{return 5;}
  }
  return 0;
 }
 [STAThread]static int Main(string[] args){
  Application.EnableVisualStyles();
  try{
#if REMOVE
   Engine.Arch=IntPtr.Size==4?"x86":"x64";
   Engine.Machine=String.Equals(Path.GetDirectoryName(Application.ExecutablePath),Engine.Location(true),StringComparison.OrdinalIgnoreCase);
   if(args.Length==1 && args[0]=="/machine-remove"){Engine.MachineWorker(true);return 0;}
   if(args.Length==0 && !Engine.Machine){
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
#if !REMOVE
   if(args.Length==1 && args[0]=="/machine-install"){Engine.MachineWorker(false);return 0;}
   Engine.Machine=Engine.Installed(true) && !Engine.Installed(false);
#endif
   bool first;
   using(var mutex=new Mutex(true,@"Local\OutlookMCP.Install",out first)){
    if(!first)throw new Exception("Установка уже запущена.");
    if(!remove && args.Length>0 && (args[0]=="/install" || args[0]=="/install-all"))return InstallFor(args);
    using(var form=new Wizard()){Application.Run(form);return form.done?0:1;}
   }
  }catch(Exception e){if(args.Length==0 || (args[0]!="/verify" && args[0]!="/install" && args[0]!="/install-all"))MessageBox.Show(e.Message,"OutlookMCP");return 2;}
 }
}
