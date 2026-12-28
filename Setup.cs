using System;
using System.IO;
using System.IO.Compression;
using System.Diagnostics;
using System.Reflection;
using System.Linq;
using System.Text;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Win32;
using System.Security.Principal;
using System.Runtime.InteropServices;
using System.Threading;
using System.Web.Script.Serialization;
[assembly:AssemblyTitle("OutlookMCP • Установка")]
internal static class Engine {
 internal const string Version="0.3.10";
 internal static bool Machine;
 internal static string Location(bool machine){
  var folder=machine?(Arch=="x86" && Environment.Is64BitOperatingSystem?
   Environment.SpecialFolder.ProgramFilesX86:Environment.SpecialFolder.ProgramFiles):Environment.SpecialFolder.LocalApplicationData;
  string path=Environment.GetFolderPath(folder);
  if(String.IsNullOrEmpty(path)||!Path.IsPathRooted(path))throw new IOException("Недоступна папка установки.");
  return machine?Path.Combine(path,"OutlookMCP"):Path.Combine(path,"Programs","OutlookMCP");
 }
 internal static string Root {get{return Location(Machine);}}
 internal static string Uninstaller {get{return Path.Combine(Root,"Uninstall.exe");}}
 internal static string Host {get{return Path.Combine(Root,"OutlookMCP.Host.exe");}}
 internal const string AppKey=@"Software\Microsoft\Windows\CurrentVersion\Uninstall\OutlookMCP";
 const string ID="{6A826A6E-5702-41D6-9BE1-D768514E07A4}", Prog="OutlookMCP.Connect",
  Cls=@"Software\Classes\CLSID\"+ID, Server=Cls+@"\InprocServer32",
  ClassKey=@"Software\Classes\"+Prog, Addin=@"Software\Microsoft\Office\Outlook\Addins\"+Prog;
 static string Dll {get{return Path.Combine(Root,"OutlookMCP.dll");}}
 internal static string Cli=FindCli();
 static string FindCli(){
  var dirs=new[]{Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),@"Programs\OpenAI\Codex\bin")}.Concat((Environment.GetEnvironmentVariable("PATH")??"").Split(';'));
  foreach(var raw in dirs) {
   string dir=raw.Trim().Trim('"');
   if(String.IsNullOrEmpty(dir) || dir.Length<3 || dir[1]!=':' || !Path.IsPathRooted(dir))continue;
   string exe=Path.Combine(dir,"codex.exe");
   if(File.Exists(exe)) return exe;
  }
  return null;
 }
 static string Quote(string s){return "\""+s+"\"";}
 internal static string Run(string exe,string args,string stdin=null){
  var info=new ProcessStartInfo(exe,args){UseShellExecute=false,CreateNoWindow=true,RedirectStandardInput=true,
   RedirectStandardOutput=true,RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8,WorkingDirectory=Path.GetDirectoryName(exe)};
  using(var p=Process.Start(info)){
   var output=p.StandardOutput.ReadToEndAsync();
   var err=p.StandardError.ReadToEndAsync();
   if(stdin!=null){
    byte[] data=new UTF8Encoding(false).GetBytes(stdin+"\n");
    p.StandardInput.BaseStream.Write(data,0,data.Length);
   }
   p.StandardInput.Close();
   if(!p.WaitForExit(30000)){p.Kill();throw new TimeoutException(Path.GetFileName(exe));}
   if(p.ExitCode!=0) throw new Exception(Path.GetFileName(exe)+" — "+err.Result.Trim());
   return output.Result;
  }
 }
 internal static void CheckOffice(){
  if(Process.GetProcessesByName("OUTLOOK").Any(p=>Machine || p.SessionId==Process.GetCurrentProcess().SessionId))
   throw new Exception(Machine?"Закройте Outlook во всех сеансах Windows.":"Сохраните изменения и закройте Outlook. Затем повторите попытку.");
  if(Arch!=OutlookDetector.Detect())throw new Exception("Изменилась версия Outlook. Запустите мастер повторно.");
  if(Convert.ToInt32(Registry.GetValue(@"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full","Release",0))<528040)
   throw new Exception("Требуется .NET Framework 4.8.");
 }
 internal static string Arch;
 static RegistryKey Open(bool machine,RegistryView view){
  return RegistryKey.OpenBaseKey(machine?RegistryHive.LocalMachine:RegistryHive.CurrentUser,view);
 }
 static readonly RegistryKey[] Hives={Open(false,RegistryView.Registry32),Open(false,RegistryView.Registry64),
                                     Open(true,RegistryView.Registry32),Open(true,RegistryView.Registry64)};
 internal static RegistryKey Hive(bool machine){
  return Hives[(machine?2:0)+(Arch=="x64" && Environment.Is64BitOperatingSystem?1:0)];
 }
 static RegistryKey Target {get{return Hive(Machine);}}
 internal static bool Installed(bool machine){
  using(var key=Hive(machine).OpenSubKey(AppKey))
   return key!=null && key.GetValue("InstallLocation")!=null;
 }
 internal static void CheckScope(){
  if(Installed(!Machine))throw new InvalidOperationException(Machine?
   "Сначала удалите личную копию OutlookMCP в параметрах Windows. Затем запустите установку для всех пользователей.":
   "На компьютере уже установлена общая копия OutlookMCP. Выберите «Для всех пользователей» или обратитесь к администратору.");
 }
 internal static void Elevate(bool remove){
  string exe=remove?Uninstaller:Application.ExecutablePath;
  var info=new ProcessStartInfo(exe,remove?"/machine-remove":"/machine-install"){
   UseShellExecute=true,Verb="runas",WorkingDirectory=Environment.SystemDirectory};
  try{
   using(var child=Process.Start(info)){
    child.WaitForExit();
    if(child.ExitCode!=0)throw new Exception("Не удалось завершить операцию для всех пользователей.");
   }
  }catch(System.ComponentModel.Win32Exception e){
   if(e.NativeErrorCode==1223)throw new OperationCanceledException("Windows не получила подтверждение администратора.");
   throw;
  }
 }
 internal static void MachineWorker(bool remove){
  if(!new WindowsPrincipal(WindowsIdentity.GetCurrent()).IsInRole(WindowsBuiltInRole.Administrator))
   throw new UnauthorizedAccessException("Нужны права администратора.");
  Machine=true;
  bool first;
  using(var guard=new Mutex(true,@"Global\OutlookMCP.MachineSetup",out first)){
   if(!first)throw new Exception("На компьютере уже выполняется установка.");
   if(remove){
    if(!String.Equals(Application.ExecutablePath,Uninstaller,StringComparison.OrdinalIgnoreCase))
     throw new UnauthorizedAccessException("Используйте установленную программу удаления.");
    if(Process.GetProcessesByName("OUTLOOK").Length>0)throw new Exception("Закройте Outlook во всех сеансах.");
    Remove();
   }else{
    CheckOffice();
    Install(false);
   }
  }
 }
 [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
 static extern bool MoveFileEx(string existing,string destination,int flags);
 static void RetireUninstaller(){
  // Never run an elevated copy from the user's temporary directory.
  string retired=Root+".remove-"+Guid.NewGuid().ToString("N")+".tmp";
  File.Move(Uninstaller,retired);
  if(!MoveFileEx(retired,null,4)){
   int error=Marshal.GetLastWin32Error();
   File.Move(retired,Uninstaller);
   throw new System.ComponentModel.Win32Exception(error);
  }
 }
 static object Read(string key,string name){
  using(var k=Target.OpenSubKey(key))return k==null?null:k.GetValue(name);
 }
 static Stack<Action> undo=new Stack<Action>();
 static void Set(string key,string name,object value){
  object prev=Read(key,name);
  using(var k=Target.CreateSubKey(key)){
   k.SetValue(name,value);
   undo.Push(delegate{using(var r=Target.OpenSubKey(key,true)){
    if(prev==null) r.DeleteValue(name,false); else r.SetValue(name,prev);
   }});
  }
 }
 internal static void Unpack(string dir){
  using(var zip=new ZipArchive(typeof(Engine).Assembly.GetManifestResourceStream("Payload"+Arch),ZipArchiveMode.Read)){
   foreach(var entry in zip.Entries){
    string dest=Path.GetFullPath(Path.Combine(dir,entry.FullName));
    if(!dest.StartsWith(dir+@"\",StringComparison.OrdinalIgnoreCase))throw new InvalidDataException();
    Directory.CreateDirectory(Path.GetDirectoryName(dest));
    using(var input=entry.Open())using(var file=new FileStream(dest,FileMode.CreateNew,FileAccess.Write)) input.CopyTo(file);
   }
  }
  foreach(string relative in new[]{"OutlookMCP.dll","OutlookMCP.Host.exe","Uninstall.exe",@"runtime\python.exe"})
   if(OutlookDetector.Machine(Path.Combine(dir,relative))!=Arch)throw new InvalidDataException("Неверная разрядность компонента "+relative);
  string text=Run(Path.Combine(dir,@"runtime\python.exe"),"-I -B -c "+Quote("import pypdf,zipfile,xml.etree.ElementTree;print('OK')"));
  if(text.Trim()!="OK")throw new Exception("Модуль чтения вложений не прошёл проверку.");
  string list=Run(Path.Combine(dir,"OutlookMCP.Host.exe"),"","{\"jsonrpc\":\"2.0\",\"id\":1,\"method\":\"tools/list\"}");
  if(!list.Contains("read_attachment")||!list.Contains("get_message"))throw new Exception("Ошибка проверки MCP. "+list.Substring(0,Math.Min(160,list.Length)));
 }
 static void TrustedDirectory(string dir){
  if(Directory.Exists(dir)&&(File.GetAttributes(dir)&FileAttributes.ReparsePoint)!=0) throw new IOException("Недопустимая ссылка в папке установки.");
 }
 internal static void Clean(string dir){
  TrustedDirectory(dir);
  TrustedDirectory(Path.Combine(dir,"runtime"));
  foreach(string name in Manifest.Paths){
   string file=Path.Combine(dir,name);
   if(File.Exists(file)) File.Delete(file);
  }
  foreach(string folder in new[]{Path.Combine(dir,"runtime"),dir})
   if(Directory.Exists(folder)&&!Directory.EnumerateFileSystemEntries(folder).Any())Directory.Delete(folder);
 }
 internal static string CodexState(string json){
  var entries=new JavaScriptSerializer().Deserialize<Dictionary<string,object>[]>(json);
  foreach(var entry in entries){
   if(!"outlook".Equals(entry["name"]))continue;
   object value;
   var tr=entry.TryGetValue("transport",out value)?value as Dictionary<string,object>:null;
   if(tr==null || !tr.TryGetValue("command",out value) || tr.ContainsKey("url"))return "conflict";
   string command=value as string;
   if(entry.TryGetValue("enabled",out value) && !true.Equals(value))return "conflict";
   if(tr.TryGetValue("type",out value) && !"stdio".Equals(value))return "conflict";
   if(tr.TryGetValue("args",out value) && (!(value is System.Collections.IList) || ((System.Collections.IList)value).Count!=0))return "conflict";
   if(String.Equals(command,Host,StringComparison.OrdinalIgnoreCase))return "same";
   return Client.Legacy(command)?"legacy":"conflict";
  }
  return "new";
 }
 internal static string CheckCodex(){return CodexState(Run(Cli,"mcp list --json"));}
 internal static void Install(bool connect){
  if(Machine && connect)throw new InvalidOperationException();
  string tmp=Root+".new-"+Guid.NewGuid().ToString("N"),old=Root+".old-"+Guid.NewGuid().ToString("N");
  TrustedDirectory(Root);
  bool prior=Directory.Exists(Root), moved=false, ready=false;
  if(prior){
   TrustedDirectory(Path.Combine(Root,"runtime"));
   if(!String.Equals(Read(AppKey,"InstallLocation") as string,Root,StringComparison.OrdinalIgnoreCase))throw new Exception("Папка назначения уже занята. Проверьте её содержимое.");
   foreach(string file in Manifest.Paths){
    string full=Path.Combine(Root,file);
    if(File.Exists(full))using(File.Open(full,FileMode.Open,FileAccess.Read,FileShare.None)){}
   }
  }
  bool managed=connect || (!Machine && prior && (int)(Read(AppKey,"CodexManaged")??0)==1);
  try{
   Unpack(tmp);
   Connection.Export(tmp);
   if(prior){Directory.Move(Root,old);moved=true;}
   Directory.Move(tmp,Root);ready=true;
   Set(ClassKey+@"\CLSID","",ID);Set(Cls+@"\ProgId","",Prog);
   Set(Server,"","mscoree.dll");Set(Server,"Class",Prog);Set(Server,"ThreadingModel","Both");
   Set(Server,"Assembly",AssemblyName.GetAssemblyName(Dll).FullName);Set(Server,"RuntimeVersion","v4.0.30319");
   Set(Server,"CodeBase",new Uri(Dll).AbsoluteUri);
   Set(Addin,"FriendlyName","OutlookMCP");Set(Addin,"Description","OutlookMCP • Почта и вложения");Set(Addin,"LoadBehavior",3);
   Set(AppKey,"DisplayName","OutlookMCP ("+Arch+(Machine?", для всех пользователей":"")+")");Set(AppKey,"DisplayVersion",Version);Set(AppKey,"InstallLocation",Root);
   Set(AppKey,"DisplayIcon",Quote(Host)+",0");
   Set(AppKey,"NoModify",1);Set(AppKey,"NoRepair",1);Set(AppKey,"EstimatedSize",13000);
   Set(AppKey,"UninstallString",Quote(Path.Combine(Root,"Uninstall.exe")));
   Set(AppKey,"CodexManaged",managed?1:0);
   if(connect)Run(Cli,"mcp add outlook -- "+Quote(Host));
   undo.Clear();
  } catch {
   while(undo.Count>0)undo.Pop()();
   if(ready)Clean(Root);
   if(moved)Directory.Move(old,Root);
   throw;
  } finally {if(Directory.Exists(tmp))Clean(tmp);}
  if(moved)Clean(old);
 }
 internal static void Remove(){
  if(!String.Equals(Read(AppKey,"InstallLocation") as string,Root,StringComparison.OrdinalIgnoreCase))throw new Exception("Регистрация OutlookMCP не найдена.");
  TrustedDirectory(Root);TrustedDirectory(Path.Combine(Root,"runtime"));
  foreach(string f in Manifest.Paths) {
   if(Machine && f=="Uninstall.exe")continue;
   string path=Path.Combine(Root,f);
   if(File.Exists(path))using(File.Open(path,FileMode.Open,FileAccess.Read,FileShare.None)){}
  }
  if(Machine)RetireUninstaller();
  if(!Machine && (int)(Read(AppKey,"CodexManaged")??0)==1 && Cli!=null){
   try {
   string response=Run(Cli,"mcp list --json");
   if(CodexState(response)=="same")Run(Cli,"mcp remove outlook");
   }catch(Exception){MessageBox.Show("Не удалось проверить запись outlook. При необходимости удалите её в клиенте вручную.","OutlookMCP");}
  }
  if(String.Equals(Read(Server,"CodeBase") as string,new Uri(Dll).AbsoluteUri,StringComparison.OrdinalIgnoreCase)){
   foreach(string k in new[]{Addin,ClassKey,Cls})Target.DeleteSubKeyTree(k,false);
  }
  Clean(Root);
  Target.DeleteSubKeyTree(AppKey,false);
 }
}
