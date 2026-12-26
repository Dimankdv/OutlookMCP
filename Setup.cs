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
using System.Web.Script.Serialization;
[assembly:AssemblyTitle("OutlookMCP • Установка")]
internal static class Engine {
 internal const string Version="0.3.4";
 internal static string Root=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"Programs","OutlookMCP");
 internal static string Host {get{return Path.Combine(Root,"OutlookMCP.Host.exe");}}
 internal const string AppKey=@"Software\Microsoft\Windows\CurrentVersion\Uninstall\OutlookMCP";
 const string ID="{6A826A6E-5702-41D6-9BE1-D768514E07A4}", Prog="OutlookMCP.Connect",
  Cls=@"Software\Classes\CLSID\"+ID, Server=Cls+@"\InprocServer32",
  ClassKey=@"Software\Classes\"+Prog, Addin=@"Software\Microsoft\Office\Outlook\Addins\"+Prog;
 static string Dll {get{return Path.Combine(Root,"OutlookMCP.dll");}}
 internal static string Prefix="";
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
  if(Process.GetProcessesByName("OUTLOOK").Any(p=>p.SessionId==Process.GetCurrentProcess().SessionId))
   throw new Exception("Сохраните изменения и закройте Outlook. Затем повторите попытку.");
  if(Arch!=OutlookDetector.Detect())throw new Exception("Изменилась версия Outlook. Запустите мастер повторно.");
  if(Convert.ToInt32(Registry.GetValue(@"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full","Release",0))<528040)
   throw new Exception("Требуется .NET Framework 4.8.");
 }
 internal static string Arch;
 static RegistryKey User {get{return Arch=="x86"?User32:User64;}}
 static readonly RegistryKey User32=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,RegistryView.Registry32);
 static readonly RegistryKey User64=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,Environment.Is64BitOperatingSystem?RegistryView.Registry64:RegistryView.Registry32);
 static object Read(string key,string name){
  using(var k=User.OpenSubKey(Prefix+key))return k==null?null:k.GetValue(name);
 }
 static Stack<Action> undo=new Stack<Action>();
 static void Set(string key,string name,object value){
  object prev=Read(key,name);
  using(var k=User.CreateSubKey(Prefix+key)){
   k.SetValue(name,value);
   undo.Push(delegate{using(var r=User.OpenSubKey(Prefix+key,true)){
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
   if(tr!=null && tr.TryGetValue("command",out value) && string.Equals(value as string,Host,StringComparison.OrdinalIgnoreCase))return "same";
   return "conflict";
  }
  return "new";
 }
 internal static string CheckCodex(){return CodexState(Run(Cli,"mcp list --json"));}
 internal static void Install(bool connect){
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
  bool managed=connect || (prior && (int)(Read(AppKey,"CodexManaged")??0)==1);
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
   Set(AppKey,"DisplayName","OutlookMCP ("+Arch+")");Set(AppKey,"DisplayVersion",Version);Set(AppKey,"InstallLocation",Root);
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
   string path=Path.Combine(Root,f);
   if(File.Exists(path))using(File.Open(path,FileMode.Open,FileAccess.Read,FileShare.None)){}
  }
  if((int)(Read(AppKey,"CodexManaged")??0)==1 && Cli!=null){
   try {
   string response=Run(Cli,"mcp list --json");
   var list=new JavaScriptSerializer().Deserialize<Dictionary<string,object>[]>(response);
   foreach(var entry in list){
    var tr=entry["transport"] as Dictionary<string,object>;
    if("outlook".Equals(entry["name"]) && tr!=null && tr.ContainsKey("command") && String.Equals(tr["command"] as string,Host,StringComparison.OrdinalIgnoreCase))
     Run(Cli,"mcp remove outlook");
   }
   }catch(Exception){MessageBox.Show("Не удалось проверить запись outlook. При необходимости удалите её в клиенте вручную.","OutlookMCP");}
  }
  if(String.Equals(Read(Server,"CodeBase") as string,new Uri(Dll).AbsoluteUri,StringComparison.OrdinalIgnoreCase)){
   foreach(string k in new[]{Addin,ClassKey,Cls})User.DeleteSubKeyTree(Prefix+k,false);
  }
  Clean(Root);
  User.DeleteSubKeyTree(Prefix+AppKey,false);
 }
}
