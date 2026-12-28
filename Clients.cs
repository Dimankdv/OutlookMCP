using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

internal sealed class Client {
 internal string Name, Kind, Target, Id;
 public override string ToString(){return Name;}
 internal Client(string name,string kind,string target,string id=null){Id=id??kind;Name=name;Kind=kind;Target=target;}
 static string Find(string file,params string[] extra){
  foreach(string dir in extra.Concat((Environment.GetEnvironmentVariable("PATH")??"").Split(';'))){
   string d=dir.Trim().Trim('"');
   if(d.Length<3 || d[1]!=':' || d[2]!='\\')continue;
   string path=Path.Combine(d,file);
   if(File.Exists(path))return path;
  }
  return null;
 }
 static string ConfigHome(string variable,string fallback){
  var value=Environment.GetEnvironmentVariable(variable);
  if(String.IsNullOrWhiteSpace(value))return fallback;
  if(!Path.IsPathRooted(value) || Path.GetPathRoot(value).Length<3)return null;
  return value;
 }
 internal static string[] Folders(string path){
  try{return Directory.Exists(path)?Directory.GetDirectories(path):new string[0];}
  catch(IOException){}catch(UnauthorizedAccessException){}
  return new string[0];
 }
 internal static bool Plugin(string root){
  if(String.IsNullOrEmpty(root))return false;
  string folder=Path.Combine(root,@"node_modules\@deepseek-ai\dsh-mcp-client");
  return File.Exists(Path.Combine(folder,"package.json")) && File.Exists(Path.Combine(folder,@"lib\index.js"));
 }
 internal bool Ready(){
  if(Kind!="dsh")return true;
  string profile=Path.GetDirectoryName(Target);
  string app=Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
  string cli=Find("dsh.cmd",Path.Combine(app,"npm"))??Find("dsh.exe");
  string bin=cli==null?null:Path.GetDirectoryName(cli);
  return Plugin(profile) || (Id!="dsh" && Plugin(Path.GetDirectoryName(Path.GetDirectoryName(profile)))) ||
   (bin!=null && (Plugin(bin)||Plugin(Path.Combine(bin,@"node_modules\@deepseek-ai\dsh"))));
 }
 internal static IEnumerable<Client> CodeProfiles(string code){
  foreach(string dir in Folders(Path.Combine(code,"profiles")).OrderBy(x=>x)){
   if(!Directory.Exists(dir))continue;
   string id=Path.GetFileName(dir);
   yield return new Client("VS Code · "+id,"servers",Path.Combine(dir,"mcp.json"),"vscode:"+id);
  }
 }
 internal static IEnumerable<Client> Detect(){
  string home=Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
   app=Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
   local=Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
  if(Engine.Cli!=null)yield return new Client("Codex","codex",Engine.Cli);
  string claude=Find("claude.exe",Path.Combine(home,@".local\bin"));
  if(claude!=null)yield return new Client("Claude Code","claude",claude);
  string copilot=ConfigHome("COPILOT_HOME",Path.Combine(home,".copilot"));
  string code=Path.Combine(app,@"Code\User");
  bool vs=Directory.Exists(code)||Find("code.cmd")!=null;
  if(copilot!=null && (vs || Directory.Exists(copilot)||Find("copilot.exe")!=null||Find("copilot.cmd")!=null||Environment.GetEnvironmentVariable("COPILOT_HOME")!=null))
   yield return new Client("GitHub Copilot","copilot",Path.Combine(copilot,"mcp-config.json"));
  string dsh=ConfigHome("DSH_HOME",Path.Combine(home,".dsh"));
  if(dsh!=null){
   string profiles=Path.Combine(dsh,"profiles");
   string[] dirs=Folders(profiles);
   foreach(string dir in dirs.OrderBy(x=>x)){
    if(File.Exists(Path.Combine(dir,"package.json")) || File.Exists(Path.Combine(dir,"cordis.patch.yml")))
     yield return new Client("DSH · "+Path.GetFileName(dir),"dsh",Path.Combine(dir,"cordis.patch.yml"),"dsh:"+Path.GetFileName(dir));
   }
   if(dirs.Length==0 && (Find("dsh.cmd",Path.Combine(app,"npm"))!=null || Find("dsh.exe")!=null))
    yield return new Client("DSH · все профили","dsh",Path.Combine(dsh,"cordis.patch.yml"));
  }
  string kodik=Path.Combine(app,@".kodik\User");
  if(Directory.Exists(kodik)||Find("Kodik.exe",Path.Combine(local,@"Programs\Kodik"))!=null||Find("kodik.cmd")!=null)
   yield return new Client("Kodik","servers",Path.Combine(kodik,"mcp.json"),"kodik");
  if(vs){
   yield return new Client("VS Code","servers",Path.Combine(code,"mcp.json"),"vscode");
   foreach(var client in CodeProfiles(code))yield return client;
  }
  if(Directory.Exists(Path.Combine(home,".cursor"))||Find("cursor.cmd")!=null)
   yield return new Client("Cursor","mcpServers",Path.Combine(home,@".cursor\mcp.json"),"cursor");
  if(Directory.Exists(Path.Combine(app,"Claude")))
   yield return new Client("Claude Desktop","mcpServers",Path.Combine(app,@"Claude\claude_desktop_config.json"),"claude-desktop");
 }
 internal static string CodexFile(){
  string home=Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
  string dir=ConfigHome("CODEX_HOME",Path.Combine(home,".codex"));
  return dir==null?null:Path.Combine(dir,"config.toml");
 }
 internal static bool Legacy(string command){
  if(String.IsNullOrEmpty(command)||!Path.IsPathRooted(command))return false;
  string file=Path.GetFileName(command);
  if(!String.Equals(file,"OutlookMCP.03.exe",StringComparison.OrdinalIgnoreCase)
     && !String.Equals(file,"OutlookMCP.exe",StringComparison.OrdinalIgnoreCase))return false;
  string dir=Path.GetDirectoryName(command);
  if(!String.Equals(Path.GetFileName(dir),"bin",StringComparison.OrdinalIgnoreCase))return false;
  string name=Path.GetFileName(Path.GetDirectoryName(dir));
  return String.Equals(name,"MCP",StringComparison.OrdinalIgnoreCase)||String.Equals(name,"OutlookMCP",StringComparison.OrdinalIgnoreCase);
 }
 internal static bool MayHaveLegacyCodex(){
  try{
   string file=CodexFile();
   return Engine.Cli!=null && File.Exists(file) && File.ReadLines(file).Any(line=>
    line.IndexOf("OutlookMCP.03.exe",StringComparison.OrdinalIgnoreCase)>=0 ||
    line.IndexOf("OutlookMCP.exe",StringComparison.OrdinalIgnoreCase)>=0);
  }catch(IOException){return false;}catch(UnauthorizedAccessException){return false;}
 }
 internal static void MigrateCodex(){
  string file=CodexFile();
  if(!File.Exists(file) || Engine.CheckCodex()!="legacy")throw new InvalidOperationException();
  new Client("Codex","codex",Engine.Cli).Configure(file);
  if(Engine.CheckCodex()!="same")throw new InvalidOperationException();
 }
 string Configure(string file){
  return Engine.Run(Path.Combine(Engine.Root,@"runtime\python.exe"),"-I -B ..\\clients.py "+Kind+" \""+file+"\"").Trim();
 }
 internal void Connect(){
  if(!Ready())throw new InvalidOperationException("DSH plugin missing");
  if(Kind=="claude"){
   string home=Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
   string dir=ConfigHome("CLAUDE_CONFIG_DIR",home);
   if(dir==null)throw new InvalidOperationException();
   string file=Path.Combine(dir,".claude.json");
   if(Configure(file)=="same")return;
   Engine.Run(Target,"mcp add --scope user --transport stdio outlook -- \""+Engine.Host+"\"");
   if(Configure(file)!="same")throw new InvalidOperationException();
  }else if(Kind!="codex")Configure(Target);
 }
}
