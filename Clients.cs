using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

internal sealed class Client {
 internal string Name, Kind, Target;
 public override string ToString(){return Name;}
 internal Client(string name,string kind,string target){Name=name;Kind=kind;Target=target;}
 static string Find(string file,params string[] extra){
  foreach(string dir in extra.Concat((Environment.GetEnvironmentVariable("PATH")??"").Split(';'))){
   string d=dir.Trim().Trim('"');
   if(d.Length<3 || d[1]!=':' || d[2]!='\\')continue;
   string path=Path.Combine(d,file);
   if(File.Exists(path))return path;
  }
  return null;
 }
 internal static IEnumerable<Client> Detect(){
  string home=Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
   app=Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
   local=Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
  if(Engine.Cli!=null)yield return new Client("Codex","codex",Engine.Cli);
  string claude=Find("claude.exe",Path.Combine(home,@".local\bin"));
  if(claude!=null)yield return new Client("Claude Code","claude",claude);
  string dsh=Environment.GetEnvironmentVariable("DSH_HOME");
  if(String.IsNullOrEmpty(dsh)||!Path.IsPathRooted(dsh))dsh=Path.Combine(home,".dsh");
  string profiles=Path.Combine(dsh,"profiles");
  string[] dirs={};
  try{if(Directory.Exists(profiles))dirs=Directory.GetDirectories(profiles);}catch(IOException){}catch(UnauthorizedAccessException){}
  foreach(string dir in dirs.OrderBy(x=>x)){
   if(File.Exists(Path.Combine(dir,"package.json")) || File.Exists(Path.Combine(dir,"cordis.patch.yml")))
    yield return new Client("DSH · "+Path.GetFileName(dir),"dsh",Path.Combine(dir,"cordis.patch.yml"));
  }
  if(dirs.Length==0 && (Find("dsh.cmd",Path.Combine(app,"npm"))!=null || Find("dsh.exe")!=null))
   yield return new Client("DSH · все профили","dsh",Path.Combine(dsh,"cordis.patch.yml"));
  string kodik=Path.Combine(app,@".kodik\User");
  if(Directory.Exists(kodik)||Find("Kodik.exe",Path.Combine(local,@"Programs\Kodik"))!=null||Find("kodik.cmd")!=null)
   yield return new Client("Kodik","servers",Path.Combine(kodik,"mcp.json"));
  string code=Path.Combine(app,@"Code\User");
  if(Directory.Exists(code)||Find("code.cmd")!=null)
   yield return new Client("VS Code","servers",Path.Combine(code,"mcp.json"));
  if(Directory.Exists(Path.Combine(home,".cursor"))||Find("cursor.cmd")!=null)
   yield return new Client("Cursor","mcpServers",Path.Combine(home,@".cursor\mcp.json"));
  if(Directory.Exists(Path.Combine(app,"Claude")))
   yield return new Client("Claude Desktop","mcpServers",Path.Combine(app,@"Claude\claude_desktop_config.json"));
 }
 internal void Connect(){
  if(Kind=="claude"){
   Engine.Run(Target,"mcp add --scope user --transport stdio outlook -- \""+Engine.Host+"\"");
  }else if(Kind!="codex"){
   Engine.Run(Path.Combine(Engine.Root,@"runtime\python.exe"),"-I -B ..\\clients.py "+Kind+" \""+Target+"\"");
  }
 }
}
