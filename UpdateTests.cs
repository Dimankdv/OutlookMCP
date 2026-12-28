using System;
using System.IO;
using System.Linq;
using OutlookMCP;
class UpdateTests {
 static void Require(bool ok,[System.Runtime.CompilerServices.CallerLineNumber]int line=0){if(!ok)throw new Exception("Test failed at line "+line);}
 static void Reject(Action action){
  try{action();}catch(InvalidDataException){return;}
  throw new Exception("Unsafe release accepted");
 }
 static void Main(string[] args){
  Engine.Arch=Environment.Is64BitProcess?"x64":"x86";
  foreach(string arch in Environment.Is64BitOperatingSystem?new[]{"x86","x64"}:new[]{"x86"}){
   Engine.Arch=arch;
   foreach(bool machine in new[]{false,true}){
    Engine.Machine=machine;
    var hive=Engine.Hive(machine);
    Require(hive.Name==(machine?"HKEY_LOCAL_MACHINE":"HKEY_CURRENT_USER"));
    Require(hive.View==(arch=="x86"?Microsoft.Win32.RegistryView.Registry32:Microsoft.Win32.RegistryView.Registry64));
    string expected=machine?Environment.GetEnvironmentVariable(arch=="x86" && Environment.Is64BitOperatingSystem?
     "ProgramFiles(x86)":"ProgramFiles"):Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"Programs");
    Require(Engine.Root==Path.Combine(expected,"OutlookMCP"));
    Require(Engine.Uninstaller==Path.Combine(Engine.Root,"Uninstall.exe"));
    Require(Connection.Value(0)==Path.Combine(Engine.Root,"OutlookMCP.Host.exe"));
    foreach(int mode in new[]{1,2})Require(Connection.Value(mode).Contains(Engine.Host.Replace(@"\",@"\\")));
    Require(Connection.Value(3).Contains(Engine.Host));
   }
  }
  Engine.Machine=false;
  Console.WriteLine("User/machine folders, registry views and connection exports OK");
  Require(UpdateController.AutoEnabled(null) && UpdateController.AutoEnabled(1) && !UpdateController.AutoEnabled(0));
  var old=new Version(0,3,2);
  string url=Release.Site+"download/v0.3.3/OutlookMCP-Setup-0.3.3.exe";
  string json="{\"draft\":false,\"prerelease\":false,\"tag_name\":\"v0.3.3\",\"assets\":[{\"size\":3,\"name\":\"OutlookMCP-Setup-0.3.3.exe\",\"browser_download_url\":\""+url+"\",\"digest\":\"sha256:"+new string('a',64)+"\"}]}";
  Require(Release.Parse(json,old)!=null);
  Require(Release.Parse(json,new Version(0,3,3))==null);
  Require(Release.Parse(json,new Version(0,3,4))==null);
  Reject(()=>Release.Parse(json.Replace("false","true"),old));
  Reject(()=>Release.Parse(json.Replace("Dimankdv","unknown"),old));
  Reject(()=>Release.Parse(json.Replace("sha256:","md5:"),old));
  Reject(()=>Release.Parse(json.Replace("v0.3.3","v0.3.3-beta"),old));
  Reject(()=>Release.Parse(json,old).Verify(new MemoryStream(new byte[3])));
  Require(Engine.CodexState("[]")=="new");
  Require(Engine.CodexState("[{\"name\":\"outlook\",\"transport\":{\"url\":\"https://example.org\"}}]")=="conflict");
  string entry=new System.Web.Script.Serialization.JavaScriptSerializer().Serialize(new[]{new {name="outlook",transport=new {command=Engine.Host}}});
  Require(Engine.CodexState(entry)=="same");
  var serializer=new System.Web.Script.Serialization.JavaScriptSerializer();
  string legacy=serializer.Serialize(new[]{new {name="outlook",transport=new {command=@"C:\old\outlook\MCP\bin\OutlookMCP.03.exe",type="stdio",args=new string[0]}}});
  Require(Engine.CodexState(legacy)=="legacy");
  Require(Engine.CodexState(legacy.Replace("OutlookMCP.03.exe","OutlookMCP.exe"))=="legacy");
  Require(Engine.CodexState(legacy.Replace("MCP\\","other\\"))=="conflict");
  Require(Engine.CodexState(legacy.Replace("stdio","http"))=="conflict");
  foreach(var argsList in new[]{new string[0],new[]{"--other"}}){
   var test=serializer.Serialize(new[]{new {name="outlook",enabled=true,transport=new {type="stdio",command=Engine.Host,args=argsList}}});
   Require(Engine.CodexState(test)==(argsList.Length==0?"same":"conflict"));
   Require(Engine.CodexState(test.Replace("stdio","http"))=="conflict");
   Require(Engine.CodexState(test.Replace("true","false"))=="conflict");
  }
  string temp=Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N"));
  try{
   string profile=Directory.CreateDirectory(Path.Combine(temp,"profiles","demo")).FullName;
   Require(Client.CodeProfiles(temp).Single().Target==Path.Combine(profile,"mcp.json"));
   Require(!Client.Plugin(profile));
   string plugin=Directory.CreateDirectory(Path.Combine(profile,@"node_modules\@deepseek-ai\dsh-mcp-client\lib")).FullName;
   File.WriteAllText(Path.Combine(plugin,"index.js"),"");
   File.WriteAllText(Path.Combine(plugin,@"..\package.json"),"{}");
   Require(Client.Plugin(profile));
   Environment.SetEnvironmentVariable("COPILOT_HOME",temp);
   Require(Client.Detect().Single(c=>c.Id=="copilot").Target==Path.Combine(temp,"mcp-config.json"));
  }finally{Directory.Delete(temp,true);}
  Console.WriteLine("Version, URL, digest, tamper, Codex states OK");
  if(!args.Contains("--live"))return;
  var r=Release.Check(old);
  if(r==null)throw new Exception("No release");
  Console.WriteLine("GitHub: "+r.Number+" "+r.Hash);
  var file=r.Download();
  try{
   using(var stream=File.Open(file,FileMode.Open,FileAccess.Read,FileShare.Read))r.Verify(stream);
   Console.WriteLine("Download verified, never launched");
  }finally{File.Delete(file);Directory.Delete(Path.GetDirectoryName(file));}
 }
}
