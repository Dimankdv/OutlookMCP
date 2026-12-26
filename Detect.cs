using System;
using System.IO;
using Microsoft.Win32;
using System.Collections.Generic;
using System.Linq;
internal static class OutlookDetector {
 internal static string Machine(string path) {
  using(var r=new BinaryReader(File.Open(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))){
   if(r.ReadUInt16()!=0x5a4d)throw new InvalidDataException("Неверный формат приложения.");
   r.BaseStream.Position=60;int offset=r.ReadInt32();
   if(offset<64||offset>r.BaseStream.Length-6)throw new InvalidDataException("Неверный заголовок приложения.");
   r.BaseStream.Position=offset;
   if(r.ReadUInt32()!=0x4550)throw new InvalidDataException("Неверный заголовок PE.");
   switch(r.ReadUInt16()){case 0x14c:return "x86";case 0x8664:return "x64";default:return "unsupported";}
  }
 }
 static string Value(RegistryHive hive,RegistryView view,string key,string name){
  using(var root=RegistryKey.OpenBaseKey(hive,view))
  using(var sub=root.OpenSubKey(key))return sub==null?"":Convert.ToString(sub.GetValue(name)).Trim();
 }
 static void AddPath(List<string> paths,string command){
  string path=Environment.ExpandEnvironmentVariables(command.Trim().TrimStart('"'));
  int end=path.IndexOf("OUTLOOK.EXE",StringComparison.OrdinalIgnoreCase);
  if(end<0)return;
  path=path.Substring(0,end+11);
  if(path.Length>3 && path[1]==':' && path[2]=='\\' && Path.GetFileName(path).Equals("OUTLOOK.EXE",StringComparison.OrdinalIgnoreCase) && File.Exists(path))paths.Add(path);
 }
 internal static string Choose(bool registered,IEnumerable<string> exe,IEnumerable<string> hints,bool os64){
  if(!registered)throw new InvalidOperationException("Не найден классический Outlook. Новый Outlook не поддерживает эту надстройку.");
  string[] found=exe.Distinct().ToArray();
  if(found.Length==0)found=hints.Where(a=>a=="x86"||a=="x64"||a=="arm64").Distinct().ToArray();
  if(found.Length!=1)throw new InvalidOperationException("Не удалось однозначно определить разрядность классического Outlook. Проверьте установку Office.");
  if(found[0]=="x86" || (found[0]=="x64" && os64))return found[0];
  throw new InvalidOperationException("Поддерживаются только версии Outlook x86 и x64.");
 }
 internal static string Detect(){
  bool os64=Environment.Is64BitOperatingSystem, registered=false;
  var com=new List<string>();var apps=new List<string>();var hints=new List<string>();
  foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32}){
   if(!os64 && view==RegistryView.Registry64)continue;
   string cls=Value(RegistryHive.ClassesRoot,view,@"Outlook.Application\CLSID","");
   Guid guid;
   if(Guid.TryParse(cls,out guid)){
    string cmd=Value(RegistryHive.ClassesRoot,view,@"CLSID\"+guid.ToString("B")+@"\LocalServer32","");
    if(cmd.Length!=0){registered=true;AddPath(com,cmd);}
   }
   AddPath(apps,Value(RegistryHive.LocalMachine,view,@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE",""));
   foreach(var ver in new[]{"16.0","15.0","14.0"}){
    string key=@"SOFTWARE\Microsoft\Office\"+ver+@"\Outlook";
    hints.Add(Value(RegistryHive.LocalMachine,view,key,"Bitness").ToLowerInvariant());
    string folder=Value(RegistryHive.LocalMachine,view,key+@"\InstallRoot","Path");
    if(folder.Length>0)AddPath(apps,Path.Combine(folder,"OUTLOOK.EXE"));
   }
   hints.Add(Value(RegistryHive.LocalMachine,view,@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration","Platform").ToLowerInvariant());
  }
  var paths=com.Count>0?com:apps;
  return Choose(registered && paths.Count>0,paths.Select(Machine),hints,os64);
 }
}
