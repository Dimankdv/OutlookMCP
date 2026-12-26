using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Collections.Generic;
using System.Diagnostics;
using System.Web.Script.Serialization;
using Map=System.Collections.Generic.Dictionary<string,object>;

static class Attachments {
 const int MB=1024*1024;
 static object Result(object value) {
  return Bridge.Content(new JavaScriptSerializer().Serialize(value),false);
 }
 static object Error(string reason) {return Bridge.Content(reason,true);}
 internal static object Call(dynamic app,string tool,Map a) {
  string key=(string)a["folder"];
  dynamic session=app.Session;
  string[] parts=key.Split(':');
  dynamic f=parts.Length==2?session.GetFolderFromID(parts[1],parts[0]):session.GetDefaultFolder(key=="inbox"?6:5);
  dynamic message=session.GetItemFromID((string)a["id"],f.StoreID);
  if(message.Class!=43 || message.Parent.EntryID!=f.EntryID || message.Parent.StoreID!=f.StoreID)
   return Error("Message outside selected folder.");
  return Handle((object)message.Attachments,tool,a);
 }
 internal static object Handle(dynamic files,string tool,Map a) {
  int count=files.Count, pos=Rules.Number(a,"offset",0);
  if(tool=="list_attachments") {
   var rows=new List<object>();
   int limit=Rules.Number(a,"limit",10);
   while(pos<count && rows.Count<limit) {
    dynamic file=files[++pos];
    rows.Add(new {index=pos,name=(string)file.FileName,size=(int)file.Size,type=(int)file.Type});
   }
   return Result(new {attachments=rows,count,nextOffset=pos<count?(int?)pos:null});
  }
  int i=(int)a["index"];
  if(i>count) return Error("Attachment index not found. Refresh list_attachments.");
  dynamic att=files[i];
  int type=att.Type;
  if(type!=1 && type!=5) return Error("Linked and OLE attachments cannot be exported.");
  string name=type==5?"message.msg":SafeName((string)att.FileName);
  string ext=Path.GetExtension(name).ToLowerInvariant();
  bool save=tool=="save_attachment";
  int max=save?100*MB:25*MB;
  if(att.Size<0 || att.Size>max) return Error("Size limit exceeded.");
  string temp=Path.Combine(Path.GetTempPath(),"OutlookMCP-"+Guid.NewGuid().ToString("N")+(type==5?".msg":".tmp"));
  try {
   att.SaveAsFile(temp);
   long size=new FileInfo(temp).Length;
   if(size>max) return Error("Size limit exceeded.");
   if(save) return Save(temp,name,size);
   string mode=a.ContainsKey("format")?(string)a["format"]:"auto";
   string mime=ext==".png"?"image/png":ext==".jpg" || ext==".jpeg"?"image/jpeg":null;
   if(mode=="base64") {
    if(pos>size) return Error("Offset beyond file.");
    byte[] data=new byte[Math.Min(12288,(int)size-pos)];
    using(var input=File.OpenRead(temp)) {
     input.Position=pos;
     using(var reader=new BinaryReader(input)) data=reader.ReadBytes(data.Length);
    }
    int next=pos+data.Length;
    return Result(new {name,size,base64=Convert.ToBase64String(data),nextOffset=next<size?(int?)next:null});
   }
   if(mode=="auto" && mime!=null) {
    if(size>5*MB || pos!=0) return Error("Image must be <=5 MiB at offset 0. Use save_attachment or base64.");
    byte[] data=File.ReadAllBytes(temp);
    if(data.Length<8 || (mime=="image/png"?BitConverter.ToString(data,0,8)!="89-50-4E-47-0D-0A-1A-0A":data[0]!=255 || data[1]!=216))
     return Error("Invalid image header.");
    return new {isError=false,content=new[]{new {type="image",mimeType=mime,data=Convert.ToBase64String(data)}}};
   }
   string text;
   if(Regex.IsMatch(ext,@"^\.(pdf|docx|xlsx|pptx)$")) {
    text=Extract(temp,ext);
    if(String.IsNullOrWhiteSpace(text)) return Error("No extractable text. Check document, local Python dependencies or use base64.");
   } else {
    if(mode=="auto" && !Regex.IsMatch(ext,@"^\.(txt|log|csv|tsv|md|json|xml|html?|yml|yaml|ini|bsl|sql|eml|js|cs|py|ps1)$"))
     return Error("Use format=base64 for binary data or text for plain text.");
    byte[] bytes=File.ReadAllBytes(temp);
    try {text=Decode(bytes,new UTF8Encoding(false,true));}
    catch(DecoderFallbackException) {text=Decode(bytes,Encoding.GetEncoding(1251));}
    if(text.IndexOf('\0')>=0) return Error("Binary data. Use format=base64.");
   }
   if(pos>text.Length || (pos<text.Length && char.IsLowSurrogate(text[pos]))) return Error("Invalid text offset.");
   int end=Math.Min(pos+12000,text.Length);
   if(end<text.Length && char.IsHighSurrogate(text[end-1])) end--;
   return Result(new {name,size,text=text.Substring(pos,end-pos),nextOffset=end<text.Length?(int?)end:null});
  } catch(Exception ex) {return Error("Attachment operation failed: "+ex.GetType().Name+" "+ex.HResult.ToString("X8"));}
  finally {File.Delete(temp);}
 }
 static string Decode(byte[] data,Encoding enc) {
  using(var r=new StreamReader(new MemoryStream(data),enc,true)) return r.ReadToEnd();
 }
 internal static string SafeName(string name) {
  string clean=Regex.Replace(name??"", @"[^\p{L}\p{N} ._()\-]","_").Trim(' ','.');
  if(clean.Length==0) clean="attachment.bin";
  if(clean.Length>100) clean=clean.Substring(clean.Length-100);
  if(!Regex.IsMatch(Path.GetExtension(clean),@"^\.(txt|csv|tsv|log|md|json|xml|pdf|docx|xlsx|pptx|doc|xls|ppt|png|jpe?g|gif|webp|bmp|tiff?|zip|rar|7z|msg|eml|bsl|epf|erf|cfe|cf|mxl|mp3|wav|mp4)$",RegexOptions.IgnoreCase))
   clean+=".bin";
  return clean;
 }
 [System.Runtime.InteropServices.DllImport("kernel32.dll",CharSet=System.Runtime.InteropServices.CharSet.Unicode,SetLastError=true)]
 static extern bool WritePrivateProfileString(string section,string key,string value,string path);
 static object Save(string temp,string name,long size) {
  string dir=Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
  foreach(string part in new[]{"OutlookMCP","Attachments"}) {
   dir=Path.Combine(dir,part);
   if((Directory.CreateDirectory(dir).Attributes&FileAttributes.ReparsePoint)!=0) return Error("Destination is a link.");
  }
  string path=Path.Combine(dir,Guid.NewGuid().ToString("N")+"_"+name);
  File.Copy(temp,path,false);
  try {if(!WritePrivateProfileString("ZoneTransfer","ZoneId","3",path+":Zone.Identifier")) throw new IOException("Cannot set zone.");}
  catch {File.Delete(path);throw;}
  return Result(new {path,size});
 }
 static string Extract(string path,string ext) {
  string python=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,@"runtime\python.exe");
  if(!File.Exists(python)) throw new FileNotFoundException();
  string script=Path.Combine(Path.GetDirectoryName(typeof(Attachments).Assembly.Location),"extract.py");
  var start=new ProcessStartInfo(python,"-I -B \""+script+"\" \""+path+"\" "+ext) {
   CreateNoWindow=true,UseShellExecute=false,RedirectStandardOutput=true,RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8};
  using(var p=Process.Start(start)) {
   var output=p.StandardOutput.ReadToEndAsync();
   p.BeginErrorReadLine();
   if(!p.WaitForExit(20000)) {p.Kill();throw new TimeoutException();}
   if(p.ExitCode!=0) throw new InvalidDataException();
   return output.Result;
  }
 }
}


