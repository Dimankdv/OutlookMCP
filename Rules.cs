using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
internal static class Rules {
 internal static int Number(Dictionary<string,object> a,string key,int fallback) {
  if(!a.ContainsKey(key)) return fallback;
  if(!(a[key] is int)) throw new ArgumentException();
  int n=(int)a[key];
  if(key=="limit" ? n<1 || n>30 : n<0 || n>100000000) throw new ArgumentException();
  return n;
 }
 internal static DateTime Date(Dictionary<string,object> a,string key) {
  DateTime d;
  if(!DateTime.TryParseExact(a[key] as string,"yyyy-MM-dd",System.Globalization.CultureInfo.InvariantCulture,
      System.Globalization.DateTimeStyles.None,out d) || d.Year<1602 || d.Year>9998) throw new ArgumentException();
  return d;
 }
 internal static void Validate(string t,Dictionary<string,object> a) {
  if(a==null) throw new ArgumentException();
  var keys=new List<string>{"offset"};
  Number(a,"offset",0);
  if(t=="save_attachment" || t=="read_attachment") {
   keys.Add("index");
   if(!a.ContainsKey("index") || !(a["index"] is int) || (int)a["index"]<1 || (int)a["index"]>100000) throw new ArgumentException();
   if(t=="save_attachment") keys.Remove("offset");
   else {
    keys.Add("format");
    if(a.ContainsKey("format") && !Array.Exists(new[]{"auto","text","base64"},x=>x.Equals(a["format"]))) throw new ArgumentException();
   }
  }
  if(t!="get_message" && t!="read_attachment" && t!="save_attachment") { keys.Add("limit"); Number(a,"limit",10); }
  if(t!="get_selected_messages") {
   keys.Add("folder");
   if(a.ContainsKey("folder")) {
    if(!Regex.IsMatch(a["folder"] as string ?? "",@"\A(inbox|sent|[0-9A-Fa-f]{2,4096}:[0-9A-Fa-f]{2,4096})\z")) throw new ArgumentException();
   } else if(t!="list_folders") throw new ArgumentException();
  }
  if(t=="list_messages") {
   keys.AddRange(new[]{"query","unread","date_from","date_to"});
   if(a.ContainsKey("query") && (!(a["query"] is string) || ((string)a["query"]).Length>200)) throw new ArgumentException();
   if(a.ContainsKey("unread") && !(a["unread"] is bool)) throw new ArgumentException();
   var start=a.ContainsKey("date_from")?Date(a,"date_from"):DateTime.MinValue;
   if(a.ContainsKey("date_to") && Date(a,"date_to")<start) throw new ArgumentException();
  } else if(t=="get_message" || t=="get_conversation" || t=="list_attachments" || t=="read_attachment" || t=="save_attachment") {
   keys.Add("id");
   if(!a.ContainsKey("id") || !Regex.IsMatch(a["id"] as string ?? "",@"\A[0-9a-fA-F]{2,4096}\z")) throw new ArgumentException();
  } else if(t!="list_folders" && t!="get_selected_messages") throw new ArgumentException();
  foreach(string k in a.Keys) if(!keys.Contains(k)) throw new ArgumentException();
 }
}

