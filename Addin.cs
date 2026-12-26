using Map=System.Collections.Generic.Dictionary<string,object>;
using Extensibility;
using Office=Microsoft.Office.Core;
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Web.Script.Serialization;

[assembly: ComVisible(false)]
namespace OutlookMCP {
 [ComVisible(true), Guid("21376D1B-54EB-49FA-9F62-9DD12384C731"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
 public interface IMailReader {
  [DispId(1)] string Read(string tool, string args);
 }
 [ComVisible(true), Guid("47C38EC8-B135-4085-8B39-2FB873496CAD"), ClassInterface(ClassInterfaceType.None)]
 public sealed class Reader : IMailReader {
  internal dynamic App;
  public string Read(string tool,string args) {
   var json=new JavaScriptSerializer {MaxJsonLength=16384};
   var a=json.Deserialize<Dictionary<string,object>>(args);
   Rules.Validate(tool,a);
   dynamic session=App.Session;
   int pos=Rules.Number(a,"offset",0), limit=Rules.Number(a,"limit",10);
   var rows=new List<object>();
   if(tool=="get_selected_messages") {
    dynamic explorer=App.ActiveExplorer();
    if(explorer==null) return Encode(new {error="No active Outlook Explorer."});
    dynamic selection=explorer.Selection;
    int total=selection.Count;
    while(pos<total && rows.Count<limit) {
     dynamic item=selection[++pos];
     if(item.Class==43 && !String.IsNullOrEmpty((string)item.EntryID)) rows.Add(Summary((object)item));
    }
    return Encode(new {messages=rows,selectionCount=total,nextOffset=Next(pos,total)});
   }
   dynamic folder=a.ContainsKey("folder")?Resolve((object)session,(string)a["folder"]):null;
   if(tool=="list_folders") {
    dynamic children=folder==null?session.Folders:folder.Folders;
    int total=children.Count;
    while(pos<total && rows.Count<limit) {
     dynamic child=children[++pos];
     rows.Add(new {folder=Token((object)child),name=(string)child.Name,path=(string)child.FolderPath,
      mail=(int)child.DefaultItemType==0});
    }
    return Encode(new {folders=rows,nextOffset=Next(pos,total)});
   }
   if(tool=="get_message" || tool=="get_conversation") {
    dynamic m=session.GetItemFromID((string)a["id"],folder.StoreID);
    if(m.Class!=43 || m.Parent.EntryID!=folder.EntryID || m.Parent.StoreID!=folder.StoreID)
     return Encode(new {error="Message outside selected folder. Refresh list_messages."});
    if(tool=="get_conversation") return ThreadPage((object)session,(object)m,pos,limit);
    string body=m.Body ?? "";
    int offset=Rules.Number(a,"offset",0);
    int end=Math.Min(body.Length,offset+12000);
    if(offset>body.Length || (offset<body.Length && char.IsLowSurrogate(body[offset]))) throw new ArgumentException();
    if(end<body.Length && char.IsHighSurrogate(body[end-1])) end--;
    return new JavaScriptSerializer().Serialize(new {message=Summary((object)m),to=(string)m.To,cc=(string)m.CC,body=body.Substring(offset,end-offset),nextOffset=end<body.Length?(int?)end:null});
   }
   dynamic items=folder.Items;
   bool sent=(string)a["folder"]=="sent";
   if(!sent && (string)a["folder"]!="inbox") {
    try { sent=folder.EntryID==folder.Store.GetDefaultFolder(5).EntryID; }
    catch(COMException) { sent=false; }
   }
   string field=sent?"[SentOn]":"[ReceivedTime]";
   var filters=new List<string>();
   if(a.ContainsKey("date_from")) filters.Add(field+" >= '"+Rules.Date(a,"date_from").ToString("g")+"'");
   if(a.ContainsKey("date_to")) filters.Add(field+" < '"+Rules.Date(a,"date_to").AddDays(1).ToString("g")+"'");
   if(filters.Count>0) items=items.Restrict(String.Join(" AND ",filters));
   items.Sort(field,true);
   int count=items.Count;
   int stop=Math.Min(count,pos+200);

   while(pos<stop && rows.Count<limit) {
    dynamic m=items[++pos];
     if(m.Class!=43 || (a.ContainsKey("unread") && (bool)m.UnRead!=(bool)a["unread"])) continue;
     if(a.ContainsKey("query")) {
      string s=(string)m.Subject+" "+(string)m.SenderName+" "+(string)m.To;
      if(s.IndexOf((string)a["query"],StringComparison.OrdinalIgnoreCase)<0) continue;
     }
     rows.Add(Summary((object)m));
   }
   return Encode(new {messages=rows,nextOffset=Next(pos,count)});
  }
  static string Encode(object value) {return new JavaScriptSerializer().Serialize(value);}
  static int? Next(int pos,int count) {return pos<count?(int?)pos:null;}
  static string Token(dynamic f) {return (string)f.StoreID+":"+(string)f.EntryID;}
  static object Resolve(dynamic session,string key) {
   if(key=="inbox" || key=="sent") return session.GetDefaultFolder(key=="inbox"?6:5);
   string[] ids=key.Split(':');
   dynamic folder=session.GetFolderFromID(ids[1],ids[0]);
   if(!String.Equals(Token((object)folder),key,StringComparison.OrdinalIgnoreCase)) throw new ArgumentException();
   return folder;
  }
  static string ThreadPage(dynamic session,dynamic seed,int pos,int limit) {
   dynamic conv=seed.GetConversation();
   if(conv==null) return Encode(new {error="Outlook has no conversation for this item or store."});
   const string store="http://schemas.microsoft.com/mapi/proptag/0x0FFB0102";
   dynamic table=conv.GetTable();
   table.Columns.Add(store);
   int skipped=0, index=0;
   var rows=new List<object>();
   while(!table.EndOfTable && index<pos) {table.GetNextRow();index++;}
   while(!table.EndOfTable && rows.Count<limit) {
    dynamic row=table.GetNextRow();
    index++;
    try {
     dynamic item=session.GetItemFromID(row["EntryID"],row.BinaryToString(store));
     if(item.Class==43) rows.Add(Summary((object)item));
    } catch(COMException) { skipped++; }
   }
   return Encode(new {messages=rows,skipped,nextOffset=table.EndOfTable?(int?)null:index});
  }
  static object Summary(dynamic m) {
   return new {folder=Token((object)m.Parent),id=(string)m.EntryID,subject=(string)m.Subject,sender=(string)m.SenderName,
    received=((DateTime)m.ReceivedTime).ToString("s"),sent=((DateTime)m.SentOn).ToString("s"),unread=(bool)m.UnRead};
  }
 }
 [ComVisible(true),Guid("8FFDCC15-BCDB-42C5-99CC-42F1AE1462F9"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
 public interface IRibbonCallbacks {
  [DispId(10)] void RibbonLoaded(Office.IRibbonUI ui);
  [DispId(11)] string StatusText(Office.IRibbonControl control);
  [DispId(12)] [return:MarshalAs(UnmanagedType.IDispatch)] object StatusImage(Office.IRibbonControl control);
  [DispId(14)] void OpenUpdates(Office.IRibbonControl control);
  [DispId(15)] string UpdateTip(Office.IRibbonControl control);
  [DispId(16)] [return:MarshalAs(UnmanagedType.IDispatch)] object UpdateImage(Office.IRibbonControl control);
  [DispId(13)] void RefreshStatus(Office.IRibbonControl control);
 }
 internal sealed class IconMaker : System.Windows.Forms.AxHost {
  private IconMaker():base("") {}
  internal static object Arrow(bool available){
   using(var image=new System.Drawing.Bitmap(16,16))
   using(var g=System.Drawing.Graphics.FromImage(image))
   using(var p=new System.Drawing.Pen(available?System.Drawing.Color.FromArgb(31,193,101):System.Drawing.Color.FromArgb(68,145,226),2)){
    g.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
    g.DrawLine(p,8,1,8,11);
    g.DrawLines(p,new[]{new System.Drawing.Point(3,6),new System.Drawing.Point(8,11),new System.Drawing.Point(13,6)});
    g.DrawLine(p,2,14,14,14);
    return GetIPictureDispFromPicture(image);
   }
  }
  internal static object Dot(System.Drawing.Color color) {
   using(var image=new System.Drawing.Bitmap(16,16)) {
    using(var graphics=System.Drawing.Graphics.FromImage(image))
    using(var brush=new System.Drawing.SolidBrush(color)) {
     graphics.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
     graphics.FillEllipse(brush,1,1,14,14);
    }
    return GetIPictureDispFromPicture(image);
   }
  }
 }
 [ComDefaultInterface(typeof(IRibbonCallbacks))]
 [ComVisible(true),Guid("6A826A6E-5702-41D6-9BE1-D768514E07A4"),ProgId("OutlookMCP.Connect"),ClassInterface(ClassInterfaceType.None)]
 public sealed class Connect : IDTExtensibility2, Office.IRibbonExtensibility, IRibbonCallbacks {
  readonly UpdateController updates=new UpdateController();
  bool notified;
  public void OpenUpdates(Office.IRibbonControl control){updates.Show();}
  public string UpdateTip(Office.IRibbonControl control){return updates.Tip;}
  public object UpdateImage(Office.IRibbonControl control){return IconMaker.Arrow(updates.Available);}
  Office.IRibbonUI ribbon;
  System.Windows.Forms.Timer timer;
  string label;
  public string GetCustomUI(string ribbonID) {
   if(!String.Equals(ribbonID,"Microsoft.Outlook.Explorer",StringComparison.OrdinalIgnoreCase)) return null;
   return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='RibbonLoaded'>
    <ribbon><tabs><tab idMso='TabMail'><group id='OutlookMcpGroup' label='MCP'>
    <button id='OutlookMcpStatus' label='OutlookMCP' showLabel='false' getImage='StatusImage' getScreentip='StatusText' supertip='Нажмите, чтобы обновить состояние.' onAction='RefreshStatus'/>
    <button id='OutlookMcpUpdates' label='Обновления' showLabel='false' getImage='UpdateImage' getScreentip='UpdateTip' supertip='Проверить версию на GitHub и настроить обновления.' onAction='OpenUpdates'/>
    </group></tab></tabs></ribbon></customUI>";
  }
  public string StatusText(Office.IRibbonControl control) {return Status.Label();}
  public object StatusImage(Office.IRibbonControl control) {
   string state=Status.Label();
   return IconMaker.Dot(state.StartsWith("MCP: подключён")?System.Drawing.Color.FromArgb(31,193,101):
    state.StartsWith("MCP: ожидание")?System.Drawing.Color.FromArgb(155,164,177):System.Drawing.Color.FromArgb(230,68,68));
  }
  public void RefreshStatus(Office.IRibbonControl control) {
   if(ribbon!=null) ribbon.InvalidateControl("OutlookMcpStatus");
  }
  public void RibbonLoaded(Office.IRibbonUI ui) {
   StopTimer();
   ribbon=ui;
   timer=new System.Windows.Forms.Timer {Interval=2000};
   timer.Tick+=delegate {
    try {
     updates.Tick();
     if(notified!=updates.Available && ribbon!=null){ribbon.InvalidateControl("OutlookMcpUpdates");notified=updates.Available;}
     string next=Status.Label();
     if(next!=label && ribbon!=null) {ribbon.InvalidateControl("OutlookMcpStatus"); label=next;}
    } catch(COMException) {}
   };
   timer.Start();
  }
  void StopTimer() {
   if(timer!=null) {timer.Stop();timer.Dispose();timer=null;}
   ribbon=null;
  }
  Reader reader;
  public void OnConnection(object application,ext_ConnectMode mode,object addin,ref Array custom) {
   reader=new Reader { App=application };
   ((dynamic)addin).Object=reader;
  }
  public void OnDisconnection(ext_DisconnectMode mode,ref Array custom) { StopTimer(); updates.Shutdown(); if(reader!=null) reader.App=null; }
  public void OnBeginShutdown(ref Array custom) { StopTimer(); updates.Shutdown(); if(reader!=null) reader.App=null; }
  public void OnStartupComplete(ref Array custom) {}
  public void OnAddInsUpdate(ref Array custom) {}
 }
}






