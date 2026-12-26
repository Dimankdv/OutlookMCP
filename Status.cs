using System;
using System.IO.MemoryMappedFiles;
using System.Threading;

internal static class Status {
 const string OnlineName=@"Local\OutlookMCP.03.Initialized";
 static EventWaitHandle online;
 static MemoryMappedFile shared;
 static MemoryMappedViewAccessor view;
 static void Open() {
  if(view!=null) return;
  shared=MemoryMappedFile.CreateOrOpen(@"Local\OutlookMCP.03.LastCall",8);
  view=shared.CreateViewAccessor();
 }
 internal static void Record(bool init) {
  try {
   if(init && online==null) online=new EventWaitHandle(true,EventResetMode.ManualReset,OnlineName);
   Open();
   if(!init) view.Write(0,DateTime.UtcNow.Ticks);
  } catch(Exception) {}
 }
 internal static string Label() {
  try {
   Open();
   EventWaitHandle handle;
   bool connected=EventWaitHandle.TryOpenExisting(OnlineName,out handle);
   if(connected) handle.Dispose();
   long ticks=view.ReadInt64(0);
   string last=ticks==0?"":new DateTime(ticks,DateTimeKind.Utc).ToLocalTime().ToString("dd.MM HH:mm:ss");
   return (connected?"MCP: подключён":"MCP: ожидание")+(last==""?"":"   ·   Запрос "+last);
  } catch(Exception) {return "MCP: нет данных";}
 }
}
