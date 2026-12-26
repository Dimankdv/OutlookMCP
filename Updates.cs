using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Drawing;
using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Security.Cryptography;
using System.Windows.Forms;
using System.Web.Script.Serialization;
using Microsoft.Win32;

namespace OutlookMCP {
 internal sealed class Release {
  internal const string Api="https://api.github.com/repos/Dimankdv/OutlookMCP/releases/latest";
  internal const string Site="https://github.com/Dimankdv/OutlookMCP/releases/";
  internal static readonly Version Current=new Version(typeof(Release).Assembly.GetName().Version.ToString(3));
  internal Version Number;
  internal string Url,Hash;
  internal long Size;
  public sealed class Metadata {
   public string tag_name {get;set;}
   public bool? draft {get;set;}
   public bool? prerelease {get;set;}
   public Asset[] assets {get;set;}
  }
  public sealed class Asset {
   public string name {get;set;}
   public string browser_download_url {get;set;}
   public string digest {get;set;}
   public long size {get;set;}
  }
  internal static Release Parse(string json,Version current){
   var r=new JavaScriptSerializer().Deserialize<Metadata>(json);
   Version version;
   if(r==null || r.draft!=false || r.prerelease!=false || !Regex.IsMatch(r.tag_name??"",@"\Av[0-9]+\.[0-9]+\.[0-9]+\z")
      || !Version.TryParse(r.tag_name.Substring(1),out version) || r.tag_name!="v"+version)
    throw new InvalidDataException("Неверные данные релиза GitHub.");
   if(version<=current)return null;
   string file="OutlookMCP-Setup-"+version+".exe";
   string url=Site+"download/"+r.tag_name+"/"+file;
   foreach(var a in r.assets??new Asset[0]){
    if(a.name==file && a.browser_download_url==url && a.size>0 && a.size<=104857600 &&
       Regex.IsMatch(a.digest??"",@"\Asha256:[0-9a-fA-F]{64}\z"))
     return new Release {Number=version,Url=url,Hash=a.digest.Substring(7),Size=a.size};
   }
   throw new InvalidDataException("Нет подходящего EXE с контрольной суммой SHA-256.");
  }
  static void Fetch(string address,Stream dest,long max,bool asset){
   Uri uri=new Uri(address);
   var clock=Stopwatch.StartNew();
   for(int hop=0;hop<4;hop++){
    if(uri.Scheme!="https" || !uri.IsDefaultPort || uri.UserInfo!="" ||
       (hop==0 ? uri.Host!=(asset?"github.com":"api.github.com") :
        !asset || (uri.Host!="release-assets.githubusercontent.com" && uri.Host!="objects.githubusercontent.com")))
     throw new InvalidDataException("Неожиданный адрес загрузки.");
    using(var handler=new HttpClientHandler {AllowAutoRedirect=false,SslProtocols=System.Security.Authentication.SslProtocols.Tls12})
    using(var client=new HttpClient(handler){Timeout=TimeSpan.FromSeconds(20)}){
    client.DefaultRequestHeaders.UserAgent.ParseAdd("OutlookMCP/"+Current);
    client.DefaultRequestHeaders.Accept.ParseAdd(asset?"application/octet-stream":"application/vnd.github+json");
    using(var res=client.GetAsync(uri,HttpCompletionOption.ResponseHeadersRead).GetAwaiter().GetResult()){
     if((int)res.StatusCode>=300 && (int)res.StatusCode<400 && res.Headers.Location!=null){
      uri=new Uri(uri,res.Headers.Location);continue;
     }
     if(res.StatusCode!=HttpStatusCode.OK || res.Content.Headers.ContentLength>max)throw new InvalidDataException("Неверный ответ GitHub.");
     using(var input=res.Content.ReadAsStreamAsync().GetAwaiter().GetResult()){
      if(input.CanTimeout)input.ReadTimeout=20000;
      byte[] buf=new byte[65536];int n;
      while((n=input.Read(buf,0,buf.Length))>0){
       if(clock.Elapsed.TotalSeconds>120 || dest.Length+n>max)throw new InvalidDataException("Превышено время или размер загрузки.");
       dest.Write(buf,0,n);
      }
     }
     return;
    }
   }
   }
   throw new InvalidDataException("Слишком много перенаправлений.");
  }
  internal static Release Check(Version current){
   using(var data=new MemoryStream()){
    Fetch(Api,data,2097152,false);
    return Parse(Encoding.UTF8.GetString(data.ToArray()),current);
   }
  }
  internal void Verify(Stream stream){
   stream.Position=0;
   using(var sha=SHA256.Create()){
    if(stream.Length!=Size || !String.Equals(Hash,BitConverter.ToString(sha.ComputeHash(stream)).Replace("-",""),StringComparison.OrdinalIgnoreCase))
     throw new InvalidDataException("Контрольная сумма установщика не совпадает. Запуск отменён.");
   }
  }
  [System.Runtime.InteropServices.DllImport("kernel32.dll",CharSet=System.Runtime.InteropServices.CharSet.Unicode)]
  static extern bool WritePrivateProfileString(string section,string key,string value,string path);
  internal string Download(){
   string folder=Path.Combine(Path.GetTempPath(),"OutlookMCP-"+Guid.NewGuid().ToString("N"));
   Directory.CreateDirectory(folder);
   string file=Path.Combine(folder,"OutlookMCP-Setup-"+Number+".exe");
   try{
    using(var stream=new FileStream(file,FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None)){
     Fetch(Url,stream,Size,true);Verify(stream);
    }
    if(!WritePrivateProfileString("ZoneTransfer","ZoneId","3",file+":Zone.Identifier"))throw new IOException("Не удалось отметить источник файла.");
    return file;
   }catch{File.Delete(file);throw;}
  }
 }

 internal sealed class UpdateController {
  const string Key=@"HKEY_CURRENT_USER\Software\OutlookMCP\Updates";
  DateTime next=DateTime.UtcNow.AddSeconds(15);
  bool enabled=true,checkedBefore;
  Task<Release> checking;
  Task<string> download;
  Release available;
  string status="Проверка ещё не выполнялась.";
  ThemedWindow window;
  Label summary;
  bool failed;
  ThemedWindow.ActionButton retry,install;
  Label detail;
  internal bool Available {get{return available!=null;}}
  internal string Tip {get{return Available?"Доступна версия "+available.Number:"Обновления OutlookMCP";}}
  internal static bool AutoEnabled(object value){return value==null || Convert.ToInt32(value)!=0;}
  internal UpdateController(){
   try{
    enabled=AutoEnabled(Registry.GetValue(Key,"Enabled",null));
    DateTime last=new DateTime(Convert.ToInt64(Registry.GetValue(Key,"LastUtc",0)),DateTimeKind.Utc);
    if(last<=DateTime.UtcNow && last.AddDays(1)>next){
     checkedBefore=true;
     next=last.AddDays(1);
     string newer=Registry.GetValue(Key,"NewVersion","") as string;
     Version v;
     if(Version.TryParse(newer,out v) && v>Release.Current){next=DateTime.UtcNow.AddSeconds(10);checkedBefore=false;}
     status="Последняя успешная проверка — "+last.ToLocalTime().ToString("g");
    }
   }catch(Exception){}
  }
  void Start(){
   if(checking!=null || download!=null)return;
   failed=false;status="Ищем последний стабильный выпуск OutlookMCP.";available=null;
   checking=Task.Run(()=>Release.Check(Release.Current));
   Render();
  }
  void Render(){
   if(window==null || window.IsDisposed)return;
   bool running=checking!=null || download!=null;
   window.Status(running?"В процессе":failed?"Ошибка":Available?"Новая версия":checkedBefore?"✓   Актуально":"Ожидание",
    failed?"Red":running?"Amber":"Accent");
   summary.Text=running?(checking!=null?"Проверяем GitHub":"Загружаем установщик"):failed?(Available?"Ошибка загрузки":"Ошибка проверки"):Available?"Доступна версия "+available.Number:checkedBefore?"Обновлений нет":"Проверка обновлений";
   detail.Text=status;
   retry.Primary=!Available;
   install.Primary=Available;
   retry.Invalidate();install.Invalidate();
   retry.Enabled=checking==null && download==null;
   install.Enabled=retry.Enabled && Available;
  }
  internal void Tick(){
   if(download!=null && download.IsCompleted){
    var job=download;download=null;
    try{
     string path=job.GetAwaiter().GetResult();
     using(var locked=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read)){
      available.Verify(locked);
      Process.Start(new ProcessStartInfo(path){UseShellExecute=true,WorkingDirectory=Path.GetDirectoryName(path)});
     }
     status="Мастер запущен. Сохраните работу и закройте Outlook и клиенты MCP.";
     if(window!=null)window.Close();
    }catch(Exception ex){failed=true;status=ex.Message;}
    Render();return;
   }
   if(checking!=null && checking.IsCompleted){
    checkedBefore=true;
    var job=checking;checking=null;
    try{
     available=job.GetAwaiter().GetResult();
     next=DateTime.UtcNow.AddDays(1);
     status=Available?"Установщик без цифровой подписи. Перед запуском проверим SHA-256 по данным GitHub.":"Последняя успешная проверка — "+DateTime.Now.ToString("g");
     try{
      Registry.SetValue(Key,"LastUtc",DateTime.UtcNow.Ticks,RegistryValueKind.QWord);
      Registry.SetValue(Key,"NewVersion",Available?available.Number.ToString():"");
     }catch(Exception){}
    }catch(Exception ex){failed=true;status=ex.Message;next=DateTime.UtcNow.AddHours(1);}
    Render();
   }
   if(enabled && DateTime.UtcNow>=next && checking==null && download==null)Start();
  }
  internal void Show(){
   if(window!=null && !window.IsDisposed){window.Activate();return;}
   window=new ThemedWindow(604,404,"v"+Release.Current+"  /  Обновления",""){
    Text="Обновления OutlookMCP",MinimizeBox=false,ShowIcon=false};
   var card=window.Card(window,24,87,556,157);
   summary=window.Caption(card,16,6,520,39,"",14,"Violet",true);
   detail=window.Caption(card,16,47,520,60,"",10.5f,"Ink");
   detail.AutoEllipsis=true;
   window.Rule(card,110,556);
   window.Caption(card,16,114,307,37,"Dimankdv/OutlookMCP",10.5f,"Muted",false,true);
   var link=window.ButtonAt(card,355,118,185,31,"Релизы на GitHub  ↗");
   link.Click+=delegate{try{Process.Start(new ProcessStartInfo(Release.Site){UseShellExecute=true});}catch(Exception ex){detail.Text=ex.Message;}};
   var settings=window.Card(window,24,254,556,74);
   var auto=window.Option(settings,15,4,526,37,"Проверять обновления раз в сутки");
   auto.Checked=enabled;
   window.Caption(settings,50,37,496,28,"Скачивание и запуск — только с вашего согласия.",10,"Muted");
   auto.CheckedChanged+=delegate{enabled=auto.Checked;try{Registry.SetValue(Key,"Enabled",enabled?1:0);}catch(Exception){detail.Text="Не удалось сохранить настройку."; }};
   retry=window.ButtonAt(window,24,346,216,38,"Проверить сейчас");
   retry.Click+=delegate{Start();};
   install=window.ButtonAt(window,252,346,328,38,"Скачать и запустить мастер");
   install.Click+=delegate{
    if(!Available || download!=null || checking!=null)return;
    if(MessageBox.Show(window,"Скачать и запустить неподписанный установщик "+available.Number+" из Dimankdv/OutlookMCP на GitHub? Для установки потребуется закрыть Outlook и клиенты MCP.","OutlookMCP",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
    failed=false;status="Проверим размер файла и контрольную сумму SHA-256.";
    download=Task.Run(()=>available.Download());Render();
   };
   window.Ready();
   window.FormClosing+=delegate(object sender,FormClosingEventArgs e){if(download!=null && e.CloseReason==CloseReason.UserClosing)e.Cancel=true;};
   Render();window.Show();
   if(enabled && !checkedBefore && checking==null)Start();
  }
  internal void Shutdown(){
   if(window!=null && !window.IsDisposed)window.Dispose();
  }
 }
}
