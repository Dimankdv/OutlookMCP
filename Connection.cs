using System;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;
internal static class Connection {
 internal static string[] Names={"Путь к программе","JSON • mcpServers","JSON • servers","Codex CLI"};
 internal static string Value(int mode){
  if(mode==0)return Engine.Host;
  if(mode==3)return "codex mcp add outlook -- \""+Engine.Host+"\"";
  string exe=new JavaScriptSerializer().Serialize(Engine.Host);
  return "{\r\n  \""+(mode==1?"mcpServers":"servers")+"\": {\r\n    \"outlook\": {\r\n"+
   (mode==2?"      \"type\": \"stdio\",\r\n":"")+"      \"command\": "+exe+",\r\n      \"args\": []\r\n    }\r\n  }\r\n}";
 }
 internal static void Export(string dir){
  File.WriteAllText(Path.Combine(dir,"outlook.mcpServers.json"),Value(1),new UTF8Encoding(false));
  File.WriteAllText(Path.Combine(dir,"outlook.servers.json"),Value(2),new UTF8Encoding(false));
  File.WriteAllText(Path.Combine(dir,"Connection.txt"),
   "OutlookMCP  •  Подключение локального сервера\r\n\r\n"+
   "Откройте классический Outlook в том же сеансе Windows, что и клиент MCP.\r\n"+
   "В клиенте добавьте локальный сервер outlook с транспортом stdio.\r\n"+
   "Укажите полный путь к программе без аргументов и без дополнительных переменных окружения.\r\n\r\n"+
   Value(0)+"\r\n\r\nКлиент сам запускает процесс. Ручной запуск и сетевой адрес не нужны.\r\n"+
   "Если клиент поддерживает JSON, выберите подходящий пример из этой папки.\r\n"+
   "Скопируйте объект outlook в существующий раздел, сохранив другие серверы.\r\n"+
   "Файлы примеров обновляются при переустановке. Изменяйте настройки в клиенте.\r\n\r\n"+
   "Формат mcpServers (например, Claude Desktop)\r\n"+Value(1)+"\r\n\r\n"+
   "Формат servers (например, VS Code mcp.json)\r\n"+Value(2)+"\r\n\r\n"+
   "Дополнительно для Codex CLI\r\n"+Value(3)+"\r\n\r\n"+
   "Проверка — запросите список папок через list_folders. Серый индикатор на ленте означает ожидание, зелёный — активное подключение.\r\n"+
   "Подключайте только доверенные клиенты. Инструменты дают доступ к почте и вложениям, включая сохранение файлов на диск.\r\n"+
   "При удалении уберите вручную добавленные записи в настройках клиентов.\r\n",Encoding.UTF8);
 }
}
