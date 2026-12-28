# Установка OutlookMCP с помощью ИИ-агента

Инструкция для локального агента Windows с доступом к PowerShell. Версия 0.3.8 и новее. Репозиторий — [Dimankdv/OutlookMCP](https://github.com/Dimankdv/OutlookMCP).

## Область установки

Сценарий ниже предназначен для личной установки. Никогда не выбирай общую установку без явной просьбы. До запуска проверь также HKLM\Software\Microsoft\Windows\CurrentVersion\Uninstall\OutlookMCP в обеих разрядностях. Если общая копия уже установлена, не устанавливай поверх неё личную.

Для явно запрошенной установки на весь компьютер нужна версия 0.3.9 или новее. Используй проверку SHA-256 ниже. Вместо личной ветки HKCU проверяй DisplayVersion и InstallLocation в соответствующем разделе HKLM. Закрой Outlook во всех сеансах по согласованию с пользователями. Вместо /install используй /install-all. Предоставь пользователю подтвердить повышение прав. Настройка клиента относится только к текущей учётной записи. Проверь OutlookMCP.Host.exe в InstallLocation. Не удаляй прежнюю установку без согласования.

## До установки

1. Уточни, какой **один** клиент пользователь хочет подключить, если он ещё не назван. Установка даёт клиенту доступ к письмам, общим папкам и вложениям текущего профиля. Убедись, что пользователь разрешил установку и этот доступ. Не подключай все найденные приложения.
2. Убедись, что это Windows с .NET Framework 4.8 и настроенным классическим Outlook x86 или x64. Работай в сеансе пользователя без повышения прав. Новый Outlook, веб-версия, удалённый контейнер и WSL для установки не подходят.
3. Проверь установленную версию в `HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\OutlookMCP` (DisplayVersion). Не понижай версию. Если текущая версия уже подключена к нужному клиенту, перейди к проверке. Для добавления клиента к той же версии можно повторить установку.
4. Перед установкой сохрани изменения и согласуй закрытие Outlook и клиентов, удерживающих OutlookMCP.Host.exe. Если текущий агент сам удерживает сервер, продолжи из отдельного сеанса после штатного отключения. Не завершай процессы принудительно. Не меняй защиту Windows или корпоративные политики.

## Выбор клиента

Передай в установщик идентификатор из таблицы. Для профилей используй фактическое имя папки, без угловых скобок.

| Клиент | Аргумент |
| --- | --- |
| Codex | `codex` |
| Claude Code | `claude` |
| Claude Desktop | `claude-desktop` |
| GitHub Copilot, включая Copilot в VS Code | `copilot` |
| VS Code, конфигурация редактора | `vscode` или `vscode:<ID>` из `%APPDATA%\Code\User\profiles` |
| Kodik | `kodik` |
| Cursor | `cursor` |
| DeepSeek DSH | `dsh:<имя>` из `DSH_HOME\profiles` или `~\.dsh\profiles`. Только при отсутствии профилей доступен общий вариант `dsh` |

Если пользователь просит только установить надстройку, передай один ключ `/install` без клиента. При нестандартном пути проверь [таблицу настроек](README.md#выбор-клиентов-в-мастере). Не выбирай другой профиль автоматически.

## Скачать и проверить

Выполни команды в одном сеансе PowerShell. Используй только стабильный релиз из указанного репозитория. Проверка SHA-256 подтверждает совпадение с файлом на GitHub. Установщик не имеет цифровой подписи. Если ОС запрашивает решение о доверии, оставь его пользователю.

```powershell
$ErrorActionPreference = 'Stop'
$repo = 'Dimankdv/OutlookMCP'
$r = Invoke-RestMethod "https://api.github.com/repos/$repo/releases/latest"
if ($r.draft -or $r.prerelease -or $r.tag_name -cnotmatch '^v(\d+\.\d+\.\d+)$') { throw 'Unexpected release' }
$v = $Matches[1]
if ([version]$v -lt [version]'0.3.8') { throw 'Unsupported release' }
$key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\OutlookMCP'
if ((Test-Path $key) -and ([version](Get-ItemProperty $key).DisplayVersion -gt [version]$v)) { throw 'Downgrade blocked' }
$name = "OutlookMCP-Setup-$v.exe"
$url = "https://github.com/$repo/releases/download/v$v/$name"
$a = @($r.assets | Where-Object { $_.name -ceq $name })
if ($a.Count -ne 1 -or $a[0].browser_download_url -cne $url -or $a[0].digest -notmatch '^sha256:[0-9a-f]{64}$') { throw 'Invalid asset' }
$dir = New-Item -ItemType Directory -Path (Join-Path $env:TEMP ([guid]::NewGuid().ToString()))
$exe = Join-Path $dir.FullName $name
Invoke-WebRequest -UseBasicParsing -Uri $url -OutFile $exe
if ("sha256:$((Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash)" -ne $a[0].digest) { throw 'SHA-256 mismatch' }
```

## Установить

Продолжай только после успешной проверки. Код ниже запрашивает один идентификатор. При выполнении без интерактивного ввода замени строку с Read-Host на присваивание согласованного значения, например `$client = 'copilot'`.

```powershell
$client = Read-Host 'Client ID'
if ($client -notmatch '^(codex|claude|claude-desktop|copilot|kodik|cursor|(?:vscode|dsh)(?::[^"\\/\r\n]+)?)$') { throw 'Invalid client' }
if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) { throw 'Close Outlook first' }
$check = Start-Process -FilePath $exe -ArgumentList '/verify' -PassThru -Wait
if ($check.ExitCode -ne 0) { throw 'Payload verification failed' }
$result = Start-Process -FilePath $exe -ArgumentList @('/install', ('"' + $client + '"')) -PassThru -Wait
if ($result.ExitCode -ne 0) { throw "Setup exit code $($result.ExitCode)" }
if ((Get-ItemProperty $key).DisplayVersion -ne $v) { throw 'Version mismatch' }
```

| Код | Действие |
| --- | --- |
| 0 | Операция завершена. Для `/verify` это только проверка, без установки. |
| 2 | Проверь совместимость Outlook, занятые файлы и разрешения. При необходимости открой графический мастер для диагностики. |
| 3 | Проверь идентификатор, обнаружение клиента и наличие плагина DSH. |
| 4 | В Codex есть конфликтующая запись. Не заменяй её без решения пользователя. |
| 5 | Надстройка установлена, подключение не завершено. Проверь конфликт имени, формат и права на файл. Не перезаписывай настройки целиком. |

## Перенос старого подключения

С версии 0.3.10 явный выбор клиента также разрешает мастеру обновить стандартную старую команду OutlookMCP. Перед запуском проверь, что пользователь хочет перенести именно это подключение. Для Codex используй `/install codex` с учётом выбранной области установки. После переноса сравни путь через `codex mcp get outlook --json`, не выводя переменные окружения. Если сервер уже запущен, сообщи о необходимости перезапуска клиента. Сохрани резервную копию рядом с конфигурацией.

## Проверить результат

Убедись, что существует `%LOCALAPPDATA%\Programs\OutlookMCP\OutlookMCP.Host.exe`. Проверь запись `outlook` в выбранном клиенте, абсолютный путь к этому EXE, локальный stdio и отсутствие аргументов. Не выводи полный конфиг, токены или резервные копии.

Открой классический Outlook, перезагрузи список MCP-серверов или перезапусти клиент. Проверь наличие инструментов `list_folders` и `get_message` через `tools/list`. Для проверки установки не читай почту. Если перезапуск текущего агента невозможен, сообщи об этом пользователю. Укажи версию, выбранный профиль и какие проверки действительно выполнены.
