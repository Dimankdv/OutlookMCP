from pathlib import Path
import tempfile,subprocess,json
for arch in ['x64','x86']:
 root=Path('build',arch).resolve()
 with tempfile.TemporaryDirectory(dir='build') as d:
  for kind in ['servers','mcpServers','dsh','copilot']:
   f=Path(d,kind).resolve()
   key = 'mcpServers' if kind == 'copilot' else kind
   def run(ok=True):
    r=subprocess.run([root/'runtime/python.exe','-I','-B','../clients.py',kind,f],cwd=root/'runtime',capture_output=True)
    assert (r.returncode==0)==ok,(r.stderr,kind)
   run()
   assert 'outlook' in f.read_text()
   f.write_bytes(b'# test\n- id: existing\n  name: foo\n' if kind=='dsh' else b'{"a":1,"'+key.encode()+b'":{"existing":{"command":"abc"}}}')
   initial=f.read_bytes()
   run()
   assert next(f.parent.glob(kind+'.*.bak')).read_bytes()==initial
   after=f.read_bytes()
   run()
   assert f.read_bytes()==after and b'existing' in after
   if kind=='dsh': assert b'@deepseek-ai/dsh-mcp-client' in after and b'serverName: outlook' in after
   else: assert json.loads(after)[key]['outlook']['command']==str(root/'OutlookMCP.Host.exe')
   modified=after.replace(b'OutlookMCP.Host.exe',b'other.exe')
   f.write_bytes(modified)
   run(False)
   assert f.read_bytes()==modified
   f.write_bytes(b'{bad}')
   run(False)
   assert f.read_bytes()==b'{bad}'
 print(arch,'fresh, merge, backup, repeat, conflict, invalid OK')

from clients import update, parse
host = r"C:\Тест программы\OutlookMCP.Host.exe"
for kind in ("servers","mcpServers","copilot"):
 key = "servers" if kind=="servers" else "mcpServers"
 original = '/*keep*/{"sub":{"KEY":{}}, "url":"https://a//b,}", "KEY":{// note\n "old": {},},}'.replace("KEY",key)
 new = update(original,kind,host)
 assert "// note" in new and "/*keep*/" in new
 data = parse(new)[0]
 assert data["sub"][key] == {} and data[key]["old"] == {}
 assert data["url"]=="https://a//b,}" and data[key]["outlook"]["command"]==host
 assert update(new,kind,host)==new
 if kind=="copilot": assert data[key]["outlook"]["tools"]==["*"]
 for wrong in ({"type":"http"},{"args":["--test"]},{"disabled":True},{"enabled":False}):
  bad = json.dumps({key:{"outlook":{"command":host,**wrong}}})
  try: update(bad,kind,host)
  except ValueError: pass
  else: raise AssertionError(wrong)
assert update("{}","claude",host) is None
existing=update("{}","mcpServers",host)
assert update(existing,"claude",host)==existing
for bad in ('{,}', '{"a":1,"a":2}', '{"servers":[]}', '/*missing'):
 try: update(bad,"servers",host)
 except ValueError: pass
 else: raise AssertionError(bad)
print("JSONC, nested keys, Claude, Copilot, conflict checks OK")

old=r"C:\Старый проект\outlook\MCP\bin\OutlookMCP.03.exe"
for arch in ("x64","x86"):
 root=Path("build",arch).resolve()
 expected=str(root/"OutlookMCP.Host.exe")
 with tempfile.TemporaryDirectory(dir="build") as d:
  for kind in ("codex","servers","mcpServers","claude","copilot","dsh"):
   f=Path(d,kind).resolve()
   if kind=="codex":
    source=("[mcp_servers.other]\ncommand = '"+old+"'\n[mcp_servers.outlook]\ncommand = '"+old+
            "' # keep\nstartup_timeout_sec = 20\n[mcp_servers.outlook.env]\nTEST='value'\n")
   elif kind=="dsh":
    source=update("# keep\n",kind,old)
   else:
    key="servers" if kind=="servers" else "mcpServers"
    source='// keep\n'+json.dumps({key:{"other":{"command":old},"outlook":{"command":old,"args":[],"env":{"TEST":"value"}}}},ensure_ascii=False)
   before=source.replace("\n","\r\n").encode()
   f.write_bytes(before)
   def invoke():
    return subprocess.run([root/"runtime/python.exe","-I","-B","../clients.py",kind,f],cwd=root/"runtime",capture_output=True)
   assert invoke().returncode==0,kind
   after=f.read_bytes()
   assert after!=before and b"keep" in after and b"OutlookMCP.Host.exe" in after
   if kind=="codex":
    assert after==source.replace("'"+old+"' # keep",json.dumps(expected,ensure_ascii=False)+" # keep").replace("\n","\r\n").encode()
   else:
    assert after==update(source,kind,expected).replace("\n","\r\n").encode()
   assert next(f.parent.glob(kind+".*.bak")).read_bytes()==before
   assert invoke().returncode==0 and f.read_bytes()==after
   assert len(list(f.parent.glob(kind+".*.bak")))==1
   bad=before.replace(b"OutlookMCP.03.exe",b"unrelated.exe")
   f.write_bytes(bad)
   assert invoke().returncode!=0 and f.read_bytes()==bad
  f=Path(d,"codex").resolve()
  kind="codex"
  for extra in ('enabled=false','args=["x"]','url="https://example.com"'):
   bad=("[mcp_servers.outlook]\ncommand='"+old+"'\n"+extra).encode()
   f.write_bytes(bad)
   assert invoke().returncode!=0 and f.read_bytes()==bad
 print(arch,"legacy migration, backups, conflicts OK")
