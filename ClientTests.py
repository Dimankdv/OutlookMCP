from pathlib import Path
import tempfile,subprocess,json
for arch in ['x64','x86']:
 root=Path('build',arch).resolve()
 with tempfile.TemporaryDirectory(dir='build') as d:
  for kind in ['servers','mcpServers','dsh']:
   f=Path(d,kind).resolve()
   def run(ok=True):
    r=subprocess.run([root/'runtime/python.exe','-I','-B','../clients.py',kind,f],cwd=root/'runtime',capture_output=True)
    assert (r.returncode==0)==ok,(r.stderr,kind)
   run()
   assert 'outlook' in f.read_text()
   f.write_bytes(b'# test\n- id: existing\n  name: foo\n' if kind=='dsh' else b'{"a":1,"'+kind.encode()+b'":{"existing":{"command":"abc"}}}')
   initial=f.read_bytes()
   run()
   assert next(f.parent.glob(kind+'.*.bak')).read_bytes()==initial
   after=f.read_bytes()
   run()
   assert f.read_bytes()==after and b'existing' in after
   if kind=='dsh': assert b'@deepseek-ai/dsh-mcp-client' in after and b'serverName: outlook' in after
   else: assert json.loads(after)[kind]['outlook']['command']==str(root/'OutlookMCP.Host.exe')
   modified=after.replace(b'OutlookMCP.Host.exe',b'other.exe')
   f.write_bytes(modified)
   run(False)
   assert f.read_bytes()==modified
   f.write_bytes(b'{bad}')
   run(False)
   assert f.read_bytes()==b'{bad}'
 print(arch,'fresh, merge, backup, repeat, conflict, invalid OK')
