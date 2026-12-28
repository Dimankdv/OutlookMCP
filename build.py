"""Build the universal OutlookMCP installer on Windows with Python 3.10+."""
from pathlib import Path
import hashlib, os, subprocess, zipfile, shutil, sys
source = Path(__file__).resolve().parent
output = source / "build"
output.mkdir(exist_ok=True)
os.chdir(output)
csc = Path(os.environ["WINDIR"]) / "Microsoft.NET/Framework/v4.0.30319/csc.exe"
deps = [
    "https://www.python.org/ftp/python/3.13.12/python-3.13.12-embed-win32.zip",
    "https://www.python.org/ftp/python/3.13.12/python-3.13.12-embed-amd64.zip",
    "https://files.pythonhosted.org/packages/3f/4b/77e8ad4ac42c9d93600f40541a50e9feb3a61d2bbee2d76f659346072051/pypdf-6.21.4-py3-none-any.whl"
]
hashes = [
    "51ec4c741212f9488d678033bd2c8a67fc27cf7d36abffee7cb9f4481c9fb52b",
    "76f238f606250c87c6beac75dccd35ee99070a13490555936abb6cb64ecce3d0",
    "33e4fb41ca352810eb4e9838aa0d82d6888a5f8bf682f43e99cce5faa666255c"
]
archives = []
for url, digest in zip(deps, hashes):
    dest = Path(url.split("/")[-1])
    if not dest.exists():
        subprocess.run(["curl.exe", "-q", "--fail", "--show-error", "-o", dest, url], check=True)
    if hashlib.sha256(dest.read_bytes()).hexdigest() != digest:
        raise ValueError(f"Checksum mismatch: {dest}")
    archives.append(dest)

def compile_cs(out, files, arch="anycpu", kind="exe", flags=()):
    subprocess.run([csc, "/nologo", "/codepage:65001", "/optimize+", "/platform:"+arch,
        *(["/resource:preview.png,OutlookMCP.Logo.png"] if "Theme.cs" in files else []),
        *([ "/win32icon:OutlookMCP.ico" ] if kind=="winexe" or out.name=="OutlookMCP.Host.exe" else []), "/target:"+kind, "/out:"+str(out), "/r:System.Drawing.dll", "/r:System.Windows.Forms.dll",
        "/r:System.Web.Extensions.dll", "/r:System.IO.Compression.dll", "/r:System.Net.Http.dll", *flags,
        *[source/f if f!="Manifest.cs" else output/f for f in files]], check=True)

compile_cs(output/"IconBuilder.exe", ["IconBuilder.cs"])
subprocess.run([output/"IconBuilder.exe"],check=True)
arches = ["x86","x64"]
names = {"Connection.txt","outlook.mcpServers.json","outlook.servers.json","Uninstall.exe"}
for arch, archive in zip(arches, archives):
    folder = Path(arch)
    rt = folder / "runtime"
    rt.mkdir(parents=True,exist_ok=True)
    with zipfile.ZipFile(archive) as z:
        z_names = [n for n in z.namelist() if n not in ("pythonw.exe","python.cat")]
        for name in z_names:
            if name not in ("pythonw.exe","python.cat"):
                z.extract(name,rt)
    with zipfile.ZipFile(archives[2]) as wheel, zipfile.ZipFile(rt/"packages.zip","w",zipfile.ZIP_DEFLATED) as z:
        for name in wheel.namelist():
            if name.startswith("pypdf/") and name.endswith(".py"):
                z.writestr(name,wheel.read(name))
            if name.endswith("/licenses/LICENSE"):
                (rt/"LICENSE-pypdf.txt").write_bytes(wheel.read(name))
    (rt/"python313._pth").write_text("python313.zip\npackages.zip\n.\n",encoding="ascii")
    shutil.copyfile(source/"extract.py",folder/"extract.py")
    shutil.copyfile(source/"clients.py",folder/"clients.py")
    common = ["Version.cs","Status.cs","Rules.cs"]
    compile_cs(folder/"OutlookMCP.dll",common+["Addin.cs","Updates.cs","Theme.cs"],arch,"library",[
        r"/link:C:\Windows\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll",
        r"/link:C:\Windows\assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\Extensibility.dll"])
    compile_cs(folder/"OutlookMCP.Host.exe",common+["Bridge.cs","Attachments.cs"],arch)
    names.update(["OutlookMCP.dll","OutlookMCP.Host.exe","extract.py","clients.py"])
    names.update("runtime/"+n for n in z_names)
    names.update(["runtime/packages.zip","runtime/LICENSE-pypdf.txt"])

Path("Manifest.cs").write_text("class Manifest { public static string[] Paths={"+",".join('"'+x+'"' for x in sorted(names))+"};}")
wizard = ["Setup.cs","Version.cs","Manifest.cs","Detect.cs","Connection.cs","Clients.cs","Theme.cs","Wizard.cs"]
resources = []
for arch in arches:
    folder=Path(arch)
    compile_cs(folder/"Uninstall.exe",wizard,arch,"winexe",["/define:REMOVE"])
    with zipfile.ZipFile(arch+".zip","w",zipfile.ZIP_DEFLATED) as z:
        for name in sorted(names):
            if (folder/name).is_file():
                z.write(folder/name,name)
    resources.append("/resource:"+arch+".zip,Payload"+arch)
exe = output/"OutlookMCP-Setup-0.3.10.exe"
compile_cs(exe,wizard,kind="winexe",flags=resources)
subprocess.run([exe,"/verify"],check=True,timeout=90)
print(exe,hashlib.sha256(exe.read_bytes()).hexdigest())
compile_cs(output/"UpdateTests.exe",wizard[:-1]+["Updates.cs","UpdateTests.cs"])
subprocess.run([output/"UpdateTests.exe"],check=True)

subprocess.run([sys.executable,"ClientTests.py"],cwd=source,check=True)
