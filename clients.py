"""Add an explicitly selected local stdio server. Do not execute user configuration."""
import json
from pathlib import Path
import re
import sys
import tempfile


def unique(items):
    result = dict(items)
    if len(result) != len(items):
        raise ValueError("Duplicate key")
    return result


def update(text, kind, host):
    if kind == "dsh":
        # Preserve Cordis tags and expressions literally. Accept block-list patches only.
        active = "\n".join(line for line in text.splitlines()
                           if line.strip() and not line.lstrip().startswith("#"))
        if re.search(r"(?m)^(?:---|\.\.\.|%)", active):
            raise ValueError("Unsupported document")
        if active.strip() == "[]":
            text = re.sub(r"(?m)^[ \t]*\[\][ \t]*\r?$", "", text)
        elif active and not active.startswith("- "):
            raise ValueError("Unsupported patch")
        entry = ("- insert:\n"
                 "    - id: mcp-outlook\n"
                 "      name: '@deepseek-ai/dsh-mcp-client'\n"
                 "      config:\n"
                 "        serverName: outlook\n"
                 "        transport: stdio\n"
                 "        command: " + json.dumps(host, ensure_ascii=False) + "\n"
                 "        args: []\n")
        if entry in text.replace("\r\n", "\n"):
            return text
        if re.search(r"(?i)mcp-outlook|serverName['\"]?\s*:\s*['\"]?outlook\b", active):
            raise ValueError("Existing server")
        return text + ("" if not text or text.endswith("\n") else "\n") + entry
    if kind not in ("servers", "mcpServers"):
        raise ValueError("Unknown format")
    data = json.loads(text or "{}", object_pairs_hook=unique)
    servers = data.setdefault(kind, {})
    if not isinstance(servers, dict):
        raise ValueError("Invalid server list")
    if "outlook" in servers:
        if servers["outlook"].get("command") == host:
            return text
        raise ValueError("Existing server")
    servers["outlook"] = {"command": host, "args": []}
    if kind == "servers":
        servers["outlook"]["type"] = "stdio"
    return json.dumps(data, ensure_ascii=False, indent=2, allow_nan=False) + "\n"


def install(path, kind, host):
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.is_symlink() or any(p.is_symlink() or getattr(p, "is_junction", lambda: False)() for p in path.parents):
        raise ValueError("Indirect path")
    original = path.read_bytes() if path.exists() else None
    text = (original or b"").decode("utf-8-sig")
    result = update(text, kind, host)
    if result == text:
        return
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as out:
        tmp = Path(out.name)
    try:
        tmp.write_bytes(result.encode("utf-8"))
        if original is None:
            tmp.rename(path)  # Windows refuses to overwrite a concurrently created file.
        else:
            if path.read_bytes() != original:
                raise ValueError("Changed concurrently")
            # ReplaceFile preserves the existing DACL and keeps a rollback copy.
            import ctypes
            backup = str(path) + ".outlookmcp-" + tmp.name + ".bak"
            if not ctypes.windll.kernel32.ReplaceFileW(str(path), str(tmp), backup, 0, None, None):
                raise ctypes.WinError()
    finally:
        tmp.unlink(missing_ok=True)


if __name__ == "__main__":
    try:
        install(Path(sys.argv[2]), sys.argv[1], str(Path(__file__).with_name("OutlookMCP.Host.exe")))
    except Exception:
        sys.exit("Configuration was not updated.")
