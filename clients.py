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


# Mask comments without moving offsets, then insert only the new member.
TOKEN = re.compile(r'"(?:\\.|[^"\\])*"|//[^\r\n]*|/\*.*?\*/', re.S)


def parse(text):
    clean = TOKEN.sub(lambda m: m[0] if m[0][0] == '"' else ' ' * len(m[0]), text)
    if re.search(r'[\[{]\s*,', TOKEN.sub('""', clean)):
        raise ValueError("Unexpected comma")
    clean = re.sub(r'"(?:\\.|[^"\\])*"|,(?=\s*[\]}])',
                   lambda m: ' ' if m[0] == ',' else m[0], clean)
    data = json.loads(clean, object_pairs_hook=unique)
    if not isinstance(data, dict):
        raise ValueError("Invalid root")
    return data, clean


def matching(item, host, kind):
    return (isinstance(item, dict) and item.get("type", "stdio") in (("stdio", "local") if kind=="copilot" else ("stdio",))
            and not any(k in item for k in ("url", "httpUrl"))
            and item.get("args", []) == [] and item.get("enabled", True) is True
            and item.get("disabled", False) is False
            and isinstance(item.get("command"), str)
            and Path(item["command"]) == Path(host))


def legacy(command):
    if not isinstance(command, str):
        return False
    path = Path(command)
    return (path.is_absolute() and ".." not in path.parts
            and path.parent.name.lower() == "bin"
            and path.parent.parent.name.lower() in ("mcp", "outlookmcp")
            and path.name.lower() in ("outlookmcp.03.exe", "outlookmcp.exe"))


def migrate_codex(text, host):
    import tomllib
    data = tomllib.loads(text)
    item = data["mcp_servers"]["outlook"]
    old = item.get("command")
    if not matching(item, host, "codex") and not (legacy(old) and matching(item, old, "codex")):
        raise ValueError("Unexpected Codex command")
    if Path(old) == Path(host):
        return text
    # Change only a standalone command string. Reparse the whole document
    # to reject other servers, examples inside strings and ambiguous edits.
    item["command"] = host
    for m in re.finditer(r"""(?m)^[ \t]*command[ \t]*=[ \t]*('([^'\r\n]*)'|"(?:\\.|[^"\\\r\n])*")""", text):
        if tomllib.loads("v="+m[1])["v"] != old:
            continue
        result = text[:m.start(1)] + json.dumps(host, ensure_ascii=False) + text[m.end(1):]
        if tomllib.loads(result) == data:
            return result
    raise ValueError("Unsupported Codex layout")


def update(text, kind, host):
    if kind == "codex":
        return migrate_codex(text, host)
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
        normalized = text.replace("\r\n", "\n")
        if (normalized.endswith(entry) or entry + "- " in normalized) and normalized.count("mcp-outlook") == 1:
            return text
        # Only migrate an exact block emitted by this installer.
        if normalized.count("mcp-outlook") == 1 and normalized.count("serverName: outlook") == 1:
            before, after = entry.split(json.dumps(host, ensure_ascii=False))
            for newline in ("\r\n", "\n"):
                pattern = ("(?m)^" + re.escape(before.replace("\n", newline))
                           + r'(".*?")' + re.escape(after.replace("\n", newline)) + r'(?=- |\Z)')
                match = re.search(pattern, text)
                if match and legacy(json.loads(match[1])):
                    return text[:match.start(1)] + json.dumps(host, ensure_ascii=False) + text[match.end(1):]
        if re.search(r"(?i)mcp-outlook|serverName['\"]?\s*:\s*['\"]?outlook\b", active):
            raise ValueError("Existing server")
        return text + ("" if not text or text.endswith("\n") else "\n") + entry
    if kind not in ("servers", "mcpServers", "copilot", "claude"):
        raise ValueError("Unknown format")
    key = kind if kind == "servers" else "mcpServers"
    text = text or "{}"
    data, clean = parse(text)
    servers = data.get(key, {})
    if not isinstance(servers, dict):
        raise ValueError("Invalid server list")
    if "outlook" in servers:
        if matching(servers["outlook"], host, kind):
            return text
        item = servers["outlook"]
        old = item.get("command") if isinstance(item, dict) else None
        if legacy(old) and matching(item, old, kind):
            item["command"] = host
            for match in TOKEN.finditer(clean):
                if json.loads(match[0]) != old:
                    continue
                result = text[:match.start()] + json.dumps(host, ensure_ascii=False) + text[match.end():]
                if parse(result)[0] == data:
                    return result
        raise ValueError("Existing server")
    if kind == "claude":
        return None  # The CLI owns writes to .claude.json.
    item = {"command": host, "args": []}
    if kind in ("servers", "copilot"):
        item["type"] = "stdio"
    if kind == "copilot":
        item["tools"] = ["*"]
    pos = clean.index("{") + 1
    member = {key: {"outlook": item}}
    existing = data
    if key in data:
        # Locate the top-level property, even if a nested object has the same key.
        decoder = json.JSONDecoder()
        while True:
            pos = re.compile(r"[\s,]*").match(clean, pos).end()
            name, pos = decoder.raw_decode(clean, pos)
            pos = re.compile(r"\s*:\s*").match(clean, pos).end()
            if name == key:
                pos += 1
                break
            _, pos = decoder.raw_decode(clean, pos)
        member = {"outlook": item}
        existing = servers
    block = json.dumps(member, ensure_ascii=False, indent=2)[1:-1].rstrip()
    if key in data:
        block = block.replace("\n", "\n  ")
    result = text[:pos] + block + ("," if existing else "") + "\n" + text[pos:]
    data.setdefault(key, {})["outlook"] = item
    if parse(result)[0] != data:
        raise ValueError("Merge failed")
    return result


def install(path, kind, host):
    if kind == "claude":
        text = path.read_text("utf-8-sig") if path.exists() else ""
        check = update(text, kind, host)
        if check is None or check == text:
            print("new" if check is None else "same")
            return
    if kind == "dsh" and path.parent.parent.name == "profiles":
        shared = path.parents[2] / "cordis.patch.yml"
        if shared.exists():
            common = shared.read_text("utf-8-sig")
            if re.search(r"(?i)mcp-outlook|serverName['\"]?\s*:\s*['\"]?outlook\b", common):
                raise ValueError("Check home patch")
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.is_symlink() or any(p.is_symlink() or getattr(p, "is_junction", lambda: False)() for p in path.parents):
        raise ValueError("Indirect path")
    original = path.read_bytes() if path.exists() else None
    text = (original or b"").decode("utf-8-sig")
    result = update(text, kind, host)
    if result is None:
        raise ValueError("Server disappeared")
    if result == text:
        return
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as out:
        tmp = Path(out.name)
    try:
        tmp.write_bytes(result.encode("utf-8-sig" if (original or b"").startswith(b"\xef\xbb\xbf") else "utf-8"))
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
        if kind in ("claude", "codex"):
            print("same")
    finally:
        tmp.unlink(missing_ok=True)


if __name__ == "__main__":
    try:
        install(Path(sys.argv[2]), sys.argv[1], str(Path(__file__).with_name("OutlookMCP.Host.exe")))
    except Exception:
        sys.exit("Configuration was not updated.")
