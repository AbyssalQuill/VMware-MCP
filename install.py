# -*- coding: utf-8 -*-
"""把本 MCP 注册到各客户端。用法: python install.py [claude-code|claude-desktop|cursor|windsurf|cline|all|--print]

只合并 'vmware' 一个条目，其余配置原样保留；改前先备份成 .bak；目录不存在的客户端会跳过。
"""
import json, os, shutil, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
ENTRY = {"command": sys.executable, "args": [os.path.join(HERE, "server.py")]}
H = os.path.expanduser("~"); A = os.environ.get("APPDATA", "")
TARGETS = {
    "claude-code": (os.path.join(H, ".claude.json"), "mcpServers"),
    "claude-desktop": (os.path.join(A, "Claude", "claude_desktop_config.json"), "mcpServers"),
    "cursor": (os.path.join(H, ".cursor", "mcp.json"), "mcpServers"),
    "windsurf": (os.path.join(H, ".codeium", "windsurf", "mcp_config.json"), "mcpServers"),
    "cline": (os.path.join(A, "Code", "User", "globalStorage", "saoudrizwan.claude-dev", "settings",
                           "cline_mcp_settings.json"), "mcpServers"),
}


def merge(path, key):
    if not os.path.isdir(os.path.dirname(path)):
        return "跳过（没装）: " + path
    data = {}
    if os.path.exists(path):
        with open(path, encoding="utf-8-sig") as f:
            raw = f.read()
        if raw.strip():
            data = json.loads(raw)                 # 解析失败就抛错，绝不覆盖用户原文件
        shutil.copy2(path, path + ".bak")
    data.setdefault(key, {})["vmware"] = ENTRY
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)
    return "已写入: " + path


def main():
    a = sys.argv[1] if len(sys.argv) > 1 else "all"
    if a == "--print":
        print(json.dumps({"mcpServers": {"vmware": ENTRY}}, ensure_ascii=False, indent=2)); return
    for t in (TARGETS if a == "all" else [a]):
        if t not in TARGETS:
            print("未知目标:", t); continue
        if t == "claude-code" and shutil.which("claude"):     # 官方 CLI 优先
            r = subprocess.run(["claude", "mcp", "add", "--scope", "user", "vmware", "--", ENTRY["command"], *ENTRY["args"]],
                               capture_output=True, text=True, shell=(os.name == "nt"))
            print("claude mcp add:", (r.stdout + r.stderr).strip() or r.returncode); continue
        try:
            print(merge(*TARGETS[t]))
        except Exception as ex:
            print("失败 %s: %s" % (t, ex))


if __name__ == "__main__":
    main()
