#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""VMware MCP — VMware Workstation 控制（多虚拟机）+ Word 生成。轻量版：只依赖系统 Python + paramiko + python-docx。

工具:
  vm_doctor                                       一键自检（配置/vmrun/依赖/SSH/Tools/截图/Word）
  vm_list / vm_info / vm_power / vm_snapshot      电源与快照
  vm_exec / vm_guest_run / vm_copy_file           客户机执行与传文件
  vm_screenshot / vm_type / vm_capture / vm_boot  屏幕、可见终端、开机准备
  vm_awake / vm_autologin / vm_tools_install      屏幕休眠、自动登录、VMware Tools
  docx_build                                      按规范生成 Word 文档

配置: 同目录 config.json（改完无需重启，下次调用自动重载）
"""
import base64, json, os, re, shlex, socket, subprocess, sys, tempfile, threading, time, traceback

HERE = os.path.dirname(os.path.abspath(__file__))
_VENDOR = os.path.join(HERE, "vendor")          # 可选：pip install --target vendor 的离线依赖
if os.path.isdir(_VENDOR) and _VENDOR not in sys.path:
    sys.path.insert(0, _VENDOR)

VERSION = "2.2.0"
IS_WIN = os.name == "nt"
NOWIN = 0x08000000 if IS_WIN else 0           # CREATE_NO_WINDOW：不闪黑框
MAX_OUT = 30000                                # 单次回传文本上限，防止撑爆上下文


class VMError(RuntimeError):
    pass


def log(*a):
    try:
        sys.stderr.write(" ".join(str(x) for x in a) + "\n"); sys.stderr.flush()
    except Exception:
        pass


# ---------------- 配置（按 mtime 热重载） ----------------
_CFG = {"mtime": None, "data": {}}
_CFG_LOCK = threading.Lock()


def cfg():
    p = os.path.join(HERE, "config.json")
    try:
        mt = os.path.getmtime(p)
    except OSError:
        raise VMError("找不到配置文件 %s（复制 config.example.json 改一份）" % p)
    with _CFG_LOCK:
        if _CFG["mtime"] != mt:
            try:
                with open(p, encoding="utf-8-sig") as f:
                    _CFG["data"] = json.load(f)
            except ValueError as ex:
                raise VMError("config.json 不是合法 JSON: %s" % ex)
            _CFG["mtime"] = mt
        return _CFG["data"]


def vms():
    return cfg().get("vms") or []


def resolve(args):
    want = (args or {}).get("vm") or cfg().get("default_vm")
    lst = vms()
    for v in lst:
        if want and (v.get("id") == want or v.get("name") == want):
            return _check_vm(v)
    for v in lst:                              # 宽松：忽略大小写
        if want and str(want).lower() in (str(v.get("id", "")).lower(), str(v.get("name", "")).lower()):
            return _check_vm(v)
    raise VMError("未知虚拟机 %r（已配置: %s）" % (want, ", ".join(str(v.get("id", "?")) for v in lst) or "无"))


def _check_vm(v):
    if not v.get("vmx"):
        raise VMError("虚拟机 %s 的配置缺少 vmx 路径" % v.get("id"))
    if not os.path.isfile(v["vmx"]):
        raise VMError("vmx 文件不存在: %s" % v["vmx"])
    return v


# ---------------- 子进程（统一：不读 stdin、不弹窗、按 ANSI 解码） ----------------
def _dec(b):
    if not b:
        return ""
    for enc in (("mbcs",) if IS_WIN else ()) + ("utf-8",):
        try:
            return b.decode(enc)
        except Exception:
            pass
    return b.decode("utf-8", "replace")


def run_proc(cmd, timeout=240, env=None, utf8=False):
    """返回 (rc, 合并输出)。stdin 必须断开，否则子进程会抢走 MCP 的 stdin 管道。"""
    try:
        p = subprocess.run(cmd, stdin=subprocess.DEVNULL, capture_output=True, timeout=timeout,
                           creationflags=NOWIN, env=env)
        dec = (lambda b: b.decode("utf-8", "replace")) if utf8 else _dec
        return p.returncode, (dec(p.stdout) + dec(p.stderr)).strip()
    except subprocess.TimeoutExpired:
        return -2, "超时（%ss）: %s" % (timeout, os.path.basename(str(cmd[0])))
    except FileNotFoundError:
        return -1, "找不到可执行文件: %s" % cmd[0]
    except Exception as ex:
        return -1, "%s: %s" % (type(ex).__name__, ex)


def clip(s, n=MAX_OUT):
    s = s or ""
    if len(s) <= n:
        return s
    h = n * 2 // 3
    return s[:h] + "\n…[省略 %d 字符]…\n" % (len(s) - n) + s[-(n - h):]


# ---------------- vmrun ----------------
_VMRUN_GUESS = [r"C:\Program Files (x86)\VMware\VMware Workstation\vmrun.exe",
                r"C:\Program Files\VMware\VMware Workstation\vmrun.exe",
                r"C:\Program Files (x86)\VMware\VMware VIX\vmrun.exe"]


def vmrun_path():
    p = cfg().get("vmrun")
    if p and os.path.isfile(p):
        return p
    for g in _VMRUN_GUESS:
        if os.path.isfile(g):
            return g
    from shutil import which
    return which("vmrun") or p or "vmrun"


def vmrun(extra, timeout=240, vm=None, guest=False):
    cmd = [vmrun_path(), "-T", cfg().get("host_type", "ws")]
    if guest and vm and vm.get("guest_user"):
        cmd += ["-gu", vm["guest_user"], "-gp", vm.get("guest_password", "")]
    return run_proc(cmd + [str(x) for x in extra], timeout)


def _normp(s):
    return os.path.normcase(os.path.normpath(s.strip().replace("/", "\\")))


def running_list():
    rc, out = vmrun(["list"], 30)
    return rc, [l.strip() for l in out.splitlines() if l.strip().lower().endswith(".vmx")], out


def is_running(vmx):
    rc, lst, out = running_list()
    n = _normp(vmx)
    return any(_normp(x) == n for x in lst), out


def parse_snaps(out):
    """vmrun listSnapshots：首行 'Total snapshots: N'，其余每行一个名字。"""
    lines = [l.strip() for l in out.splitlines() if l.strip()]
    if lines and re.match(r"(?i)total snapshots\s*:", lines[0]):
        lines = lines[1:]
    return lines


# ---------------- SSH ----------------
def _need_paramiko():
    try:
        import paramiko
        return paramiko
    except ImportError:
        raise VMError("缺少依赖 paramiko：%s -m pip install paramiko python-docx" % sys.executable)


def ssh_conn(vm):
    paramiko = _need_paramiko()
    s = vm.get("ssh")
    if not s:
        raise VMError("虚拟机 %s 没配 ssh" % vm.get("id"))
    c = paramiko.SSHClient()
    c.set_missing_host_key_policy(paramiko.AutoAddPolicy())
    kw = dict(port=int(s.get("port", 22)), username=s["user"], timeout=int(s.get("timeout", 15)),
              banner_timeout=30, auth_timeout=30, allow_agent=False, look_for_keys=False)
    if s.get("key_file"):
        kw["key_filename"] = os.path.expanduser(s["key_file"])
        if s.get("passphrase"):
            kw["passphrase"] = s["passphrase"]
    if s.get("password") is not None:
        kw["password"] = s["password"]
    try:
        c.connect(s["host"], **kw)
    except paramiko.AuthenticationException:
        raise VMError("SSH 认证失败 %s@%s（账号/密码/密钥不对，或 sshd 禁止该登录方式）" % (s["user"], s["host"]))
    except Exception as ex:
        on = None
        try:
            on, _ = is_running(vm["vmx"])
        except Exception:
            pass
        hint = "虚拟机没开机（先 vm_boot / vm_power on）" if on is False else "sshd 没起、IP 变了或防火墙拦了？"
        raise VMError("SSH 连不上 %s:%s（%s: %s）—— %s" % (s.get("host"), s.get("port", 22),
                                                        type(ex).__name__, str(ex)[:120], hint))
    return c


def ssh_run(vm, cmd, timeout=120):
    """执行远程命令，返回 (rc, stdout, stderr)。整体超时；stdout/stderr 同步抽取，避免管道写满死锁。"""
    c = ssh_conn(vm)
    try:
        ch = c.get_transport().open_session()
        ch.exec_command(cmd)
        out, err = bytearray(), bytearray()
        end = time.time() + timeout
        while True:
            got = False
            while ch.recv_ready():
                out += ch.recv(65536); got = True
            while ch.recv_stderr_ready():
                err += ch.recv_stderr(65536); got = True
            if ch.exit_status_ready() and not ch.recv_ready() and not ch.recv_stderr_ready():
                break
            if time.time() > end:
                ch.close()
                err += ("\n[超时 %ss，已中止]" % timeout).encode()
                return 124, out.decode("utf-8", "replace"), err.decode("utf-8", "replace")
            if not got:
                time.sleep(0.03)
        rc = ch.recv_exit_status()
        return rc, out.decode("utf-8", "replace"), err.decode("utf-8", "replace")
    finally:
        c.close()


def q(s):
    return shlex.quote(str(s))


def xenv(vm, xauth=""):
    a = "export DISPLAY=%s; " % q(vm.get("display") or ":0")
    xa = xauth or vm.get("xauthority")
    if xa:
        a += "export XAUTHORITY=%s; " % q(xa)
    return a


def safe_name(n, default):
    n = re.sub(r"[^\w.\-]", "_", str(n or ""), flags=re.U).strip("._")
    return n[:80] or default


def need(args, *keys):
    miss = [k for k in keys if args.get(k) in (None, "")]
    if miss:
        raise VMError("缺少必填参数: " + ", ".join(miss))


# ---------------- 工具：基础 ----------------
def tool_vm_list(args):
    rc, running, out = running_list()
    run_n = {_normp(x) for x in running}
    conf = [{"id": v.get("id"), "name": v.get("name"), "vmx": v.get("vmx"),
             "running": _normp(v.get("vmx", "")) in run_n} for v in vms()]
    res = {"ok": rc == 0, "configured": conf, "running": running}
    if rc != 0:
        res["error"] = out
    return res


def tool_vm_info(args):
    vm = resolve(args)
    on, _ = is_running(vm["vmx"])
    info = {"ok": True, "id": vm.get("id"), "name": vm.get("name"), "vmx": vm["vmx"],
            "powered_on": on, "ssh": bool(vm.get("ssh"))}
    rc, out = vmrun(["listSnapshots", vm["vmx"]])
    info["snapshots"] = parse_snaps(out) if rc == 0 else out[:300]
    if on:
        rc, tout = vmrun(["checkToolsState", vm["vmx"]])
        info["tools"] = tout[:80]
    return info


def tool_vm_power(args):
    vm = resolve(args); action = args.get("action"); vmx = vm["vmx"]
    mode = args.get("mode", "soft")
    if mode not in ("soft", "hard"):
        return {"ok": False, "error": "mode 只能是 soft / hard"}
    on, _ = is_running(vmx)
    if action == "status":
        return {"ok": True, "id": vm.get("id"), "powered_on": on}
    if action == "on":
        if on:
            return {"ok": True, "changed": False, "message": "已经在运行"}
        rc, out = vmrun(["start", vmx, "nogui" if args.get("nogui") else "gui"], int(args.get("timeout", 300)))
        return {"ok": rc == 0, "changed": rc == 0, "output": out}
    if action in ("off", "shutdown"):
        if not on:
            return {"ok": True, "changed": False, "message": "本来就没开"}
        rc, out = vmrun(["stop", vmx, mode], int(args.get("timeout", 240)))
        r = {"ok": rc == 0, "changed": rc == 0, "mode": mode, "output": out}
        if rc != 0 and mode == "soft":
            r["hint"] = "soft 关机需要 VMware Tools；不行就 mode=hard"
        return r
    if action in ("reboot", "reset", "suspend"):
        if not on:
            return {"ok": False, "error": "虚拟机没开机，无法 %s" % action}
        vact = "reset" if action == "reboot" else action     # reboot = reset soft（通知客户机自己重启）
        rc, out = vmrun([vact, vmx, mode], int(args.get("timeout", 240)))
        return {"ok": rc == 0, "changed": rc == 0, "mode": mode, "output": out[:400]}
    return {"ok": False, "error": "action 只能是 on/off/shutdown/reboot/suspend/reset/status"}


def tool_vm_snapshot(args):
    vm = resolve(args); action = args.get("action", "list"); name = args.get("name") or ""
    vmx = vm["vmx"]
    if action == "list":
        rc, out = vmrun(["listSnapshots", vmx])
        return {"ok": rc == 0, "snapshots": parse_snaps(out) if rc == 0 else [], "raw": out[:400]}
    if not name:
        return {"ok": False, "error": "create/revert/delete 需要 name"}
    if action == "create":
        rc, out = vmrun(["snapshot", vmx, name])
    elif action == "revert":
        rc, out = vmrun(["revertToSnapshot", vmx, name])
    elif action == "delete":
        rc, out = vmrun(["deleteSnapshot", vmx, name] + (["andDeleteChildren"] if args.get("delete_children") else []))
    else:
        return {"ok": False, "error": "action 只能是 list/create/revert/delete"}
    return {"ok": rc == 0, "action": action, "name": name, "output": out[:400]}


# ---------------- 工具：执行与传文件 ----------------
def _guest_is_win(vm):
    return str(vm.get("guest_os", "linux")).lower().startswith("win")


def _tools_exec(vm, cmd, timeout):
    """无 SSH 时走 VMware Tools，并把输出重定向到客户机临时文件再取回（runProgramInGuest 本身拿不到 stdout）。"""
    tag = "vmcp_%d" % int(time.time() * 1000)
    win = _guest_is_win(vm)
    gout = ("C:\\Windows\\Temp\\%s.out" % tag) if win else "/tmp/%s.out" % tag
    inter = ["-interactive"] if vm.get("interactive") else []
    if win:
        prog, pa = vm.get("guest_shell") or r"C:\Windows\System32\cmd.exe", ["/c", "%s > %s 2>&1" % (cmd, gout)]
    else:
        prog, pa = vm.get("guest_shell") or "/bin/bash", ["-c", "( %s ) > %s 2>&1" % (cmd, gout)]
    rc, o = vmrun(["runProgramInGuest", vm["vmx"]] + inter + [prog] + pa, timeout, vm, True)
    local = os.path.join(tempfile.gettempdir(), tag + ".out")
    text = ""
    rc2, o2 = vmrun(["copyFileFromGuestToHost", vm["vmx"], gout, local], 60, vm, True)
    if rc2 == 0 and os.path.exists(local):
        with open(local, "rb") as f:
            text = f.read().decode("utf-8", "replace")
        os.remove(local)
    vmrun(["deleteFileInGuest", vm["vmx"], gout], 30, vm, True)
    return rc, text, o


def tool_vm_exec(args):
    need(args, "command")
    vm = resolve(args)
    cmd = args["command"]; timeout = int(args.get("timeout", 120))
    if vm.get("ssh"):
        rc, out, err = ssh_run(vm, cmd, timeout)
        return {"ok": rc == 0, "exit_code": rc, "stdout": clip(out), "stderr": clip(err), "via": "ssh"}
    rc, text, vo = _tools_exec(vm, cmd, timeout)
    return {"ok": rc == 0, "exit_code": rc, "stdout": clip(text), "vmrun": vo[:300], "via": "vmware-tools"}


def tool_vm_guest_run(args):
    need(args, "program")
    vm = resolve(args)
    inter = [] if args.get("interactive") is False else ["-interactive"]
    rc, out = vmrun(["runProgramInGuest", vm["vmx"]] + inter + [args["program"]] + [str(a) for a in (args.get("args") or [])],
                    int(args.get("timeout", 240)), vm, True)
    return {"ok": rc == 0, "exit_code": rc, "output": out[:2000]}


def tool_vm_copy_file(args):
    need(args, "direction", "host_path", "guest_path")
    vm = resolve(args)
    d = args["direction"]; hp = os.path.abspath(args["host_path"]); gp = args["guest_path"]
    if d not in ("to_guest", "from_guest"):
        return {"ok": False, "error": "direction 只能是 to_guest / from_guest"}
    if d == "to_guest" and not os.path.isfile(hp):
        return {"ok": False, "error": "宿主机文件不存在（只支持单个文件）: %s" % hp}
    if d == "from_guest":
        os.makedirs(os.path.dirname(hp) or ".", exist_ok=True)
    notes = []
    if vm.get("guest_user"):
        if d == "to_guest":
            rc, out = vmrun(["copyFileFromHostToGuest", vm["vmx"], hp, gp], 300, vm, True)
        else:
            rc, out = vmrun(["copyFileFromGuestToHost", vm["vmx"], gp, hp], 300, vm, True)
        if rc == 0:
            return {"ok": True, "via": "vmware-tools", "output": out[:200]}
        notes.append("vmware-tools: " + out[:150])
    if vm.get("ssh"):                           # 兜底：SFTP，不依赖 Tools
        try:
            c = ssh_conn(vm); sf = c.open_sftp()
            try:
                (sf.put if d == "to_guest" else sf.get)(*((hp, gp) if d == "to_guest" else (gp, hp)))
            finally:
                sf.close(); c.close()
            return {"ok": True, "via": "sftp", "tried": notes}
        except Exception as ex:
            notes.append("sftp: " + str(ex)[:150])
    return {"ok": False, "error": "传输失败", "tried": notes}


# ---------------- 截图 ----------------
def _window_shot(out_path, process):
    ps1 = os.path.join(HERE, "xshell-shot.ps1")
    if not os.path.exists(ps1):
        return {"found": False, "error": "xshell-shot.ps1 缺失"}
    rc, out = run_proc(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", ps1,
                        "-Out", out_path, "-ProcessName", process], 90, utf8=True)
    lines = [l for l in out.splitlines() if l.strip()]
    if not lines:
        return {"found": False, "error": "无输出"}
    try:
        return json.loads(lines[-1])
    except Exception:
        return {"found": False, "error": lines[-1][:200]}


def _session_env(vm):
    """找出图形会话属主与 DBUS/XAUTHORITY（每个会话的 bus 地址都不一样，不能写死）。"""
    sh = ("pid=$(pgrep -x gnome-shell | head -1); [ -z \"$pid\" ] && pid=$(pgrep -x mate-session | head -1); "
          "[ -z \"$pid\" ] && pid=$(pgrep -x xfce4-session | head -1); "
          "[ -n \"$pid\" ] && { ps -o user= -p $pid; tr '\\0' '\\n' < /proc/$pid/environ 2>/dev/null "
          "| grep -E '^(DBUS_SESSION_BUS_ADDRESS|XAUTHORITY)='; }; true")
    rc, out, _ = ssh_run(vm, sh, 20)
    lines = out.splitlines()
    user = lines[0].strip() if lines else ""
    dbus = xauth = ""
    for l in lines[1:]:
        if l.startswith("DBUS_SESSION_BUS_ADDRESS="):
            dbus = l.split("=", 1)[1]
        elif l.startswith("XAUTHORITY="):
            xauth = l.split("=", 1)[1]
    if not user:
        user = vm.get("desktop_user") or vm["ssh"]["user"]
    if not xauth:
        cand = "/root/.Xauthority" if user == "root" else "/home/%s/.Xauthority" % user
        rc, t, _ = ssh_run(vm, "test -f %s && echo YES || echo NO" % q(cand), 15)
        xauth = cand if "YES" in t else ""
    return user, dbus, xauth


def _as_user(vm, user, dbus, xauth, cmd, timeout=60):
    env = "DISPLAY=%s" % q(vm.get("display") or ":0")
    if xauth:
        env += " XAUTHORITY=%s" % q(xauth)
    if dbus:
        env += " DBUS_SESSION_BUS_ADDRESS=%s" % q(dbus)
    inner = "env %s sh -c %s" % (env, q(cmd))
    if user == vm["ssh"]["user"]:
        full = inner
    else:                                       # CentOS 7 的 runuser 没有 -u，用 su 通用
        full = "su -s /bin/sh %s -c %s" % (q(user), q(inner))
    return ssh_run(vm, full + " 2>&1", timeout)


def _guest_x11_shot(vm, local):
    remote = "/tmp/%s" % os.path.basename(local)
    user, dbus, xauth = _session_env(vm)
    cmd = ("import -window root %s || ffmpeg -y -loglevel error -f x11grab -video_size "
           "$(xrandr | sed -nE 's/.*current ([0-9]+) x ([0-9]+).*/\\1x\\2/p' | head -1) -i %s -frames:v 1 %s; "
           "chmod 644 %s; test -s %s" % (q(remote), q(vm.get("display") or ":0"), q(remote), q(remote), q(remote)))
    rc, out, err = _as_user(vm, user, dbus, xauth, cmd, 90)
    if rc != 0:
        return None
    c = ssh_conn(vm)
    try:
        sf = c.open_sftp()
        try:
            sf.get(remote, local); sf.remove(remote)
        finally:
            sf.close()
    finally:
        c.close()
    return local


def tool_vm_screenshot(args):
    vm = resolve(args)
    name = safe_name(args.get("name"), "shot_%d" % int(time.time() * 1000))
    local_dir = os.path.abspath(args.get("save_dir") or os.path.join(HERE, "shots"))
    os.makedirs(local_dir, exist_ok=True)
    local = os.path.join(local_dir, name + ".png")
    sc = cfg().get("screenshot", {})
    target = str(args.get("target") or sc.get("target") or "auto").lower()
    tried = []
    if target in ("auto", "window", "xshell") and IS_WIN:
        proc = args.get("process") or sc.get("prefer_window") or "Xshell"
        res = _window_shot(local, proc)
        if res.get("found"):
            return {"ok": True, "image": local, "source": "window:" + proc, "window": res.get("title", ""),
                    "size": [res.get("width"), res.get("height")]}
        tried.append("window:%s 未找到%s" % (proc, "（" + res["error"] + "）" if res.get("error") else ""))
        if target in ("window", "xshell"):
            return {"ok": False, "error": "没找到已打开的 %s 窗口" % proc, "tried": tried}
    if target in ("auto", "guest", "x11") and vm.get("ssh"):
        try:
            if _guest_x11_shot(vm, local):
                return {"ok": True, "image": local, "source": "guest-x11", "tried": tried}
            tried.append("guest-x11: 客户机没有 import/ffmpeg 或没有图形会话")
        except Exception as ex:
            tried.append("guest-x11: " + str(ex)[:120])
    if target in ("auto", "guest", "vmrun"):
        on, _ = is_running(vm["vmx"])
        if on and vm.get("guest_user"):
            rc, out = vmrun(["captureScreen", vm["vmx"], local], 60, vm, True)
            if rc == 0 and os.path.exists(local) and os.path.getsize(local) > 1000:
                return {"ok": True, "image": local, "source": "vmrun-captureScreen", "tried": tried}
            tried.append("vmrun-captureScreen: " + out[:120])
        else:
            tried.append("vmrun-captureScreen: 虚拟机未运行或没配 guest_user")
    return {"ok": False, "error": "所有截图方式都失败", "tried": tried}


# ---------------- 可见终端（tmux） ----------------
def _sess(vm):
    return q(vm.get("tmux_session") or cfg().get("tmux_session") or "demo")


def _tmux_send(vm, text, enter=True):
    s = _sess(vm)
    # -l：按字面输入（否则 "Enter"/"C-c" 之类会被当按键名）；shlex 引号避免 $ ` ! 被远端 shell 展开、中文被转义
    rc, out, err = ssh_run(vm, "tmux send-keys -t %s -l -- %s" % (s, q(text)), 30)
    if rc == 0 and enter:
        rc, out, err = ssh_run(vm, "tmux send-keys -t %s Enter" % s, 30)
    return rc, err


def tool_vm_type(args):
    need(args, "text")
    vm = resolve(args)
    rc, err = _tmux_send(vm, args["text"], args.get("enter", True))
    if rc != 0:
        return {"ok": False, "error": "tmux 会话 %s 不存在（先 vm_boot 或手工起一个）" % (vm.get("tmux_session") or "demo"),
                "detail": err.strip()[:200]}
    time.sleep(float(args.get("settle", 0.8)))
    return {"ok": True}


def tool_vm_capture(args):
    vm = resolve(args)
    for cmd in args.get("commands") or []:
        rc, err = _tmux_send(vm, cmd)
        if rc != 0:
            return {"ok": False, "error": "tmux 发送失败: " + (err.strip() or "会话不存在")}
        time.sleep(float(args.get("settle", 1.2)))
    time.sleep(float(args.get("wait", 1.0)))
    back = int(args.get("scrollback", 0))
    rc, pane, err = ssh_run(vm, "tmux capture-pane -p -t %s%s" % (_sess(vm), " -S -%d" % back if back > 0 else ""), 30)
    if rc != 0:
        return {"ok": False, "error": "tmux capture-pane 失败: " + err.strip()[:200]}
    res = {"ok": True, "pane": clip(pane)}
    if args.get("screenshot", True):
        s = tool_vm_screenshot({"vm": vm.get("id"), "name": args.get("name"), "save_dir": args.get("save_dir")})
        res["images"] = [s["image"]] if s.get("ok") else []
        if not s.get("ok"):
            res["shot_error"] = s.get("error")
    return res


def tool_vm_boot(args):
    vm = resolve(args)
    steps = []
    on, _ = is_running(vm["vmx"])
    if not on:
        rc, out = vmrun(["start", vm["vmx"], "nogui" if args.get("nogui") else "gui"], int(args.get("timeout", 300)))
        steps.append({"start": "ok" if rc == 0 else "fail"})
        if rc != 0:
            return {"ok": False, "steps": steps, "output": out[:300]}
    else:
        steps.append({"start": "already running"})
    if vm.get("ssh"):
        t0 = time.time(); ok = False; last = ""
        while time.time() - t0 < int(args.get("boot_timeout", 240)):
            try:
                rc, out, err = ssh_run(vm, "echo ready", 10)
                if "ready" in out:
                    ok = True; break
            except Exception as ex:
                last = str(ex)[:160]
            time.sleep(4)
        steps.append({"ssh": ("up after %.1fs" % (time.time() - t0)) if ok else "timeout"})
        if not ok:
            return {"ok": False, "steps": steps, "detail": last}
    if args.get("prepare", True) and vm.get("ssh") and vm.get("display"):
        sess = vm.get("tmux_session") or "demo"
        user, dbus, xauth = _session_env(vm)
        steps.append({"desktop_user": user})
        xok = False
        for _ in range(20):
            rc, xo, _ = ssh_run(vm, xenv(vm, xauth) + "(xdpyinfo || xset q) >/dev/null 2>&1 && echo XOK || echo NOX", 20)
            if "XOK" in xo:
                xok = True; break
            time.sleep(3)
        steps.append({"x": "ready" if xok else "timeout"})
        rc, s, _ = ssh_run(vm, "tmux has-session -t %s 2>/dev/null && echo HAS || echo NO" % q(sess), 15)
        if "HAS" in s:
            steps.append({"tmux": "exists"})
        else:
            rc, has, _ = ssh_run(vm, "command -v xterm >/dev/null && echo XT || echo NOXT", 15)
            term = ("xterm -maximized -bg black -fg white -e %s" % q("tmux new-session -A -s %s" % q(sess))) if "XT" in has \
                else "gnome-terminal --maximize -- tmux new-session -A -s %s" % q(sess)
            ssh_run(vm, xenv(vm, xauth) + "nohup %s >/dev/null 2>&1 & sleep 6" % term, 40)
            rc, s2, _ = ssh_run(vm, "tmux has-session -t %s 2>/dev/null && echo HAS || echo NO" % q(sess), 15)
            steps.append({"tmux": "created" if "HAS" in s2 else "FAILED（检查 xterm/gnome-terminal/tmux 是否装了、display/用户是否对）"})
        try:
            aw = tool_vm_awake({"vm": vm.get("id")})
            steps.append({"awake": "ok" if aw.get("ok") else "partial"})
        except Exception as ex:
            steps.append({"awake": "failed: " + str(ex)[:80]})
    return {"ok": True, "steps": steps}


def tool_vm_awake(args):
    """关掉客户机的屏幕休眠/屏保：X11 的 DPMS + GNOME/MATE 的空闲策略。"""
    vm = resolve(args)
    user, dbus, xauth = _session_env(vm)
    steps = [{"desktop_user": user, "dbus": bool(dbus), "xauth": bool(xauth)}]
    cmd = ("xset s off; xset -dpms; xset s noblank; XRC=$?; "
           "gsettings set org.gnome.desktop.screensaver idle-activation-enabled false 2>/dev/null; "
           "gsettings set org.gnome.desktop.session idle-delay 0 2>/dev/null; "
           "gsettings set org.gnome.settings-daemon.plugins.power sleep-inactive-ac-type 'nothing' 2>/dev/null; "
           "gsettings set org.gnome.settings-daemon.plugins.power sleep-inactive-battery-type 'nothing' 2>/dev/null; "
           "gsettings set org.mate.screensaver idle-activation-enabled false 2>/dev/null; "
           "gsettings set org.mate.power-manager sleep-computer-ac 0 2>/dev/null; "
           "echo AWAKE-XRC=$XRC")
    rc, out, err = _as_user(vm, user, dbus, xauth, cmd)
    xok = "AWAKE-XRC=0" in out
    steps.append({"apply": "ok" if xok else "fail", "output": out.strip()[-300:]})
    ssh_run(vm, "for t in /dev/tty1 /dev/tty2; do setterm -blank 0 -powerdown 0 -term linux < $t > $t 2>/dev/null; done; true", 15)
    rc, qo, _ = _as_user(vm, user, dbus, xauth, "xset q 2>/dev/null | grep -A2 DPMS | head -3")
    steps.append({"verify": qo.strip().replace("\n", " ") or "(xset 不可用)"})
    return {"ok": xok, "steps": steps}


# ---------------- VMware Tools ----------------
_PKG = {"apt-get": "export DEBIAN_FRONTEND=noninteractive; apt-get update -qq; apt-get install -y open-vm-tools open-vm-tools-desktop",
        "dnf": "dnf install -y open-vm-tools open-vm-tools-desktop || dnf install -y open-vm-tools",
        "yum": "yum install -y open-vm-tools open-vm-tools-desktop || yum install -y open-vm-tools",
        "zypper": "zypper --non-interactive install open-vm-tools open-vm-tools-desktop"}


def tool_vm_tools_install(args):
    vm = resolve(args)
    action = args.get("action", "status"); method = args.get("method", "auto")
    vmx = vm["vmx"]
    out = {"ok": True, "action": action}
    on, _ = is_running(vmx)
    out["powered_on"] = on
    if on:
        out["tools_state"] = vmrun(["checkToolsState", vmx])[1][:60]
    if vm.get("ssh") and on:
        rc, ver, _ = ssh_run(vm, "vmtoolsd --version 2>/dev/null | head -1 || vmware-toolbox-cmd -v 2>/dev/null | head -1", 20)
        out["guest_version"] = ver.strip() or "(未安装)"
    if action == "status":
        return out
    if not on:
        return {"ok": False, "error": "虚拟机没开机"}
    ok = False
    if vm.get("ssh") and method in ("auto", "package"):
        rc, pm, _ = ssh_run(vm, "for p in apt-get dnf yum zypper; do command -v $p >/dev/null 2>&1 && { echo $p; break; }; done; id -u", 20)
        pl = pm.split()
        mgr = pl[0] if pl and pl[0] in _PKG else ""
        is_root = pl[-1] == "0" if pl else False
        if mgr:
            cmd = _PKG[mgr] if is_root else "sudo -n sh -c %s" % q(_PKG[mgr])
            rc, o, e = ssh_run(vm, cmd, int(args.get("timeout", 900)))
            ok = rc == 0
            tail = (o + e).strip()[-400:]
            out["package"] = {"manager": mgr, "ok": ok, "tail": tail}
            if re.search(r"mirrorlist\.centos\.org|Cannot find a valid baseurl|Could not resolve host", tail):
                out["hint"] = "源不可用（CentOS 7 官方源已下线）：改用 vault.centos.org / 阿里云镜像源，或 method=iso"
            if ok:
                ssh_run(vm, "systemctl enable --now vmtoolsd 2>/dev/null || systemctl enable --now open-vm-tools 2>/dev/null; true", 60)
        else:
            out["package"] = {"ok": False, "tail": "没认出包管理器"}
    if not ok and method in ("auto", "iso"):
        rc, o = vmrun(["installTools", vmx], int(args.get("timeout", 300)))
        out["installTools"] = {"ok": rc == 0, "output": o[:400]}
        ok = rc == 0
    out["ok"] = bool(ok)
    if vm.get("ssh"):
        rc, ver, _ = ssh_run(vm, "vmtoolsd --version 2>/dev/null | head -1; systemctl is-active vmtoolsd open-vm-tools 2>/dev/null | head -2", 20)
        out["after"] = ver.strip()
    return out


# ---------------- 自动登录 ----------------
def gdm_conf_text(cur, enable, user):
    """在 [daemon] 段里写入/移除 AutomaticLogin*，保留其余内容。纯函数，便于测试。"""
    lines = [l for l in cur.splitlines()
             if not re.match(r"\s*(AutomaticLoginEnable|AutomaticLogin)\s*=", l)]
    ins = ["AutomaticLoginEnable=%s" % ("True" if enable else "False")]
    if enable:
        ins.append("AutomaticLogin=%s" % user)
    for i, l in enumerate(lines):
        if l.strip() == "[daemon]":
            lines[i + 1:i + 1] = ins
            break
    else:
        lines = ["[daemon]"] + ins + ([""] + lines if lines else [])
    return "\n".join(lines).rstrip("\n") + "\n"


def _write_remote(vm, path, text):
    b = base64.b64encode(text.encode("utf-8")).decode()
    return ssh_run(vm, "cp -p %s %s.vmcp.bak 2>/dev/null; echo %s | base64 -d > %s" % (q(path), q(path), b, q(path)), 30)


def tool_vm_autologin(args):
    vm = resolve(args)
    enable = bool(args.get("enable", True))
    user = args.get("user") or vm.get("desktop_user") or (vm["ssh"]["user"] if vm.get("ssh") else "root")
    if not re.fullmatch(r"[A-Za-z0-9_][A-Za-z0-9_.\-]*", user):
        return {"ok": False, "error": "用户名不合法: %r" % user}
    rc, det, _ = ssh_run(vm, "for f in /etc/gdm/custom.conf /etc/gdm3/custom.conf /etc/gdm3/daemon.conf; do [ -e $f ] && echo GDM:$f && break; done; "
                             "[ -d /etc/lightdm ] && echo LIGHTDM; true", 20)
    m = re.search(r"GDM:(\S+)", det)
    if m:
        conf = m.group(1)
        rc, cur, _ = ssh_run(vm, "cat %s 2>/dev/null" % q(conf), 20)
        new = gdm_conf_text(cur, enable, user)
        rc, o, e = _write_remote(vm, conf, new)
        rc2, chk, _ = ssh_run(vm, "grep -n AutomaticLogin %s" % q(conf), 20)
        return {"ok": rc == 0, "dm": "gdm", "config": conf, "enabled": enable, "user": user if enable else None,
                "backup": conf + ".vmcp.bak", "result": chk.strip(), "detail": (o + e).strip()[:200]}
    if "LIGHTDM" in det:
        conf = "/etc/lightdm/lightdm.conf"
        line = ("autologin-user=%s" % user) if enable else "#autologin-user="
        ssh_run(vm, "touch %s; cp -p %s %s.vmcp.bak" % (q(conf), q(conf), q(conf)), 15)
        rc, has, _ = ssh_run(vm, "grep -cE '^#?autologin-user=' %s" % q(conf), 15)
        if has.strip() not in ("", "0"):
            rc, o, e = ssh_run(vm, "sed -i %s %s" % (q("s|^#\\?autologin-user=.*|%s|" % line), q(conf)), 15)
        else:
            rc, o, e = ssh_run(vm, "grep -q '^\\[Seat' %s || printf '[Seat:*]\\n' >> %s; "
                                   "sed -i %s %s" % (q(conf), q(conf), q("/^\\[Seat/a %s" % line), q(conf)), 15)
        return {"ok": rc == 0, "dm": "lightdm", "config": conf, "enabled": enable, "user": user if enable else None,
                "backup": conf + ".vmcp.bak"}
    return {"ok": False, "error": "没认出显示管理器（gdm/lightdm）"}


# ---------------- 文档生成 ----------------
def _need_docx():
    try:
        import docx
        return docx
    except ImportError:
        raise VMError("缺少依赖 python-docx：%s -m pip install python-docx" % sys.executable)


def _set_cn(run, size, bold=False, mono=False):
    from docx.shared import Pt, RGBColor
    from docx.oxml.ns import qn
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = "Consolas" if mono else "宋体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    run.font.color.rgb = RGBColor(0, 0, 0)


def _three_line_table(doc, headers, rows, caption=None, anchor=None, added=None):
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    n = len(headers)
    t = doc.add_table(rows=1, cols=n)
    if anchor is not None:
        anchor._p.addprevious(t._tbl)
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; c.text = ""
        _set_cn(c.paragraphs[0].add_run(str(h)), 12, True)
    for row in rows:
        row = list(row)[:n] + [""] * (n - len(row))          # 行长不齐：截断/补空，不再 IndexError
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            _set_cn(cells[i].paragraphs[0].add_run(str(v)), 12)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "bottom"):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), "single"); el.set(qn("w:sz"), "12"); el.set(qn("w:color"), "000000")
        borders.append(el)
    for edge in ("left", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge); el.set(qn("w:val"), "none"); borders.append(el)
    # 必须按 schema 顺序插在 tblLook 等之前，否则 Word 可能报“内容有问题”
    t._tbl.tblPr.insert_element_before(borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook",
                                       "w:tblCaption", "w:tblDescription", "w:tblPrChange")
    for c in t.rows[0].cells:
        tcB = OxmlElement("w:tcBorders"); b = OxmlElement("w:bottom")
        b.set(qn("w:val"), "single"); b.set(qn("w:sz"), "8"); b.set(qn("w:color"), "000000")
        tcB.append(b)
        c._tc.get_or_add_tcPr().insert_element_before(tcB, "w:shd", "w:noWrap", "w:tcMar", "w:textDirection",
                                                     "w:tcFitText", "w:vAlign", "w:hideMark")
    if caption:
        p = doc.add_paragraph(); p.alignment = 1
        _set_cn(p.add_run(caption), 10.5)
        if added is not None:
            added.append(p)
        if anchor is not None:
            anchor._p.addprevious(p._p)
    return t


def _word_convert(src, dst):
    """docx → doc：用 PowerShell 驱动 Word（不再依赖 pywin32）。"""
    # 只读打开 + SaveAs2 + 关闭快速保存；旧写法 SaveAs([ref]…) 之后 Close 会抛 RPC 错误，文件已写出却返回失败
    ps = ("$w=$null; try { $w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0; "
          "$w.Options.AllowFastSave=$false; $d=$w.Documents.Open($env:VMCP_SRC,$false,$true); "
          "$d.SaveAs2($env:VMCP_DST,0); $d.Close(0) } catch { Write-Output ('ERR: ' + $_.Exception.Message) } "
          "finally { if($w){ try { $w.Quit() } catch {} } }")
    env = dict(os.environ, VMCP_SRC=src, VMCP_DST=dst)
    return run_proc(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], 180, env=env, utf8=True)


def tool_docx_build(args):
    need(args, "out_docx")
    _need_docx()
    from docx import Document
    from docx.shared import Cm, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.image.image import Image as DImg
    d = cfg().get("docx", {})
    body = float(args.get("body_pt") or d.get("body_pt", 12))
    ls = float(args.get("line_spacing") or d.get("line_spacing", 1.5))
    tpl = args.get("template")
    if tpl:
        if not os.path.isfile(tpl):
            return {"ok": False, "error": "模板不存在: %s" % tpl}
        doc = Document(tpl)
    else:
        doc = Document()
    anchor = None; warnings = []
    if args.get("anchor"):
        for p in doc.paragraphs:
            if p.text.strip().startswith(args["anchor"]):
                anchor = p; break
        if anchor is None:
            warnings.append("没找到锚点段落 %r，内容已追加到文末" % args["anchor"])
    added = []                                    # 只处理我们新增的段落，不动模板原有格式

    def place(p):
        added.append(p)
        if anchor is not None:
            anchor._p.addprevious(p._p)
        return p

    def add_para(text, bold=False, mono=False, before=0):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = ls
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.space_after = Pt(0)
        _set_cn(p.add_run(text), body, bold, mono)
        return place(p)

    for idx, blk in enumerate(args.get("blocks") or []):
        k = blk.get("type")
        try:
            if k == "heading":
                add_para(blk["text"], bold=True, before=blk.get("space_before", 8))
            elif k == "text":
                add_para(blk["text"])
            elif k == "code":
                for line in blk.get("lines", []):
                    add_para(line, mono=True)
            elif k == "image":
                path = os.path.abspath(blk["path"])
                if not os.path.isfile(path):
                    raise VMError("图片不存在: %s" % path)
                im = DImg.from_file(path)
                width = float(blk.get("width_cm") or (12.0 if im.px_height / im.px_width > 0.6 else 14.5))
                p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.keep_with_next = True
                p.add_run().add_picture(path, width=Cm(width))
                place(p)
                if blk.get("caption"):
                    c = doc.add_paragraph(); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    _set_cn(c.add_run(blk["caption"]), 10.5)
                    place(c)
            elif k == "table":
                _three_line_table(doc, blk["columns"], blk["rows"], blk.get("caption"), anchor, added)
            elif k == "pagebreak":
                p = doc.add_paragraph(); p.add_run().add_break(WD_BREAK.PAGE)
                place(p)
            else:
                warnings.append("第 %d 块类型未知已跳过: %r" % (idx, k))
        except KeyError as ex:
            return {"ok": False, "error": "第 %d 块（%s）缺少字段 %s" % (idx, k, ex)}
        except VMError as ex:
            return {"ok": False, "error": "第 %d 块（%s）: %s" % (idx, k, ex)}
    for p in added:
        if p.paragraph_format.line_spacing is None:
            p.paragraph_format.line_spacing = ls
    out_docx = os.path.abspath(args["out_docx"])
    os.makedirs(os.path.dirname(out_docx), exist_ok=True)
    doc.save(out_docx)
    out = {"ok": True, "docx": out_docx, "blocks": len(args.get("blocks") or [])}
    if warnings:
        out["warnings"] = warnings
    if args.get("out_doc"):
        dst = os.path.abspath(args["out_doc"])
        rc, o = _word_convert(out_docx, dst)
        if rc == 0 and os.path.exists(dst):
            out["doc"] = dst
        else:
            out["doc_error"] = o[:200] or "转换失败（本机装了 Word 吗？）"
    return out


# ---------------- Xshell 终端自动化：注入命令 + 不抢焦点截图 + 自动红框 ----------------
# 做法（做实验报告时摸索出来的，踩过的坑都写在 README「截图工作流」里）：
#  1. 命令从客户机侧用 TIOCSTI 注入到 Xshell 那个会话的 pty，等同于真人敲键盘，不碰 Windows 焦点；
#  2. 截图用 PrintWindow。Xshell 被别的窗口（比如最大化的 VMware）盖住时不会重绘，会抓到残影，
#     所以截图期间让它变成 alpha=1 的透明、点击穿透、不激活的窗口放到最上层（肉眼看不见），结束后原样还原；
#  3. 按提示符模板找出命令所在行画红框，再裁掉 PrintWindow 带来的黑边。
_INJ_PY = ("import fcntl, termios, sys, os, base64\n"
           "fd = os.open(sys.argv[1], os.O_RDWR)\n"
           "d = base64.b64decode(sys.argv[2])\n"
           "for i in range(len(d)):\n"
           "    fcntl.ioctl(fd, termios.TIOCSTI, d[i:i+1])\n")
_RED = (255, 0, 0)


def _need_pil():
    try:
        from PIL import Image, ImageChops, ImageDraw, ImageStat
        return Image, ImageChops, ImageDraw, ImageStat
    except ImportError:
        raise VMError("vm_term 需要 Pillow：%s -m pip install pillow" % sys.executable)


def _ps(script, *a, timeout=60):
    return run_proc(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File",
                     os.path.join(HERE, script)] + list(a), timeout, utf8=True)


def _guest_tty(vm, args):
    if args.get("tty"):
        return args["tty"]
    # Xshell 的会话来自宿主机 IP（host 列形如 (192.168.x.x)）；桌面里的本地终端 host 列是 (:0)，要排除
    rc, out, _ = ssh_run(vm, "who -u", 20)
    cand = []
    for l in out.splitlines():
        t = l.split()
        if len(t) >= 7 and t[1].startswith("pts/") and re.fullmatch(r"\(\d+\.\d+\.\d+\.\d+\)", t[-1]):
            idle = t[4]
            secs = 0 if idle == "." else (int(idle[:2]) * 3600 + int(idle[3:5]) * 60 if re.fullmatch(r"\d\d:\d\d", idle) else 10 ** 9)
            cand.append((secs, "/dev/" + t[1]))
    if not cand:
        raise VMError("客户机上没有来自宿主机的 pts 会话（Xshell 连上了吗？）；也可以用 tty 参数手动指定")
    return sorted(cand)[0][1]       # 多个会话时取最近有操作的；不对就传 tty


def _inject(vm, tty, text):
    b = base64.b64encode(text.encode("utf-8")).decode()
    rc, o, e = ssh_run(vm, "py=$(command -v python3 || command -v python); $py /tmp/.vmcp_inj.py %s %s" % (q(tty), q(b)), 30)
    if rc != 0:
        raise VMError("注入失败（需要 root 且内核允许 TIOCSTI）: " + (e or o).strip()[:160])


def _term_top(im):
    px = im.load(); W, H = im.size; x = int(W * 0.55)
    for y in range(120, H - 40):
        if all(px[x, y + k] == (0, 0, 0) for k in range(30)):
            return y
    raise VMError("截图里找不到终端区域")


def _row_band(y0, r, ph):
    return y0 + ph * r, y0 + ph * (r + 1)


def _row_ink(g, y0, r, ph):
    """本行亮像素数；空心光标的下沿会溢到下一行，只有几十个像素，用阈值排除。"""
    b = _row_band(y0, r, ph)
    return g.crop((8, b[0], g.width - 40, b[1])).point(lambda v: 255 if v > 140 else 0).histogram()[255]


def _last_text_row(g, y0, ph, nrows):
    return max((r for r in range(nrows) if _row_ink(g, y0, r, ph) > 80), default=-1)


def _prompt_tpl(g, y0, ph, nrows, w):
    """用屏幕最后一个提示符行的前 w 像素当模板（各行前几个字符相同即可，cwd 变化不影响）。"""
    r = _last_text_row(g, y0, ph, nrows)
    if r < 0:
        return None
    b = _row_band(y0, r, ph)
    return g.crop((14, b[0] + 7, 14 + w, b[1] - 4))


def _is_prompt(g, y0, r, ph, tpl):
    if tpl is None:
        return False
    _, ImageChops, _, ImageStat = _need_pil()
    b = _row_band(y0, r, ph)
    c = g.crop((14, b[0] + 7, 14 + tpl.width, b[1] - 4))
    return ImageStat.Stat(ImageChops.difference(c, tpl)).mean[0] < 10


def _prompt_rows(g, y0, ph, nrows, tpl):
    return [r for r in range(nrows) if _is_prompt(g, y0, r, ph, tpl)]


def _same_img(a, b):
    _, ImageChops, _, _ = _need_pil()
    d = ImageChops.difference(a.convert("L"), b.convert("L")).point(lambda v: 255 if v > 40 else 0)
    return d.histogram()[255] < 60


def _same_row(gA, yA, ra, gB, yB, rb, ph):
    _, ImageChops, _, ImageStat = _need_pil()
    a = gA.crop((8, _row_band(yA, ra, ph)[0], gA.width - 40, _row_band(yA, ra, ph)[1]))
    b = gB.crop((8, _row_band(yB, rb, ph)[0], gB.width - 40, _row_band(yB, rb, ph)[1]))
    return ImageStat.Stat(ImageChops.difference(a, b)).mean[0] < 1.5


def _locate_scrolled(gA, yA, gB, yB, ph, nrows, tplA):
    """输出很长时：用执行前后的历史行对比算出滚动量，得到第一条命令在执行后屏幕里的行号；滚出屏幕返回 None。"""
    r0 = max(_last_text_row(gA, yA, ph, nrows), 0)
    for s in range(0, r0):
        n = r0 - s
        miss = sum(1 for k in range(n) if not _same_row(gA, yA, s + k, gB, yB, k, ph))
        if miss <= min(2, n // 3):
            return r0 - s
    return 0 if _is_prompt(gB, yB, 0, ph, tplA) else None


def _draw_box(im, y0, r, ph):
    _, _, ImageDraw, _ = _need_pil()
    px = im.load(); b = _row_band(y0, r, ph)
    if r < 0 or b[1] > im.height:
        return
    xs = [x for x in range(8, im.width - 40) for y in range(b[0], b[1], 2)
          if max(px[x, y]) > 90 and not (px[x, y][0] < 90 and px[x, y][1] > 150 and px[x, y][2] < 90)]
    if not xs:
        return
    cols = sorted(set(xs)); cut = cols[-1]
    for a, c in zip(cols, cols[1:]):
        if c - a > 120:
            cut = a; break
    xs = [x for x in xs if x <= cut]
    d = ImageDraw.Draw(im); bb = (max(2, min(xs) - 9), b[0] + 2, max(xs) + 9, b[1] - 2)
    for k in range(3):
        d.rectangle((bb[0] + k, bb[1] + k, bb[2] - k, bb[3] - k), outline=_RED)


def _crop_black(im):
    """去掉 PrintWindow 带来的纯黑窗口外边，并把被裁细的红框左边补齐。"""
    bb = im.convert("L").point(lambda v: 255 if v > 12 else 0).getbbox()
    c = im.crop(bb) if bb else im
    p = c.load()
    for y in range(c.height):
        if p[0, y] == _RED or p[1, y] == _RED:
            for x in range(3):
                p[x, y] = _RED
    return c


def tool_vm_term(args):
    """往 Xshell 会话里敲命令并截图（不抢焦点）。commands 里每条按回车执行；red 指定给前几条命令画红框。"""
    need(args, "commands")
    if not IS_WIN:
        raise VMError("vm_term 只支持 Windows 宿主机（Xshell）")
    Image, _, _, _ = _need_pil()
    vm = resolve(args)
    if not vm.get("ssh"):
        raise VMError("vm_term 需要配置 ssh（用来往终端注入命令）")
    cmds = [str(c) for c in args["commands"]]
    sc = cfg().get("screenshot", {})
    proc = args.get("process") or sc.get("prefer_window") or "Xshell"
    ph = int(sc.get("term_row_px", 34)); cw = float(sc.get("term_col_px", 17.1))
    red = int(args.get("red", 1)); wait = float(args.get("wait", 1.5)); tmo = float(args.get("timeout", 10))
    mode = args.get("mode", "sh"); mode_after = args.get("mode_after") or mode
    nchars = 5 if mode == "gdb" else int(args.get("prompt_chars", 6))
    tplw = int(nchars * cw)
    name = safe_name(args.get("name"), "term_%d" % int(time.time() * 1000))
    save_dir = os.path.abspath(args.get("save_dir") or os.path.join(HERE, "shots")); os.makedirs(save_dir, exist_ok=True)
    out = os.path.join(save_dir, name + ".png"); tmp = os.path.join(tempfile.gettempdir(), "vmcp_term_tmp.png")
    tty = _guest_tty(vm, args)
    rc, rows_s, _ = ssh_run(vm, "stty -F %s size 2>/dev/null" % q(tty), 15)
    nrows = int(rows_s.split()[0]) if rows_s.split() else 22
    ssh_run(vm, "echo %s | base64 -d > /tmp/.vmcp_inj.py" % q(base64.b64encode(_INJ_PY.encode()).decode()), 20)

    def grab():
        rc, o = _ps("xshell-grab.ps1", "-Out", tmp, "-ProcessName", proc)
        if '"found":true' not in o:
            raise VMError("没找到 %s 窗口：%s" % (proc, o[:160]))
        return Image.open(tmp).convert("RGB").copy()

    stealth = args.get("stealth", True)
    if stealth:
        rc, o = _ps("xshell-cloak.ps1", "-Mode", "on")
        if rc != 0 or "cloaked" not in o:
            raise VMError("隐形叠加层启用失败: " + o[:160])
    try:
        A = grab(); yA = _term_top(A); gA = A.convert("L")
        tplA = _prompt_tpl(gA, yA, ph, nrows, tplw)
        for c in cmds:
            _inject(vm, tty, c + "\n"); time.sleep(0.25)
        if args.get("send_after"):
            time.sleep(wait); _inject(vm, tty, args["send_after"])
        time.sleep(wait)
        t0 = time.time(); prev = None; settled = False; B = None
        while time.time() - t0 < tmo:
            B = grab()
            gB = B.convert("L"); yB = _term_top(B)
            last = _last_text_row(gB, yB, ph, nrows)
            prompt_back = mode_after != mode or (last >= 0 and _is_prompt(gB, yB, last, ph, tplA))
            if prev is not None and _same_img(prev, B) and prompt_back:
                settled = True; break
            prev = B; time.sleep(0.8)
        if B is None:
            B = grab()
        gB = B.convert("L"); yB = _term_top(B)
        rows = []
        if args.get("long"):
            c1 = _locate_scrolled(gA, yA, gB, yB, ph, nrows, tplA)
            if c1 is not None:
                rows = [c1] + [r for r in _prompt_rows(gB, yB, ph, nrows, tplA) if r > c1]
        else:
            pr = _prompt_rows(gB, yB, ph, nrows, tplA)
            base = pr[:-1] if mode == mode_after else pr
            rows = base[-len(cmds):] if len(base) >= len(cmds) else []
        boxed = rows[:red]
        for r in boxed:
            _draw_box(B, yB, r, ph)
        if args.get("crop", True):
            B = _crop_black(B)
        B.save(out)
        if args.get("repair"):       # 二进制乱码之后：恢复字符集、清掉终端回灌到命令行的应答串、清屏
            ssh_run(vm, r"printf '\033[0m\017\033(B' > %s" % q(tty), 15)
            time.sleep(0.4); _inject(vm, tty, "\x15"); time.sleep(0.3); _inject(vm, tty, "\x0c"); time.sleep(0.6)
    finally:
        if stealth:
            _ps("xshell-cloak.ps1", "-Mode", "off")
    return {"ok": True, "image": out, "tty": tty, "settled": settled, "boxed_rows": boxed,
            "note": "" if boxed or not cmds else "命令行已滚出屏幕或没识别到提示符，未画红框"}


# ---------------- 自检 ----------------
def _port_open(host, port, t=2.0):
    try:
        with socket.create_connection((host, int(port)), t):
            return True
    except Exception:
        return False


def tool_vm_doctor(args):
    """逐项检查并给出修复建议。deep=true 时会真登录 SSH、查 Tools、探测 Xshell 窗口。"""
    deep = bool(args.get("deep", True))
    items = []

    def add(name, ok, detail="", fix=""):
        items.append({"check": name, "ok": ok, "detail": detail, **({"fix": fix} if (fix and not ok) else {})})

    add("python", True, "%s (%s)" % (sys.version.split()[0], sys.executable))
    for mod, pipn in (("paramiko", "paramiko"), ("docx", "python-docx")):
        try:
            m = __import__(mod); add("依赖 " + pipn, True, getattr(m, "__version__", "ok"))
        except ImportError:
            add("依赖 " + pipn, False, "未安装", "%s -m pip install %s" % (sys.executable, pipn))
    try:
        import PIL
        add("Pillow（可选，仅 vm_term）", True, getattr(PIL, "__version__", "ok"))
    except ImportError:
        add("Pillow（可选，仅 vm_term）", False, "未安装", "%s -m pip install pillow" % sys.executable)
    try:
        c = cfg(); add("config.json", True, "%d 台虚拟机，default=%s" % (len(vms()), c.get("default_vm")))
    except VMError as ex:
        add("config.json", False, str(ex), "复制 config.example.json 为 config.json 并填写")
        return {"ok": False, "checks": items}
    ids = [v.get("id") for v in vms()]
    if len(ids) != len(set(ids)):
        add("vm id 唯一", False, "存在重复 id: %s" % ids, "每台虚拟机 id 必须唯一")
    if c.get("default_vm") and c["default_vm"] not in ids:
        add("default_vm", False, "%r 不在 vms 里" % c["default_vm"], "改成 %s 之一" % ids)
    vp = vmrun_path()
    if os.path.isfile(vp):
        rc, lst, out = running_list()
        add("vmrun", rc == 0, "%s ; 运行中 %d 台" % (vp, len(lst)) if rc == 0 else out[:200],
            "确认 VMware Workstation 已安装，config.json 的 vmrun 指向 vmrun.exe")
    else:
        add("vmrun", False, "不存在: %s" % vp, "config.json 的 vmrun 改成真实路径")
    pw = IS_WIN and os.path.exists(os.path.join(HERE, "xshell-shot.ps1"))
    add("xshell-shot.ps1", pw, "", "文件缺失则只能用 guest/vmrun 截图")
    if IS_WIN:
        try:
            import winreg
            winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application")); wd = True
        except Exception:
            wd = False
        add("Word（仅 out_doc 需要）", wd, "已安装" if wd else "未检测到", "不需要 .doc 输出可忽略")
    sel = [resolve({"vm": args["vm"]})] if args.get("vm") else None
    for v in (sel or vms()):
        vid = v.get("id")
        try:
            _check_vm(v)
        except VMError as ex:
            add("[%s] vmx" % vid, False, str(ex), "修正 config.json 里的 vmx 路径"); continue
        on, _ = is_running(v["vmx"])
        add("[%s] 电源" % vid, True, "运行中" if on else "已关机")
        if not on:
            continue
        s = v.get("ssh")
        if s:
            up = _port_open(s["host"], s.get("port", 22))
            add("[%s] SSH 端口" % vid, up, "%s:%s" % (s["host"], s.get("port", 22)),
                "虚拟机里 sshd 没起 / IP 变了（VMnet 网段）/ 防火墙")
            if up and deep:
                try:
                    rc, o, _ = ssh_run(v, "echo ok; id -un; uname -sr", 20)
                    add("[%s] SSH 登录" % vid, rc == 0 and "ok" in o, o.replace("\n", " | ").strip()[:120])
                except VMError as ex:
                    add("[%s] SSH 登录" % vid, False, str(ex)[:200], "核对 config.json 的 ssh.user/password")
        else:
            add("[%s] SSH" % vid, True, "未配置（exec 将走 VMware Tools）")
        if deep:
            rc, t = vmrun(["checkToolsState", v["vmx"]], 30)
            tools_ok = rc == 0 and "running" in t.lower()
            add("[%s] VMware Tools" % vid, tools_ok, t[:60], "vm_tools_install action=install（快照/传文件/Tools 抓屏需要）")
            if v.get("guest_user") and tools_ok:
                rc, o = vmrun(["listProcessesInGuest", v["vmx"]], 40, v, True)
                add("[%s] guest 账号" % vid, rc == 0, "可登录客户机" if rc == 0 else o[:120],
                    "核对 guest_user/guest_password（Tools 侧账号）")
    if deep and IS_WIN and pw:
        proc = cfg().get("screenshot", {}).get("prefer_window") or "Xshell"
        from_ps = run_proc(["powershell", "-NoProfile", "-NonInteractive", "-Command",
                            "(Get-Process -Name %s -ErrorAction SilentlyContinue | Where-Object {$_.MainWindowHandle -ne 0}).Count" % proc], 20)
        n = from_ps[1].strip()
        add("宿主机窗口 %s" % proc, n not in ("", "0"), "%s 个窗口" % (n or 0), "没开也行，会自动退回 guest/vmrun 截图")
    bad = [i for i in items if not i["ok"]]
    return {"ok": not bad, "summary": "%d 项通过，%d 项有问题" % (len(items) - len(bad), len(bad)), "checks": items}


# ---------------- 答题纸 / 图形终端截图（见 README） ----------------
def tool_docx_answer_sheet(args):
    """黑白简约答题纸：题号 + 答案 + 代码框 + 终端截图，见 answer_sheet.py 顶部的 spec 说明。"""
    need(args, "out_docx", "blocks")
    _need_docx()
    sys.path.insert(0, HERE)
    import answer_sheet
    spec = {k: args[k] for k in ("title", "subtitle", "info", "blocks", "out_docx") if k in args}
    try:
        out_docx = answer_sheet.build(spec, base_dir=os.path.abspath(args.get("base_dir") or os.getcwd()))
    except (KeyError, ValueError, OSError) as ex:
        raise VMError("答题纸生成失败: %s: %s" % (type(ex).__name__, ex))
    out = {"ok": True, "docx": out_docx, "blocks": len(args["blocks"])}
    if args.get("out_doc"):
        dst = os.path.abspath(args["out_doc"])
        rc, o = _word_convert(out_docx, dst)
        if rc == 0 and os.path.exists(dst):
            out["doc"] = dst
        else:
            out["doc_error"] = o[:200] or "转换失败（本机装了 Word 吗？）"
    return out


def tool_vm_gui_term(args):
    """在客户机桌面开真终端（mate-terminal/xterm），xdotool 打字，截图并给命令画红框；提示符里带黄色姓名。"""
    need(args, "commands", "prompt_name")
    _need_pil()
    vm = resolve(args)
    if not vm.get("ssh"):
        raise VMError("vm_gui_term 需要配置 ssh")
    sys.path.insert(0, HERE)
    import gui_term
    if args.get("close"):
        gui_term.close(vm)
        return {"ok": True, "closed": True}
    name = safe_name(args.get("name"), "gui_%d" % int(time.time() * 1000))
    save_dir = os.path.abspath(args.get("save_dir") or os.path.join(HERE, "shots")); os.makedirs(save_dir, exist_ok=True)
    out = os.path.join(save_dir, name + ".png")
    try:
        gui_term.shot(vm, [str(c) for c in args["commands"]], out, args["prompt_name"],
                      prompt_prefix=args.get("prompt_prefix", ""), waits=args.get("wait", 2.5),
                      cols=int(args.get("cols", 110)), rows=int(args.get("rows", 26)),
                      red=args.get("red", True), clear=args.get("clear", True), fresh=args.get("fresh", False))
    except (ValueError, RuntimeError) as ex:
        raise VMError(str(ex))
    return {"ok": True, "image": out}


# ---------------- 注册表 ----------------
VMARG = {"type": "string", "description": "虚拟机 id（config.vms），默认 default_vm"}
OBJ = lambda props, req=(): {"type": "object", "properties": props, "required": list(req)}
RO = {"readOnlyHint": True}

TOOLS = {
    "vm_doctor": ("一键自检：配置 / vmrun / 依赖 / SSH / Tools / 截图 / Word，并给出修复建议",
                  OBJ({"vm": VMARG, "deep": {"type": "boolean", "description": "默认 true：真登录 SSH、查 Tools"}}), tool_vm_doctor, RO),
    "vm_list": ("列出已配置与正在运行的虚拟机", OBJ({}), tool_vm_list, RO),
    "vm_info": ("虚拟机状态：电源、快照、Tools 状态", OBJ({"vm": VMARG}), tool_vm_info, RO),
    "vm_power": ("电源：on / off(shutdown) / reboot / suspend / reset / status；mode=soft|hard",
                 OBJ({"vm": VMARG, "action": {"type": "string", "enum": ["on", "off", "shutdown", "reboot", "suspend", "reset", "status"]},
                      "mode": {"type": "string", "enum": ["soft", "hard"]}, "nogui": {"type": "boolean"},
                      "timeout": {"type": "integer"}}, ["action"]), tool_vm_power, None),
    "vm_snapshot": ("快照：list / create / revert / delete（revert/delete 不可逆，慎用）",
                    OBJ({"vm": VMARG, "action": {"type": "string", "enum": ["list", "create", "revert", "delete"]},
                         "name": {"type": "string"}, "delete_children": {"type": "boolean"}}, ["action"]), tool_vm_snapshot, None),
    "vm_exec": ("客户机执行命令（有 SSH 走 SSH，否则用 VMware Tools 并取回输出）",
                OBJ({"vm": VMARG, "command": {"type": "string"}, "timeout": {"type": "integer"}}, ["command"]), tool_vm_exec, None),
    "vm_guest_run": ("用 VMware Tools 直接跑客户机程序（无需 SSH；默认 -interactive，可 interactive=false）",
                     OBJ({"vm": VMARG, "program": {"type": "string"}, "args": {"type": "array", "items": {"type": "string"}},
                          "interactive": {"type": "boolean"}, "timeout": {"type": "integer"}}, ["program"]), tool_vm_guest_run, None),
    "vm_copy_file": ("宿主机↔客户机拷单个文件（先 VMware Tools，失败退回 SFTP）",
                     OBJ({"vm": VMARG, "direction": {"type": "string", "enum": ["to_guest", "from_guest"]},
                          "host_path": {"type": "string"}, "guest_path": {"type": "string"}},
                         ["direction", "host_path", "guest_path"]), tool_vm_copy_file, None),
    "vm_screenshot": ("截图：宿主机窗口（Xshell）→ 客户机 X11 → VMware Tools 抓屏",
                      OBJ({"vm": VMARG, "name": {"type": "string"}, "save_dir": {"type": "string"},
                           "target": {"type": "string", "enum": ["auto", "window", "xshell", "guest", "x11", "vmrun"]},
                           "process": {"type": "string"}}), tool_vm_screenshot, None),
    "vm_type": ("往客户机可见终端按字面打字（需 tmux 会话；enter=false 不回车）",
                OBJ({"vm": VMARG, "text": {"type": "string"}, "enter": {"type": "boolean"}, "settle": {"type": "number"}}, ["text"]),
                tool_vm_type, None),
    "vm_capture": ("连发多条命令 + 回终端文本 + 截图（tmux 模式）",
                   OBJ({"vm": VMARG, "commands": {"type": "array", "items": {"type": "string"}}, "wait": {"type": "number"},
                        "settle": {"type": "number"}, "scrollback": {"type": "integer"}, "name": {"type": "string"},
                        "save_dir": {"type": "string"}, "screenshot": {"type": "boolean"}}), tool_vm_capture, None),
    "vm_term": ("往 Xshell 会话里敲命令并截图：不抢焦点、不清屏，自动给命令行画红框并裁黑边（需 Pillow，仅 Windows）。"
                "输出很长的 cat 请设 long=true；cat 二进制后设 repair=true",
                OBJ({"vm": VMARG, "commands": {"type": "array", "items": {"type": "string"}},
                     "red": {"type": "integer", "description": "给前几条命令画红框，默认 1"},
                     "mode": {"type": "string", "enum": ["sh", "gdb"], "description": "执行前的提示符类型"},
                     "mode_after": {"type": "string", "enum": ["sh", "gdb"], "description": "执行后的提示符类型（启动/退出 gdb 时与 mode 不同）"},
                     "long": {"type": "boolean"}, "repair": {"type": "boolean"},
                     "send_after": {"type": "string", "description": "等待后再补发的输入，如退出 gdb 时的 \"y\\n\""},
                     "wait": {"type": "number"}, "timeout": {"type": "number"},
                     "name": {"type": "string"}, "save_dir": {"type": "string"}, "tty": {"type": "string"},
                     "stealth": {"type": "boolean"}, "crop": {"type": "boolean"},
                     "prompt_chars": {"type": "integer"}, "process": {"type": "string"}}, ["commands"]),
                tool_vm_term, None),
    "vm_boot": ("开机 → 等 SSH → （可选）准备可见终端会话 + 关屏保",
                OBJ({"vm": VMARG, "nogui": {"type": "boolean"}, "boot_timeout": {"type": "integer"},
                     "prepare": {"type": "boolean"}}), tool_vm_boot, None),
    "vm_awake": ("阻止客户机屏幕休眠/屏保：xset -dpms + GNOME/MATE 空闲策略", OBJ({"vm": VMARG}), tool_vm_awake, None),
    "vm_autologin": ("配置/关闭图形自动登录（GDM/LightDM，改前自动备份 .vmcp.bak）",
                     OBJ({"vm": VMARG, "enable": {"type": "boolean"}, "user": {"type": "string"}}), tool_vm_autologin, None),
    "vm_tools_install": ("VMware Tools：status / install / upgrade（优先 open-vm-tools 包，退回 vmrun installTools）",
                         OBJ({"vm": VMARG, "action": {"type": "string", "enum": ["status", "install", "upgrade"]},
                              "method": {"type": "string", "enum": ["auto", "package", "iso"]},
                              "timeout": {"type": "integer"}}), tool_vm_tools_install, None),
    "docx_build": ("按规范生成 Word：宋体小四 / 1.5 倍行距 / 三线表；blocks: heading/text/code/image/table/pagebreak",
                   OBJ({"template": {"type": "string"}, "out_docx": {"type": "string"}, "out_doc": {"type": "string"},
                        "anchor": {"type": "string"}, "body_pt": {"type": "number"}, "line_spacing": {"type": "number"},
                        "blocks": {"type": "array", "items": {"type": "object"}}}, ["out_docx"]), tool_docx_build, None),
    "docx_answer_sheet": ("黑白简约答题纸（宋体小四、无颜色、代码框、截图加灰框和图注）：blocks 类型 section/question/line/hint/label/text/item/code/image/pagebreak，"
                          "title/subtitle/info 生成抬头；out_doc 需要本机 Word",
                          OBJ({"out_docx": {"type": "string"}, "out_doc": {"type": "string"}, "title": {"type": "string"},
                               "subtitle": {"type": "string"}, "info": {"type": "array", "items": {"type": "array"}},
                               "base_dir": {"type": "string", "description": "blocks 里相对路径（图片/代码文件）的基准目录"},
                               "blocks": {"type": "array", "items": {"type": "object"}}}, ["out_docx", "blocks"]),
                          tool_docx_answer_sheet, None),
    "vm_gui_term": ("没有 Xshell 会话时的截图：在客户机桌面开真终端，xdotool 打字，ffmpeg 抓屏裁剪并画红框；提示符带黄色姓名（命令须为 ASCII）",
                    OBJ({"vm": VMARG, "commands": {"type": "array", "items": {"type": "string"}},
                         "prompt_name": {"type": "string", "description": "提示符里显示的黄色姓名"},
                         "prompt_prefix": {"type": "string", "description": "提示符前缀，如 \"(base) \""},
                         "wait": {"type": "number", "description": "每条命令后等待秒数"},
                         "cols": {"type": "integer"}, "rows": {"type": "integer"},
                         "red": {"type": "boolean"}, "clear": {"type": "boolean"}, "fresh": {"type": "boolean"},
                         "close": {"type": "boolean", "description": "只关闭终端窗口"},
                         "name": {"type": "string"}, "save_dir": {"type": "string"}}, ["commands", "prompt_name"]),
                    tool_vm_gui_term, None),
}
ALIASES = {"doc_build": "docx_build"}       # 兼容旧名（不出现在 tools/list）


def _coerce(schema, args):
    for k, p in (schema.get("properties") or {}).items():
        v = args.get(k)
        if v is None:
            continue
        t = p.get("type")
        try:
            if t == "integer" and not isinstance(v, bool):
                args[k] = int(float(v))
            elif t == "number" and not isinstance(v, bool):
                args[k] = float(v)
            elif t == "boolean" and isinstance(v, str):
                args[k] = v.strip().lower() in ("1", "true", "yes", "y", "on")
        except (TypeError, ValueError):
            raise VMError("参数 %s 应为 %s，收到 %r" % (k, t, v))
    return args


def call_tool(name, args):
    name = ALIASES.get(name, name)
    if name not in TOOLS:
        raise VMError("未知工具 %r" % name)
    if not isinstance(args, dict):
        raise VMError("arguments 必须是对象")
    _, schema, fn, _ = TOOLS[name]
    args = _coerce(schema, dict(args))
    need(args, *schema.get("required", []))
    return fn(args)


# ---------------- JSON-RPC ----------------
def _err(rid, code, msg):
    return {"jsonrpc": "2.0", "id": rid, "error": {"code": code, "message": msg}}


def handle(req):
    if not isinstance(req, dict):
        return _err(None, -32600, "Invalid Request")
    m = req.get("method"); rid = req.get("id")
    if m is None:                                # 客户端的响应包，忽略
        return None
    if m == "initialize":
        return {"jsonrpc": "2.0", "id": rid, "result": {
            "protocolVersion": (req.get("params") or {}).get("protocolVersion") or "2025-06-18",
            "capabilities": {"tools": {"listChanged": False}},
            "serverInfo": {"name": "vmware-mcp", "version": VERSION}}}
    if m.startswith("notifications/") or m == "initialized":
        return None
    if m == "ping":
        return {"jsonrpc": "2.0", "id": rid, "result": {}}
    if m == "tools/list":
        tl = []
        for n, (d, s, _, ann) in TOOLS.items():
            t = {"name": n, "description": d, "inputSchema": s}
            if ann:
                t["annotations"] = ann
            tl.append(t)
        return {"jsonrpc": "2.0", "id": rid, "result": {"tools": tl}}
    if m == "tools/call":
        p = req.get("params") or {}
        try:
            res = call_tool(p.get("name"), p.get("arguments") or {})
            ok = res.get("ok", True) if isinstance(res, dict) else True
            text = json.dumps(res, ensure_ascii=False)
        except Exception as ex:
            if not isinstance(ex, VMError):
                log(traceback.format_exc())
            ok = False
            text = "ERROR: %s%s" % ("" if isinstance(ex, VMError) else type(ex).__name__ + ": ", ex)
        return {"jsonrpc": "2.0", "id": rid, "result": {"content": [{"type": "text", "text": text}], "isError": not ok}}
    if rid is not None:
        return _err(rid, -32601, "unknown method " + str(m))
    return None


_OUT_LOCK = threading.Lock()


def _emit(obj):
    with _OUT_LOCK:
        sys.stdout.write(json.dumps(obj, ensure_ascii=False) + "\n")
        sys.stdout.flush()


def _process(line):
    try:
        try:
            req = json.loads(line)
        except ValueError:
            _emit(_err(None, -32700, "Parse error")); return
        if isinstance(req, list):                # JSON-RPC 批量
            rs = [r for r in (handle(x) for x in req) if r is not None]
            if rs:
                _emit(rs)
            return
        resp = handle(req)
        if resp is not None:
            _emit(resp)
    except Exception:
        log(traceback.format_exc())


def main():
    # MCP 规定 UTF-8；Windows 管道默认是 GBK，中文/特殊字符会乱码甚至崩溃
    for st, kw in ((sys.stdin, {}), (sys.stdout, {"newline": "\n"}), (sys.stderr, {})):
        try:
            st.reconfigure(encoding="utf-8", errors="replace", **kw)
        except Exception:
            pass
    from concurrent.futures import ThreadPoolExecutor
    pool = ThreadPoolExecutor(max_workers=6)     # 长任务（vm_boot 等）不阻塞 ping 和并行调用
    for line in sys.stdin:
        line = line.strip()
        if line:
            pool.submit(_process, line)
    pool.shutdown(wait=True)


if __name__ == "__main__":
    main()
