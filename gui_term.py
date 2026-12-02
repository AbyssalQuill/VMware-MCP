"""Screenshot workflow for a Linux guest WITHOUT an Xshell session: drive a real terminal window on the guest's
X desktop (mate-terminal / xterm) with xdotool, grab it with ffmpeg x11grab, crop to the terminal, and draw
red boxes around the command lines. Used for lab reports / answer sheets (see README "GUI terminal screenshots").

Needs on the guest: xdotool, ffmpeg, a logged-in X session (default display :0) and mate-terminal or xterm.
Needs on the host: paramiko, Pillow.

The prompt shows a YELLOW name (so every screenshot carries the student's name): PS1 = "<prefix><name>@host:cwd$ ".
Limitation: xdotool breaks the keymap on non-ASCII text, so typed commands must be ASCII (put Chinese in files
and upload them with vm_copy_file; Chinese program OUTPUT is fine).
"""
import io, os, re, shlex, time

_STATE = {}          # vm id -> {"wid": ..., "name": ..., "kind": ...}


def _vm_gui(vm):
    g = dict(vm.get("gui") or {})
    ssh = vm.get("ssh") or {}
    g.setdefault("host", ssh.get("host"))
    g.setdefault("port", ssh.get("port", 22))
    g.setdefault("user", vm.get("guest_user") or ssh.get("user"))
    g.setdefault("password", vm.get("guest_password") if g["user"] == vm.get("guest_user") else ssh.get("password"))
    g.setdefault("display", vm.get("display") or ":0")
    g.setdefault("terminal", "mate-terminal")
    g.setdefault("font", "Monospace 12")
    g.setdefault("cwd", "~")
    return g


def _connect(g):
    import paramiko
    cl = paramiko.SSHClient()
    cl.set_missing_host_key_policy(paramiko.AutoAddPolicy())
    cl.connect(g["host"], g["port"], g["user"], g["password"], timeout=15, allow_agent=False, look_for_keys=False)
    return cl


def _sh(g, cmd, timeout=60):
    env = "export DISPLAY=%s XAUTHORITY=%s; " % (g["display"], g.get("xauthority") or "$HOME/.Xauthority")
    cl = _connect(g)
    try:
        _, out, _ = cl.exec_command(env + cmd, timeout=timeout)
        o = out.read().decode("utf-8", "replace")
        out.channel.recv_exit_status()
        return o.strip()
    finally:
        cl.close()


def _setup(g, name, prefix, host_label):
    """rc file with the yellow-name prompt; terminal profile (font, dark colours) for mate-terminal."""
    ps1 = prefix + r"\[\e[1;33m\]" + name + r"\[\e[0m\]\[\e[1;32m\]@" + host_label + r"\[\e[0m\]:\[\e[1;34m\]\w\[\e[0m\]\$ "
    rc = "source ~/.bashrc 2>/dev/null\nPS1=" + shlex.quote(ps1) + "\nunset PROMPT_COMMAND\n"
    _sh(g, "mkdir -p ~/.vmcp && printf %s " + shlex.quote(rc) + " > ~/.vmcp/gui_rc")
    if g["terminal"] == "mate-terminal":
        _sh(g, "export DBUS_SESSION_BUS_ADDRESS=unix:path=/run/user/$(id -u)/bus; "
               "P=org.mate.terminal.profile:/org/mate/terminal/profiles/default/; "
               "gsettings set $P use-system-font false; gsettings set $P font %s; "
               "gsettings set $P use-theme-colors false; gsettings set $P background-color '#1E1E1E'; "
               "gsettings set $P foreground-color '#E8E8E8'; gsettings set $P scrollbar-position hidden"
            % shlex.quote(g["font"]))
    # Caps Lock left on by a previous session turns every typed command into upper case
    if "on" in _sh(g, "xset q | grep -o 'Caps Lock: *o[nf]*'").split(":")[-1]:
        _sh(g, "xdotool key Caps_Lock")


def _open(g, cols, rows, x, y):
    _sh(g, "pkill -f '[v]mcp-gui-term' ; sleep 0.4")
    cwd = g["cwd"]
    if g["terminal"] == "xterm":
        fs = re.search(r"(\d+)", g["font"]); fs = fs.group(1) if fs else "12"
        launch = ("xterm -title vmcp-gui-term -geometry %dx%d+%d+%d -fa Monospace -fs %s -bg '#1E1E1E' -fg '#E8E8E8' "
                  "-e bash --rcfile $HOME/.vmcp/gui_rc" % (cols, rows, x, y, fs))
    else:
        launch = ("mate-terminal --hide-menubar --title=vmcp-gui-term --geometry=%dx%d+%d+%d "
                  "-e 'bash --rcfile '$HOME'/.vmcp/gui_rc'" % (cols, rows, x, y))
    _sh(g, "(cd %s && setsid nohup %s) >/dev/null 2>&1 < /dev/null &" % (cwd, launch))
    wid = ""
    for _ in range(24):
        time.sleep(0.5)
        wid = _sh(g, "xdotool search --name vmcp-gui-term | head -1")
        if wid:
            break
    if not wid:
        raise RuntimeError("terminal window did not appear on %s (is an X session logged in?)" % g["display"])
    time.sleep(1.0)
    return wid


def _screen_locked(g):
    """True when a screensaver / lock screen is up. We never type into it: keystrokes would go to the password box."""
    out = _sh(g, "(ukui-screensaver-command --query || mate-screensaver-command -q || gnome-screensaver-command -q) 2>&1 | head -2")
    low = out.lower()
    if not out:
        return False
    if "未激活" in out or "inactive" in low or "not active" in low:
        return False
    return "激活" in out or "active" in low


def _focus(g, wid):
    _sh(g, "xdotool windowactivate %s 2>/dev/null; xdotool windowfocus %s" % (wid, wid))


def _type_line(g, wid, text, wait):
    _focus(g, wid)
    _sh(g, "xdotool type --delay 12 -- %s && xdotool key Return" % shlex.quote(text))
    time.sleep(wait)


def _grab(g, local_path, cols, rows):
    from PIL import Image, ImageChops
    cl = _connect(g)
    try:
        env = "export DISPLAY=%s XAUTHORITY=%s; " % (g["display"], g.get("xauthority") or "$HOME/.Xauthority")
        _, o, _ = cl.exec_command(env + "xdotool getdisplaygeometry")
        w, h = o.read().decode().split()
        _, o, _ = cl.exec_command(env + "ffmpeg -loglevel error -y -f x11grab -video_size %sx%s -i %s -frames:v 1 /tmp/vmcp_gui.png"
                                  % (w, h, g["display"]))
        o.channel.recv_exit_status()
        sf = cl.open_sftp(); sf.get("/tmp/vmcp_gui.png", local_path); sf.close()
    finally:
        cl.close()
    im = Image.open(local_path).convert("RGB")
    W, H = im.size
    bg = Image.new("RGB", im.size, (30, 30, 30))
    m = ImageChops.difference(im, bg).convert("L").point(lambda v: 255 if v < 3 else 0)
    cols_ = [i for i, v in enumerate(m.resize((W, 1), Image.BOX).getdata()) if v > 80]
    rows_ = [i for i, v in enumerate(m.resize((1, H), Image.BOX).getdata()) if v > 80]
    im = im.crop((cols_[0], rows_[0], cols_[-1] + 1, rows_[-1] + 1))
    im.save(local_path)
    return im


def _redbox(path, prefix_cells, name_cells, cols, rows, n_boxes):
    """Prompt rows are the rows with bold-yellow pixels over the name; box the first n_boxes of them."""
    from PIL import Image, ImageDraw
    im = Image.open(path).convert("RGB")
    W, H = im.size
    px = im.load()
    cw, rh = W / cols, H / rows
    x0, x1 = int(prefix_cells * cw) + 2, int((prefix_cells + name_cells) * cw) - 2
    hits = {}
    for y in range(H):
        n = sum(1 for x in range(x0, x1) if px[x, y][0] > 220 and px[x, y][1] > 200 and px[x, y][2] < 130)
        if n >= 3:
            hits[int(y // rh)] = hits.get(int(y // rh), 0) + n
    prompt_rows = [r for r in sorted(hits) if hits[r] >= 20]
    d = ImageDraw.Draw(im)
    for r in prompt_rows[:n_boxes]:
        ya, yb = int(r * rh), min(int((r + 1) * rh), H)
        right = 0
        for x in range(W - 1, 0, -1):
            if any(max(abs(px[x, y][i] - 30) for i in range(3)) > 25 for y in range(ya + 3, yb - 3)):
                right = x; break
        if right > x1:                       # skip an empty prompt (only the cursor block after the prompt)
            d.rectangle([1, ya + 1, right + 5, yb - 2], outline=(255, 0, 0), width=2)
    im.save(path)
    return len(prompt_rows)


def shot(vm, commands, out_path, prompt_name, prompt_prefix="", waits=2.5, cols=110, rows=26, x=60, y=30,
         red=True, clear=True, fresh=False, host_label=None, keep_open=True):
    """Type the commands one by one into the guest terminal and save one cropped screenshot to out_path."""
    for c in commands:
        if any(ord(ch) > 127 for ch in c):
            raise ValueError("commands must be ASCII (xdotool breaks on CJK); put Chinese text in a file instead: %r" % c)
    g = _vm_gui(vm)
    if _screen_locked(g):
        raise RuntimeError("the guest screen is locked / screensaver is active; unlock it in the VM first (vm_awake keeps it from coming back)")
    st = _STATE.get(vm["id"])
    if fresh or not st or st["name"] != prompt_name or st["prefix"] != prompt_prefix:
        _setup(g, prompt_name, prompt_prefix, host_label or (_sh(g, "hostname") or "host"))
        st = _STATE[vm["id"]] = {"wid": _open(g, cols, rows, x, y), "name": prompt_name, "prefix": prompt_prefix}
    wid = st["wid"]
    if clear:
        _focus(g, wid); _sh(g, "xdotool key ctrl+l"); time.sleep(0.4)
    if isinstance(waits, (int, float)):
        waits = [waits] * len(commands)
    for c, w in zip(commands, waits):
        _type_line(g, wid, c, w)
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    _grab(g, out_path, cols, rows)
    name_cells = sum(2 if ord(ch) > 127 else 1 for ch in prompt_name)
    prefix_cells = sum(2 if ord(ch) > 127 else 1 for ch in prompt_prefix)
    if red:
        _redbox(out_path, prefix_cells, name_cells, cols, rows, len(commands))
    if not keep_open:
        close(vm)
    return out_path


def key(vm, keys):
    g = _vm_gui(vm); st = _STATE.get(vm["id"])
    if not st:
        raise RuntimeError("no terminal open for %s; run a shot first" % vm["id"])
    _focus(g, st["wid"]); _sh(g, "xdotool key " + keys)


def close(vm):
    g = _vm_gui(vm)
    _sh(g, "pkill -f '[v]mcp-gui-term'")
    _STATE.pop(vm["id"], None)
