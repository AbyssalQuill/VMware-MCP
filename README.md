# VMware MCP（轻量版）

VMware Workstation 控制 MCP：多虚拟机 + 电源/快照 + 客户机执行 + 截图 + Word 生成 + 一键自检。
**包本体约 0.1 MB**，直接用系统 Python，不再自带运行时和依赖。

## 环境要求

- Python 3.10+，装两个包：`pip install -r requirements.txt`（paramiko、python-docx）
- VMware Workstation（`vmrun.exe`）；生成 `.doc` 才需要本机装 Word（用 PowerShell COM 转换，不需要 pywin32）
- 可选：Pillow（`vm_term`、`vm_gui_term` 的红框/裁边和 `docx_answer_sheet` 的截图裁剪要用，`pip install pillow`）
- 已不再需要：pywin32、嵌入式 runtime、vendor 目录（想完全离线可 `pip install --target vendor -r requirements.txt`，存在 `vendor/` 会自动加入 `sys.path`）

## 包内结构

```
VMware MCP/
├── server.py          服务本体（单文件）
├── config.json        你的配置（改完无需重启，下次调用自动重载）
├── config.example.json
├── run.cmd            启动器（python server.py）
├── install.py/.cmd    注册到 Claude Code / Claude Desktop / Cursor / Windsurf / Cline
├── test_server.py     离线测试；加 --live 做真机只读检查
├── xshell-shot.ps1    截宿主机窗口（前台方式，已处理高 DPI）
├── xshell-grab.ps1    PrintWindow 截图（不抢焦点，vm_term 用）
├── xshell-cloak.ps1   截图期间让 Xshell 变成不可见/点击穿透的最上层窗口，结束后原样还原（vm_term 用）
└── xshell-drive.ps1   手工往 Xshell 打字的小工具（server 不调用）
```

## 注册

```powershell
python install.py claude-code      # 用户级，等价于 claude mcp add --scope user vmware -- python server.py
python install.py all              # 探测到的客户端全写（只合并 vmware 一项，先备份 .bak）
python install.py --print          # 只打印条目
```

条目最小形态：`{"command": "<python.exe>", "args": ["<路径>\\server.py"]}`。
自检：`python test_server.py`（离线）、`python test_server.py --live`（连真虚拟机，只读）。

## 工具（19）

| 工具 | 说明 |
| --- | --- |
| `vm_doctor` | **一键自检**：配置、vmrun、依赖、SSH 端口/登录、Tools、guest 账号、Xshell 窗口、Word，附修复建议 |
| `vm_list` / `vm_info` | 已配置与运行中的虚拟机 / 单机电源、快照、Tools |
| `vm_power` | `on / off / reboot / suspend / reset / status`，`mode=soft|hard` |
| `vm_snapshot` | `list / create / revert / delete`（可 `delete_children`） |
| `vm_exec` | 有 `ssh` 走 SSH；没配就走 VMware Tools，**并取回输出** |
| `vm_guest_run` | 用 Tools 直接跑客户机程序 |
| `vm_copy_file` | 宿主机 ↔ 客户机单文件；Tools 失败自动退回 SFTP |
| `vm_screenshot` | 宿主机窗口 → 客户机 X11 → Tools `captureScreen` |
| `vm_type` / `vm_capture` | tmux 可见终端：按字面打字 / 连发命令 + 截图（`scrollback` 可取历史） |
| `vm_term` | **往 Xshell 会话里敲命令并截图**：不抢焦点、不清屏，自动给命令行画红框并裁黑边（见下面「截图工作流」） |
| `vm_boot` | 开机 → 等 SSH → 准备可见终端 → 关屏保 |
| `vm_awake` | 阻止客户机屏幕休眠 |
| `vm_autologin` | GDM/LightDM 自动登录（改前备份 `*.vmcp.bak`） |
| `vm_tools_install` | VMware Tools：`status / install / upgrade` |
| `vm_gui_term` | **没有 Xshell 会话时的截图**：在客户机桌面开真终端（mate-terminal / xterm），xdotool 打字，ffmpeg 抓屏、裁剪、给命令行画红框；提示符里带**黄色姓名**（见下面「图形终端截图」） |
| `docx_answer_sheet` | **黑白简约答题纸**：题号 + 答案 + 代码框 + 终端截图（灰框 + 图注）；`out_doc` 需要本机 Word（见「答题纸」） |
| `docx_build` | 宋体小四 / 1.5 倍行距 / 三线表；`heading/text/code/image/table/pagebreak` |

所有 `vm_*` 都接受 `vm`（`vms[].id` 或 `name`，大小写不敏感），省略取 `default_vm`。

## 图形终端截图（vm_gui_term）

没有 Xshell 会话（或虚拟机本身有桌面）时用。例（bigdata4 是 Ubuntu + MATE/UKUI 桌面）：

```
vm_gui_term {"vm": "bigdata4", "prompt_name": "张三", "prompt_prefix": "(base) ",
             "commands": ["ls -l /home/hadoop/data/", "python -V"], "name": "demo", "save_dir": "shots"}
```

- 客户机需要 `xdotool`、`ffmpeg`、已登录的 X 会话（默认 `:0`）和 `mate-terminal` 或 `xterm`；宿主机需要 Pillow。
- SSH 账号默认用 `guest_user/guest_password`（要和桌面登录用户一致，否则截不到），也可在 vm 里加 `"gui": {"user","password","display","xauthority","terminal","font","cwd"}` 覆盖。
- 提示符是 `<prefix><prompt_name>@主机:路径$`，名字是**加粗黄色**，每张截图都带着名字；终端深色底（1E1E1E）、字体 `Monospace 12`、110×26。
- 每次截图前先 Ctrl+L 清屏，所以命令总在最上面；红框按「黄色名字所在的行」找提示符行，只框前 N 条命令（N=命令条数），格子宽高由截图尺寸除以行列数得出，换字体也不用校准。
- 截图 = 整个桌面抓屏后按终端底色裁到只剩终端，不带标题栏。
- **命令必须是 ASCII**：xdotool 打中文会把键盘映射打乱。含中文的脚本先用 `vm_copy_file` 传上去，程序输出里的中文没问题。
- **锁屏检测**：屏保/锁屏激活时直接报错，不会往锁屏密码框里打字（打了会变成一次次认证失败）。用 `vm_awake` 或在虚拟机里手动解锁。
- 另一个坑：虚拟机里 Caps Lock 开着会让所有命令变大写，`vm_gui_term` 开终端前会检测并关掉。
- 连着调用时复用同一个终端窗口；`prompt_name` / `prompt_prefix` 变了或 `fresh=true` 会重开；`close=true` 关窗口。

## 答题纸（docx_answer_sheet）

「题号 + 答案」型作业（主观题答题纸）用。风格：A4、宋体小四 1.5 倍行距、黑体标题、**纯黑白**（无底色、无页眉、无表格线，只有代码框一圈细灰线），页脚「第N页　共M页」，关闭中英文自动加空格（`25数据2` 不会变成 `25 数据 2`）。

`blocks` 类型：`section` 大题标题 / `question` 小题号 + 简称 / `line` 一行答案（填空题） / `hint` 一句话思路 / `label` 粗体小标签（命令、代码、运行结果） / `code`（`lines` 或 `file`，行数 > 12 允许跨页） / `image`（深色终端截图会自动裁掉底部空白，加灰框和「图N　说明」） / `item` 步骤（`prefix` 写 `(1)　`，`keep` 让它和下面的代码框不分页） / `text` 首行缩进段落 / `pagebreak`。顶部 `title / subtitle / info`（`[["姓名","张三"],…]`）生成抬头。示例见 `examples/answer_sheet_example.json` 和 `examples/answer_sheet_preview.png`。

写作约定（用户要求）：答案像人写的，不带括号里的解释和套话；编号用 `(1)` 不用 `①`；姓名学号班级放抬头；删掉多余的线。

**PDF/预览的坑**：Word 的 `ExportAsFixedFormat` 在这台机器上会让 Word 进程崩（RPC 不可用）。用 `SaveAs2(path, 17)`（17 = PDF），而且要**重新打开**文档再另存，别在 `SaveAs2(...,0)` 存成 .doc 之后接着导出；`_word_convert` 已按这个思路改成只读打开 + `SaveAs2`。

## config.json

```json
{
 "vmrun": "D:\\虚拟机\\vmrun.exe",
 "host_type": "ws",
 "default_vm": "centos7",
 "vms": [{
  "id": "centos7", "name": "CentOS 7 64 位", "vmx": "C:\\...\\x.vmx",
  "guest_user": "root", "guest_password": "***",
  "guest_os": "linux",
  "ssh": { "host": "192.168.92.128", "port": 22, "user": "root", "password": "***", "key_file": "" },
  "desktop_user": "root", "display": ":0", "tmux_session": "demo"
 }],
 "screenshot": { "target": "auto", "prefer_window": "Xshell" },
 "docx": { "body_pt": 12, "line_spacing": 1.5 }
}
```

- `vmrun` 路径不对时会自动找默认安装目录和 PATH。
- `ssh` 可不填（`vm_exec` 走 Tools）；支持 `key_file` 密钥登录。
- `guest_user/guest_password` 是 **Tools 侧**账号（快照外的抓屏、传文件、Tools 执行要用）。
- `config.json` 里是明文密码，别发给别人；分发用 `config.example.json`。

## 截图工作流（vm_term，做实验报告用）

```
vm_term {"commands": ["gcc -E test.c -o test.i", "ls -l test.i"]}            # 默认给第 1 条命令画红框，red=2 画两条
vm_term {"commands": ["cat test.i"], "long": true}                           # 输出很长：命令滚出屏幕就不画框，直接截最后一屏
vm_term {"commands": ["cat test.o"], "long": true, "repair": true}           # 二进制：截完恢复终端并清屏
vm_term {"commands": ["gdb mul99"], "mode": "sh", "mode_after": "gdb"}       # 进入 gdb（提示符从 [root@… 变成 (gdb)）
vm_term {"commands": ["quit"], "mode": "gdb", "mode_after": "sh", "send_after": "y
"}
```

做法和踩过的坑（都已经在代码里处理了，改的时候别改回去）：

- **注入而不是模拟键盘**：命令从客户机侧用 `TIOCSTI` 写进 Xshell 那个 pts（来自宿主机 IP 的会话，桌面里的本地终端 `(:0)` 会被排除；多个会话时取最近活跃的，不对就传 `tty`）。等同真人打字，不碰 Windows 焦点，也不会把 Xshell 窗口弹出来。需要 root。
- **截图用 PrintWindow，但窗口被盖住时会抓到残影**：Xshell 被最大化的 VMware 盖住就不会重绘，滚屏后会出现残缺行。所以截图期间让 Xshell 变成 alpha=1、点击穿透、不激活的最上层窗口，肉眼看不到也点不到，结束后样式、层级、最小化状态都还原。
- **多行内容逐行注入**：一次灌十几行会让 Xshell 滚屏重绘不全，出现残影。
- **找红框位置**：用屏幕最后一个提示符行的前几个字符当模板（cwd 变了也能认），短输出直接取最后 n 条提示符行；长输出靠「执行前后历史行对比」算出滚动量。非激活窗口的空心光标下沿会溢到下一行，已用亮像素数阈值排除。
- **二进制文件 `cat`**：里面的 ENQ 字符会让终端把应答串 `Xshell` 当键盘输入灌回命令行，下一条命令会变成 `XshellXshellgcc…`。`repair=true` 会恢复字符集、Ctrl-U 清掉命令行、再清屏。
- **终端一屏只有 22 行**：`cat` 大文件（`test.i` 800 多行）只截最后一屏，别用 `head`/`tail` 改命令，也不要写注释行，报告里看起来才像真人操作。
- **提示符校准**：默认行高 34px、列宽 17.1px（Xshell 默认字体，100% 缩放），不一样的话在 `config.json` 的 `screenshot` 里加 `term_row_px` / `term_col_px`。
- **写源码用 vi**：`vi test.c` → 注入 `i` + 代码 + Esc + `:wq`，截一张 INSERT 画面，再 `cat`。vim 默认不自动缩进，逐行注入即可。

生成 Word 报告：`docx_build` 用原报告当 `template`、用 `anchor` 插在「五、上机小结」前面；步骤只放 `heading` + `image`（`width_cm` 14.4，页宽 14.65cm）；模板里的红字改黑可以直接改 XML 里的 `w:color`（`FF0000`/`C00000`）；封面别动。

**报告写作约定**（用户要求）：「五、上机小结」写 2 段内，简短自然；英文/数字与汉字之间不加空格；标题后不留空行；段落首行缩进 2 字；`docx_build` 出文档后给「步骤N」标题设 `keep_with_next`、图片段落取消 `keep_with_next`（否则标题会和图分页）。`vm_term` 的红框在输出有超过屏幕 55% 宽的行（如 UUID）时会错位，`_term_top` 会误判终端顶边，补框时把顶边固定为 218。注册到客户端的 MCP 名字不要带 `mcp`（如 `vmware`、`windows`、`autocad`）。

**封面居中**：用 `cover_center.py <docx> 学期=… 课程名称=… 学号=…`（制表位法，纯文本不用表格）。Word 居中不计行尾空格，补空格对齐会歪；模板里的 `firstLineChars` 会盖掉 `firstLine`，要先删。

**改旧 `.doc` 的坑**：别用 Word COM 在 `.doc` 上原地 `Range.Text` 改字再 `Save`——Word 里正常，WPS 打开会把改动的段落排到文档最前面且字体错乱。正确做法：`.doc` → Word 另存 `.docx` → python-docx 改 → Word 关闭快速保存 (`Options.AllowFastSave=$false`) 后整份 `SaveAs2(...,0)` 回 `.doc`。用户用 WPS 打开，交付前别只信 Word 渲染。

**Xshell 免密**：给会话配 SSH 密钥登录——`ssh-keygen -m PEM` 生成 → 公钥写入客户机 `~/.ssh/authorized_keys`（`restorecon -R ~/.ssh`）→ Xshell「工具→用户密钥管理器→导入」私钥 → 会话属性「用户身份验证」勾 Public Key 并选该密钥。手改 `.xsh` 里的 `UserKey`/`AuthMethodList` 无效（Xshell 不认手放进 UserKeys 目录的文件）。

## 这一版修掉的问题（相对旧版）

**会崩/会坏数据**
- 调用未知工具名或缺 `params` 会让整个服务进程退出 → 现在任何异常都只返回错误
- `vm_autologin` 用 `printf %s "…\n…"` 写 gdm 配置，换行变成字面 `\n`，会把 `custom.conf` 写坏 → 改 base64 写入 + 自动备份
- `install.ps1` 在 Windows PowerShell 5.1 下 `-AsHashtable` 报错后用空对象**覆盖整份客户端配置** → 换成 `install.py`（解析失败绝不覆盖，写前备份）
- stdin/stdout 用系统编码（GBK），中文/emoji 会乱码或抛 `UnicodeEncodeError` → 强制 UTF-8

**行为错误**
- `is_running` 的路径归一化把 `/` 替换成两个反斜杠，匹配不稳 → 规范化后逐行比较
- `vm_type` 用 `json.dumps` 当 shell 引号：中文变 `\uXXXX`、`$HOME` 被远端展开、`Enter` 被当按键名 → `shlex.quote` + `tmux send-keys -l`
- SSH 命令先读 stdout 再读 stderr，输出多时死锁；`timeout` 只是 socket 超时 → 同步抽取 + 整体超时
- `vm_exec` 的 Tools 回退根本拿不到输出 → 重定向到客户机临时文件再取回
- X11 截图以 root 身份且不带 `XAUTHORITY`、`runuser -u` 在 CentOS 7 不存在 → 自动探测桌面用户并用 `su`
- 截图名 `name` 可路径穿越/注入客户机 shell → 白名单清洗
- 子进程继承 MCP 的 stdin 会抢走请求、`vmrun` 输出 GBK 解码失败被误判为失败 → `stdin=DEVNULL` + ANSI 解码
- `docx_build`：`tblBorders` 位置不符合 schema（Word 可能提示损坏）、分页符无视锚点、锚点找不到静默追加、模板缺失静默用空白文档、会改动模板原有段落行距、行长不齐 `IndexError`、Word 进程泄漏 → 全部修复
- `vm_tools_install` 里一行恒为假的死代码、`dnf` 被当 `yum` 用、非 root 不处理、CentOS 7 源失效无提示 → 修复并给提示
- `xshell-shot.ps1`：高 DPI 缩放下截错区域、窗口标题含 `\` 时 JSON 失效 → DPI 感知 + `ConvertTo-Json`

**新增**：`vm_doctor`、配置热重载、并行处理请求（长任务不阻塞 `ping`）、输出截断、参数校验、`readOnlyHint` 注解、SFTP 兜底、SSH 密钥、`tools/list` 不再重复列出 `doc_build`。

## 已知取舍

- SSH 主机密钥用 `AutoAddPolicy`（不校验），只适合本机 host-only/NAT 网段的实验虚拟机。
- CentOS 7 官方源已下线，`vm_tools_install` 走包管理器会失败，需换 vault/镜像源或 `method=iso`。
- `guest_os: windows` 的 Tools 执行路径未在真机验证。
