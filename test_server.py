# -*- coding: utf-8 -*-
"""离线测试：python test_server.py   （不需要虚拟机；--live 额外跑只读真机检查）"""
import json, os, subprocess, sys, tempfile, unittest, zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import server as S


class Proto(unittest.TestCase):
    def rpc(self, *lines, raw=None):
        data = raw if raw is not None else "".join(json.dumps(l, ensure_ascii=False) + "\n" for l in lines).encode("utf-8")
        p = subprocess.run([sys.executable, os.path.join(HERE, "server.py")], input=data, capture_output=True, timeout=60)
        return [json.loads(x) for x in p.stdout.decode("utf-8").splitlines() if x.strip()], p

    def test_init_list_and_hidden_alias(self):
        r, _ = self.rpc({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}},
                        {"jsonrpc": "2.0", "method": "notifications/initialized"},
                        {"jsonrpc": "2.0", "id": 2, "method": "tools/list"})
        self.assertEqual(len(r), 2)
        names = [t["name"] for t in r[1]["result"]["tools"]]
        self.assertIn("vm_doctor", names); self.assertNotIn("doc_build", names)
        self.assertEqual(len(names), len(set(names)))

    def test_bad_inputs_do_not_kill_server(self):
        r, p = self.rpc({"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": {"name": "nope"}},
                        {"jsonrpc": "2.0", "id": 2, "method": "tools/call"},
                        {"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "vm_exec", "arguments": []}},
                        {"jsonrpc": "2.0", "id": 4, "method": "tools/call", "params": {"name": "vm_exec", "arguments": {}}},
                        {"jsonrpc": "2.0", "id": 5, "method": "nonsense"},
                        {"jsonrpc": "2.0", "id": 9, "method": "ping"})
        by = {x.get("id"): x for x in r}
        self.assertTrue(by[1]["result"]["isError"]); self.assertIn("未知工具", by[1]["result"]["content"][0]["text"])
        self.assertTrue(by[2]["result"]["isError"]); self.assertTrue(by[3]["result"]["isError"])
        self.assertIn("缺少必填参数", by[4]["result"]["content"][0]["text"])
        self.assertEqual(by[5]["error"]["code"], -32601)
        self.assertEqual(by[9]["result"], {})            # 最后的 ping 仍然有回包 → 进程没崩

    def test_garbage_and_batch(self):
        r, _ = self.rpc(raw=b'not json\n[1,2]\n[{"jsonrpc":"2.0","id":7,"method":"ping"}]\n{"jsonrpc":"2.0","id":8,"method":"ping"}\n')
        self.assertTrue(any(x.get("error", {}).get("code") == -32700 for x in r if isinstance(x, dict)))
        self.assertTrue(any(isinstance(x, dict) and x.get("id") == 8 for x in r))

    def test_utf8_roundtrip(self):
        r, _ = self.rpc({"jsonrpc": "2.0", "id": 1, "method": "tools/call",
                         "params": {"name": "vm_info", "arguments": {"vm": "不存在😀"}}})
        self.assertIn("不存在😀", r[0]["result"]["content"][0]["text"])


class Units(unittest.TestCase):
    def test_norm_path(self):
        self.assertEqual(S._normp("C:/A/B c/x.vmx"), S._normp("c:\\a\\b C\\X.VMX"))

    def test_parse_snaps(self):
        self.assertEqual(S.parse_snaps("Total snapshots: 2\r\n快照 1\r\n快照 2\r\n"), ["快照 1", "快照 2"])
        self.assertEqual(S.parse_snaps("Total snapshots: 0"), [])

    def test_safe_name(self):
        self.assertEqual(S.safe_name("../../x; rm -rf /", "d"), "x__rm_-rf")
        self.assertEqual(S.safe_name("", "d"), "d"); self.assertEqual(S.safe_name("截图1", "d"), "截图1")

    def test_clip(self):
        self.assertLess(len(S.clip("a" * 100000)), 31000)

    def test_gdm_conf(self):
        cur = "[daemon]\n#x=1\nAutomaticLoginEnable=False\nAutomaticLogin=old\n[security]\nA=1\n"
        t = S.gdm_conf_text(cur, True, "root")
        self.assertEqual(t, "[daemon]\nAutomaticLoginEnable=True\nAutomaticLogin=root\n#x=1\n[security]\nA=1\n")
        self.assertNotIn("\\n", t)
        t2 = S.gdm_conf_text(t, False, "root")
        self.assertIn("AutomaticLoginEnable=False", t2); self.assertNotIn("AutomaticLogin=", t2)
        self.assertTrue(S.gdm_conf_text("", True, "u").startswith("[daemon]\nAutomaticLoginEnable=True"))

    def test_tmux_quoting(self):
        calls = []
        old = S.ssh_run
        S.ssh_run = lambda vm, cmd, timeout=0: (calls.append(cmd) or (0, "", ""))
        try:
            S._tmux_send({"tmux_session": "d"}, "echo $HOME `id` 你好 'q' \"d\" Enter", True)
        finally:
            S.ssh_run = old
        self.assertIn("send-keys -t d -l -- ", calls[0])
        self.assertIn("$HOME", calls[0]); self.assertIn("你好", calls[0]); self.assertNotIn("\\u", calls[0])
        self.assertTrue(calls[1].endswith("Enter"))

    def test_coerce_and_required(self):
        with self.assertRaises(S.VMError):
            S.call_tool("vm_power", {})
        with self.assertRaises(S.VMError):
            S.call_tool("vm_power", {"action": "on", "timeout": "abc"})

    def test_unknown_vm(self):
        with self.assertRaises(S.VMError):
            S.resolve({"vm": "zzz"})


class Docx(unittest.TestCase):
    def test_build(self):
        try:
            import docx  # noqa
        except ImportError:
            self.skipTest("no python-docx")
        d = tempfile.mkdtemp()
        png = os.path.join(d, "a.png")
        import base64
        open(png, "wb").write(base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="))
        out = os.path.join(d, "sub", "o.docx")
        r = S.call_tool("docx_build", {"out_docx": out, "blocks": [
            {"type": "heading", "text": "标题"}, {"type": "text", "text": "正文"},
            {"type": "table", "columns": ["a", "b"], "rows": [[1], [1, 2, 3]], "caption": "表1"},
            {"type": "image", "path": png, "caption": "图1"}, {"type": "pagebreak"}, {"type": "weird"}]})
        self.assertTrue(r["ok"], r); self.assertTrue(os.path.exists(out)); self.assertTrue(r["warnings"])
        xml = zipfile.ZipFile(out).read("word/document.xml").decode("utf-8")
        i = xml.index("<w:tblPr>"); j = xml.index("</w:tblPr>")
        seg = xml[i:j]
        self.assertLess(seg.index("w:tblBorders"), seg.index("w:tblLook"))        # schema 顺序
        self.assertIn('w:type="page"', xml)
        # 锚点：内容进锚点前，找不到锚点要警告；分页符也要在锚点前
        r2 = S.call_tool("docx_build", {"template": out, "out_docx": os.path.join(d, "o2.docx"), "anchor": "正文",
                                        "blocks": [{"type": "text", "text": "插入"}, {"type": "pagebreak"}]})
        x2 = docx.Document(os.path.join(d, "o2.docx")).paragraphs
        txt = [p.text for p in x2]
        self.assertLess(txt.index("插入"), txt.index("正文"))
        r3 = S.call_tool("docx_build", {"out_docx": os.path.join(d, "o3.docx"), "anchor": "没有这段", "blocks": []})
        self.assertTrue(r3["warnings"])
        self.assertFalse(S.call_tool("docx_build", {"out_docx": out, "template": "X:\\none.docx"})["ok"])
        self.assertFalse(S.call_tool("docx_build", {"out_docx": out, "blocks": [{"type": "image", "path": "nope.png"}]})["ok"])


class Term(unittest.TestCase):
    """vm_term 的纯图像逻辑：提示符行识别、红框、去黑边（用合成截图，不需要 Xshell）"""
    def setUp(self):
        try:
            from PIL import Image, ImageDraw, ImageFont
        except ImportError:
            self.skipTest("no Pillow")
        self.Image = Image
        im = Image.new("RGB", (1000, 600), (240, 240, 240))
        d = ImageDraw.Draw(im)
        d.rectangle((0, 150, 999, 599), fill=(0, 0, 0))
        f = ImageFont.load_default(22)
        rows = {0: "[root@Jeason ~]# ls", 1: "a.c b.c", 2: "[root@Jeason lab6]# pwd", 3: "/root/lab6", 5: "[root@Jeason lab6]# "}
        for r, t in rows.items():
            d.text((14, 150 + 34 * r + 4), t, fill=(255, 255, 255), font=f)
        self.im = im

    def test_rows_box_crop(self):
        S = __import__("server")
        y0 = S._term_top(self.im)
        self.assertEqual(y0, 150)
        g = self.im.convert("L")
        self.assertEqual(S._last_text_row(g, y0, 34, 12), 5)
        tpl = S._prompt_tpl(g, y0, 34, 12, 66)
        self.assertEqual(S._prompt_rows(g, y0, 34, 12, tpl), [0, 2, 5])   # cwd 不同的提示符也能认出来
        S._draw_box(self.im, y0, 2, 34)
        red = [(x, y) for x in range(self.im.width) for y in range(150 + 34 * 2, 150 + 34 * 3) if self.im.getpixel((x, y)) == (255, 0, 0)]
        self.assertGreater(len(red), 100)                                   # 第 2 行画了红框
        self.assertFalse(any(y < 150 + 34 * 2 or y >= 150 + 34 * 3 for _, y in [(0, p[1]) for p in red]))
        self.assertEqual(sum(1 for x in range(self.im.width) for y in range(150 + 34 * 3, 600) if self.im.getpixel((x, y)) == (255, 0, 0)), 0)
        framed = self.Image.new("RGB", (120, 80), (0, 0, 0)); framed.paste((200, 200, 200), (9, 9, 111, 71))
        self.assertEqual(S._crop_black(framed).size, (102, 62))

    def test_tool_registered(self):
        import server as S
        self.assertIn("vm_term", S.TOOLS)


class AnswerSheet(unittest.TestCase):
    """docx_answer_sheet：用 examples 里的 spec 生成，检查文本、图片、无颜色、页脚字段"""
    def test_example_spec(self):
        here = os.path.dirname(os.path.abspath(__file__))
        spec = json.load(open(os.path.join(here, "examples", "answer_sheet_example.json"), encoding="utf-8"))
        d = tempfile.mkdtemp()
        spec["base_dir"] = os.path.join(here, "examples"); spec["out_docx"] = os.path.join(d, "a.docx")
        r = S.call_tool("docx_answer_sheet", spec)
        self.assertTrue(r["ok"], r)
        z = zipfile.ZipFile(r["docx"]); xml = z.read("word/document.xml").decode("utf-8")
        for t in ("主观题答题纸", "张三", "(1)", "BeautifulSoup"):
            self.assertIn(t, xml)
        self.assertNotIn("w:shd", xml)                       # 没有底色
        self.assertNotIn("w:headerReference", xml)           # 没有页眉
        self.assertTrue(any(n.startswith("word/media/") for n in z.namelist()))
        self.assertIn("PAGE", z.read("word/footer1.xml").decode("utf-8"))
        with self.assertRaises(S.VMError):
            S.call_tool("docx_answer_sheet", {"out_docx": os.path.join(d, "b.docx"), "blocks": [{"type": "nope"}]})


class GuiTerm(unittest.TestCase):
    """gui_term 的纯图像逻辑：黄色姓名定位提示符行、只框前 N 条命令、空提示符不框"""
    def test_redbox(self):
        try:
            from PIL import Image, ImageDraw, ImageFont
        except ImportError:
            self.skipTest("no Pillow")
        import gui_term
        cols, rows, cw, rh = 40, 8, 10, 24
        im = Image.new("RGB", (cols * cw, rows * rh), (30, 30, 30)); d = ImageDraw.Draw(im)
        f = ImageFont.load_default(18)
        for r, (txt, name) in {0: ("$ ls", True), 1: ("a.txt b.txt", False), 2: ("$ pwd", True), 3: ("/root", False), 4: ("$", True)}.items():
            if name:
                d.text((0, r * rh + 2), "ABCDEF", fill=(252, 233, 79), font=f)    # 6 个格子的黄色“姓名”
                d.text((70, r * rh + 2), txt, fill=(230, 230, 230), font=f)
            else:
                d.text((0, r * rh + 2), txt, fill=(230, 230, 230), font=f)
        p = os.path.join(tempfile.mkdtemp(), "t.png"); im.save(p)
        n = gui_term._redbox(p, 0, 6, cols, rows, 2)
        self.assertEqual(n, 3)                                        # 3 个提示符行
        out = Image.open(p).convert("RGB")
        red = lambda r: sum(1 for x in range(out.width) for y in range(r * rh, (r + 1) * rh) if out.getpixel((x, y)) == (255, 0, 0))
        self.assertGreater(red(0), 50); self.assertGreater(red(2), 50); self.assertEqual(red(4), 0)

    def test_ascii_only(self):
        import gui_term
        with self.assertRaises(ValueError):
            gui_term.shot({"id": "x", "ssh": {"host": "h"}}, ["echo 中文"], "x.png", "n")


@unittest.skipUnless("--live" in sys.argv, "加 --live 才跑")
class Live(unittest.TestCase):
    def test_readonly(self):
        r = S.call_tool("vm_list", {}); self.assertTrue(r["ok"], r); print(json.dumps(r, ensure_ascii=False)[:400])
        for v in S.vms():
            i = S.call_tool("vm_info", {"vm": v["id"]}); print(json.dumps(i, ensure_ascii=False)[:300])
            self.assertEqual(i["powered_on"], any(c["id"] == v["id"] and c["running"] for c in r["configured"]))
        d = S.call_tool("vm_doctor", {"deep": True}); print(json.dumps(d, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    if "--live" in sys.argv:
        sys.argv.remove("--live"); sys.argv.append("--live") if False else None
    unittest.main(argv=[a for a in sys.argv if a != "--live"])
