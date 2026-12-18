import io
import struct
import tempfile
import unittest
from email.message import EmailMessage
from pathlib import Path
from types import SimpleNamespace

import pythoncom
from PIL import Image
from win32com import storagecon as st

import native_ole_drop as drop
from extract import create, process, safe


def make_msg(path):
    mode = st.STGM_CREATE | st.STGM_READWRITE | st.STGM_SHARE_EXCLUSIVE
    doc = pythoncom.StgCreateDocfile(str(path), mode, 0)

    def put(store, name, value):
        stream = store.CreateStream(name, mode)
        stream.Write(value)
        stream.Commit(0)

    def string(store, tag, value):
        put(store, "__substg1.0_"+tag+"001F", value.encode("utf-16-le"))

    put(doc, "__properties_version1.0", struct.pack("<8I", 0, 0, 0, 2, 0, 2, 0, 0)
        + struct.pack("<IIQ", 0x0E060040, 6, 133800000000000000))
    for key, val in [("0C1A", "飯田"), ("5D01", "test@example.org"), ("0037", "資料"), ("1000", "本文")]:
        string(doc, key, val)
    for i in range(2):
        child = doc.CreateStorage(f"__attach_version1.0_#{i:08X}", mode, 0, 0)
        put(child, "__properties_version1.0", bytes(8))
        string(child, "3707", "査定.xlsx" if not i else "署名.png")
        if i:
            string(child, "3712", "logo")
        put(child, "__substg1.0_37010102", b"sample\x00\xff")
        child.Commit(0)
        del child
    doc.Commit(0)


def make_eml(path, files):
    msg = EmailMessage()
    msg["From"] = "飯田 <test@example.org>"
    msg["Subject"] = "テスト"
    msg["Received"] = "by example.org; Thu, 17 Dec 2026 13:30:00 +0900"
    msg.set_content("確認用本文")
    for name, raw in files:
        msg.add_attachment(raw, maintype="application", subtype="octet-stream", filename=name)
    msg.add_attachment(b"logo", maintype="image", subtype="png", disposition="inline", filename="署名.png")
    path.write_bytes(msg.as_bytes())


def sample_pdf(locked=False):
    # Test-only dependency. A4 vector strokes and tiny figures.
    from reportlab.pdfgen.canvas import Canvas
    buf = io.BytesIO()
    c = Canvas(buf, pagesize=(595, 842), encrypt="test" if locked else None)
    c.setLineWidth(0.24)
    c.setStrokeGray(.68)
    c.bezier(20, 814, 37, 828, 31, 801, 20, 811)
    c.bezier(20, 811, 9, 823, 36, 819, 22, 803)
    c.line(34, 818, 43, 818)
    c.line(43, 818, 36, 803)
    c.setFont("Helvetica", 4)
    c.drawString(48, 810, "128.67")
    c.showPage()
    c.setFont("Helvetica", 8)
    c.drawString(24, 750, "2")
    c.save()
    return buf.getvalue()


class TestApp(unittest.TestCase):
    def setUp(self):
        Path("build").mkdir(exist_ok=True)
        temp = tempfile.TemporaryDirectory(dir="build")
        self.addCleanup(temp.cleanup)
        self.base = Path(temp.name).resolve()
        self.opts = dict(base=str(self.base), sender=True, info=True, png=False, dpi=300, enhance=False)
        self.results = []
        self.msg = self.base / "資料.msg"
        make_msg(self.msg)
        self.eml = self.base / "複数.eml"
        make_eml(self.eml, [("査定.xlsx", b"a"), ("査定.xlsx", b"b"), ("資料.zip", b"PK")])

    def batch(self, *paths):
        return process(paths, self.opts, lambda *r: self.results.append(r))

    def test_batch(self):
        before = [p.read_bytes() for p in (self.msg, self.eml)]
        bad = self.base/"bad.msg"
        bad.write_bytes(b"bad")
        empty = self.base/"empty.eml"
        empty.write_bytes(b"Subject: test\r\n\r\nbody")
        out = self.batch(self.msg, bad, empty, self.eml)

        self.assertEqual((out/"飯田_査定.xlsx").read_bytes(), b"sample\x00\xff")
        self.assertEqual((out/"飯田_査定 (2).xlsx").read_bytes(), b"a")
        self.assertEqual((out/"飯田_査定 (3).xlsx").read_bytes(), b"b")
        self.assertEqual(len(list(out.iterdir())), 5)
        info = (out/"メール情報.txt").read_text("utf-8-sig")
        for word in ("2026-12-17", "2024-", "確認用本文", "飯田_査定 (2).xlsx", "test@example.org"):
            self.assertIn(word, info)
        self.assertEqual(before, [p.read_bytes() for p in (self.msg, self.eml)])
        self.assertIn(("empty", empty.name), self.results)
        self.assertIn(("read", bad.name), self.results)

    def test_names(self):
        self.opts.update(info=False, sender=False)
        out = self.batch(self.msg)
        self.assertEqual([p.name for p in out.iterdir()], ["査定.xlsx"])
        self.assertNotEqual(create(self.base, out.name), out)
        self.assertEqual(safe("CON.txt"), "_CON.txt")
        self.assertEqual(safe("A:B?"), "A_B_")

    def test_virtual(self):
        descriptors = []
        for name in ("資料.msg", "失敗.msg", "再送.msg"):
            obj = drop._FILEDESCRIPTORW()
            obj.cFileName = name
            descriptors.append(bytes(obj))
        data = struct.pack("<I", 3) + b"".join(descriptors)
        raw = self.msg.read_bytes()

        def get(fmt):
            if fmt[0] == drop.FILE_GROUP_DESCRIPTOR_W:
                return SimpleNamespace(data=data)
            if fmt[2:] == (1, 0, drop.CONTENT_TYMED_MASK):
                return SimpleNamespace(tymed=pythoncom.TYMED_HGLOBAL, data=raw)
            if fmt[3] == 2:
                stream = pythoncom.CreateStreamOnHGlobal()
                stream.Write(raw)
                return SimpleNamespace(tymed=pythoncom.TYMED_ISTREAM, data=stream)
            raise ValueError(fmt)

        payload = drop.virtual_drop(SimpleNamespace(GetData=get))
        self.addCleanup(payload.cleanup.cleanup)
        self.assertEqual(payload.errors, ("失敗.msg",))
        self.assertEqual(len(payload.paths), 2)
        self.assertTrue((self.batch(*payload.paths)/"飯田_査定 (2).xlsx").exists())

    def test_shell_drop(self):
        from win32com.shell import shell
        items = [shell.SHILCreateFromPath(str(p), 0)[0] for p in (self.msg, self.eml)]
        obj = shell.SHCreateDataObject(items[0][:-1], [p[-1:] for p in items],
                                       None, pythoncom.IID_IDataObject)
        queue = drop.queue.Queue()
        target = drop.win32com.server.util.wrap(drop.NativeOleDropTarget(queue), pythoncom.IID_IDropTarget)
        self.assertEqual(target.DragEnter(obj, 0, (0, 0), 1), 1)
        self.assertEqual(target.Drop(obj, 0, (0, 0), 1), 1)
        self.assertEqual(queue.get_nowait().paths, [str(self.msg), str(self.eml)])

    def test_storage(self):
        storage = pythoncom.StgOpenStorage(str(self.msg), None, st.STGM_READ | st.STGM_SHARE_EXCLUSIVE)
        dest = self.base / "copy.msg"
        try:
            drop.write_content(SimpleNamespace(GetData=lambda fmt: SimpleNamespace(
                tymed=pythoncom.TYMED_ISTORAGE, data=storage)), 0, dest)
        finally:
            del storage
        self.assertEqual((self.batch(dest)/"飯田_査定.xlsx").read_bytes(), b"sample\x00\xff")

    def test_failure_and_missing_sender(self):
        from unittest.mock import patch
        msg = EmailMessage()
        msg["From"] = "test@example.org"
        msg.set_content("text")
        for name in ("a.docx", "b.docx"):
            msg.add_attachment(b"doc", maintype="application", subtype="octet-stream", filename=name)
        self.eml.write_bytes(msg.as_bytes())
        def save(folder, name, writer=None):
            if name == "a.docx":
                raise PermissionError()
            return create(folder, name, writer)
        with patch("extract.create", save), patch("socket.socket", side_effect=OSError):
            out = self.batch(self.eml)
        self.assertEqual((out/"b.docx").read_bytes(), b"doc")
        self.assertIn(("write", self.eml.name+" / a.docx"), self.results)

    def test_pdf(self):
        raw = sample_pdf()
        locked = sample_pdf(True)
        make_eml(self.eml, [("保護.pdf", locked), ("失敗.pdf", b"bad"), ("資料.pdf", raw)])
        self.opts.update(png=True, enhance=True)
        out = self.batch(self.eml)
        self.assertEqual((out/"飯田_保護.pdf").read_bytes(), locked)
        self.assertEqual((out/"飯田_資料.pdf").read_bytes(), raw)
        self.assertEqual(sum(k == "pdf_error" for k, _ in self.results), 2)
        with Image.open(out/"AI解析用/飯田_資料_p002.png") as im:
            self.assertEqual(im.size, (2480, 3509))


if __name__ == "__main__":
    unittest.main()
