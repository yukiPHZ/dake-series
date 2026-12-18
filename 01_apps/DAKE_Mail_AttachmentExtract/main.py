import ctypes
import json
import os
import queue
import sys
import threading
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import filedialog, font, ttk
from tkinter.scrolledtext import ScrolledText

import pythoncom
from win32com.shell import shell, shellcon

from extract import UI_TEXT, process
from native_ole_drop import NativeOleDropRegistration, OleDropPayload

APP_NAME = "Dakeメール添付抽出"
KAITORI_APP_ID = "dake_mail_attachmentextract"
KAITORI_URL = f"https://dakeapp.com/go/kaitori?app={KAITORI_APP_ID}"
CONFIG = Path(os.getenv("LOCALAPPDATA", Path.home())) / "PEAKHEADZ" / "DakeMail_AttachmentExtract" / "settings.json"
UI_TEXT.update({
    "title": APP_NAME, "drop": "ここにメールをドロップ",
    "hint": "Outlook クラシック  /  MSG・EML　複数選択可",
    "choose": "メールを選ぶ", "types": "メール", "base": "保存先", "browse": "変更",
    "sender": "送信者名をファイル名に追加", "info": "メール情報を保存（本文を含む）",
    "png": "PDFをAI解析用画像に変換", "enhance": "薄い線を軽く補正",
    "dpi": "{} dpi", "open": "保存先を開く", "result": "処理結果",
    "ready": "メールを入れると自動で抽出します。", "busy": "抽出中…",
    "done": "完了　{} ファイル保存", "issues": "保存 {} 件　要確認 {} 件",
    "failed": "処理を完了できません。保存先の空き容量や権限を確認してください。",
    "config": "設定を保存できませんでした。", "ole": "ドロップを利用できません。メールを選んでください。",
    "open_error": "フォルダを開けませんでした。{}", "drop_error": "ドロップを読み取れません。{}",
    "footer_kaitori": "戸建買取査定", "footer_author": " ｜ by Yukihiko Kikuta",
})
BG, BLUE, MUTED, INK = "#f4f6f9", "#185bc1", "#576579", "#18283e"


def settings():
    try:
        base = shell.SHGetKnownFolderPath(shellcon.FOLDERID_Downloads, 0, None)
    except Exception:
        base = str(Path.home() / "Downloads")
    defaults = dict(base=base, sender=True, info=False, png=False, dpi=300, enhance=False)
    try:
        stored = json.loads(CONFIG.read_text("utf8"))
        for k, v in defaults.items():
            if isinstance(stored, dict) and type(stored.get(k)) is type(v):
                defaults[k] = stored[k]
    except (OSError, ValueError):
        pass
    if defaults["dpi"] not in (300, 600):
        defaults["dpi"] = 300
    return defaults


class App:
    def __init__(self, root):
        self.root = root
        self.busy = False
        self.last = None
        self.drops = queue.Queue()
        self.events = queue.Queue()
        self.controls = []
        self.options = {k: {bool: tk.BooleanVar, str: tk.StringVar, int: tk.IntVar}[type(v)](value=v)
                        for k, v in settings().items()}
        root.title(APP_NAME)
        root.configure(bg=BG)
        for icon in (Path(__file__).with_name("dake_icon.ico"), Path(__file__).resolve().parents[2] / "02_assets/dake_icon.ico"):
            try:
                root.iconbitmap(str(icon))
                break
            except tk.TclError:
                pass
        family = next((f for f in ("BIZ UDPGothic", "Yu Gothic UI", "Meiryo") if f in font.families()), "Segoe UI")
        normal = (family, 10)
        root.option_add("*Font", normal)
        style = ttk.Style()
        style.configure(".", font=normal)
        for kind in ("TCheckbutton", "TRadiobutton"):
            style.configure(kind, background=BG, foreground=INK)
        outer = tk.Frame(root, bg=BG)
        outer.pack(fill="both", expand=True, padx=22, pady=18)

        def label(parent, key, size=10, color=INK, weight="normal"):
            return tk.Label(parent, text=UI_TEXT[key], bg=parent["bg"], fg=color, font=(family, size, weight))

        def row():
            frame = tk.Frame(outer, bg=BG)
            frame.pack(fill="x", pady=(12, 0))
            return frame

        label(outer, "title", 16, INK, "bold").pack(anchor="w", pady=(0, 14))
        drop = tk.Frame(outer, bg="#eaf3ff", highlightthickness=1, highlightbackground="#94b9eb")
        drop.pack(fill="x")
        label(drop, "drop", 14, BLUE, "bold").pack(pady=(18, 4))
        label(drop, "hint", 9, MUTED).pack()
        choose = tk.Button(drop, text=UI_TEXT["choose"], command=self.choose, bg=BLUE, fg="white",
                           relief="flat", padx=22, pady=6, cursor="hand2")
        choose.pack(pady=(12, 16))
        dest = row()
        label(dest, "base").pack(side="left")
        browse = ttk.Button(dest, text=UI_TEXT["browse"], command=self.browse, width=7)
        browse.pack(side="right")
        ttk.Entry(dest, state="readonly", textvariable=self.options["base"]).pack(side="left", fill="x", expand=True, padx=10)
        self.controls.extend([choose, browse])
        opts = row()
        self.detail = tk.Frame(outer, bg=BG)
        for key in ("sender", "info", "png", "enhance"):
            check = ttk.Checkbutton(self.detail if key == "enhance" else opts, text=UI_TEXT[key],
                                    variable=self.options[key], command=self.changed)
            check.pack(side="right" if key == "enhance" else "top", anchor="w", pady=3)
            self.controls.append(check)
        for dpi in (300, 600):
            radio = ttk.Radiobutton(self.detail, text=UI_TEXT["dpi"].format(dpi), value=dpi,
                                    variable=self.options["dpi"], command=self.changed)
            radio.pack(side="left", padx=6)
            self.controls.append(radio)
        self.bar = row()
        label(self.bar, "result", 11, INK, "bold").pack(side="left")
        op = ttk.Button(self.bar, text=UI_TEXT["open"], command=self.open_folder)
        op.pack(side="right")
        self.controls.append(op)
        self.status = label(self.bar, "ready", 9, MUTED)
        self.status.pack(side="left", padx=10)
        foot = tk.Frame(outer, bg=BG)
        foot.pack(side="bottom", fill="x", pady=(12, 0))
        label(foot, "footer_author", 8, MUTED).pack(side="right")
        link = label(foot, "footer_kaitori", 8, MUTED)
        link.configure(cursor="hand2")
        link.bind("<Button-1>", lambda _: webbrowser.open(KAITORI_URL))
        link.pack(side="right")
        self.log = ScrolledText(outer, height=6, width=55, wrap="char", state="disabled", relief="flat",
                                bg="white", fg=INK, padx=10, pady=8, font=normal)
        self.log.pack(fill="both", expand=True, pady=(7, 0))
        self.log.tag_config("error", foreground="#b43326")
        self.detail.pack(before=self.bar, fill="x", padx=18)
        root.update_idletasks()
        root.minsize(max(560, root.winfo_reqwidth()), root.winfo_reqheight())
        self.details()
        root.protocol("WM_DELETE_WINDOW", self.close)
        try:
            self.ole = NativeOleDropRegistration([drop, *drop.winfo_children()], self.drops)
        except Exception:
            self.ole = None
            self.line("ole")
        root.after(80, self.poll)

    def details(self):
        if self.options["png"].get():
            self.detail.pack(before=self.bar, fill="x", padx=18)
        else:
            self.detail.pack_forget()

    def values(self):
        return {k: v.get() for k, v in self.options.items()}

    def changed(self):
        self.details()
        try:
            CONFIG.parent.mkdir(parents=True, exist_ok=True)
            CONFIG.write_text(json.dumps(self.values()), "utf8")
        except OSError:
            self.line("config")

    def browse(self):
        folder = filedialog.askdirectory(initialdir=self.options["base"].get(), mustexist=True)
        if folder:
            self.options["base"].set(folder)
            self.last = None
            self.changed()

    def choose(self):
        paths = filedialog.askopenfilenames(filetypes=[(UI_TEXT["types"], "*.msg *.eml")])
        if paths:
            self.drops.put(OleDropPayload(list(paths)))

    def open_folder(self):
        folder = self.last or self.options["base"].get()
        try:
            os.startfile(str(folder), "explore")
        except OSError:
            self.line("open_error", folder)

    def line(self, key, value=""):
        error = key not in ("saved", "empty")
        self.log.configure(state="normal")
        self.log.insert("end", UI_TEXT[key].format(value)+"\n", "error" if error else "")
        self.log.see("end")
        self.log.configure(state="disabled")
        return error

    def run(self, payload, opts):
        result = None
        try:
            for error in payload.errors:
                self.events.put(("drop_error", error))
            if payload.paths:
                result = process(payload.paths, opts, lambda k, v: self.events.put((k, v)))
            elif not payload.errors:
                self.events.put(("drop_error", ""))
        except Exception:
            self.events.put(("failed", ""))
        finally:
            try:
                if payload.cleanup:
                    payload.cleanup.cleanup()
            finally:
                self.events.put((None, result))

    def poll(self):
        if not self.busy and not self.drops.empty():
            self.busy = True
            self.saved = self.errors = 0
            self.log.configure(state="normal")
            self.log.delete("1.0", "end")
            self.log.configure(state="disabled")
            self.status.configure(text=UI_TEXT["busy"], fg=BLUE)
            for c in self.controls:
                c.configure(state="disabled")
            threading.Thread(target=self.run, args=(self.drops.get(), self.values())).start()
        for _ in range(50):
            if self.events.empty():
                break
            key, value = self.events.get()
            if key:
                self.errors += self.line(key, value)
                self.saved += key == "saved"
                continue
            self.last = value
            self.busy = False
            for c in self.controls:
                c.configure(state="normal")
            self.status.configure(text=UI_TEXT["issues" if self.errors else "done"].format(self.saved, self.errors),
                                  fg="#b43326" if self.errors else "#11724e")
            if value:
                self.open_folder()
        self.root.after(80, self.poll)

    def close(self):
        if not self.busy:
            if self.ole:
                self.ole.revoke()
            self.root.destroy()


if __name__ == "__main__":
    pythoncom.OleInitialize()
    try:
        root = tk.Tk()
        if "--launch-check" in sys.argv:
            root.withdraw()
        app = App(root)
        if "--launch-check" in sys.argv:
            app.close()
            sys.exit(int(app.ole is None))
        if sys.argv[1:]:
            app.drops.put(OleDropPayload(sys.argv[1:]))
        root.mainloop()
    finally:
        ctypes.windll.ole32.OleUninitialize()
