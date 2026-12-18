import re
from datetime import datetime
from pathlib import Path

import pypdfium2 as pdf
from PIL import ImageEnhance, ImageFilter

from mail_reader import read_eml, read_msg

UI_TEXT = {
    "folder": "DAKE_メール添付抽出_%Y%m%d_%H%M%S",
    "images": "AI解析用", "info_file": "メール情報.txt",
    "record": "【{index}】{source}\n送信者名：{sender}\n送信者メールアドレス：{address}\n受信日時：{received}\n件名：{subject}\n抽出した添付ファイル名：\n{files}\nメール本文：\n{body}\n",
    "saved": "保存　{}", "empty": "添付なし　{}", "skip": "対象外　{}",
    "read": "読み取り失敗　{}", "write": "保存失敗　{}",
    "pdf_error": "画像化失敗（破損・暗号化など）　{}",
    "page_error": "画像化・保存失敗（サイズ超過など）　{}",
    "large": "ページが大きすぎます", "none": "なし",
}


def safe(name):
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip().rstrip(". ") or "attachment"
    if re.fullmatch(r"CON|PRN|AUX|NUL|(?:COM|LPT)[0-9¹²³]", name.split(".")[0].strip(), re.I):
        name = "_" + name
    return name


def create(base, name, writer=None):
    """Reserve atomically. Remove only our own unfinished output on write failure."""
    name = safe(name)
    ext = Path(name).suffix if writer else ""
    stem = name.removesuffix(ext)
    limit = min(250, 255-len(str(base).encode("utf-16-le"))//2)
    for n in range(1, 100000):
        tail = (f" ({n})" if n > 1 else "") + ext
        space = 2*limit - len(tail.encode("utf-16-le"))
        if space < 2:
            raise OSError(name)
        short = stem.encode("utf-16-le")[:space].decode("utf-16-le", "ignore")
        path = base / safe(short + tail)
        try:
            if writer is None:
                path.mkdir()
                return path
            f = path.open("xb")
        except FileExistsError:
            continue
        try:
            with f:
                writer(f)
        except Exception:
            path.unlink(missing_ok=True)
            raise
        return path
    raise FileExistsError(name)


def render_page(doc, index, directory, name, dpi, enhance):
    # DAKE_PDF_SplitSelect/pdf_backend.py: release bitmap before closing its page.
    page = doc[index]
    bitmap = None
    try:
        w, h = page.get_size()
        scale = dpi / 72
        if min(w, h) <= 0 or w*h*scale**2 > 85_000_000:
            raise ValueError(UI_TEXT["large"])
        bitmap = page.render(scale=scale, rev_byteorder=True)
        image = bitmap.to_pil()
        if enhance:
            image = ImageEnhance.Contrast(image).enhance(1.035)
            image = image.filter(ImageFilter.UnsharpMask(radius=1, percent=30, threshold=3))
        return create(directory, name, lambda f: image.save(f, "PNG", dpi=(dpi, dpi)))
    finally:
        if bitmap is not None:
            bitmap.close()
        page.close()


def process(paths, settings, report):
    root = create(Path(settings["base"]), datetime.now().strftime(UI_TEXT["folder"]))
    records = []
    images = None
    for index, source in enumerate(map(Path, paths), 1):
        reader = {".msg": read_msg, ".eml": read_eml}.get(source.suffix.lower())
        if not reader:
            report("skip", source.name)
            continue
        try:
            mail = reader(source, settings["info"])
        except Exception:
            report("read", source.name)
            continue
        for error in mail.errors:
            report("read", f"{source.name} / {error}")
        if not mail.files and not mail.errors:
            report("empty", source.name)
        saved = []
        prefix = safe(mail.sender)+"_" if settings["sender"] and mail.sender.strip() else ""
        for name, data in mail.files:
            try:
                target = create(root, prefix+name, lambda f: f.write(data))
            except Exception:
                report("write", f"{source.name} / {name}")
                continue
            saved.append(target.name)
            report("saved", target.name)
            if not settings["png"] or target.suffix.lower() != ".pdf":
                continue
            try:
                with pdf.PdfDocument(target) as doc:
                    if not len(doc):
                        raise ValueError(target)
                    if images is None:
                        images = create(root, UI_TEXT["images"])
                    for i in range(len(doc)):
                        page_name = f"{target.stem}_p{i+1:03d}.png"
                        try:
                            png = render_page(doc, i, images, page_name, settings["dpi"], settings["enhance"])
                            report("saved", str(png.relative_to(root)))
                        except Exception:
                            report("page_error", page_name)
            except Exception:
                report("pdf_error", target.name)
        if settings["info"]:
            records.append(UI_TEXT["record"].format(
                index=index, source=source.name, sender=mail.sender, address=mail.address,
                received=mail.received, subject=mail.subject, body=mail.body,
                files="\n".join(saved) or UI_TEXT["none"]))
    if records:
        try:
            raw = "\n".join(records).encode("utf-8-sig", "replace")
            report("saved", create(root, UI_TEXT["info_file"], lambda f: f.write(raw)).name)
        except Exception:
            report("write", UI_TEXT["info_file"])
    return root
