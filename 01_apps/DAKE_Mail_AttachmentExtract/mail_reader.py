"""Read local mail without opening Outlook or resolving external references."""
import re
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from email import policy
from email.parser import BytesParser
from email.utils import parsedate_to_datetime
from html.parser import HTMLParser

import olefile


@dataclass
class Mail:
    sender: str = ""
    address: str = ""
    received: str = ""
    subject: str = ""
    body: str = ""
    files: list = field(default_factory=list)
    errors: list = field(default_factory=list)


class TextOnly(HTMLParser):
    def __init__(self):
        super().__init__()
        self.lines = []
        self.hidden = False

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style", "head"):
            self.hidden = True
        if tag in ("p", "div", "br", "tr"):
            self.lines.append("\n")

    def handle_endtag(self, tag):
        if tag in ("script", "style", "head"):
            self.hidden = False

    def handle_data(self, data):
        if not self.hidden:
            self.lines.append(data)

    @classmethod
    def convert(cls, html):
        parser = cls()
        parser.feed(html)
        return "".join(parser.lines).strip()


def read_eml(path, info):
    with path.open("rb") as f:
        msg = BytesParser(policy=policy.default).parse(f)
    if not msg.keys() or msg.defects:
        raise ValueError("MIME")
    mail = Mail()
    try:
        sender = msg.get("From") or msg.get("Sender")
        if sender:
            addr = sender.addresses[0]
            mail.sender, mail.address = addr.display_name, addr.addr_spec
        if info:
            mail.subject = str(msg.get("Subject", ""))
            body = msg.get_body(("plain", "html"))
            if body:
                mail.body = body.get_content()
                if body.get_content_type() == "text/html":
                    mail.body = TextOnly.convert(mail.body)
    except Exception:
        mail.errors.append("MIME header/body")
    if info and msg.get("Received"):
        try:
            stamp = str(msg["Received"]).rsplit(";", 1)[-1].strip()
            mail.received = parsedate_to_datetime(stamp).isoformat(" ")
        except (ValueError, TypeError, OverflowError):
            pass

    def visit(part, related=False):
        name = part.get_filename()
        if part.get_content_maintype() == "multipart":
            for child in part.iter_parts():
                try:
                    visit(child, related or part.get_content_subtype() == "related")
                except Exception:
                    mail.errors.append(child.get("Content-Type", "MIME"))
            return
        explicit = part.is_attachment()
        if part.get_content_maintype() == "image" and not explicit and (
            related or part.get("Content-ID") or part.get_content_disposition() == "inline"
        ):
            return
        if not (name or explicit or part.get_content_maintype() in ("application", "image", "audio", "video")):
            return
        data = part.get_payload(decode=True)
        if data is None or part.defects:
            mail.errors.append(name or part.get_content_type())
        else:
            mail.files.append((name or "attachment.bin", data))

    visit(msg)
    return mail


def properties(ole, folder, offset):
    key = folder + ["__properties_version1.0"]
    if not ole.exists(key):
        return {}
    data = ole.openstream(key).read()
    return {data[i+2:i+4][::-1].hex().upper(): int.from_bytes(data[i+8:i+16], "little")
            for i in range(offset, len(data)-15, 16)}


def read_msg(path, info):
    with olefile.OleFileIO(str(path)) as ole:
        if not ole.exists("__properties_version1.0"):
            raise ValueError("MSG")
        props = properties(ole, [], 32)
        codepage = props.get("3FFD", 932) & 0xffffffff

        def stream(folder, tag):
            key = folder + ["__substg1.0_" + tag]
            if ole.exists(key):
                return ole.openstream(key).read()
            return None

        def string(tag, folder=None):
            raw = stream(folder or [], tag+"001F")
            if raw is not None:
                return raw.decode("utf-16-le", "replace").rstrip("\0")
            raw = stream(folder or [], tag+"001E") or b""
            try:
                return raw.decode(f"cp{codepage}", "replace").rstrip("\0")
            except LookupError:
                return raw.decode("cp932", "replace").rstrip("\0")

        mail = Mail(string("0C1A") or string("0042"))
        mail.address = next((s for s in (string("5D01"), string("0C1F"),
                                        string("5D02"), string("0065")) if "@" in s), "")
        html = stream([], "10130102") or b""
        if info:
            mail.subject = string("0037")
            mail.body = string("1000")
            if not mail.body and html:
                try:
                    text = html.decode("cp%d" % (props.get("3FDE", 65001) & 0xffffffff), "replace")
                except LookupError:
                    text = html.decode("utf8", "replace")
                mail.body = TextOnly.convert(text)
            if props.get("0E06"):
                try:
                    date = datetime(1601, 1, 1, tzinfo=timezone.utc) + timedelta(microseconds=props["0E06"]//10)
                    mail.received = date.astimezone().isoformat(" ")
                except (OverflowError, OSError, ValueError):
                    pass
        for folder in ole.listdir(streams=False, storages=True):
            if len(folder) != 1 or not folder[0].startswith("__attach_version1.0_"):
                continue
            name = folder[0]
            try:
                name = string("3707", folder) or string("3704", folder) or "attachment.bin"
                cid = string("3712", folder).strip("<>")
                flags = properties(ole, folder, 8)
                image = string("370E", folder).lower().startswith("image/") or re.search(
                    r"\.(png|jpe?g|gif|bmp|webp|svg|tiff?|ico|emf|wmf)$", name, re.I)
                if image and (flags.get("7FFE", 0) & 1 or flags.get("3714", 0) & 4 or
                              (cid and (not html or ("cid:"+cid).encode().lower() in html.lower()))):
                    continue
                data = stream(folder, "37010102")
                if data is None:
                    raise ValueError(name)
                mail.files.append((name, data))
            except Exception:
                mail.errors.append(name)
        return mail
