"""Generate fictional fixtures and compare the old and new distribution EXEs."""
from __future__ import annotations

import argparse
from contextlib import closing
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import random
import subprocess
import sys
import time
import zlib

import pikepdf as pdf
import pypdfium2 as pdfium
from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import adaptive

W, H = 595, 842


def save_fixture(doc, path):
    doc.save(path, compress_streams=False, object_stream_mode=pdf.ObjectStreamMode.disable,
             fix_metadata_version=False)


def write_compact_pdf(path):
    objects = [
        b"<</Type/Catalog/Pages 2 0 R>>",
        b"<</Type/Pages/Kids[3 0 R]/Count 1>>",
        b"<</Type/Page/Parent 2 0 R/MediaBox[0 0 72 72]>>",
    ]
    data = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for index, obj in enumerate(objects, 1):
        offsets.append(len(data))
        data += f"{index} 0 obj\n".encode() + obj + b"\nendobj\n"
    xref = len(data)
    data += b"xref\n0 4\n0000000000 65535 f \n"
    for offset in offsets[1:]:
        data += f"{offset:010} 00000 n \n".encode()
    data += f"trailer\n<</Size 4/Root 1 0 R>>\nstartxref\n{xref}\n%%EOF\n".encode()
    path.write_bytes(data)


def add_document_page(doc, number=1):
    page = doc.add_blank_page(page_size=(W, H))
    page.Resources = pdf.Dictionary(Font=pdf.Dictionary(F1=pdf.Dictionary(
        Type=pdf.Name.Font, Subtype=pdf.Name.Type1, BaseFont=pdf.Name.Helvetica)))
    lines = [b"BT /F1 16 Tf 40 795 Td (DAKE TEST / FICTIONAL DOCUMENT) Tj ET"]
    for index in range(42):
        label = f"{number:03d}-{index:02d} Contract sample 0123456789 Il1 O0 rn m 8B"
        lines.append(f"BT /F1 7 Tf 44 {740-index*14} Td ({label}) Tj ET".encode())
    for index, width in enumerate((0.15, 0.25, 0.5, 0.75, 1)):
        y = 132 - index * 8
        lines.append(f"{width} w 40 {y} m 430 {y} l S".encode())
    lines += [b"0.75 0.08 0.12 RG 0.6 w 465 70 66 30 re S",
              b"0.75 0.08 0.12 rg BT /F1 11 Tf 477 81 Td (STAMP) Tj ET",
              f"0 g BT /F1 10 Tf 40 35 Td (PAGE {number:03d}) Tj ET".encode()]
    page.Contents = doc.make_stream(b"\n".join(lines))
    return page


def image_page(doc, image, encoding="raw", stream=None):
    page = doc.add_blank_page(page_size=(W, H))
    if stream is None:
        attrs = pdf.Dictionary(Type=pdf.Name.XObject, Subtype=pdf.Name.Image,
                               Width=image.width, Height=image.height,
                               ColorSpace=pdf.Name.DeviceRGB if image.mode == "RGB" else pdf.Name.DeviceGray,
                               BitsPerComponent=1 if image.mode == "1" else 8)
        stream = doc.make_stream(b"", attrs)
        if encoding == "flate":
            stream.write(zlib.compress(image.tobytes()), filter=pdf.Name.FlateDecode)
        elif encoding == "jpeg":
            buffer = BytesIO()
            image.save(buffer, format="JPEG", quality=96, subsampling=0)
            stream.write(buffer.getvalue(), filter=pdf.Name.DCTDecode)
        else:
            stream.write(image.tobytes())
    page.Resources = pdf.Dictionary(XObject=pdf.Dictionary(Im=stream))
    page.Contents = doc.make_stream(b"q 595 0 0 842 0 0 cm /Im Do Q")
    return page, stream


def scanned_document():
    with pdf.Pdf.new() as doc, BytesIO() as buffer:
        add_document_page(doc)
        doc.save(buffer)
        with pdfium.PdfDocument(buffer.getvalue()) as render_doc, closing(render_doc[0]) as page:
            return adaptive.render(page, scale=5.5)


def photo():
    rng = random.Random(582)
    width, height = 1050, 1485
    pixels = bytearray()
    for y in range(height):
        for x in range(width):
            noise = rng.randrange(-16, 17)
            sky = y < 600 + x // 8
            base = (67+x//15, 142+y//12, 179+y//10) if sky else (98+x//22, 126+y//20, 59+x//24)
            pixels.extend(max(0, min(255, c+noise)) for c in base)
    with Image.frombytes("RGB", (width, height), bytes(pixels)) as small:
        result = small.resize((3150, 4455), Image.Resampling.BICUBIC)
    draw = ImageDraw.Draw(result)
    draw.ellipse((2240, 190, 2470, 420), fill=(238, 210, 138))
    draw.polygon([(0, 2500), (1460, 1200), (2540, 2630), (3150, 2140), (3150, 3000), (0, 3000)],
                 fill=(89, 109, 90))
    return result


def add_interactive(doc):
    first = add_document_page(doc, 1)
    second = add_document_page(doc, 2)
    second.Rotate = 90
    second.CropBox = pdf.Array([10, 15, W-10, H-15])
    link = doc.make_indirect(pdf.Dictionary(Type=pdf.Name.Annot, Subtype=pdf.Name.Link,
        Rect=pdf.Array([44, 744, 200, 760]), Dest=pdf.Array([second.obj, pdf.Name.Fit])))
    note = doc.make_indirect(pdf.Dictionary(Type=pdf.Name.Annot, Subtype=pdf.Name.Text,
        Rect=pdf.Array([480, 760, 504, 784]), Contents=pdf.String("Fictional note"), Name=pdf.Name.Note))
    appearance = doc.make_stream(b"0 0 0 RG 0 0 160 22 re S BT /F1 9 Tf 4 7 Td (sample value) Tj ET",
        pdf.Dictionary(Type=pdf.Name.XObject, Subtype=pdf.Name.Form,
                       BBox=pdf.Array([0, 0, 160, 22]), Resources=first.Resources))
    widget = doc.make_indirect(pdf.Dictionary(Type=pdf.Name.Annot, Subtype=pdf.Name.Widget,
        FT=pdf.Name.Tx, T=pdf.String("sample_field"), V=pdf.String("sample value"),
        Rect=pdf.Array([44, 56, 204, 78]), AP=pdf.Dictionary(N=appearance), P=first.obj))
    first.Annots = pdf.Array([link, note, widget])
    doc.Root.AcroForm = pdf.Dictionary(Fields=pdf.Array([widget]), NeedAppearances=False)
    with doc.open_outline() as outline:
        outline.root.extend([pdf.OutlineItem("First page", 0), pdf.OutlineItem("Rotated page", 1)])
    doc.attachments["sample.txt"] = pdf.AttachedFileSpec(doc, b"DAKE fictional fixture attachment\n")


def fixtures(folder):
    folder.mkdir(parents=True, exist_ok=True)
    paths = {key: folder / f"{key}.pdf" for key in ("photo", "scan", "fax", "drawing", "mixed_interactive", "already_compact")}
    with photo() as image, pdf.Pdf.new() as doc:
        image_page(doc, image, "flate")
        save_fixture(doc, paths["photo"])
    with scanned_document() as scan:
        with pdf.Pdf.new() as doc:
            image_page(doc, scan, "flate")
            save_fixture(doc, paths["scan"])
        with scan.convert("L").point(lambda x: 255 if x > 170 else 0, mode="1") as bitonal, pdf.Pdf.new() as doc:
            image_page(doc, bitonal)
            save_fixture(doc, paths["fax"])
        with pdf.Pdf.new() as doc:
            add_interactive(doc)
            image_page(doc, scan, "flate")
            doc.Root.Metadata = doc.make_stream(
                b'<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF '
                b'xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
                b'<rdf:Description xmlns:dc="http://purl.org/dc/elements/1.1/" '
                b'dc:title="DAKE fictional interactive test"/></rdf:RDF></x:xmpmeta>',
                pdf.Dictionary(Type=pdf.Name.Metadata, Subtype=pdf.Name.XML),
            )
            save_fixture(doc, paths["mixed_interactive"])
    with pdf.Pdf.new() as doc:
        for number in range(1, 5):
            add_document_page(doc, number)
        save_fixture(doc, paths["drawing"])
    write_compact_pdf(paths["already_compact"])
    return paths


def compare(executables, output):
    result = {}
    for category, source in fixtures(output / "inputs").items():
        want = adaptive.analyze(source)
        digest = sha256(source.read_bytes()).hexdigest()
        results = {}
        for label, executable in executables.items():
            folder = output / label
            folder.mkdir(exist_ok=True)
            candidate = folder / source.name
            candidate.write_bytes(source.read_bytes())
            start = time.monotonic()
            run = subprocess.run([executable, "--from-shimarisu", "--inputs", str(candidate)],
                                 capture_output=True, text=True, encoding="utf-8", timeout=180)
            elapsed = time.monotonic() - start
            untouched = sha256(candidate.read_bytes()).hexdigest() == digest
            products = sorted(folder.glob(f"{candidate.stem}_compressed*.pdf"))
            row = {"exit": run.returncode, "seconds": round(elapsed, 3), "source_unchanged": untouched,
                   "stderr": run.stderr.strip(), "out": None, "reduction": None}
            if run.returncode == 0:
                path = Path(run.stdout.strip())
                assert products == [path] and not run.stderr.strip(), (category, label, run)
                with pdf.open(path) as doc, pdfium.PdfDocument(str(path)) as render_doc:
                    got = adaptive.structure(doc, render_doc)
                deltas = []
                with pdfium.PdfDocument(str(source)) as original, pdfium.PdfDocument(str(path)) as compressed:
                    for a, b in zip(original, compressed, strict=True):
                        with closing(a), closing(b), adaptive.render(a) as reference, adaptive.render(b) as actual:
                            deltas.append(adaptive.visual_difference(reference, actual))
                size = path.stat().st_size
                row.update(out=size, reduction=round((1-size/source.stat().st_size)*100, 3),
                           structure={key: got[key] == want[key] for key in got},
                           visual={key: max(entry[key] for entry in deltas) for key in deltas[0]})
            else:
                assert not products and not run.stdout.strip(), (category, label, run)
            assert untouched, (category, label)
            results[label] = row
        result[category] = {"input": source.stat().st_size, "sha256": digest,
                            "kind": want["kind"], "results": results}
    (output / "comparison.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--old", type=Path, required=True)
    parser.add_argument("--new", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    print(json.dumps(compare({"v1.1.1": args.old.resolve(), "v1.2.0": args.new.resolve()},
                             args.out.resolve()), ensure_ascii=False, indent=2))
