"""Local adaptive PDF compression. Local PDF analysis, compression, and verification."""
from __future__ import annotations

from contextlib import closing
import ctypes
from io import BytesIO
from math import ceil
import hashlib
import multiprocessing as mp
import os
from pathlib import Path
import tempfile
import time

ANALYSIS_SAMPLE_LIMIT = 12
VISUAL_DPI = 96
# Calibrated with tests/benchmark.py, including deliberately damaged controls.
QUALITY_LIMITS = {
    "photo": (0.025, 0.12, 0.12),
    "document": (0.008, 0.045, 0.035),
    "lossless": (0.00001, 0.00001, 0.00001),
}
CANDIDATE_TIMEOUT = 60.0
TOTAL_CANDIDATE_BUDGET = 120.0


class AdaptiveStageError(RuntimeError):
    """Preserve internal stage context without exposing it in the normal UI."""

    def __init__(self, stage, exc, *, page_index=None, candidate=None):
        super().__init__(f"{type(exc).__name__}: {exc}")
        self.stage = stage
        self.page_index = page_index
        self.candidate = candidate
        self.exception_type = type(exc).__name__
        self.exception_message = str(exc)


def library():
    import pikepdf
    import pypdfium2
    from PIL import Image

    return pikepdf, pypdfium2, Image


def sample_pages(count, limit):
    return sorted({round(i * (count - 1) / (min(count, limit) - 1))
                   for i in range(min(count, limit))}) if count > 1 else [0]


def render(page, scale=None):
    if scale is None:
        scale = min(VISUAL_DPI / 72, 1400 / max(page.get_size()))
    with closing(page.render(scale=scale)) as bitmap:
        return bitmap.to_pil().convert("RGB")


def visual_difference(before, after):
    from PIL import ImageChops

    if before.size != after.size:
        raise ValueError("render dimensions differ")
    with ImageChops.difference(before, after) as delta:
        if not delta.getbbox():
            return {"mae": 0.0, "changed": 0.0, "ink_loss": 0.0, "tile_ink_loss": 0.0}
        red, green, blue = delta.split()
        maximum = ImageChops.lighter(ImageChops.lighter(red, green), blue)
    hist = maximum.histogram()
    pixels = before.width * before.height
    a = ImageChops.darker(ImageChops.darker(*before.split()[:2]), before.getchannel("B"))
    b = ImageChops.darker(ImageChops.darker(*after.split()[:2]), after.getchannel("B"))
    ink = a.point(lambda value: 255 if value < 160 else 0)
    lighter = ImageChops.subtract(b, a).point(lambda value: 255 if value > 60 else 0)
    lost = ImageChops.multiply(ink, lighter)
    tile_loss = 0.0
    for y in range(0, before.height, 64):
        for x in range(0, before.width, 64):
            region = (x, y, min(x+64, before.width), min(y+64, before.height))
            count = ink.crop(region).histogram()[255]
            if count >= 8:
                tile_loss = max(tile_loss, lost.crop(region).histogram()[255] / count)
    return {
        "mae": sum(i * count for i, count in enumerate(hist)) / (pixels * 255),
        "changed": sum(hist[33:]) / pixels,
        "ink_loss": lost.histogram()[255] / max(1, ink.histogram()[255]),
        "tile_ink_loss": tile_loss,
    }


def is_thin_stroke(obj):
    from pypdfium2 import raw

    fill = ctypes.c_int()
    stroke = ctypes.c_int()
    width = ctypes.c_float()
    return bool(raw.FPDFPath_GetDrawMode(obj, fill, stroke) and stroke.value
                and raw.FPDFPageObj_GetStrokeWidth(obj, width) and 0 <= width.value < 0.6)


def pdf_value(value, page_numbers, depth=0):
    """Compare PDF values across saves, where indirect object numbers may change."""
    import pikepdf

    number = page_numbers.get(getattr(value, "objgen", (0, 0)))
    if number is not None:
        return ("page", number)
    if depth > 12:
        raise ValueError("PDF structure is too deeply nested to verify")
    if isinstance(value, pikepdf.Stream):
        try:
            data = value.read_bytes()
        except pikepdf.PdfError:
            data = value.read_raw_bytes()
        attrs = tuple((key, pdf_value(value.get(key), page_numbers, depth+1))
                      for key in ("/Subtype", "/BBox", "/Matrix") if key in value)
        return ("stream", hashlib.sha256(data).hexdigest(), attrs)
    if isinstance(value, pikepdf.Dictionary):
        return tuple((key, pdf_value(child, page_numbers, depth+1))
                     for key, child in sorted(value.items()) if key not in ("/Parent", "/P"))
    if isinstance(value, pikepdf.Array):
        return tuple(pdf_value(child, page_numbers, depth+1) for child in value)
    return str(value)


def structure(pdf, renderer):
    page_numbers = {page.obj.objgen: index for index, page in enumerate(pdf.pages)}
    structure_pages = []
    for page, rendered in zip(pdf.pages, renderer, strict=True):
        with closing(rendered), closing(rendered.get_textpage()) as text:
            extracted = "".join(text.get_text_bounded().split())
            boxes = (page.mediabox, page.cropbox, page.bleedbox, page.trimbox, page.artbox)
            annotations = page.obj.get("/Annots")
            structure_pages.append({
                "geometry": tuple(tuple(float(v) for v in box) for box in boxes) + (rendered.get_rotation(),),
                "text": hashlib.sha256(extracted.encode("utf-8")).hexdigest(),
                "chars": len(extracted),
                "annotations": pdf_value(annotations, page_numbers),
            })

    def outline_items(items, depth=0):
        if depth > 12:
            raise ValueError("PDF outline is too deeply nested to verify")
        return tuple((item.title, item.is_closed, pdf_value(item.destination, page_numbers),
                      pdf_value(item.action, page_numbers), outline_items(item.children, depth+1))
                     for item in items)

    toc = outline_items(pdf.open_outline(max_depth=13, strict=True).root)
    attachments = tuple((name, hashlib.sha256(pdf.attachments[name].get_file().read_bytes()).hexdigest())
                        for name in sorted(pdf.attachments))
    return {
        "page_info": structure_pages,
        "toc": toc,
        "attachments": attachments,
        "forms": pdf_value(pdf.Root.get("/AcroForm"), page_numbers),
        "metadata": pdf_value(pdf.Root.get("/Metadata"), page_numbers),
        "destinations": pdf_value(pdf.Root.get("/Dests"), page_numbers),
        "named_destinations": pdf_value(pdf.Root.get("/Names", {}).get("/Dests"), page_numbers),
    }


def analyze(path):
    from pypdfium2 import raw

    pikepdf, pdfium, _ = library()
    with pikepdf.open(path) as pdf, pdfium.PdfDocument(str(path)) as renderer:
        if pdf.is_encrypted or not len(pdf.pages):
            raise ValueError("unreadable or encrypted PDF")
        summary = structure(pdf, renderer)
        modes = {"color": 0, "gray": 0, "bitonal": 0}
        unique = set()
        for page in pdf.pages:
            for image in page.get_images(recursive=False).values():
                if image.objgen in unique:
                    continue
                unique.add(image.objgen)
                if image.get("/ImageMask", False):
                    continue
                color_space = image.get("/ColorSpace")
                if color_space not in (pikepdf.Name.DeviceGray, pikepdf.Name.DeviceRGB):
                    continue
                mode = "bitonal" if image.get("/BitsPerComponent") == 1 else (
                    "gray" if color_space == pikepdf.Name.DeviceGray else "color")
                modes[mode] += 1

        sampled = sample_pages(len(pdf.pages), ANALYSIS_SAMPLE_LIMIT)
        areas, scan_pages, photo_pages, protected_pages = [], [], [], []
        for index in sampled:
            with closing(renderer[index]) as page:
                width, height = page.get_size()
                area = sum(max(0, min(width, right)-max(0, left)) * max(0, min(height, top)-max(0, bottom))
                           for left, bottom, right, top in
                           (image.get_bounds() for image in page.get_objects(filter=(raw.FPDF_PAGEOBJ_IMAGE,))))
                coverage = min(1.0, area / (width * height))
                areas.append(coverage)
                if any(is_thin_stroke(obj) for obj in page.get_objects(filter=(raw.FPDF_PAGEOBJ_PATH,))):
                    protected_pages.append(index)
                if coverage >= 0.45:
                    with render(page, scale=min(0.35, 350 / max(width, height))) as image:
                        white = sum(image.convert("L").histogram()[226:]) / (image.width * image.height)
                    (scan_pages if white >= 0.55 else photo_pages).append(index)

        coverage = sum(areas) / len(areas)
        kind = "drawing" if protected_pages else "text"
        if not protected_pages and unique and coverage >= 0.15:
            kind = "scan" if scan_pages else "photo" if photo_pages else "mixed"
        num_pages = len(pdf.pages)
        visual_pages = sorted({0, num_pages//2, num_pages-1,
                               *(scan_pages + protected_pages + photo_pages)[:2]})
        return {**summary, "pages": num_pages, "bytes": Path(path).stat().st_size,
                "images": len(unique), "image_modes": modes, "sampled_image_coverage": coverage,
                "kind": kind, "visual_pages": visual_pages, "protected_pages": protected_pages}


def candidate_plan(profile):
    names = ["A_lossless"]
    if profile["image_modes"]["bitonal"]:
        names.append("C_bitonal_fax")
    if (profile["image_modes"]["color"] or profile["image_modes"]["gray"]) and profile["sampled_image_coverage"] >= 0.15:
        names.append("B_balanced" if profile["kind"] == "photo" else "C_document")
    return names


def group4(image):
    """Encode one TIFF strip, then use only its raw T.6 payload in the PDF."""
    from PIL import Image, TiffImagePlugin

    buf = BytesIO()
    width, height = image.size
    image.save(buf, format="TIFF", compression="group4", strip_size=((width+7)//8)*height)
    with Image.open(buf) as tiff:
        tags = tiff.tag_v2
        offsets = tags[TiffImagePlugin.STRIPOFFSETS]
        sizes = tags[TiffImagePlugin.STRIPBYTECOUNTS]
        if len(offsets) != 1 or tags.get(266, 1) != 1:
            return None, None
        buf.seek(offsets[0])
        return buf.read(sizes[0]), tags[TiffImagePlugin.PHOTOMETRIC_INTERPRETATION] == 1


def image_resources(pdf):
    """Visit image names in page and form resource dictionaries exactly once."""
    import pikepdf

    visited = set()

    def walk(resources):
        if not isinstance(resources, pikepdf.Dictionary):
            return
        xobjects = resources.get("/XObject", {})
        for key, stream in list(xobjects.items()):
            subtype = stream.get("/Subtype")
            if subtype == pikepdf.Name.Image:
                yield xobjects, key, stream
            elif subtype == pikepdf.Name.Form and stream.objgen not in visited:
                visited.add(stream.objgen)
                yield from walk(stream.get("/Resources"))

    for page in pdf.pages:
        yield from walk(page.obj.get("/Resources"))


def deduplicate_images(pdf):
    import pikepdf

    seen = {}
    keys = {}
    for resources, key, stream in image_resources(pdf):
        identity = stream.objgen
        if identity not in keys:
            attrs = pikepdf.Dictionary({k: v for k, v in stream.items() if k != "/Length"})
            keys[identity] = hashlib.sha256(attrs.unparse() + stream.read_raw_bytes()).digest()
        digest = keys[identity]
        canonical = seen.setdefault(digest, stream)
        if canonical.objgen != identity:
            resources[key] = canonical


def recompress_images(pdf, name):
    """Use the SHIMARISU in-place image rewrite, preserving page content/resources."""
    import pikepdf
    from PIL import Image

    bitonal = name == "C_bitonal_fax"
    dpi, quality = (150, 82) if name == "B_balanced" else (300, 92)
    images = {}
    for page in pdf.pages:
        # Use the largest page that draws a shared image; never reduce it twice.
        box = page.cropbox
        edge = max(float(box[2])-float(box[0]), float(box[3])-float(box[1]))
        max_edge = ceil(max(edge, 72) * dpi / 72)
        for stream in page.get_images(recursive=False).values():
            previous = images.get(stream.objgen, (None, 0))[1]
            images[stream.objgen] = (stream, max(max_edge, previous))
    for stream, max_edge in images.values():
        if (stream.get("/ImageMask", False) or any(key in stream for key in
                ("/Mask", "/SMask", "/SMaskInData", "/Decode", "/Alternates", "/Intent"))):
            continue
        bpc = stream.get("/BitsPerComponent")
        space = stream.get("/ColorSpace")
        if bpc != (1 if bitonal else 8) or space not in (pikepdf.Name.DeviceGray, pikepdf.Name.DeviceRGB):
            continue
        if not bitonal and int(stream.Width) * int(stream.Height) < 100_000:
            continue
        if bitonal and stream.get("/Filter") == pikepdf.Name.CCITTFaxDecode:
            continue
        try:
            with pikepdf.PdfImage(stream).as_pil_image() as image:
                if bitonal:
                    if image.mode != "1":
                        continue
                    payload, black_is_one = group4(image)
                    size = image.size
                else:
                    if image.mode not in ("RGB", "L"):
                        continue
                    buf = BytesIO()
                    image.thumbnail((max_edge, max_edge), Image.Resampling.LANCZOS)
                    image.save(buf, format="JPEG", quality=quality, subsampling=0, optimize=True)
                    payload, size = buf.getvalue(), image.size
        except (pikepdf.PdfError, OSError, ValueError, NotImplementedError):
            continue
        if not payload or len(payload) >= int(stream.get("/Length", 0)):
            continue
        if bitonal:
            stream.write(payload, filter=pikepdf.Name.CCITTFaxDecode, decode_parms=pikepdf.Dictionary(
                K=-1, Columns=size[0], Rows=size[1], BlackIs1=black_is_one))
        else:
            stream.write(payload, filter=pikepdf.Name.DCTDecode)
            stream.Width, stream.Height = size


def create_candidate(source, output, name):
    import pikepdf

    with pikepdf.open(source) as doc:
        if name in ("B_balanced", "C_document", "C_bitonal_fax"):
            recompress_images(doc, name)
        elif name != "A_lossless":
            raise ValueError("unknown candidate")
        deduplicate_images(doc)
        pikepdf.settings.set_flate_compression_level(9)
        doc.save(output, object_stream_mode=pikepdf.ObjectStreamMode.generate,
                 compress_streams=True, recompress_flate=True, fix_metadata_version=False)


def verify_candidate(source, output, profile, name):
    pikepdf, pdfium, _ = library()
    if not Path(output).is_file() or Path(output).stat().st_size <= 0:
        raise ValueError("empty output")
    with (pikepdf.open(output) as pdf, pdfium.PdfDocument(str(source)) as original,
          pdfium.PdfDocument(str(output)) as result):
        if pdf.is_encrypted or len(result) != profile["pages"]:
            raise ValueError("page count or PDF format changed")
        for key, value in structure(pdf, result).items():
            if value != profile[key]:
                raise ValueError(f"PDF structure changed: {key}")
        level = "lossless" if name in ("A_lossless", "C_bitonal_fax") else "photo" if profile["kind"] == "photo" else "document"
        limits = QUALITY_LIMITS[level]
        differences = []
        # When rewriting image pixels, check all pages including repeated images.
        pages = profile["visual_pages"] if name == "A_lossless" else range(len(result))
        for index in pages:
            with closing(original[index]) as before, closing(result[index]) as after, render(before) as a, render(after) as b:
                delta = visual_difference(a, b)
            if (any(delta[key] > limit for key, limit in zip(("mae", "changed", "ink_loss"), limits))
                    or delta["tile_ink_loss"] > (0.45 if level == "photo" else 0.2)):
                raise ValueError(f"visual quality rejected on page {index+1}: {delta}")
            differences.append(dict(page=index+1, **delta))
        worst = {key: max(d[key] for d in differences) for key in ("mae", "changed", "ink_loss", "tile_ink_loss")}
        return {"checks": "passed", "visual": differences, "worst": worst, "quality_level": level}


def _candidate_worker(connection, source, output, profile, name):
    try:
        start = time.monotonic()
        create_candidate(source, output, name)
        connection.send(("phase", "status_verifying"))
        check = verify_candidate(source, output, profile, name)
        connection.send(("result", {"name": name, "size": Path(output).stat().st_size,
                                   "seconds": time.monotonic()-start, **check}))
    except Exception as exc:
        connection.send(("error", f"{type(exc).__name__}: {exc}"))
    finally:
        connection.close()


def run_candidate(source, output, profile, name, phase, timeout):
    # Bound native calls. A bad PDF cannot hang the GUI.
    ctx = mp.get_context("spawn")
    receive, send = ctx.Pipe(duplex=False)
    process = ctx.Process(target=_candidate_worker, args=(send, source, output, profile, name))
    start = time.monotonic()
    process.start()
    send.close()
    try:
        while time.monotonic() - start < timeout:
            if receive.poll(0.05):
                event, data = receive.recv()
                if event == "phase":
                    phase(data)
                elif event == "result":
                    data["seconds"] = time.monotonic() - start
                    return data
                else:
                    raise ValueError(data)
            if not process.is_alive():
                raise ValueError(f"candidate process exited: {process.exitcode}")
        raise TimeoutError("candidate time budget exceeded")
    finally:
        if process.is_alive():
            process.join(0.15)
        if process.is_alive():
            process.terminate()
        process.join(2)
        receive.close()
        process.close()


def choose_candidate(candidates, original_size):
    acceptable = [c for c in candidates if c.get("checks") == "passed" and 0 < c["size"] < original_size]
    for c in acceptable:
        reduction = 1 - c["size"] / original_size
        quality_cost = c["worst"]["mae"] * 4 + c["worst"]["ink_loss"] * 0.5
        time_cost = min(c["seconds"] / TOTAL_CANDIDATE_BUDGET, 1) * 0.03
        # A lossless result wins close calls; minimum size alone is not the goal.
        c["score"] = reduction - quality_cost - time_cost + (0.015 if c["name"] in ("A_lossless", "C_bitonal_fax") else 0)
    return max(acceptable, key=lambda c: c["score"]) if acceptable else None


def compress(source, phase=lambda key: None):
    source = Path(source).absolute()
    start = time.monotonic()
    fingerprint = (source.stat().st_size, source.stat().st_mtime_ns)
    phase("status_analyzing")
    profile = analyze(source)
    candidates = []
    with tempfile.TemporaryDirectory(prefix=".dake_pdf_compress_", dir=source.parent) as folder:
        paths = {}
        for name in candidate_plan(profile):
            base = next((c for c in candidates if c["name"] == "A_lossless" and c.get("checks") == "passed"), None)
            if name in ("B_balanced", "C_document") and base and base["size"] < profile["bytes"] * 0.1 and base["size"] / profile["pages"] < 65536:
                candidates.append({"name": name, "skipped": "lossless already compact (<64 KiB/page, >90% reduction)"})
                continue
            remaining = TOTAL_CANDIDATE_BUDGET - (time.monotonic()-start)
            if remaining < 1:
                candidates.append({"name": name, "rejected": "total time budget"})
                continue
            phase("status_optimizing" if name == "A_lossless" else "status_images")
            path = Path(folder) / (name + ".pdf")
            paths[name] = path
            try:
                candidates.append(run_candidate(source, path, profile, name, phase,
                                                min(CANDIDATE_TIMEOUT, remaining)))
            except Exception as exc:
                candidates.append({
                    "name": name,
                    "rejected": str(exc),
                    "stage": getattr(exc, "stage", "candidate"),
                    "page_index": getattr(exc, "page_index", None),
                    "candidate": getattr(exc, "candidate", name),
                    "exception_type": getattr(exc, "exception_type", type(exc).__name__),
                    "exception_message": getattr(exc, "exception_message", str(exc)),
                })
        chosen = choose_candidate(candidates, profile["bytes"])
        if chosen is None:
            return None, profile, candidates
        if fingerprint != (source.stat().st_size, source.stat().st_mtime_ns):
            raise ValueError("source changed during compression")
        phase("status_saving")
        # Atomic no-clobber publication: link complete temp inode into a new
        # name. Unlike exists()+replace(), this also protects concurrent runs.
        index = 1
        while True:
            suffix = "" if index == 1 else f"_{index}"
            target = source.with_name(f"{source.stem}_compressed{suffix}.pdf")
            try:
                os.link(paths[chosen["name"]], target)
                break
            except FileExistsError:
                index += 1
            except OSError:
                # Windows rename is atomic and refuses to replace an existing
                # target, including on filesystems without hardlinks.
                if os.name != "nt":
                    raise
                try:
                    os.rename(paths[chosen["name"]], target)
                    break
                except FileExistsError:
                    index += 1
        return {"path": str(target), **chosen, "total_seconds": time.monotonic()-start}, profile, candidates
