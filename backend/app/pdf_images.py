"""Stamp Salesforce logo images into Gold Sheet PDF image widgets."""

from __future__ import annotations

import re
from io import BytesIO
from pathlib import Path

from pypdf import PdfReader, PdfWriter, Transformation
from pypdf.generic import ArrayObject, NameObject


_LOGO_DOC_RE = re.compile(
    r"/document/download/([a-zA-Z0-9]{15,18})",
    re.IGNORECASE,
)

# Image widget names on the 4-page template (corp + division headers)
LOGO_WIDGET_NAMES = (
    "Company_Logo",
    "Builders Logo_af_image",
    "Image21_af_image",
)

_SF_ID_RE = re.compile(r"\b([a-zA-Z0-9]{15}|[a-zA-Z0-9]{18})\b")


def content_document_id_from_logo_html(html: str | None) -> str | None:
    """Extract ContentDocument Id from rich-text HTML or a bare Salesforce Id."""
    if not html:
        return None
    text = str(html).strip()
    match = _LOGO_DOC_RE.search(text)
    if match:
        doc_id = match.group(1)
        if len(doc_id) >= 15:
            return doc_id
    if re.fullmatch(r"[a-zA-Z0-9]{15}|[a-zA-Z0-9]{18}", text):
        return text
    # Empty shepherd URLs contain "/document/download/" with no Id — ignore those.
    if "/document/download/" in text.lower() and not match:
        return None
    embedded = _SF_ID_RE.search(text)
    if embedded and "document" not in text.lower():
        candidates = _SF_ID_RE.findall(text)
        for c in candidates:
            if c.startswith("069"):
                return c
        if candidates:
            return candidates[0]
    return None


def _annot_field_name(annot) -> str:
    """Resolve fully-qualified AcroForm name (walk /Parent for kid widgets)."""
    parts: list[str] = []
    cur = annot
    seen: set[int] = set()
    while cur is not None:
        cid = id(cur)
        if cid in seen:
            break
        seen.add(cid)
        title = cur.get("/T")
        if title:
            parts.append(str(title))
        parent = cur.get("/Parent")
        if parent is None:
            break
        try:
            cur = parent.get_object()
        except Exception:
            break
    parts.reverse()
    return ".".join(parts) if parts else ""


def _is_logo_widget(name: str, field_names: tuple[str, ...]) -> bool:
    wanted = {n.lower() for n in field_names}
    leaf = name.split(".")[-1] if name else ""
    return name.lower() in wanted or leaf.lower() in wanted


def _widget_rects(
    reader: PdfReader, field_names: tuple[str, ...]
) -> list[tuple[int, list[float], object]]:
    """Return (page_index, [x0,y0,x1,y1], annot_ref) for matching image widgets."""
    found: list[tuple[int, list[float], object]] = []
    for page_index, page in enumerate(reader.pages):
        annots = page.get("/Annots") or []
        for annot_ref in annots:
            try:
                annot = annot_ref.get_object()
            except Exception:
                continue
            name_s = _annot_field_name(annot)
            if not _is_logo_widget(name_s, field_names):
                continue
            rect = annot.get("/Rect")
            if not rect:
                continue
            try:
                coords = [float(rect[i]) for i in range(4)]
            except Exception:
                continue
            found.append((page_index, coords, annot_ref))
    return found


def _remove_logo_annots(
    writer: PdfWriter,
    field_names: tuple[str, ...],
    page_indices: list[int] | None,
) -> None:
    """
    Drop logo button widgets so their placeholder appearance no longer covers
    the stamped image (annotations paint above page content).
    """
    allowed = set(page_indices) if page_indices is not None else None
    for page_index, page in enumerate(writer.pages):
        if allowed is not None and page_index not in allowed:
            continue
        annots = page.get("/Annots")
        if not annots:
            continue
        kept = ArrayObject()
        for annot_ref in annots:
            try:
                annot = annot_ref.get_object()
                name_s = _annot_field_name(annot)
            except Exception:
                kept.append(annot_ref)
                continue
            if _is_logo_widget(name_s, field_names):
                continue
            kept.append(annot_ref)
        if len(kept) == 0:
            if "/Annots" in page:
                del page["/Annots"]
        else:
            page[NameObject("/Annots")] = kept


def _trim_logo_margins(img: "Image.Image", threshold: int = 248) -> "Image.Image":
    """Crop near-white / transparent borders so the logo fills its box."""
    from PIL import Image as PILImage

    rgba = img.convert("RGBA") if img.mode != "RGBA" else img
    pixels = rgba.load()
    w, h = rgba.size
    left, top, right, bottom = w, h, 0, 0
    found = False
    for y in range(h):
        for x in range(w):
            r, g, b, a = pixels[x, y]
            if a < 8:
                continue
            if r >= threshold and g >= threshold and b >= threshold:
                continue
            found = True
            left = min(left, x)
            top = min(top, y)
            right = max(right, x)
            bottom = max(bottom, y)
    if not found:
        return img
    # Small inset so we don't shave anti-aliased edges
    pad = 2
    box = (
        max(0, left - pad),
        max(0, top - pad),
        min(w, right + 1 + pad),
        min(h, bottom + 1 + pad),
    )
    return img.crop(box)


def stamp_png_into_pdf(
    pdf_path: Path,
    image_bytes: bytes,
    *,
    field_names: tuple[str, ...] = LOGO_WIDGET_NAMES,
    page_indices: list[int] | None = None,
) -> bool:
    """
    Overlay image into widgets named in field_names, then remove those button
    widgets so Acrobat/Chrome do not paint the empty-image placeholder on top.
    """
    if not image_bytes:
        return False
    try:
        from PIL import Image
    except ImportError:
        return False

    reader = PdfReader(str(pdf_path))
    targets = _widget_rects(reader, field_names)
    if page_indices is not None:
        allowed = set(page_indices)
        targets = [(p, r, a) for p, r, a in targets if p in allowed]
    if not targets:
        return False

    img = Image.open(BytesIO(image_bytes))
    if img.mode not in ("RGB", "RGBA"):
        img = img.convert("RGBA")
    img = _trim_logo_margins(img)

    writer = PdfWriter()
    writer.append(reader)

    stamped = False
    for page_index, rect, _annot_ref in targets:
        if page_index < 0 or page_index >= len(writer.pages):
            continue
        x0, y0, x1, y1 = rect
        box_w = max(abs(x1 - x0), 1.0)
        box_h = max(abs(y1 - y0), 1.0)

        img_w, img_h = img.size
        # Fit inside the widget (contain), with a thin inset so edges aren't clipped
        inset = 0.94
        scale = min(box_w / img_w, box_h / img_h) * inset
        draw_w = img_w * scale
        draw_h = img_h * scale
        x = min(x0, x1) + (box_w - draw_w) / 2
        y = min(y0, y1) + (box_h - draw_h) / 2

        # Flatten alpha onto white, then resize to the exact draw size (2x for sharpness)
        if img.mode == "RGBA":
            background = Image.new("RGB", img.size, (255, 255, 255))
            background.paste(img, mask=img.split()[3])
            rgb = background
        else:
            rgb = img.convert("RGB")
        px_w = max(1, int(round(draw_w * 2)))
        px_h = max(1, int(round(draw_h * 2)))
        rgb = rgb.resize((px_w, px_h), Image.Resampling.LANCZOS)

        buf = BytesIO()
        # Force 72 DPI so 1px ≈ 1pt before we scale to draw_w/draw_h
        rgb.save(buf, format="PDF", resolution=72.0)
        buf.seek(0)
        stamp_page = PdfReader(buf).pages[0]
        sx = draw_w / float(stamp_page.mediabox.width)
        sy = draw_h / float(stamp_page.mediabox.height)
        writer.pages[page_index].merge_transformed_page(
            stamp_page,
            Transformation().scale(sx, sy).translate(x, y),
        )
        stamped = True

    if stamped:
        _remove_logo_annots(writer, field_names, page_indices)
        with open(pdf_path, "wb") as f:
            writer.write(f)
    return stamped
