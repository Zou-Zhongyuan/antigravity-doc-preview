#!/usr/bin/env python3
"""Helper CLI for rendering PDF pages, searching PDF text, and extracting PPTX slides."""

import base64
import io
import json
import sys
from pathlib import Path


def cmd_pdf_info(pdf_path: str) -> dict:
    import pymupdf

    with pymupdf.open(pdf_path) as doc:
        raw_toc = doc.get_toc(simple=True) or []
        toc = []
        for item in raw_toc[:300]:
            if len(item) >= 3:
                level, title, page = item[0], item[1], item[2]
                toc.append({
                    "level": int(level),
                    "title": str(title or "").strip(),
                    "page": max(1, int(page or 1)),
                })

        page_sizes = []
        for page in doc:
            rect = page.rect
            page_sizes.append({
                "width": round(float(rect.width), 2),
                "height": round(float(rect.height), 2),
            })

        meta = doc.metadata or {}
        return {
            "pageCount": len(doc),
            "metadata": {
                "title": meta.get("title") or "",
                "author": meta.get("author") or "",
                "subject": meta.get("subject") or "",
                "creator": meta.get("creator") or "",
            },
            "toc": toc,
            "pageSizes": page_sizes,
        }


def cmd_pdf_page(pdf_path: str, page_num: int, scale: float = 1.75) -> dict:
    import pymupdf

    scale = max(0.5, min(3.0, float(scale)))
    with pymupdf.open(pdf_path) as doc:
        total = len(doc)
        if page_num < 1 or page_num > total:
            raise ValueError(f"Page {page_num} out of range (1..{total})")
        page = doc[page_num - 1]
        pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
        png_bytes = pix.tobytes("png")
        return {
            "page": page_num,
            "pageCount": total,
            "width": pix.width,
            "height": pix.height,
            "mimeType": "image/png",
            "base64": base64.b64encode(png_bytes).decode("ascii"),
        }


def cmd_pdf_search(pdf_path: str, query: str) -> dict:
    import pymupdf

    needle = (query or "").strip()
    if not needle:
        return {"query": query, "matches": [], "truncated": False}

    needle_lower = needle.lower()
    matches = []
    truncated = False

    with pymupdf.open(pdf_path) as doc:
        for idx, page in enumerate(doc):
            text = page.get_text("text") or ""
            if not text:
                continue
            normalized = " ".join(text.split())
            lower_text = normalized.lower()
            start = 0
            while True:
                pos = lower_text.find(needle_lower, start)
                if pos == -1:
                    break
                left = max(0, pos - 45)
                right = min(len(normalized), pos + len(needle) + 65)
                snippet = ("..." if left > 0 else "") + normalized[left:right] + ("..." if right < len(normalized) else "")
                matches.append({
                    "page": idx + 1,
                    "snippet": snippet,
                })
                if len(matches) >= 50:
                    truncated = True
                    return {"query": needle, "matches": matches, "truncated": truncated}
                start = pos + max(1, len(needle))

    return {"query": needle, "matches": matches, "truncated": truncated}


def _encode_image_bytes(blob: bytes, max_width: int = 1024) -> tuple[str, str]:
    from PIL import Image

    with Image.open(io.BytesIO(blob)) as img:
        if img.width > max_width:
            ratio = max_width / float(img.width)
            new_height = max(1, int(img.height * ratio))
            img = img.resize((max_width, new_height), Image.Resampling.LANCZOS)

        out = io.BytesIO()
        has_alpha = img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info)
        if has_alpha:
            img.save(out, format="PNG", optimize=True)
            mime = "image/png"
        else:
            if img.mode != "RGB":
                img = img.convert("RGB")
            img.save(out, format="JPEG", quality=82, optimize=True)
            mime = "image/jpeg"
        b64 = base64.b64encode(out.getvalue()).decode("ascii")
        return mime, f"data:{mime};base64,{b64}"


def _extract_shape(shape, title_shape_id=None) -> list[dict]:
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    items = []
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        sub_shapes = sorted(shape.shapes, key=lambda s: (getattr(s, "top", 0) or 0, getattr(s, "left", 0) or 0))
        for sub in sub_shapes:
            items.extend(_extract_shape(sub, title_shape_id=title_shape_id))
        return items

    if getattr(shape, "has_table", False):
        rows = []
        for row in shape.table.rows:
            rows.append([cell.text.strip() for cell in row.cells])
        if rows:
            items.append({"type": "table", "rows": rows})
        return items

    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        try:
            mime, data_url = _encode_image_bytes(shape.image.blob)
            items.append({
                "type": "image",
                "mimeType": mime,
                "dataUrl": data_url,
                "name": getattr(shape, "name", "") or "Image",
            })
        except Exception as exc:
            items.append({
                "type": "image_unsupported",
                "name": getattr(shape, "name", "") or "Image",
                "error": str(exc),
            })
        return items

    if getattr(shape, "has_text_frame", False):
        if title_shape_id is not None and getattr(shape, "shape_id", None) == title_shape_id:
            return items
        paragraphs = []
        for p in shape.text_frame.paragraphs:
            text = (p.text or "").strip()
            if text:
                paragraphs.append({
                    "text": text,
                    "level": int(getattr(p, "level", 0) or 0),
                })
        if paragraphs:
            items.append({"type": "text", "paragraphs": paragraphs})
        return items

    return items


def cmd_pptx_info(pptx_path: str) -> dict:
    from pptx import Presentation

    prs = Presentation(pptx_path)
    emu_per_px = 9525.0
    slide_w = round((prs.slide_width or 12192000) / emu_per_px)
    slide_h = round((prs.slide_height or 6858000) / emu_per_px)

    slides = []
    for idx, slide in enumerate(prs.slides, start=1):
        title_shape = getattr(slide.shapes, "title", None)
        title_text = ""
        title_shape_id = None
        if title_shape is not None:
            title_shape_id = getattr(title_shape, "shape_id", None)
            if getattr(title_shape, "has_text_frame", False):
                title_text = (title_shape.text_frame.text or "").strip()

        ordered_shapes = sorted(
            slide.shapes,
            key=lambda s: (getattr(s, "top", 0) or 0, getattr(s, "left", 0) or 0),
        )
        extracted = []
        for shape in ordered_shapes:
            extracted.extend(_extract_shape(shape, title_shape_id=title_shape_id))

        notes = ""
        if getattr(slide, "has_notes_slide", False) and slide.notes_slide.notes_text_frame:
            notes = (slide.notes_slide.notes_text_frame.text or "").strip()

        slides.append({
            "index": idx,
            "title": title_text,
            "shapes": extracted,
            "notes": notes,
        })

    return {
        "slideCount": len(slides),
        "slideWidth": slide_w,
        "slideHeight": slide_h,
        "slides": slides,
    }


def main() -> int:
    if len(sys.argv) < 3:
        print(json.dumps({"error": "Usage: doc_helper.py <command> <path> [args...]"}))
        return 1

    cmd = sys.argv[1]
    target = str(Path(sys.argv[2]).expanduser())

    try:
        if cmd == "pdf-info":
            result = cmd_pdf_info(target)
        elif cmd == "pdf-page":
            page_num = int(sys.argv[3]) if len(sys.argv) > 3 else 1
            scale = float(sys.argv[4]) if len(sys.argv) > 4 else 1.75
            result = cmd_pdf_page(target, page_num, scale)
        elif cmd == "pdf-search":
            query = sys.argv[3] if len(sys.argv) > 3 else ""
            result = cmd_pdf_search(target, query)
        elif cmd == "pptx-info":
            result = cmd_pptx_info(target)
        else:
            raise ValueError(f"Unknown command: {cmd}")

        print(json.dumps(result, ensure_ascii=False))
        return 0
    except Exception as exc:
        print(json.dumps({"error": str(exc)}, ensure_ascii=False))
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
