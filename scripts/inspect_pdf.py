"""Measure PDF template geometry in points, with a top-left origin."""
import argparse
import json
from pathlib import Path

import pdfplumber


def selected_pages(spec, total):
    if not spec:
        return list(range(1, total + 1))
    pages = set()
    for part in spec.split(","):
        limits = part.strip().split("-")
        if len(limits) == 1:
            pages.add(int(limits[0]))
        elif len(limits) == 2:
            start, end = map(int, limits)
            if end < start:
                raise ValueError(f"Invalid descending page range: {part}")
            pages.update(range(start, end + 1))
        else:
            raise ValueError(f"Invalid page range: {part}")
    if not pages or min(pages) < 1 or max(pages) > total:
        raise ValueError(f"Page range must be within 1-{total}")
    return sorted(pages)


def bbox(obj):
    return [round(float(obj[key]), 3) for key in ("x0", "top", "x1", "bottom")]


def object_geometry(obj):
    item = {"bbox": bbox(obj)}
    if obj.get("linewidth") is not None:
        item["line_width"] = round(float(obj["linewidth"]), 3)
    for key in ("stroking_color", "non_stroking_color"):
        value = obj.get(key)
        if isinstance(value, (tuple, list, int, float, str)):
            item[key] = value
    return item


def text_line(line, include_chars):
    chars = line.get("chars", [])
    fonts = sorted({(c.get("fontname", ""), round(float(c.get("size", 0)), 3))
                    for c in chars})
    item = {"text": line["text"], "bbox": bbox(line),
            "fonts": [{"name": font, "size": size} for font, size in fonts]}
    if include_chars:
        item["characters"] = [
            {"text": c["text"], "bbox": bbox(c),
             "font": c.get("fontname"), "size": round(float(c["size"]), 3)}
            for c in chars
        ]
    return item


def inspect_pdf(path, page_spec=None, characters=False):
    result = {"source": str(path.resolve()), "unit": "pt", "origin": "top-left",
              "pages": []}
    with pdfplumber.open(path) as pdf:
        result["page_count"] = len(pdf.pages)
        for number in selected_pages(page_spec, len(pdf.pages)):
            page = pdf.pages[number - 1]
            result["pages"].append({
                "page": number, "width": round(float(page.width), 3),
                "height": round(float(page.height), 3),
                "rotation": page.rotation,
                "text_lines": [text_line(line, characters) for line in
                               page.extract_text_lines(return_chars=True)],
                "rectangles": [object_geometry(r) for r in page.rects],
                "lines": [object_geometry(line) for line in page.lines],
                "curves": [object_geometry(curve) for curve in page.curves],
                "images": [object_geometry(img) for img in page.images],
            })
    return result


def render_pages(path, pages, destination, scale):
    import pypdfium2

    destination.mkdir(parents=True, exist_ok=True)
    pdf = pypdfium2.PdfDocument(str(path))
    try:
        for number in pages:
            page = pdf[number - 1]
            try:
                bitmap = page.render(scale=scale)
                try:
                    bitmap.to_pil().save(destination / f"page-{number:03d}.png")
                finally:
                    bitmap.close()
            finally:
                page.close()
    finally:
        pdf.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdf", type=Path)
    parser.add_argument("--pages", help="1-indexed pages, e.g. 1,3-5")
    parser.add_argument("--characters", action="store_true")
    parser.add_argument("--output", type=Path, help="Write JSON instead of stdout")
    parser.add_argument("--render-dir", type=Path, help="Optional PNG output directory")
    parser.add_argument("--scale", type=float, default=1.5, help="PDF rendering scale")
    args = parser.parse_args()
    if args.scale <= 0:
        parser.error("--scale must be positive")
    try:
        result = inspect_pdf(args.pdf, args.pages, args.characters)
    except ValueError as exc:
        parser.error(str(exc))
    encoded = json.dumps(result, ensure_ascii=False, indent=2)
    if args.output:
        args.output.write_text(encoded + "\n", encoding="utf-8")
        print(f"Measured {len(result['pages'])} page(s): {args.output}")
    else:
        print(encoded)
    if args.render_dir:
        render_pages(args.pdf, [page["page"] for page in result["pages"]],
                     args.render_dir, args.scale)


if __name__ == "__main__":
    main()

