"""Extract bounded PDF figure/formula crops with reviewable Word insertion sizes."""
import argparse
from dataclasses import dataclass
import json
import math
from pathlib import Path
import re
from statistics import median

import pdfplumber
import pypdfium2
from PIL import ImageChops

from inspect_pdf import selected_pages
from native_word_layout import fit_picture_size


@dataclass(frozen=True)
class Box:
    left: float
    top: float
    right: float
    bottom: float

    @property
    def width(self):
        return self.right - self.left

    @property
    def height(self):
        return self.bottom - self.top

    def values(self):
        return [round(value, 3) for value in (self.left, self.top, self.right, self.bottom)]

    def intersect(self, other):
        box = Box(max(self.left, other.left), max(self.top, other.top),
                  min(self.right, other.right), min(self.bottom, other.bottom))
        return box if box.width > 0 and box.height > 0 else None

    def union(self, other):
        return Box(min(self.left, other.left), min(self.top, other.top),
                   max(self.right, other.right), max(self.bottom, other.bottom))

    def padded(self, amount):
        return Box(self.left - amount, self.top - amount,
                   self.right + amount, self.bottom + amount)

    def contains(self, other, tolerance=0):
        return (other.left >= self.left - tolerance
                and other.top >= self.top - tolerance
                and other.right <= self.right + tolerance
                and other.bottom <= self.bottom + tolerance)


def box_from_values(values):
    if len(values) != 4 or any(not math.isfinite(value) for value in values):
        raise ValueError("Bounding box must contain four finite coordinates")
    result = Box(*values)
    if result.width <= 0 or result.height <= 0:
        raise ValueError("Bounding box must have positive width and height")
    return result


def object_box(obj):
    return Box(*(float(obj[key]) for key in ("x0", "top", "x1", "bottom")))


def formula_line(line):
    """Conservative equation cues; ordinary parameter list or prose stays text."""
    text = line["text"].strip()
    chars = line.get("chars", [])
    fonts = [c.get("fontname", "") for c in chars]
    named_math = any(re.search(r"symbol|(?:cambria|stix|latinmodern|asna).*math|cmsy|cmmi|math", font, re.I)
                     for font in fonts)
    cjk_count = len(re.findall(r"[\u3400-\u9fff]", text))
    structural = re.search(r"[∑∫√∞∂∏∇≠≤≥±]", text)
    symbols = re.search(r"[=±∑∫√∞≠≤≥α-ωΑ-Ω]", text)
    sizes = [float(c["size"]) for c in chars if c.get("size")]
    small = sizes and min(sizes) < median(sizes) * 0.77
    # Ordinary prose containing a single equation symbol or parameter value
    # does not by itself trigger a full-line image crop.
    return bool(named_math and (symbols or small)
                or cjk_count <= 5 and (structural or symbols and small)
                or cjk_count <= 3 and symbols and any(
                    "TimesNewRoman" in font or "Italic" in font for font in fonts))


def is_prose(line):
    text = line["text"].strip()
    return (not line["formula"] and len(re.findall(r"[\u3400-\u9fff]", text)) >= 12
            and not re.match(r"^(?:图|表)\s*[\d一二三四五六七八九十]", text))


def is_white(color):
    """Recognize common PDF white paint values; unknown colors stay eligible."""
    if isinstance(color, (int, float)):
        return color >= .995
    if isinstance(color, (tuple, list)) and all(isinstance(value, (int, float)) for value in color):
        if len(color) in (1, 3):
            return all(component >= .995 for component in color)
        if len(color) == 4:  # CMYK
            return all(component <= .005 for component in color)
    return False


def painted_graphic(obj):
    if "stroke" not in obj and "fill" not in obj:
        return True
    return ((obj.get("stroke") and not is_white(obj.get("stroking_color")))
            or (obj.get("fill") and not is_white(obj.get("non_stroking_color"))))


def collect_page(page, body):
    """Read graphic shapes and text lines in one coordinate system."""
    lines = []
    for index, line in enumerate(page.extract_text_lines(return_chars=True), 1):
        raw = object_box(line)
        clipped = raw.intersect(body)
        if clipped and clipped.height >= raw.height * 0.5:
            lines.append({"id": f"p{page.page_number}-l{index}",
                          "text": line["text"], "box": clipped,
                          "formula": formula_line(line)})
    # PDF extractors may report subscripts, superscripts and parts of a
    # fraction as independent text lines at the same visual baseline. Group
    # them with the actual line so they cannot leak into the Word prose.
    ordered = sorted(lines, key=lambda line: line["box"].top)
    for i, first in enumerate(ordered):
        for second in ordered[i + 1:]:
            a, b = first["box"], second["box"]
            if b.top >= a.bottom - 1.5:
                break
            if a.intersect(b) and (min(a.height, b.height) < max(a.height, b.height) * .87
                                   or first["formula"] or second["formula"]):
                first["formula"] = second["formula"] = True
    graphics = []
    for kind in ("image", "line", "rect", "curve"):
        for obj in page.objects.get(kind, []):
            raw = object_box(obj)
            # Some PDF lines have a zero-height/width bounding box.
            if kind != "image":
                # White masks and invisible paths often span several unrelated
                # figures and paragraphs in Word-generated PDFs. They cannot
                # be allowed to connect those regions or block white-gap cuts.
                if not painted_graphic(obj):
                    continue
                raw = raw.padded(max(0.3, float(obj.get("linewidth") or 0) / 2))
                # The page frame/background is not a figure. Real large images
                # are retained for review rather than silently dropped.
                if (kind == "rect" and raw.width > body.width * .93
                        and raw.height > body.height * .82):
                    continue
                if (raw.width > body.width * .93 and raw.height < 2
                        and (abs(raw.top - body.top) < 5
                             or abs(raw.bottom - body.bottom) < 5)):
                    continue
            clipped = raw.intersect(body)
            if clipped:
                graphics.append(clipped)
    return lines, graphics


def merge_vertical(boxes, gap):
    result = []
    for box in sorted(boxes, key=lambda item: (item.top, item.left)):
        if result and box.top <= result[-1].bottom + gap:
            result[-1] = result[-1].union(box)
        else:
            result.append(box)
    return result


def detect_regions(lines, graphics, body, *, join_gap=3.0, context=2.0):
    """Candidate bands from source geometry, not from whole-page screenshots."""
    seeds = graphics + [line["box"] for line in lines if line["formula"]]
    groups = merge_vertical(seeds, join_gap)
    expanded = []
    for group in groups:
        # Include text that overlaps a figure or equation, e.g. diagram labels.
        # Expand only from the original group: adjacent prose must not create a
        # transitive chain of ever-growing image regions.
        original = group.padded(0.8)
        for line in lines:
            line_box = line["box"]
            vertical_overlap = min(original.bottom, line_box.bottom) - max(original.top, line_box.top)
            horizontal_gap = max(original.left - line_box.right, line_box.left - original.right, 0)
            if (original.intersect(line_box)
                    or horizontal_gap <= 5 and vertical_overlap >= line_box.height * .6):
                group = group.union(line_box)
        expanded.append(group.padded(context).intersect(body))
    return merge_vertical([box for box in expanded if box], 0)


@dataclass
class Crop:
    left: int
    top: int
    right: int
    bottom: int

    def pixels(self):
        return (self.left, self.top, self.right, self.bottom)


class PageRaster:
    def __init__(self, image, page_size, threshold):
        self.image = image.convert("RGB")
        width, height = page_size
        self.sx = self.image.width / width
        self.sy = self.image.height / height
        r, g, b = self.image.split()
        # Preserve light colored marks as well as black ink.
        minimum = ImageChops.darker(ImageChops.darker(r, g), b)
        self.ink = minimum.point(lambda value: 255 if value < threshold else 0)

    def to_pixels(self, box):
        return Crop(max(0, math.floor(box.left * self.sx)),
                    max(0, math.floor(box.top * self.sy)),
                    min(self.image.width, math.ceil(box.right * self.sx)),
                    min(self.image.height, math.ceil(box.bottom * self.sy)))

    def to_points(self, crop):
        return Box(crop.left / self.sx, crop.top / self.sy,
                   crop.right / self.sx, crop.bottom / self.sy)

    def has_ink(self, box):
        return self.ink.crop(self.to_pixels(box).pixels()).getbbox() is not None

    def trim(self, crop, padding):
        bounds = self.ink.crop(crop.pixels()).getbbox()
        if bounds is None:
            return None
        left, top, right, bottom = bounds
        px, py = math.ceil(padding * self.sx), math.ceil(padding * self.sy)
        return Crop(max(crop.left, crop.left + left - px),
                    max(crop.top, crop.top + top - py),
                    min(crop.right, crop.left + right + px),
                    min(crop.bottom, crop.top + bottom + py))

    def find_safe_cut(self, crop, protected, minimum_gap, preferred_height):
        """Find full-width white rows that do not cross a source object."""
        _, rows = self.ink.crop(crop.pixels()).getprojection()
        min_pixels = math.ceil(minimum_gap * self.sy)
        min_piece = math.ceil(18 * self.sy)
        blank_start = None
        candidates = []
        for index, ink in enumerate([*rows, 1]):
            if not ink:
                if blank_start is None:
                    blank_start = index
                continue
            if blank_start is None:
                continue
            if index - blank_start >= min_pixels:
                cut = (blank_start + index) // 2
                if cut >= min_piece and len(rows) - cut >= min_piece:
                    y = (crop.top + cut) / self.sy
                    box = self.to_points(crop)
                    crossing = any(obj.intersect(box) and obj.top < y < obj.bottom
                                   for obj in protected)
                    if not crossing:
                        # Prefer a useful split near the target height.
                        distance = abs(cut / self.sy - preferred_height)
                        candidates.append((distance, -(index - blank_start), crop.top + cut))
            blank_start = None
        return min(candidates)[2] if candidates else None


def split_oversize(raster, crop, protected, *, max_height,
                   block_height, min_scale, min_gap, padding):
    """Split a tall crop only when its pixels and PDF object geometry agree."""
    pending = [crop]
    pieces = []
    while pending:
        current = raster.trim(pending.pop(), padding)
        if current is None:
            continue
        box = raster.to_points(current)
        if box.height > block_height or box.height > max_height / min_scale:
            cut = raster.find_safe_cut(current, protected, min_gap, block_height)
            if cut is not None:
                # Stack in reverse order to preserve top-to-bottom output.
                pending.append(Crop(current.left, cut, current.right, current.bottom))
                pending.append(Crop(current.left, current.top, current.right, cut))
                continue
        pieces.append(current)
    return pieces


def explicit_regions(path, page_count):
    payload = json.loads(path.read_text(encoding="utf-8-sig"))
    items = payload["regions"] if isinstance(payload, dict) else payload
    regions = {}
    for item in items:
        number = item["page"]
        if not isinstance(number, int) or not 1 <= number <= page_count:
            raise ValueError(f"Invalid region page: {number}")
        regions.setdefault(number, []).append(box_from_values(item["bbox"]))
    if not regions:
        raise ValueError("Region list is empty")
    for boxes in regions.values():
        for i, first in enumerate(boxes):
            if any(first.intersect(second) for second in boxes[i + 1:]):
                raise ValueError("Explicit regions must not overlap; avoid duplicate content")
    return regions


def extract(args):
    args.output_dir.mkdir(parents=True, exist_ok=True)
    if (args.output_dir / "manifest.json").exists():
        raise ValueError("Choose a fresh output directory for each extraction run")
    all_pages = []
    review_count = 0
    raster_document = pypdfium2.PdfDocument(str(args.pdf))
    try:
        with pdfplumber.open(args.pdf) as pdf:
            supplied = explicit_regions(args.regions, len(pdf.pages)) if args.regions else {}
            numbers = sorted(supplied) if args.regions else selected_pages(args.pages, len(pdf.pages))
            for number in numbers:
                page = pdf.pages[number - 1]
                extent = Box(0, 0, float(page.width), float(page.height))
                body = box_from_values(args.body) if args.body else extent
                if not extent.contains(body):
                    raise ValueError(f"Source body bounds outside page {number}")
                lines, graphics = collect_page(page, body)
                pdfium_page = raster_document[number - 1]
                try:
                    pw, ph = pdfium_page.get_size()
                    if abs(pw - page.width) > .5 or abs(ph - page.height) > .5:
                        raise ValueError(f"PDF render and text coordinates disagree on page {number}")
                    bitmap = pdfium_page.render(scale=args.scale)
                    try:
                        image = bitmap.to_pil().copy()
                    finally:
                        bitmap.close()
                finally:
                    pdfium_page.close()
                raster = PageRaster(image, (page.width, page.height), args.threshold)
                # Some PDFs contain invisible text or white masks behind the
                # actual printed page; only rendered marks are crop seeds.
                lines = [line for line in lines if raster.has_ink(line["box"])]
                graphics = [box for box in graphics if raster.has_ink(box)]
                regions = (sorted(supplied[number], key=lambda box: (box.top, box.left))
                           if args.regions else detect_regions(lines, graphics, body,
                                                              join_gap=args.join_gap,
                                                              context=args.padding))
                if any(not body.contains(region) for region in regions):
                    raise ValueError(f"Explicit region outside supplied body on page {number}")
                protected = graphics + [line["box"] for line in lines]
                output_regions = []
                for region_index, box in enumerate(regions, 1):
                    raw = raster.to_pixels(box)
                    pieces = split_oversize(
                        raster, raw, protected, max_height=args.max_height,
                        block_height=args.block_height,
                        min_scale=args.min_scale, min_gap=args.min_gap, padding=args.padding,
                    )
                    if not pieces:
                        output_regions.append({"id": f"p{number:03d}-r{region_index:03d}",
                                               "bbox": box.values(), "status": "review",
                                               "reasons": ["no visible ink in candidate"]})
                        review_count += 1
                    for piece_index, piece in enumerate(pieces, 1):
                        identifier = f"p{number:03d}-r{region_index:03d}-{piece_index:02d}"
                        source_box = raster.to_points(piece)
                        width, height, shrink = fit_picture_size(
                            (source_box.width, source_box.height), args.max_width, args.max_height)
                        touched = []
                        for line in lines:
                            overlap = source_box.intersect(line["box"])
                            if overlap and raster.has_ink(overlap):
                                touched.append(line)
                        # Glyph bounding boxes can be taller than visible ink.
                        # Use tolerant source bounds for partial-line detection.
                        partial = [line["id"] for line in touched
                                   if not source_box.contains(line["box"], tolerance=3.2)
                                   and not box.contains(line["box"], tolerance=1)]
                        prose = [line["id"] for line in touched if is_prose(line)]
                        reasons = []
                        if shrink < args.min_scale:
                            reasons.append("fit would shrink below minimum readable scale")
                        if len(prose) >= 3 or (len(prose) >= 2 and source_box.height > args.block_height):
                            reasons.append("candidate includes multiple ordinary prose lines; refine bounds")
                        if partial:
                            reasons.append("candidate may cut a source text line; inspect or refine bounds")
                        ink_bounds = raster.ink.crop(piece.pixels()).getbbox()
                        # Crop boundary touching ink suggests a potentially severed
                        # figure. The agent should inspect before inserting it.
                        if ink_bounds and (ink_bounds[0] == 0 or ink_bounds[1] == 0
                                           or ink_bounds[2] == piece.right - piece.left
                                           or ink_bounds[3] == piece.bottom - piece.top):
                            reasons.append("visible ink touches crop edge; check for clipping")
                        filename = f"{identifier}.png"
                        raster.image.crop(piece.pixels()).save(args.output_dir / filename)
                        record = {
                            "id": identifier, "file": filename, "bbox": source_box.values(),
                            "source_size_pt": [round(source_box.width, 3), round(source_box.height, 3)],
                            "covered_text_ids": [line["id"] for line in touched],
                            "ordinary_prose_ids": prose,
                            "status": "review" if reasons else "ready",
                            "reasons": reasons,
                        }
                        if reasons:
                            review_count += 1
                        else:
                            record.update({
                                "insert_width_pt": round(width, 3),
                                "insert_height_pt": round(height, 3),
                                "scale": round(shrink, 4),
                                "placement": "next_page" if args.remaining_height is not None
                                and height > args.remaining_height else "current_or_next_page",
                            })
                        output_regions.append(record)
                line_records = [
                    {"id": line["id"], "text": line["text"], "bbox": line["box"].values(),
                     "formula_candidate": line["formula"],
                     "covered_by": [region["id"] for region in output_regions
                                    if line["id"] in region.get("covered_text_ids", [])]}
                    for line in lines
                ]
                ambiguous = [line["id"] for line in line_records if len(line["covered_by"]) > 1]
                uncovered = [line["id"] for line in line_records
                             if line["formula_candidate"] and not line["covered_by"]]
                # Explicit regions may intentionally select only one figure;
                # automatic mode covers the whole measured body and must report
                # any formula candidate that has not been captured at all.
                review_count += len(ambiguous) + (len(uncovered) if not args.regions else 0)
                all_pages.append({
                    "page": number, "body_bbox": body.values(), "regions": output_regions,
                    "text_lines": line_records, "ambiguous_coverage_ids": ambiguous,
                    "uncovered_formula_ids": uncovered,
                })
    finally:
        raster_document.close()
    manifest = {
        "source": args.pdf.name, "unit": "pt", "origin": "top-left",
        "max_width_pt": args.max_width, "max_height_pt": args.max_height,
        "min_scale": args.min_scale, "review_count": review_count, "pages": all_pages,
    }
    path = args.output_dir / "manifest.json"
    path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Measured {len(all_pages)} page(s); {review_count} review item(s): {path}")
    return 2 if review_count else 0


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdf", type=Path)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--pages", help="Auto-detect on 1-indexed pages, e.g. 6-8")
    mode.add_argument("--regions", type=Path, help='Explicit JSON with {"regions":[{"page":1,"bbox":[x0,y0,x1,y1]}]}')
    parser.add_argument("--body", nargs=4, type=float, metavar=("X0", "Y0", "X1", "Y1"),
                        help="Measured source content bounds; required for automatic detection")
    parser.add_argument("--output-dir", required=True, type=Path)
    parser.add_argument("--max-width", required=True, type=float, help="Available target image width in pt")
    parser.add_argument("--max-height", required=True, type=float, help="Full continuation page image height in pt")
    parser.add_argument("--remaining-height", type=float, help="Space left on current page in pt")
    parser.add_argument("--block-height", type=float, help="Prefer separate crops above this height in pt")
    parser.add_argument("--min-scale", type=float, default=.75, help="Minimum acceptable proportional fit")
    parser.add_argument("--scale", type=float, default=4, help="PDF rendering scale")
    parser.add_argument("--padding", type=float, default=2, help="White space retained around source ink in pt")
    parser.add_argument("--join-gap", type=float, default=3, help="Join nearby graphic bands within this gap in pt")
    parser.add_argument("--min-gap", type=float, default=7, help="Minimum full-width white gap for a safe split in pt")
    parser.add_argument("--threshold", type=int, default=245, help="Pixel brightness treated as white")
    args = parser.parse_args()
    if not args.regions and not args.body:
        parser.error("measure and supply --body for automatic detection, or provide --regions")
    if not all(math.isfinite(x) and x > 0 for x in
               (args.max_width, args.max_height, args.scale, args.min_gap)):
        parser.error("max widths/heights, scale and min-gap must be positive")
    if args.block_height is None:
        args.block_height = args.max_height * .60
    if not math.isfinite(args.block_height) or args.block_height <= 0:
        parser.error("block-height must be positive")
    if (not 0 < args.min_scale <= 1 or not 1 <= args.threshold <= 255
            or any(not math.isfinite(x) or x < 0 for x in (args.padding, args.join_gap))
            or args.remaining_height is not None
            and (not math.isfinite(args.remaining_height) or args.remaining_height < 0)):
        parser.error("invalid scale, threshold, padding, gap or remaining height")
    try:
        return extract(args)
    except (ValueError, KeyError, TypeError) as exc:
        parser.error(str(exc))


if __name__ == "__main__":
    raise SystemExit(main())
