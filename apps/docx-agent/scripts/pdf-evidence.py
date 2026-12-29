"""Extract physical page coordinates from a rendered PDF with PyMuPDF."""
import json
import sys
import zipfile

import fitz


def thumbnail(image):
    if image.alpha:
        image = fitz.Pixmap(image, 0)
    if image.colorspace.n != 3:
        image = fitz.Pixmap(fitz.csRGB, image)
    image.set_origin(0, 0)
    preview = fitz.Pixmap(image, 128., 32., None).samples
    # Flat or nearly blank images have too little detail for a scaled match.
    if max(preview) - min(preview) < 40 or max(preview[::3]) - min(preview[::3]) < 32:
        return None
    return preview


def match_scaled(pdf, media, images, previews):
    # Only compare resampled images with matching aspect ratios. Require a
    # distinct match in both directions, including near-duplicate originals.
    if len(media) * len(images) > 10000:
        return
    exact = {asset["digest"] for asset in media.values()}
    used = {image["digest"] for image in images}
    candidates = {}
    occurrences = {}
    for i, image in enumerate(images):
        if not image.get("xref") or image["digest"] in exact:
            continue
        try:
            preview = thumbnail(fitz.Pixmap(pdf, image["xref"]))
        except (ValueError, RuntimeError, OSError, AttributeError):
            continue
        if not preview:
            continue
        for part, source in media.items():
            ref = previews.get(part)
            if not ref or source["width"] <= image["width"] or source["height"] <= image["height"]:
                continue
            ratio = source["width"] * image["height"] / (image["width"] * source["height"])
            if not 0.99 <= ratio <= 1.01:
                continue
            error = 0
            for a, b in zip(preview, ref):
                error += (a - b) ** 2
                if error > 36 * len(ref):
                    break
            else:
                candidates.setdefault(i, []).append((part, error / len(ref)))
                occurrences.setdefault(part, []).append(i)
    for i, matches in candidates.items():
        if len(matches) != 1:
            continue
        part, mse = matches[0]
        if mse <= 4 and len(occurrences[part]) == 1 and media[part]["digest"] not in used:
            images[i].update(scaledPart=part, meanSquaredError=round(mse, 3))


def media_digests(docx, previews):
    """Decode the embedded rasters so PDF recompression can preserve their identity."""
    media = {}
    with zipfile.ZipFile(docx) as package:
        budget = 128 * 1024 * 1024
        for part in package.infolist():
            if not part.filename.lower().startswith("word/media/") or not part.filename.lower().endswith(
                    (".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff")):
                continue
            budget -= part.file_size
            if budget < 0:
                break
            try:
                image = fitz.Pixmap(package.read(part))
                if image.alpha:
                    image = fitz.Pixmap(image, 0)
                media[part.filename] = dict(digest=image.digest.hex(), width=image.width, height=image.height)
                if len(media) <= 1024:
                    previews[part.filename] = thumbnail(image)
            except (ValueError, RuntimeError, OSError):
                # A malformed or unsupported asset leaves its anchor unverified.
                continue
    return media


with fitz.open(sys.argv[1], filetype="pdf") as pdf:
    pages = []
    lines = []
    images = []
    previews = {}
    media = media_digests(sys.argv[2], previews) if len(sys.argv) > 2 else {}
    for number, page in enumerate(pdf, 1):
        rect = page.rect
        pages.append(dict(page=number, widthPt=rect.width, heightPt=rect.height))
        if media:
            for image in page.get_image_info(xrefs=True):
                box = fitz.Rect(image["bbox"])
                if box.is_empty or box.is_infinite or not box.intersects(rect * page.derotation_matrix):
                    continue
                images.append(dict(page=number, xref=image.get("xref"), digest=image["digest"].hex(), width=image["width"],
                                   height=image["height"], leftPt=box.x0, topPt=box.y0,
                                   widthPt=box.width, heightPt=box.height))
        for block in page.get_text("dict", flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES, sort=True)["blocks"]:
            for line in block.get("lines", []):
                text = "".join(span["text"] for span in line["spans"]).strip()
                if text:
                    x, y, right, bottom = line["bbox"]
                    lines.append(dict(page=number, text=text, leftPt=x, topPt=y, rightPt=right, bottomPt=bottom))
    match_scaled(pdf, media, images, previews)
    print(json.dumps(dict(pages=pages, lines=lines, outline=pdf.get_toc(), images=images, media=media), ensure_ascii=True))
