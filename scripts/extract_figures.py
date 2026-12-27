#!/usr/bin/env python3
"""
paper2slides 图表提取器：从论文 PDF 确定性提取图/表区域为 PNG + manifest。

提取策略（按可用性降级）：
  1. PyMuPDF：定位图注文本块（Figure/Fig./Table/图/表 + 编号），结合页内嵌位图
     位置与相邻文本块推断图区域，裁剪渲染 150dpi PNG；
  2. pdftotext + pdftoppm（poppler）：定位图注所在页，整页渲染（不裁剪，confidence=low）；
  3. 都不可用：写 manifest 说明失败，调用方对该图降级为 cite_only。

输出：<outdir>/manifest.json 与 <outdir>/fig-<page>-<n>.png
用法：
  python3 extract_figures.py --pdf /input/paper.pdf --out /app/work/figures \
      [--max-figures 24] [--dpi 150]
"""
import argparse
import json
import os
import re
import sys

CAPTION_RE = re.compile(
    r"^\s*(?:(Figure|Fig\.?|Table|图|表|Scheme|Chart)\s*[\.：:]?\s*([0-9]+|[IVXLC]+))"
    r"|^\s*(图|表)\s*([0-9]+)",
    re.IGNORECASE,
)


def log(msg):
    print(f"[extract_figures] {msg}", file=sys.stderr, flush=True)


def norm_ref(kind_word, num):
    kind_word = kind_word.lower()
    if kind_word.startswith("fig") or kind_word == "图":
        return f"Figure {num}"
    if kind_word.startswith("table") or kind_word == "表":
        return f"Table {num}"
    if kind_word.startswith("scheme"):
        return f"Scheme {num}"
    return f"Chart {num}"


def classify(kind_word):
    w = kind_word.lower()
    if w.startswith("fig") or w == "图":
        return "figure"
    if w.startswith("table") or w == "表":
        return "table"
    return "figure"


def extract_with_pymupdf(pdf_path, out_dir, max_figures, dpi):
    try:
        import pymupdf
    except ImportError:
        import fitz as pymupdf  # 旧版别名
    doc = pymupdf.open(pdf_path)
    manifest = []
    counters = {}
    for pno in range(len(doc)):
        if len(manifest) >= max_figures:
            break
        page = doc[pno]
        pw, ph = page.rect.width, page.rect.height
        blocks = [b for b in page.get_text("blocks") if b[6] == 0]  # 文本块
        captions = []
        for b in blocks:
            x0, y0, x1, y1, text = b[0], b[1], b[2], b[3], b[4]
            first_line = text.strip().splitlines()[0] if text.strip() else ""
            m = CAPTION_RE.match(first_line)
            if m:
                kind_word = m.group(1) or m.group(3)
                num = m.group(2) or m.group(4)
                captions.append({"rect": pymupdf.Rect(x0, y0, x1, y1), "kind": classify(kind_word), "ref": norm_ref(kind_word, num), "text": first_line[:120]})
        # 页内嵌位图位置（用于精化裁剪）
        img_rects = []
        try:
            for img in page.get_images(full=True):
                for r in page.get_image_rects(img[0]):
                    if r.width > 60 and r.height > 60:
                        img_rects.append(r)
        except Exception:
            pass

        for cap in captions:
            if len(manifest) >= max_figures:
                break
            ref = cap["ref"]
            counters[ref] = counters.get(ref, 0) + 1
            if counters[ref] > 1:
                ref = f"{ref}({counters[ref]})"
            cr = cap["rect"]
            if cap["kind"] == "figure":
                y0_limit = 0.06 * ph
                y1_limit = cr.y0 - 2
                candidates = [b for b in blocks if b[3] <= cr.y0 - 2 and (b[4].strip().splitlines() or [""])[0] and not CAPTION_RE.match((b[4].strip().splitlines() or [""])[0])]
                if candidates:
                    y0_limit = max(b[3] for b in candidates) + 2
            else:  # table 在图注下方
                y0_limit = cr.y1 + 2
                y1_limit = 0.97 * ph
                below = [b for b in blocks if b[1] >= cr.y1 + 2 and not CAPTION_RE.match((b[4].strip().splitlines() or [""])[0])]
                if below:
                    y1_limit = min(b[1] for b in below) - 2
            if y1_limit - y0_limit < 40:
                confidence = "low"
                if cap["kind"] == "figure":
                    region = pymupdf.Rect(0.05 * pw, 0.06 * ph, 0.95 * pw, max(cr.y0 - 2, 0.5 * ph))
                else:
                    region = pymupdf.Rect(0.05 * pw, cr.y1 + 2, 0.95 * pw, 0.97 * ph)
            else:
                confidence = "medium"
                region = pymupdf.Rect(0.04 * pw, max(0, y0_limit), 0.96 * pw, min(ph, y1_limit))
            # 与嵌位图求并可精化边界
            hits = [r for r in img_rects if r.intersects(region)]
            if hits:
                u = hits[0]
                for r in hits[1:]:
                    u |= r
                region = (u + pymupdf.Rect(-6, -6, 6, 6)) & page.rect
                confidence = "high"
            region = region & page.rect
            if region.width < 40 or region.height < 40:
                continue
            try:
                pix = page.get_pixmap(dpi=dpi, clip=region)
                fname = f"fig-p{pno+1}-{ref.replace(' ', '').lower()}.png"
                fpath = os.path.join(out_dir, fname)
                pix.save(fpath)
                manifest.append({
                    "paper_ref": ref,
                    "page": pno + 1,
                    "image_path": os.path.abspath(fpath),
                    "confidence": confidence,
                    "bbox": [round(region.x0, 1), round(region.y0, 1), round(region.x1, 1), round(region.y1, 1)],
                    "caption_snippet": cap["text"],
                    "extractor": "pymupdf",
                })
            except Exception as e:
                log(f"render failed for {ref} page {pno+1}: {e}")
    return manifest


def extract_with_poppler(pdf_path, out_dir, max_figures, dpi):
    """降级：pdftotext 找页码，pdftoppm 整页渲染（不裁剪）。"""
    import subprocess, shutil, tempfile
    if not (shutil.which("pdftotext") and shutil.which("pdftoppm")):
        return []
    manifest = []
    tmp = tempfile.mkdtemp(prefix="p2sfig-")
    try:
        txt = os.path.join(tmp, "p.txt")
        subprocess.run(["pdftotext", "-layout", pdf_path, txt], capture_output=True, timeout=120)
        with open(txt, "r", encoding="utf-8", errors="replace") as f:
            pages = f.read().split("\f")
        found = {}
        for i, ptext in enumerate(pages):
            for line in ptext.splitlines():
                m = CAPTION_RE.match(line.strip())
                if m:
                    kind_word = m.group(1) or m.group(3)
                    num = m.group(2) or m.group(4)
                    ref = norm_ref(kind_word, num)
                    found.setdefault(ref, i + 1)
        if not found:
            return []
        subprocess.run(["pdftoppm", "-png", "-r", str(dpi), pdf_path, os.path.join(tmp, "page")], capture_output=True, timeout=300)
        pngs = sorted(f for f in os.listdir(tmp) if f.endswith(".png"))
        page_png = {int(re.search(r"(\d+)", f).group(1)): os.path.join(tmp, f) for f in pngs}
        for ref, pno in found.items():
            if len(manifest) >= max_figures:
                break
            src = page_png.get(pno)
            if not src:
                continue
            fname = f"fig-p{pno}-{ref.replace(' ', '').lower()}.png"
            fpath = os.path.join(out_dir, fname)
            os.replace(src, fpath)
            manifest.append({
                "paper_ref": ref, "page": pno, "image_path": os.path.abspath(fpath),
                "confidence": "low", "bbox": None, "caption_snippet": "",
                "extractor": "poppler_full_page", "note": "整页渲染，未裁剪图区域",
            })
    finally:
        import shutil as sh
        sh.rmtree(tmp, ignore_errors=True)
    return manifest


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--max-figures", type=int, default=24)
    ap.add_argument("--dpi", type=int, default=150)
    args = ap.parse_args()

    if not os.path.exists(args.pdf):
        print(json.dumps({"status": "failed", "reason": f"PDF 不存在: {args.pdf}", "manifest": []}, ensure_ascii=False))
        sys.exit(1)
    os.makedirs(args.out, exist_ok=True)

    manifest, status, reason = [], "ok", ""
    try:
        manifest = extract_with_pymupdf(args.pdf, args.out, args.max_figures, args.dpi)
    except ImportError:
        log("PyMuPDF 不可用，降级 poppler")
        reason = "pymupdf unavailable"
    except Exception as e:
        log(f"pymupdf 提取异常: {e}")
        reason = f"pymupdf error: {e}"
    if not manifest:
        try:
            manifest = extract_with_poppler(args.pdf, args.out, args.max_figures, args.dpi)
        except Exception as e:
            reason = f"poppler error: {e}"
    if not manifest:
        status = "failed" if reason or True else "empty"
        reason = reason or "未定位到图注（可能为纯文本/公式型论文），相关图应 cite_only"

    mpath = os.path.join(args.out, "manifest.json")
    with open(mpath, "w", encoding="utf-8") as f:
        json.dump({"status": status, "reason": reason, "source_pdf": os.path.abspath(args.pdf), "figures": manifest}, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": status, "figures": len(manifest), "manifest": mpath, "reason": reason}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
