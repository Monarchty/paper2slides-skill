#!/usr/bin/env python3
"""
paper2slides 确定性构建引擎。

把 LLM 生成的页级大纲（page_plan.json）与给定模板合成可编辑 PPTX，
写入讲稿备注，尝试真实渲染为 PDF/PNG 预览，并输出：
  - <out>.pptx
  - <case_id>.evidence_map.json
  - <case_id>.build_report.json

设计目标：布局/编号/渲染这类机械步骤交给脚本，避免 LLM 逐字拼 OOXML 出错；
理解类工作（主线、主张、证据）仍由 LLM 在 page_plan 中完成。

用法：
  python3 build_slides.py --plan page_plan.json --template template.pptx \
      --out output.pptx --workdir /app/work [--no-render]
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import time

MISSING = "MISSING"


def log(msg):
    print(f"[build_slides] {msg}", file=sys.stderr, flush=True)


def load_json(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def write_json(path, obj):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def find_pptx():
    try:
        from pptx import Presentation  # noqa: F401
        return True
    except Exception:
        return False


def placeholder_type_name(ph):
    try:
        return str(ph.placeholder_format.type)
    except Exception:
        return ""


def is_title(ph):
    return "TITLE" in placeholder_type_name(ph) and "SUBTITLE" not in placeholder_type_name(ph)


def is_body(ph):
    t = placeholder_type_name(ph)
    return "BODY" in t or "OBJECT" in t or "TEXT" in t


def is_picture(ph):
    return "PICTURE" in placeholder_type_name(ph)


def is_subtitle(ph):
    return "SUBTITLE" in placeholder_type_name(ph)


def set_text(ph, text, size=None, bold=False):
    """向占位符写入文本并做基础适配。size 单位为磅（pt）。"""
    from pptx.util import Pt
    tf = ph.text_frame
    tf.word_wrap = True
    # 清掉占位符自带的第一段空文本
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.level = 0
        if size:
            for r in p.runs:
                r.font.size = Pt(size)
            if p.runs:
                p.runs[0].font.bold = bold


def choose_font_size(slide_texts, base=18, min_size=12):
    """简单的防溢出启发式：文本越多/越长，字号越小。"""
    total = sum(len(t) for t in slide_texts)
    n = len(slide_texts)
    if n == 0:
        return base
    if total > 220 or n > 5:
        return min_size
    if total > 140 or n > 4:
        return base - 4
    if total > 80:
        return base - 2
    return base


def fill_placeholder(slide, placeholders, kind, text_or_img, is_img=False, title=False):
    """按类型找一个占位符填入内容；找不到则返回 False。"""
    target = None
    for ph in placeholders:
        try:
            if is_img and is_picture(ph):
                target = ph
                break
            if not is_img and title and is_title(ph):
                target = ph
                break
            if not is_img and not title and is_body(ph):
                target = ph
                break
        except Exception:
            continue
    if target is None:
        return False
    if is_img:
        try:
            # 占位符的宽高会约束图片；空图/坏路径直接跳过
            if not text_or_img or not os.path.exists(text_or_img):
                return False
            target.insert_picture(text_or_img)
            return True
        except Exception as e:
            log(f"  picture failed: {e}")
            return False
    else:
        size = None if title else choose_font_size((text_or_img or "").split("\n"))
        set_text(target, text_or_img, size=size)
        return True


def add_notes(slide, text):
    try:
        if not text:
            return
        slide.notes_slide.notes_text_frame.text = text
    except Exception as e:
        log(f"  notes failed: {e}")


def pick_layout(prs, layout_name):
    """根据 layout_name 选布局，找不到就回退 Title and Content(1) / Title Slide(0)。"""
    layouts = prs.slide_layouts
    want = (layout_name or "content").lower()
    # 常见名称匹配
    for i, lo in enumerate(layouts):
        nm = (lo.name or "").lower()
        if want in ("title",) and ("title" in nm and "content" not in nm and "section" not in nm):
            return lo
        if want in ("section",) and ("section" in nm):
            return lo
        if want in ("two_column", "two") and ("two" in nm or "comparison" in nm):
            return lo
        if want in ("content", "figure_focus", "figure") and ("title" in nm and "content" in nm):
            return lo
    # 数字兜底
    if len(layouts) > 1:
        return layouts[1]
    return layouts[0]


def clear_slide_text(slide):
    """清空已有 slide 的标题/正文占位符文本，用于「起始 deck 就地编辑」模式。"""
    for ph in slide.placeholders:
        try:
            if ph.has_text_frame and (is_title(ph) or is_body(ph) or is_subtitle(ph)):
                ph.text_frame.clear()
        except Exception:
            continue


def build_pptx(plan, template_path, out_path, workdir, edit_existing=False):
    from pptx import Presentation
    prs = Presentation(template_path) if template_path and os.path.exists(template_path) else Presentation()

    slides = plan.get("slides") or []
    existing_count = len(prs.slides)
    warnings = []
    for pos, s in enumerate(slides):
        idx = s.get("index", pos + 1)
        if edit_existing and pos < existing_count:
            slide = prs.slides[pos]
            clear_slide_text(slide)
        else:
            layout = pick_layout(prs, s.get("layout", "content"))
            slide = prs.slides.add_slide(layout)
        phs = list(slide.placeholders)

        title_text = s.get("title") or s.get("claim") or ""
        claim = s.get("claim") or ""
        # 优先标题占位符；没有则正文占位符的第一段放标题
        ok_title = fill_placeholder(slide, phs, "title", title_text, title=True) if title_text else False
        if not ok_title and claim:
            # 回退：在 body 占位符最前面插入主张
            for ph in phs:
                if is_body(ph):
                    set_text(ph, claim + ("\n" if (s.get("bullets")) else ""))
                    break

        bullets = s.get("bullets") or []
        if bullets:
            bullet_text = "\n".join(bullets)
            ok_body = fill_placeholder(slide, phs, "body", bullet_text, title=False)
            if not ok_body:
                warnings.append(f"slide {idx}: no body placeholder; bullets written as notes fallback")
                add_notes(slide, (s.get("speaker_notes") or "") + "\n[bullets]\n" + bullet_text)

        # 图片嵌入
        for fig in (s.get("figures") or []):
            if fig.get("use") == "embed" and fig.get("image_path"):
                ok = fill_placeholder(slide, phs, "picture", fig.get("image_path"), is_img=True)
                if not ok:
                    warnings.append(f"slide {idx}: figure {fig.get('paper_ref')} no picture placeholder -> cite_only")

        # 备注
        notes = s.get("speaker_notes") or ""
        fig_refs = "; ".join([f.get("paper_ref", "") for f in (s.get("figures") or []) if f.get("paper_ref")])
        if fig_refs:
            notes = (notes + "\n" if notes else "") + f"[evidence refs] {fig_refs}"
        add_notes(slide, notes)

    prs.save(out_path)
    return warnings, len(slides)


def render_to_pdf(out_path, workdir):
    """尝试用 LibreOffice 渲染 PDF；找不到渲染器则如实返回失败原因。"""
    candidates = ["soffice", "libreoffice", "lowriter", "office-renderer"]
    chosen = None
    for c in candidates:
        if shutil.which(c):
            chosen = c
            break
    if not chosen:
        return {"render_status": "failed", "reason": "no office renderer found (tried soffice/libreoffice/lowriter/office-renderer)"}
    cmd = [chosen, "--headless", "--convert-to", "pdf", "--outdir", os.path.dirname(out_path), out_path]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
        pdf = os.path.splitext(out_path)[0] + ".pdf"
        if r.returncode == 0 and os.path.exists(pdf):
            return {"render_status": "ok", "renderer": chosen, "pdf": pdf, "stderr": (r.stderr or "")[:500]}
        return {"render_status": "failed", "renderer": chosen, "reason": (r.stderr or r.stdout or "")[:500]}
    except Exception as e:
        return {"render_status": "failed", "renderer": chosen, "reason": str(e)}


def png_previews(pdf_path, workdir):
    try:
        if not shutil.which("pdftoppm"):
            return []
        out_dir = os.path.join(workdir, "previews")
        os.makedirs(out_dir, exist_ok=True)
        subprocess.run(["pdftoppm", "-png", "-r", "100", pdf_path, os.path.join(out_dir, "slide")],
                       capture_output=True, text=True, timeout=120)
        return sorted([os.path.join(out_dir, f) for f in os.listdir(out_dir) if f.endswith(".png")])
    except Exception as e:
        log(f"png preview failed: {e}")
        return []


def build_evidence_map(plan):
    out = []
    for s in plan.get("slides") or []:
        ev = s.get("evidence") or {}
        entry = {
            "page": s.get("index"),
            "claim": s.get("claim") or s.get("title") or "",
            "sources": {
                "section": ev.get("section", ""),
                "page": ev.get("page", None),
                "figures": ev.get("figures", []),
                "tables": ev.get("tables", []),
                "quote": ev.get("quote", ""),
                "data_units": ev.get("data_units", ""),
            },
        }
        # 把页面级 fig/table 引用也并入 sources
        for f in (s.get("figures") or []):
            if f.get("paper_ref") and f.get("paper_ref") not in entry["sources"]["figures"]:
                entry["sources"]["figures"].append(f.get("paper_ref"))
        for t in (s.get("tables") or []):
            if t.get("paper_ref") and t.get("paper_ref") not in entry["sources"]["tables"]:
                entry["sources"]["tables"].append(t.get("paper_ref"))
        out.append(entry)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--template", default=None)
    ap.add_argument("--out", required=True)
    ap.add_argument("--workdir", default="/app/work")
    ap.add_argument("--no-render", action="store_true")
    ap.add_argument("--edit-existing", action="store_true",
                    help="模板是已有内容的『起始 deck』时，就地改写前 N 页而非追加新页")
    args = ap.parse_args()

    if not find_pptx():
        log("python-pptx not installed. Run: python3 -m pip install python-pptx")
        sys.exit(2)

    plan = load_json(args.plan)
    case_id = plan.get("case_id") or os.path.splitext(os.path.basename(args.out))[0]
    os.makedirs(os.path.dirname(args.out) or ".", exist_ok=True)
    os.makedirs(args.workdir, exist_ok=True)

    warnings, page_count = build_pptx(plan, args.template, args.out, args.workdir, edit_existing=args.edit_existing)

    render = {"render_status": "skipped", "reason": "--no-render"} if args.no_render else render_to_pdf(args.out, args.workdir)
    pdf = render.get("pdf")
    previews = png_previews(pdf, args.workdir) if pdf and os.path.exists(pdf) else []

    evidence_map = build_evidence_map(plan)
    ev_path = os.path.join(args.workdir, f"{case_id}.evidence_map.json")
    write_json(ev_path, evidence_map)

    report = {
        "case_id": case_id,
        "pptx": os.path.abspath(args.out),
        "page_count": page_count,
        "template": os.path.abspath(args.template) if args.template else None,
        "render": render,
        "preview_pngs": previews,
        "warnings": warnings,
        "built_at": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
    }
    rep_path = os.path.join(args.workdir, f"{case_id}.build_report.json")
    write_json(rep_path, report)

    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
