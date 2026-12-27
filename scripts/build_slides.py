#!/usr/bin/env python3
"""
paper2slides 确定性构建引擎。

把 LLM 生成的页级大纲（page_plan.json）与给定模板合成可编辑 PPTX，
写入讲稿备注，尝试真实渲染为 PDF/PNG 预览，并把全部交付物写入输出目录：
  - <out>.pptx                     可编辑演示文件
  - <case_id>.evidence_map.json    逐页证据映射
  - <case_id>.page_plan.json       页级大纲副本（可复核）
  - <case_id>.build_report.json    构建与渲染记录
  - <case_id>.pdf + <case_id>.page-NN.png   渲染预览（渲染器可用时）

设计目标：布局/编号/渲染这类机械步骤交给脚本，避免 LLM 逐字拼 OOXML 出错；
理解类工作（主线、主张、证据）仍由 LLM 在 page_plan 中完成。

生成链（降级有序，每级如实记录）：
  1. python-pptx + 给定模板（保真：占位符/母版/备注/嵌图）
  2. python-pptx 缺失 → scripts/pptx_min.py 零依赖生成（无模板保真，如实记录）
渲染链：
  1. soffice/libreoffice（LibreOffice）
  2. 环境 office-renderer 命令（若存在）
  3. 失败 → render_status=failed，如实记录原因，不伪造预览

用法：
  python3 build_slides.py --plan page_plan.json --template template.pptx \
      --out /app/output/<case_id>.pptx --workdir /app/work \
      [--figures-manifest /app/work/figures/manifest.json] [--no-render] [--edit-existing]
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import time

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)


def log(msg):
    print(f"[build_slides] {msg}", file=sys.stderr, flush=True)


def load_json(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def write_json(path, obj):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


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


def choose_font_size(lines, base=18, min_size=12):
    """防溢出启发式：文本越多/越长，字号越小。"""
    total = sum(len(t) for t in lines)
    n = len(lines)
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
            if not text_or_img or not os.path.exists(text_or_img):
                return False
            target.insert_picture(text_or_img)
            return True
        except Exception as e:
            log(f"  picture-into-placeholder failed: {e}")
            return False
    else:
        size = None if title else choose_font_size((text_or_img or "").split("\n"))
        set_text(target, text_or_img, size=size)
        return True


def add_picture_fallback(slide, image_path, warnings, slide_idx, ref, prs=None):
    """无 picture 占位符时，把图作为自由形状插入右侧半区。"""
    try:
        from pptx.util import Emu
        try:
            prs_w = prs.slide_width
            prs_h = prs.slide_height
        except Exception:
            prs_w, prs_h = 12192000, 6858000  # 16:9 默认
        w = Emu(int(prs_w * 0.48))
        h = Emu(int(prs_h * 0.55))
        x = Emu(int(prs_w * 0.50))
        y = Emu(int(prs_h * 0.28))
        slide.shapes.add_picture(image_path, x, y, width=w, height=h)
        return True
    except Exception as e:
        warnings.append(f"slide {slide_idx}: figure {ref} free-shape insert failed: {e}")
        return False


def add_notes(slide, text):
    try:
        if not text:
            return
        slide.notes_slide.notes_text_frame.text = text
    except Exception as e:
        log(f"  notes failed: {e}")


def pick_layout(prs, layout_name):
    """根据 layout_name 选布局，找不到就回退。"""
    layouts = prs.slide_layouts
    want = (layout_name or "content").lower()
    for lo in layouts:
        nm = (lo.name or "").lower()
        if want in ("title",) and ("title" in nm and "content" not in nm and "section" not in nm):
            return lo
        if want in ("section",) and ("section" in nm):
            return lo
        if want in ("two_column", "two") and ("two" in nm or "comparison" in nm):
            return lo
        if want in ("content", "figure_focus", "figure") and ("title" in nm and "content" in nm):
            return lo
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


def load_figures_manifest(path):
    if not path or not os.path.exists(path):
        return {}
    try:
        data = load_json(path)
        out = {}
        for f in data.get("figures") or []:
            ref = str(f.get("paper_ref", "")).strip().lower()
            if ref and f.get("image_path"):
                out[ref] = f
        return out
    except Exception as e:
        log(f"figures manifest load failed: {e}")
        return {}


def build_with_pptx(plan, template_path, out_path, edit_existing=False, fig_manifest=None):
    """python-pptx 主路径。返回 (warnings, page_count)。"""
    from pptx import Presentation
    warnings = []
    try:
        prs = Presentation(template_path) if template_path and os.path.exists(template_path) else Presentation()
    except Exception as e:
        # 模板损坏/版本过旧：降级为默认模板并如实记录
        warnings.append(f"template {template_path} 无法打开（{e}），改用默认模板")
        prs = Presentation()
        template_path = None

    slides = plan.get("slides") or []
    existing_count = len(prs.slides)
    fig_manifest = fig_manifest or {}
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
        bullets = list(s.get("bullets") or [])

        # 标题占位符优先；没有则把 claim 并入正文首行（避免 claim 被 bullets 覆盖）
        ok_title = fill_placeholder(slide, phs, "title", title_text, title=True) if title_text else False
        body_lines = list(bullets)
        if not ok_title and claim:
            body_lines = [claim] + body_lines
        if body_lines:
            bullet_text = "\n".join(body_lines)
            ok_body = fill_placeholder(slide, phs, "body", bullet_text, title=False)
            if not ok_body:
                warnings.append(f"slide {idx}: no body placeholder; bullets written as notes fallback")
                add_notes(slide, (s.get("speaker_notes") or "") + "\n[bullets]\n" + bullet_text)

        # 图片嵌入：plan 里 use=embed 且有路径；无路径时查 figures manifest 自动补
        for fig in (s.get("figures") or []):
            if fig.get("use") != "embed":
                continue
            ref = str(fig.get("paper_ref", "")).strip()
            img = fig.get("image_path")
            conf = None
            if not img or not os.path.exists(img):
                m = fig_manifest.get(ref.lower())
                if m and os.path.exists(m.get("image_path", "")):
                    img = m["image_path"]
                    conf = m.get("confidence")
                else:
                    warnings.append(f"slide {idx}: figure {ref} use=embed 但无可用图片（manifest 亦无）-> cite_only")
                    continue
            ok = fill_placeholder(slide, phs, "picture", img, is_img=True)
            if not ok:
                if add_picture_fallback(slide, img, warnings, idx, ref, prs=prs):
                    if conf and conf != "high":
                        warnings.append(f"slide {idx}: figure {ref} 嵌入为自由形状，提取置信度 {conf}")
                else:
                    warnings.append(f"slide {idx}: figure {ref} 嵌入失败 -> cite_only")

        # 备注（含证据引用，讲者可临场翻找）
        notes = s.get("speaker_notes") or ""
        fig_refs = "; ".join([f.get("paper_ref", "") for f in (s.get("figures") or []) if f.get("paper_ref")])
        if fig_refs:
            notes = (notes + "\n" if notes else "") + f"[evidence refs] {fig_refs}"
        add_notes(slide, notes)

    prs.save(out_path)
    return warnings, len(slides)


def build_fallback(plan, template_path, out_path):
    """python-pptx 不可用时的零依赖兜底（pptx_min）。"""
    try:
        from pptx_min import build_min_pptx
    except Exception as e:
        raise RuntimeError(f"pptx_min 加载失败: {e}")
    warnings = build_min_pptx(plan, out_path)
    if template_path:
        warnings.insert(0, f"fallback: 忽略模板 {os.path.basename(template_path)}（零依赖模式无模板保真）")
    return warnings, len(plan.get("slides") or [])


def render_to_pdf(out_path, workdir):
    """渲染链：soffice/libreoffice → office-renderer → 如实失败。"""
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


def png_previews(pdf_path, out_dir, case_id):
    """PDF → 逐页 PNG（写入输出目录，命名 <case_id>.page-NN.png）。"""
    try:
        if not shutil.which("pdftoppm"):
            return []
        subprocess.run(["pdftoppm", "-png", "-r", "100", pdf_path, os.path.join(out_dir, f"{case_id}.page")],
                       capture_output=True, text=True, timeout=120)
        return sorted([os.path.join(out_dir, f) for f in os.listdir(out_dir)
                       if f.startswith(f"{case_id}.page") and f.endswith(".png")])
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
                "figures": list(ev.get("figures", []) or []),
                "tables": list(ev.get("tables", []) or []),
                "quote": ev.get("quote", ""),
                "data_units": ev.get("data_units", ""),
            },
        }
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
    ap.add_argument("--figures-manifest", default=None,
                    help="extract_figures.py 产出的 manifest.json；use=embed 无路径时自动补图")
    ap.add_argument("--no-render", action="store_true")
    ap.add_argument("--edit-existing", action="store_true",
                    help="模板是已有内容的『起始 deck』时，就地改写前 N 页而非追加新页")
    args = ap.parse_args()

    plan = load_json(args.plan)
    case_id = plan.get("case_id") or os.path.splitext(os.path.basename(args.out))[0]
    out_dir = os.path.dirname(os.path.abspath(args.out))
    os.makedirs(out_dir, exist_ok=True)
    os.makedirs(args.workdir, exist_ok=True)

    fig_manifest = load_figures_manifest(args.figures_manifest)

    warnings = []
    page_count = 0
    engine = "python-pptx"
    try:
        import pptx  # noqa: F401
        warnings, page_count = build_with_pptx(plan, args.template, args.out,
                                               edit_existing=args.edit_existing, fig_manifest=fig_manifest)
    except ImportError:
        engine = "pptx_min (fallback)"
        log("python-pptx 不可用，使用零依赖 pptx_min 兜底")
        warnings, page_count = build_fallback(plan, args.template, args.out)

    # 交付物全部写入输出目录
    evidence_map = build_evidence_map(plan)
    ev_path = os.path.join(out_dir, f"{case_id}.evidence_map.json")
    write_json(ev_path, evidence_map)
    plan_copy = os.path.join(out_dir, f"{case_id}.page_plan.json")
    write_json(plan_copy, plan)

    render = {"render_status": "skipped", "reason": "--no-render"} if args.no_render else render_to_pdf(args.out, args.workdir)
    pdf = render.get("pdf")
    previews = png_previews(pdf, out_dir, case_id) if pdf and os.path.exists(pdf) else []

    report = {
        "case_id": case_id,
        "pptx": os.path.abspath(args.out),
        "page_count": page_count,
        "engine": engine,
        "template": os.path.abspath(args.template) if args.template else None,
        "figures_manifest_used": bool(fig_manifest),
        "render": render,
        "preview_pngs": previews,
        "output_artifacts": [ev_path, plan_copy],
        "warnings": warnings,
        "built_at": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
    }
    rep_path = os.path.join(out_dir, f"{case_id}.build_report.json")
    write_json(rep_path, report)

    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
