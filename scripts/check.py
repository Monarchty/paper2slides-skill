#!/usr/bin/env python3
"""
paper2slides 交付自检器（纯标准库，只读）。

在写死 result.json 之前运行，校验：
  1. result.json 含非空 case_id；
  2. 若提供 case.json，按 output_contract（对象 / 字段名列表 / 文字描述三种形态）校验
     result.json 是否包含全部必填字段；
  3. evidence_map 每条证据至少含一条来源（章节/页码/图/表/原文短句）；
  4. page_plan 每页都有 claim / title / evidence / speaker_notes；
  5. 图/表编号一致性：page_plan 里出现的每个 paper_ref 都能在 evidence 里回溯；
  6. key_facts 逐字保留：page_plan.key_facts 中的每个事实串，必须逐字出现在
     claims 或 bullets 中（防止数值/单位在搬运中被改写）；
  7. result.json 声明的可编辑文件/渲染预览路径真实存在；
  8. 输出文件不含账号/令牌/API Key 等敏感串。

用法：
  python3 check.py --result result.json --evidence evidence_map.json \
      --plan page_plan.json [--case case.json] [--workdir /app/work]
退出码：0 全部通过；1 有失败项。
"""
import argparse
import json
import os
import re
import sys

CREDENTIAL_PATTERNS = [
    r"asp_[A-Za-z0-9_\-]{16,}",   # Playground/Bohrium API token 形态
    r"(?i)(api[_-]?key|access[_-]?key|secret|password|token|bearer)\s*[:=]\s*[\"']?[A-Za-z0-9._\-]{12,}",
]


def load_json(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def log(level, msg):
    print(f"[check] {level}: {msg}")


def is_nonempty(v):
    return isinstance(v, str) and bool(v.strip())


def get_output_contract_required(case):
    """从 case.json 解析 output_contract 声明的必填字段名列表。返回 (fields, kind)。"""
    for key in ("output_contract", "outputContract", "result_schema", "outputs", "expected_artifacts"):
        if key not in case:
            continue
        v = case[key]
        if isinstance(v, dict):
            # 对象形态：字段名列表
            fields = [k for k in v.keys() if not k.startswith("_")]
            # 兼容 required / requiredFields 子键
            for sub in ("required", "requiredFields", "required_fields"):
                if isinstance(v.get(sub), list):
                    fields += [str(x) for x in v[sub]]
            return sorted(set(fields)), "object"
        if isinstance(v, list):
            # 字段名列表形态
            return sorted({str(x) for x in v}), "list"
        if isinstance(v, str) and v.strip():
            return [v.strip()], "text"
    return [], "none"


def collect_paper_refs(plan):
    refs = []
    for s in plan.get("slides") or []:
        for f in s.get("figures") or []:
            if f.get("paper_ref"):
                refs.append((s.get("index"), f["paper_ref"]))
        for t in s.get("tables") or []:
            if t.get("paper_ref"):
                refs.append((s.get("index"), t["paper_ref"]))
    return refs


def evidence_has_ref(ev):
    src = ev.get("sources", {})
    return bool(
        is_nonempty(src.get("section"))
        or src.get("page") is not None
        or (isinstance(src.get("figures"), list) and len(src["figures"]) > 0)
        or (isinstance(src.get("tables"), list) and len(src["tables"]) > 0)
        or is_nonempty(src.get("quote"))
    )


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--result", required=True)
    ap.add_argument("--evidence", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--case", default=None)
    ap.add_argument("--workdir", default="/app/work")
    args = ap.parse_args()

    checks = []  # 每项 {id, level, pass, msg}
    def add(level, ok, msg):
        checks.append({"level": level, "pass": ok, "msg": msg})
        log("PASS" if ok else ("WARN" if level == "warn" else "FAIL"), msg)

    result = load_json(args.result)
    evidence = load_json(args.evidence)
    plan = load_json(args.plan)
    case = load_json(args.case) if args.case and os.path.exists(args.case) else None

    # 1. case_id
    case_id = result.get("case_id") or plan.get("case_id")
    add("error", is_nonempty(case_id), f"result.json 含 case_id（{case_id!r}）")

    # 2. output_contract 字段
    if case is not None:
        fields, kind = get_output_contract_required(case)
        if kind == "none":
            add("warn", True, "case.json 未找到可解析的 output_contract，跳过契约字段校验（result.json 仍应尽量完整）")
        else:
            missing = [f for f in fields if f not in result]
            add("error", not missing,
                f"契约字段校验（形态={kind}，{len(fields)} 个字段）：缺失 {missing}" if missing
                else f"契约字段校验通过（形态={kind}，{len(fields)} 个字段）")
    else:
        add("warn", True, "未提供 case.json，跳过契约字段校验")

    # 3. evidence_map 完整性
    if not isinstance(evidence, list) or len(evidence) == 0:
        add("error", False, "evidence_map 为空")
    else:
        bad = [e.get("page") for e in evidence if not is_nonempty(e.get("claim"))]
        add("error", not bad, f"evidence_map 每页都有 claim（{len(evidence)} 页）" + (f"，缺 claim 的页 {bad}" if bad else ""))
        no_src = [e.get("page") for e in evidence if not evidence_has_ref(e)]
        add("error", not no_src, "evidence_map 每页至少一条来源" + (f"，无来源的页 {no_src}" if no_src else ""))

    # 4. page_plan 页结构
    slides = plan.get("slides") or []
    if not slides:
        add("error", False, "page_plan 无 slides")
    else:
        bad = []
        for s in slides:
            if not (is_nonempty(s.get("claim")) and is_nonempty(s.get("title")) and isinstance(s.get("evidence"), dict) and is_nonempty(s.get("speaker_notes"))):
                bad.append(s.get("index"))
        add("error", not bad, f"每页都有 claim/title/evidence/speaker_notes（{len(slides)} 页）" + (f"，缺项的页 {bad}" if bad else ""))

    # 5. 图/表编号一致性
    refs = collect_paper_refs(plan)
    ev_claims = []
    for e in evidence:
        src = e.get("sources", {})
        ev_claims.append((src.get("figures") or []) + (src.get("tables") or []))
    flat = {r for sub in ev_claims for r in sub}
    # 归一化（大小写/空格）便于比较
    def norm(x):
        return re.sub(r"\s+", " ", str(x)).strip().lower()
    flat_norm = {norm(r) for r in flat}
    unbacked = [(idx, r) for idx, r in refs if norm(r) not in flat_norm]
    add("warn", not unbacked,
        f"图/表编号一致性：{len(refs)} 个引用全部能在 evidence 回溯" if not unbacked
        else f"图/表编号一致性：{len(unbacked)} 个引用未在 evidence 回溯 {unbacked[:10]}")

    # 6. key_facts 逐字保留
    kf = plan.get("key_facts") or []
    haystack = []
    for s in slides:
        haystack.append(s.get("claim") or "")
        haystack.append(s.get("title") or "")
        haystack.extend(s.get("bullets") or [])
    hay = "\n".join(haystack)
    missing_facts = [f for f in kf if f not in hay]
    if kf:
        add("error", not missing_facts,
            f"key_facts 逐字保留：{len(kf) - len(missing_facts)}/{len(kf)} 个事实逐字出现在页面文字"
            + (f"，缺失 {missing_facts[:10]}" if missing_facts else ""))
    else:
        add("warn", True, "page_plan 未提供 key_facts，跳过逐字保留校验（建议提供关键数字/单位/方法名清单）")

    # 7. 文件存在性
    pres = result.get("presentation") or {}
    for key, label in (("editable_file", "可编辑文件"), ("rendered_preview", "渲染预览")):
        p = pres.get(key)
        if p:
            ok = os.path.exists(p)
            add("error", ok, f"{label}存在：{p}" if ok else f"{label}路径不存在：{p}")
        else:
            add("warn", True, f"result.json 未声明 {label} 路径")

    # 8. 凭据扫描
    blob = json.dumps([result, evidence, plan], ensure_ascii=False)
    hits = []
    for pat in CREDENTIAL_PATTERNS:
        m = re.search(pat, blob)
        if m:
            hits.append(m.group(0)[:40])
    add("error", not hits, "凭据扫描通过" if not hits else f"发现疑似凭据：{hits[:5]}")

    failures = [c for c in checks if c["level"] == "error" and not c["pass"]]
    print(json.dumps({"case_id": case_id, "checks": checks, "failed": len(failures), "status": "ok" if not failures else "failed"},
                     ensure_ascii=False, indent=2))
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
