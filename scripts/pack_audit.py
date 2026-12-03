#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pack_audit.py —— 讲次材料包批量机检（math-lesson-review 配套）

用法：
    python3 pack_audit.py "<包目录>" ["<包目录2>" ...]
    python3 pack_audit.py --root "<父目录>" --out 台账.md --json 台账.json

输出 Markdown 台账 + JSON。只做可机检的结构与版式判定，内容判定仍需人工。
"""
import argparse, json, os, re, sys
from pathlib import Path

BACKUP_PAT = re.compile(r"(_备份|/备份|_build|/build|工作区|/旧|旧版|前_|\.bak|副本|copy|ppt_pages)", re.I)
DUP_PAT = re.compile(r"\(\d+\)|（\d+）|xin|\A模板|/模板")

ROLES = {
    "讲义":       r"(课堂讲义|教师讲义|配套讲义)",
    "任务卡":     r"(任务卡|任务单)",
    "练习单":     r"(练习单|练习任务单|随堂练习)",
    "参考答案":   r"参考答案",
    "录入版":     r"(练习题答案|录入版)",
    "教案":       r"(实操教案|教学设计|赛课教学设计|备课教案)",
    "逐字稿":     r"(逐字稿|课堂实录)",
    "课件":       r"(课件|\.html$|\.pptx$)",
}
FIVEGRID = ["【考点】", "【答案】", "【分析】", "【解答】", "【点评】"]
# 同义标题（防关键词误判，参考 references/synonyms.md）
MODULE_HINT = {
    "目标": ["教学目标", "目标", "本节目标", "学习目标"],
    "重难点": ["重难点", "重点与难点", "教学重点", "难点"],
    "时长": ["任务安排与时长", "分钟级流程", "教学过程", "时间轴", "流程", "环节"],
    "板书": ["板书", "黑板"],
    "预设": ["预设", "错答", "可能卡住", "易错"],
    "分层": ["分层", "班型", "层次"],
    "评价": ["评价", "检测", "判读"],
    "作业": ["作业", "练习单使用", "回看"],
}


def is_backup(path: Path, root: Path):
    rel = str(path.relative_to(root))
    return bool(BACKUP_PAT.search(rel))


def collect(pkg: Path):
    kept, dropped = [], []
    for f in sorted(pkg.rglob("*")):
        if not f.is_file() or f.name.startswith("."):
            continue
        if f.suffix.lower() not in (".docx", ".pptx", ".html", ".pdf"):
            continue
        if is_backup(f, pkg) or DUP_PAT.search(f.name):
            dropped.append(f)
        else:
            kept.append(f)
    return kept, dropped


def docx_stats(f):
    import docx
    d = docx.Document(str(f))
    parts = [p.text.strip() for p in d.paragraphs if p.text.strip()]
    for t in d.tables:
        for row in t.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            line = " | ".join([c for c in cells if c])
            if line:
                parts.append(line)
    text = "\n".join(parts)
    heads = [p for p in parts if re.match(r"^[一二三四五六七八九十]+[、.]", p)]
    mods = {k: any(h in text for h in v) for k, v in MODULE_HINT.items()}
    return {
        "chars": len(text),
        "imgs": len(d.inline_shapes),
        "tables": len(d.tables),
        "heads": len(heads),
        "head_list": [h[:28] for h in heads[:14]],
        "five": {m: text.count(m) for m in FIVEGRID},
        "text": text,
        "modules": mods,
    }


def pptx_stats(f):
    from pptx import Presentation
    pr = Presentation(str(f))
    def count_pics(shapes):
        n = 0
        for sh in shapes:
            if sh.shape_type == 13:
                n += 1
            elif hasattr(sh, "shapes"):
                n += count_pics(sh.shapes)
        return n
    imgs = sum(count_pics(s.shapes) for s in pr.slides)
    return {"slides": len(pr.slides), "pics": imgs,
            "chars": sum(len(sh.text_frame.text) for s in pr.slides for sh in s.shapes if sh.has_text_frame)}


def html_stats(f):
    s = f.read_text(encoding="utf-8", errors="ignore")
    ext = re.findall(r'src="([^"]+\.(?:png|jpg|jpeg|svg|gif))"', s)
    miss = [e for e in ext if not e.startswith("data:") and not (f.parent / e).exists()]
    pages = len(re.findall(r'class="[^"]*slide', s))
    return {"data": s.count("data:image"), "ext": len(ext), "miss": len(miss),
            "pages": pages, "kb": round(f.stat().st_size / 1024)}


def numbering_systems(texts):
    joined = "\n".join(texts)
    return {
        "例号-练序": len(re.findall(r"^\s*\d+\s*[-－]\s*\d+", joined, re.M)),
        "连续数字": len(re.findall(r"^\s*\d+\s*[．.]\s*\S{4,}", joined, re.M)),
        "例-练一二": joined.count("练一") + joined.count("练二"),
    }


def audit(pkg: Path):
    kept, dropped = collect(pkg)
    dropped_names = [str(f.relative_to(pkg)) for f in dropped]
    dup_only = [f for f in dropped if DUP_PAT.search(f.name) and not BACKUP_PAT.search(str(f))]
    files = {k: [] for k in ROLES}
    for f in kept:
        for role, pat in ROLES.items():
            if re.search(pat, f.name):
                files[role].append(f)
    fallback = {}
    for role, pat in ROLES.items():
        if not files[role]:
            for f in dup_only:
                if re.search(pat, f.name):
                    files[role].append(f)
                    fallback[role] = f.name
                    break
    detail = []
    texts = []
    for f in kept:
        rec = {"file": str(f.relative_to(pkg)), "kb": round(f.stat().st_size / 1024)}
        try:
            if f.suffix == ".docx":
                st = docx_stats(f)
                # 题号统计只取题号类件；教案/逐字稿的条目编号（“1. 教学目标”）不是题号
                if not any(k in f.name for k in ("教案", "逐字稿", "说明", "说课", "评估")):
                    texts.append(st.pop("text"))
                else:
                    st.pop("text")
                rec.update(st)
            elif f.suffix == ".pptx":
                rec.update(pptx_stats(f))
            elif f.suffix == ".html":
                rec.update(html_stats(f))
        except Exception as e:
            rec["err"] = str(e)[:80]
        detail.append(rec)

    missing = [r for r in ROLES if r != "课件" and not files[r]]
    core_files = [f for role in ("讲义", "任务卡", "练习单", "参考答案", "录入版", "教案", "逐字稿", "课件")
                  for f in files[role]]
    naming_bad = sorted({f.name for f in core_files
                         if "·" not in f.name or re.search(r"（\d+）|\(\d+\)", f.name)})
    num = numbering_systems(texts)
    docx_imgs = sum(r.get("imgs", 0) for r in detail if "imgs" in r)
    ppt_imgs = sum(r.get("pics", 0) for r in detail if "pics" in r)
    html_ext = sum(r.get("ext", 0) for r in detail if r.get("ext") is not None)
    html_data = sum(r.get("data", 0) for r in detail if r.get("data") is not None)
    html_miss = sum(r.get("miss", 0) for r in detail if r.get("miss") is not None)
    files_kb = [r.get("kb", 0) for r in detail]
    classes = sum(1 for r in ROLES if files[r])
    merged = [f.name for f in kept
              if sum(1 for pat in ROLES.values() if re.search(pat, f.name)) >= 2]
    five_missing = [r["file"] for r in detail
                    if "录入版" in r["file"] and "five" in r and sum(r["five"].values()) == 0]
    html_zero = [r["file"] for r in detail
                 if r.get("pages", 0) >= 5 and r.get("data", 0) + r.get("ext", 0) == 0]

    # 十分制（见 references/scoring.md）
    score = 10
    score -= 2.5 * len([m for m in missing if m in ("讲义", "教案", "录入版", "参考答案", "练习单", "任务卡", "逐字稿")])
    score -= 0.5 * len([m for m in missing if m not in ("讲义", "教案", "录入版", "参考答案")])
    if naming_bad:
        score -= 1
    if len([k for k, v in num.items() if v > 0]) >= 3:
        score -= 1
    if five_missing:
        score -= 2
    if html_zero:
        score -= 1
    if html_ext > 0:
        score -= 1
    if html_miss > 0:
        score -= 2
    if max(files_kb or [0]) > 6000:
        score -= 0.5
    if len(dropped) > 5:
        score -= 0.5
    if docx_imgs == 0 and ppt_imgs <= 1 and html_data == 0:
        score -= 1
    score = max(0, min(10, round(score, 1)))
    grade = "A" if score >= 9 else "B" if score >= 7.5 else "C" if score >= 5.5 else "D"

    return {
        "pkg": pkg.name,
        "kept": len(kept),
        "dropped": len(dropped_names),
        "fallback": fallback,
        "dropped_list": dropped_names[:12],
        "files": {k: [f.name for f in v] for k, v in files.items()},
        "missing": missing,
        "naming_bad": naming_bad[:8],
        "numbering": num,
        "docx_imgs": docx_imgs,
        "pptx_pics": ppt_imgs,
        "html_ext": html_ext,
        "html_data": html_data,
        "classes": classes,
        "merged": merged,
        "html_miss": html_miss,
        "five_missing": five_missing,
        "html_zero": html_zero,
        "max_kb": max(files_kb or [0]),
        "score": score,
        "grade": grade,
        "detail": detail,
    }


def to_md(res):
    lines = ["# 收稿台账（机检）", "", f"共 {len(res)} 包", ""]
    lines.append("| 包 | 文件 | 类/8 | 排除 | 缺件 | 结构分 | 结构档 | docx图 | ppt图 | html外链 | html内嵌 |")
    lines.append("|---|---|---|---|---|---|---|---|---|---|---|")
    for r in res:
        lines.append("| {pkg} | {kept} | {cls} | {dropped} | {miss} | {score} | {g} | {di} | {pi} | {he} | {hd} |".format(
            pkg=r["pkg"], kept=r["kept"], dropped=r["dropped"],
            cls=f"{r['classes']}/8", miss="、".join(r["missing"]) or "—", score=r["score"], g=r["grade"],
            di=r["docx_imgs"], pi=r["pptx_pics"], he=r["html_ext"], hd=r["html_data"]))
    for r in res:
        lines += ["", f"## {r['pkg']}　[{r['grade']} {r['score']}/10]", ""]
        if r["fallback"]:
            lines.append(f"- 仅存重复件、需确认终版：{'；'.join(f'{k}={v}' for k,v in r['fallback'].items())}")
        if r["missing"]:
            lines.append(f"- 缺件：{'、'.join(r['missing'])}")
        if r["naming_bad"]:
            lines.append(f"- 命名不合规：{'；'.join(r['naming_bad'])}")
        if r["five_missing"]:
            lines.append(f"- **录入版缺五段式标记（无法入库）：{'；'.join(r['five_missing'])}**")
        if r["html_zero"]:
            lines.append(f"- 课件零配图：{'；'.join(r['html_zero'])}")
        if r["html_miss"]:
            lines.append(f"- **HTML 缺图 {r['html_miss']} 张（单发必白页）**")
        if r["html_ext"] and not r["html_miss"]:
            lines.append(f"- HTML 外链图 {r['html_ext']} 张（需带 assets 同发）")
        if r["dropped"]:
            lines.append(f"- 排除过程件 {r['dropped']} 个")
        ns = [f"{k}={v}" for k, v in r["numbering"].items() if v]
        if len(ns) > 1:
            lines.append(f"- 题号体系并存：{'、'.join(ns)}")
        for d in r["detail"]:
            if d.get("err") or ("five" in d and sum(d["five"].values()) == 0 and "录入版" in d["file"]):
                lines.append(f"- 异常：{d['file']}　{d.get('err','录入版无五段式标记')}")
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pkgs", nargs="*")
    ap.add_argument("--root")
    ap.add_argument("--out")
    ap.add_argument("--json")
    a = ap.parse_args()
    targets = [Path(x) for x in a.pkgs]
    if a.root:
        targets += [p for p in sorted(Path(a.root).iterdir()) if p.is_dir() and not p.name.startswith(".")]
    if not targets:
        print("no package given", file=sys.stderr)
        sys.exit(2)
    res = [audit(t) for t in targets]
    md = to_md(res)
    if a.out:
        Path(a.out).write_text(md, encoding="utf-8")
    if a.json:
        Path(a.json).write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    print(md)


if __name__ == "__main__":
    main()
