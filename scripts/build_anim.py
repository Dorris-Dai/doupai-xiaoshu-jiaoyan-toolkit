#!/usr/bin/env python3
"""把题目参数 spec.json 烧进 assets/engine.html，产出一个可离线双击的单文件动画。

用法:
    python3 scripts/build_anim.py spec.json out.html
    python3 scripts/build_anim.py spec.json out.html --check   # 只校验参数，不出文件
"""
import json, os, sys, argparse

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ENGINE = os.path.join(ROOT, "assets", "animation-engine.html")


def die(msg):
    print("✗ " + msg)
    sys.exit(1)


def validate(spec):
    if not spec.get("title"):
        die("缺 title")
    scenes = spec.get("scenes") or []
    if not scenes:
        die("scenes 不能为空")
    for i, s in enumerate(scenes, 1):
        typ = s.get("type")
        if typ not in ("meet", "chase", "round", "approach"):
            die(f"第 {i} 个情形 type 只能是 meet／chase／round／approach，收到 {typ!r}")
        if typ == "approach":
            if not isinstance(s.get("dist"), (int, float)) or s["dist"] <= 0:
                die(f"第 {i} 个情形是相向相遇（approach），必须给正数 dist（出发时相距）")
            for k in ("a", "b"):
                part = s.get(k) or {}
                for f in ("name", "v"):
                    if f not in part:
                        die(f"第 {i} 个情形缺 {k}.{f}")
                if not isinstance(part["v"], (int, float)) or part["v"] <= 0:
                    die(f"第 {i} 个情形 {k}.v 必须是正数")
            continue
        if typ == "round":
            if not isinstance(s.get("dist"), (int, float)) or s["dist"] <= 0:
                die(f"第 {i} 个情形是上下山（round），必须给正数 dist（单程路程）")
            for k in ("a", "b"):
                part = s.get(k) or {}
                for f in ("name", "v"):
                    if f not in part:
                        die(f"第 {i} 个情形缺 {k}.{f}")
                if not isinstance(part["v"], (int, float)) or part["v"] <= 0:
                    die(f"第 {i} 个情形 {k}.v 必须是正数")
            continue
        for k in ("a", "b"):
            part = s.get(k) or {}
            for f in ("name", "len", "v"):
                if f not in part:
                    die(f"第 {i} 个情形缺 {k}.{f}")
            for f in ("len", "v"):
                if not isinstance(part[f], (int, float)):
                    die(f"第 {i} 个情形 {k}.{f} 必须是数字")
            if part["len"] <= 0 or part["v"] <= 0:
                die(f"第 {i} 个情形 {k} 的长度和速度必须为正")
        if typ == "chase" and abs(s["a"]["v"] - s["b"]["v"]) < 1e-9:
            die(f"第 {i} 个情形是追及，但两车速度相同，追不上")
    return scenes


def summary(scenes):
    for i, s in enumerate(scenes, 1):
        if s["type"] == "approach":
            d = s["dist"]; v = s["a"]["v"] + s["b"]["v"]
            print(f"  情形{i} {s.get('tab','')}: 相距 {d:g}，速度和 {v:g}，相遇用时 {d/v:.2f}")
            continue
        if s["type"] == "round":
            d = s["dist"]; tu = d / s["a"]["v"]; td = d / s["b"]["v"]
            avg = 2 * d / (tu + td)
            print(f"  情形{i} {s.get('tab','')}: 单程 {d:g}，上山 {tu:g}、下山 {td:g}，平均 {avg:.2f} 千米/时")
            continue
        total = s["a"]["len"] + s["b"]["len"]
        v = (s["a"]["v"] + s["b"]["v"]) if s["type"] == "meet" else abs(s["b"]["v"] - s["a"]["v"])
        print(f"  情形{i} {s.get('tab','')}: 总长 {total:g}，{('速度和' if s['type']=='meet' else '速度差')} {v:g}，用时 {total/v:.2f} 秒")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("spec")
    ap.add_argument("out", nargs="?")
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args()

    with open(a.spec, encoding="utf-8") as f:
        spec = json.load(f)
    scenes = validate(spec)

    with open(ENGINE, encoding="utf-8") as f:
        html = f.read()

    title = spec["title"]
    payload = json.dumps(spec, ensure_ascii=False, separators=(",", ":"))
    html = html.replace("__SPEC_JSON__", payload).replace("__TITLE__", title)

    if "__SPEC_JSON__" in html or "__TITLE__" in html:
        die("模板占位符没替换干净")

    print(f"✓ 参数合法，共 {len(scenes)} 个情形")
    summary(scenes)

    if a.check:
        return
    if not a.out:
        die("要输出文件请给第二个参数，或用 --check 只校验")
    with open(a.out, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"✓ 已写出 {a.out}（{len(html)/1024:.0f} KB，单文件、无外部依赖）")


if __name__ == "__main__":
    main()
