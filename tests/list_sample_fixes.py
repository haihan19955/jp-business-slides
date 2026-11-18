#!/usr/bin/env python3
"""サンプル資料で改行位置が変わった段落を、選ばずに全部書き出す（--simulate と同じ計算）

  python tests/list_sample_fixes.py            # examples/sample_fixes.md を作り直す
  python tests/list_sample_fixes.py --count    # 件数だけ表示

README の「直すとこうなる」の表は一部だけなので、うまくいった例だけを選んで
載せていないことを誰でも確かめられるようにする。
examples/sample.pptx と examples/sample_fixed.pptx の改行位置を jp_wrap_sim で計算し、
同じスライド・同じ図形・同じ段落どうしを比べる。
"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "skills", "japanese-business-slides", "scripts"))
from jp_wrap_sim import simulate_deck  # noqa: E402

BREAKS = str.maketrans("", "", "\n\v\r ")


def paragraphs(deck):
    layout, _ = simulate_deck(os.path.join(ROOT, "examples", deck))
    out = {}
    for shape in layout:
        for para in shape.get("paragraphs") or []:
            out[(shape["slide"], shape["id"], para["index"])] = para
    return out


def changed():
    before, after = paragraphs("sample.pptx"), paragraphs("sample_fixed.pptx")
    rows, unmatched = [], 0
    for key in sorted(before):
        a = after.get(key)
        b = before[key]
        if a is None or a["text"].translate(BREAKS) != b["text"].translate(BREAKS):
            unmatched += 1
            continue
        lb = [ln.translate(BREAKS) for ln in b["lines"]]
        la = [ln.translate(BREAKS) for ln in a["lines"]]
        if lb != la:
            rows.append((key[0], " ⏎ ".join(lb), " ⏎ ".join(la)))
    return rows, unmatched


def main():
    rows, unmatched = changed()
    if "--count" in sys.argv:
        print(len(rows))
        return
    lines = [
        "# サンプル資料で改行が変わった段落（全件）",
        "",
        "`python tests/list_sample_fixes.py` で自動生成しています。手で選んだり消したりしていません。",
        "`examples/sample.pptx`（修正前）と `examples/sample_fixed.pptx`（修正後）の改行位置を",
        "`jp_lint.py --simulate` と同じ計算で求め、改行位置が変わった段落をすべて載せています（` ⏎ ` が改行の位置）。",
        "",
        f"- 改行位置が変わった段落: **{len(rows)} 件**",
        f"- 修正前と修正後で対応が取れなかった段落: {unmatched} 件",
        "",
        "| スライド | 直す前 | 直した後 |",
        "|---|---|---|",
    ]
    lines += [f"| {s} | {b} | {a} |" for s, b, a in rows]
    path = os.path.join(ROOT, "examples", "sample_fixes.md")
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write("\n".join(lines) + "\n")
    print(f"{len(rows)} 件（対応なし {unmatched} 件） → {os.path.relpath(path, ROOT)}")


if __name__ == "__main__":
    main()
