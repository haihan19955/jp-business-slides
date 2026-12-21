#!/usr/bin/env python3
"""README・plugin.json に書いた数字が、実際のコードと実行結果に合っているかを確かめる（--simulate で動く）

  python tests/check_readme_claims.py

リリース前に実行する。過去に「error 0 件」「17 項目」と書き間違えたことがあるので、
人が書いた数字を毎回コードで照合する。
"""
import json
import os
import re
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(ROOT, "skills", "japanese-business-slides", "scripts")


def read(path):
    with open(os.path.join(ROOT, path), encoding="utf-8") as fh:
        return fh.read()


def lint(deck):
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    out = subprocess.run([sys.executable, os.path.join(SCRIPTS, "jp_lint.py"), os.path.join(ROOT, deck),
                          "--simulate", "--json"], capture_output=True, text=True, encoding="utf-8", env=env).stdout
    rep = json.loads(out)
    return rep["errors"], sum(1 for i in rep["items"] if i["level"] == "warn")


def table_codes(readme):
    """「## チェック項目」の表のコード（T1–T4 のような範囲も展開する）"""
    section = readme.split("## チェック項目", 1)[1].split("\n## ", 1)[0]
    codes = set()
    for m in re.finditer(r"^\| ([A-Z])(\d+)(?:[–-][A-Z]?(\d+))? \|", section, re.M):
        for n in range(int(m.group(2)), int(m.group(3) or m.group(2)) + 1):
            codes.add(f"{m.group(1)}{n}")
    return codes


def main():
    readme = read("README.md")
    plugin = read(".claude-plugin/plugin.json")
    codes = set(re.findall(r'"([A-Z]\d+)"', read("skills/japanese-business-slides/scripts/jp_lint.py")))
    before_err, before_warn = lint("examples/sample.pptx")
    after_err, after_warn = lint("examples/sample_fixed.pptx")
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from list_sample_fixes import changed
    fixes, _ = changed()
    top = readme.split("## 直すとこうなる", 1)[1].split("\n## ", 1)[0]
    shown = sum(1 for ln in top.splitlines() if ln.startswith("| ") and "直す前" not in ln)

    checks = [
        ("README の項目数", f"{len(codes)} 項目" in readme),
        ("plugin.json の項目数", f"{len(codes)} 項目" in plugin),
        ("チェック項目の表とコードが一致", table_codes(readme) == codes),
        ("冒頭の error 件数", f"**{before_err} 件 → {after_err} 件**" in readme),
        ("サンプルの error 件数", f"error {before_err} 件）" in readme and f"error {after_err} 件）" in readme),
        ("苦手なことの warn 件数", f"warn は {before_warn} 件 → {after_warn} 件" in readme),
        ("冒頭の表が全件の何件か", f"改行位置が変わった段落 {len(fixes)} 件のうち {shown} 件" in readme),
        # 改行位置はフォントのバージョンで1字ずれることがある（GitHub の Windows runner で実際に起きた）。
        # CI（JPBS_COUNT_ONLY=1）では件数だけを照合し、行の中身はリリース前に手元で照合する。
        ("examples/sample_fixes.md が最新", f"**{len(fixes)} 件**" in read("examples/sample_fixes.md")
         and (os.environ.get("JPBS_COUNT_ONLY") == "1"
              or all(b in read("examples/sample_fixes.md") for _, b, _a in fixes))),
    ]
    print(f"実測: コード {len(codes)} 種 / sample error {before_err} warn {before_warn}"
          f" / sample_fixed error {after_err} warn {after_warn}")
    for name, ok in checks:
        print(("ok  " if ok else "NG  ") + name)
    if table_codes(readme) != codes:
        print("    表にない:", sorted(codes - table_codes(readme)), "コードにない:", sorted(table_codes(readme) - codes))
    sys.exit(0 if all(ok for _, ok in checks) else 1)


if __name__ == "__main__":
    main()
