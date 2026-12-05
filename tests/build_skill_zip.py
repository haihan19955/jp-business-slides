#!/usr/bin/env python3
"""Claude.ai / デスクトップアプリの「スキルをアップロード」用の zip を作り、形式を確かめる

  python tests/build_skill_zip.py    # dist/japanese-business-slides.zip を作り、中身を読み直して検証する

確かめること（Agent Skills の SKILL.md 形式）:
  - zip の直下がスキルのフォルダ 1 つで、その中に SKILL.md がある
  - frontmatter の name が英小文字・数字・ハイフンのみ、64 文字以内、"anthropic" / "claude" を含まない
  - description が空でなく 1024 文字以内、< > を含まない
  - スクリプトがすべて入っている（skills/ 以下のファイル数と一致）
Claude.ai 上で実際に動くかどうかまでは確かめない（README の「苦手なこと」参照）。
"""
import os
import re
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SKILL = "japanese-business-slides"
SRC = os.path.join(ROOT, "skills", SKILL)
OUT = os.path.join(ROOT, "dist", SKILL + ".zip")


def frontmatter(text):
    m = re.match(r"^---\r?\n(.*?)\r?\n---\r?\n", text, re.S)
    if not m:
        raise SystemExit("NG: SKILL.md に frontmatter（--- で囲んだ部分）がない")
    fm = {}
    for line in m.group(1).splitlines():
        k, _, v = line.partition(":")
        fm[k.strip()] = v.strip()
    return fm


def validate_fm(fm):
    errs = []
    name, desc = fm.get("name", ""), fm.get("description", "")
    if not re.fullmatch(r"[a-z0-9-]{1,64}", name):
        errs.append(f"name が形式に合わない: {name!r}")
    if "anthropic" in name or "claude" in name:
        errs.append("name に予約語（anthropic / claude）が入っている")
    if not desc:
        errs.append("description が空")
    if len(desc) > 1024:
        errs.append(f"description が長すぎる: {len(desc)} 文字 > 1024")
    if "<" in desc or ">" in desc:
        errs.append("description に < > が入っている")
    return errs, name, len(desc)


def files_under(src):
    out = []
    for d, _, fs in os.walk(src):
        for f in fs:
            if f.endswith((".pyc",)) or "__pycache__" in d:
                continue
            out.append(os.path.join(d, f))
    return sorted(out)


def build():
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    src_files = files_under(SRC)
    with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
        for p in src_files:
            arc = SKILL + "/" + os.path.relpath(p, SRC).replace(os.sep, "/")
            z.write(p, arc)
    return len(src_files)


def check(expected):
    errs = []
    with zipfile.ZipFile(OUT) as z:
        names = z.namelist()
        tops = {n.split("/")[0] for n in names}
        if tops != {SKILL}:
            errs.append(f"zip の直下がフォルダ 1 つではない: {sorted(tops)}")
        if SKILL + "/SKILL.md" not in names:
            errs.append("SKILL.md が見つからない")
            return errs, names
        fm_errs, name, dlen = validate_fm(frontmatter(z.read(SKILL + "/SKILL.md").decode("utf-8")))
        errs += fm_errs
        if expected is not None and len(names) != expected:
            errs.append(f"ファイル数が合わない: zip {len(names)} / skills {expected}")
        print(f"name={name}  description={dlen} 文字  files={len(names)}")
    return errs, names


if __name__ == "__main__":
    n = build()
    errs, names = check(n)
    for x in names:
        print("  " + x)
    if errs:
        for e in errs:
            print("NG: " + e)
        sys.exit(1)
    print(f"ok: {os.path.relpath(OUT, ROOT)}")
