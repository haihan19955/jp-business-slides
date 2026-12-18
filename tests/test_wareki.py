"""W7（和暦と西暦の混在）が拾うべきものを拾い、併記や無関係な数字を拾わないことを確かめる。"""
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/japanese-business-slides/scripts"))
from jp_lint import WAREKI_RE, SEIREKI_RE, YEAR_PAIR_RE


def mixed(s):
    u = YEAR_PAIR_RE.sub("", s)
    return bool(WAREKI_RE.search(u) and SEIREKI_RE.search(u))


HIT = ["令和5年度の実績。2024年の計画", "2023年の売上とR6年の見込み", "平成30年 と 2025年", "昭和63年から2020年まで"]
MISS = ["令和5年（2023年）の実績", "2024年（令和6年）の計画", "2024年と2025年の比較", "令和5年と令和6年", "売上 2,024年分は対象外", "R&D 2024 年次"]

bad = [s for s in HIT if not mixed(s)] + [s for s in MISS if mixed(s)]
if bad:
    print("NG:", bad)
    sys.exit(1)
print(f"ok: {len(HIT)} hit / {len(MISS)} miss")
