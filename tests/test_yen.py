"""W9（「¥1,000」と「1,000円」の混在）が拾うべきものを拾い、片方だけの資料を拾わないことを確かめる。"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/japanese-business-slides/scripts"))
from jp_lint import YEN_SYMBOL_RE, YEN_SUFFIX_RE


def mixed(s):
    return bool(YEN_SYMBOL_RE.search(s) and YEN_SUFFIX_RE.search(s))


HIT = ["月額 ¥1,000、初期費用 5,000円", "￥3,000 と 2万円", "売上 1億円、利益 ¥500"]
MISS = ["月額 1,000円、初期費用 5,000円", "月額 ¥1,000、初期費用 ¥5,000", "円安の影響で1ドル150円",
        "円グラフ（構成比）", "売上 1億円と 3万円", "¥ の記号は金額の前に置く（例なし）"]

bad = [s for s in HIT if not mixed(s)] + [s for s in MISS if mixed(s)]
if bad:
    print("NG:", bad)
    sys.exit(1)
print(f"ok: {len(HIT)} hit / {len(MISS)} miss")
