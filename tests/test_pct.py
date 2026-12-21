"""W10（「50%」と「50％／50パーセント」の混在）が拾うべきものを拾い、片方だけの資料を拾わないことを確かめる。"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/japanese-business-slides/scripts"))
from jp_lint import PCT_HALF_RE, PCT_FULL_RE


def mixed(s):
    return bool(PCT_HALF_RE.search(s) and PCT_FULL_RE.search(s))


HIT = ["成長率 12%、解約率 3％", "シェア 40% と 30パーセント", "利益率 5%、構成比 ２０％"]
MISS = ["成長率 12%、解約率 3%", "成長率 12％、解約率 3％", "パーセントとは百分率のこと",
        "% の記号は数字の後ろに置く（例なし）", "達成率 120パーセント、進捗 80パーセント"]

bad = [s for s in HIT if not mixed(s)] + [s for s in MISS if mixed(s)]
if bad:
    print("NG:", bad)
    sys.exit(1)
print(f"ok: {len(HIT)} hit / {len(MISS)} miss")
