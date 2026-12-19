"""W8（桁区切りの混在）が拾うべきものを拾い、年・電話番号・郵便番号を拾わないことを確かめる。"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/japanese-business-slides/scripts"))
from jp_lint import NUM_COMMA_RE, NUM_PLAIN_RE


def mixed(s):
    return bool(NUM_COMMA_RE.search(s) and NUM_PLAIN_RE.search(s))


HIT = ["売上 1,200万円、費用 3500万円", "1,000人に対し 2500人", "12,000円と 8000円"]
MISS = ["売上 1,200万円、費用 3,500万円", "2024年の売上 1,200万円", "TEL 03-1234-5678、1,000円",
        "〒100-0001 の 1,000人", "1000 は対象外（単位なし）と 2,000円", "2024年と2025年", "1,000円と 500円"]

bad = [s for s in HIT if not mixed(s)] + [s for s in MISS if mixed(s)]
if bad:
    print("NG:", bad)
    sys.exit(1)
print(f"ok: {len(HIT)} hit / {len(MISS)} miss")
