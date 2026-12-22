"""W11（「2026/12/22」と「2026年12月22日」の混在）が拾うべきものを拾い、片方だけの資料を拾わないことを確かめる。"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/japanese-business-slides/scripts"))
from jp_lint import DATE_SLASH_RE, DATE_KANJI_RE


def mixed(s):
    return bool(DATE_SLASH_RE.search(s) and DATE_KANJI_RE.search(s))


HIT = ["作成日 2026/12/22、改定日 2027年1月5日", "2026.12.22 発行 / 期限 2027年3月31日", "2026年12月22日 提出（前回 2026/11/30）"]
MISS = ["作成日 2026/12/22、改定日 2027/1/5", "2026年12月22日、2027年3月31日", "バージョン 1.2.3 と 2026年", "電話 03-1234-5678", "IPアドレス 192.168.100.200", "2026年12月（月のみ）、2027/1（年月のみ）"]

bad = [s for s in HIT if not mixed(s)] + [s for s in MISS if mixed(s)]
if bad:
    print("NG:", bad)
    sys.exit(1)
print(f"ok: {len(HIT)} hit / {len(MISS)} miss")
