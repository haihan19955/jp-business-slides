"""W13（時刻「14:00」と「14時」の混在）が拾うべきものを拾い、片方だけの資料を拾わないことを確かめる。"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/japanese-business-slides/scripts"))
from jp_lint import TIME_COLON_RE, TIME_KANJI_RE


def mixed(s):
    return bool(TIME_COLON_RE.search(s) and TIME_KANJI_RE.search(s))


HIT = ["開始 14:00、終了は17時です", "9時30分に集合 / 懇親会 18:30", "受付10:00\n本編 午後2時"]
MISS = ["開始 14:00、終了 17:00", "開始14時、終了17時30分", "比率 1:3 と 2時間", "Ver 2.10:5 と 3時間", "所要時間 12時間と 3:1", "開始 14:00、所要 3時間", "10:00〜12:00（2時間）"]

bad = [s for s in HIT if not mixed(s)] + [s for s in MISS if mixed(s)]
if bad:
    print("NG:", bad)
    sys.exit(1)
print(f"ok: {len(HIT)} hit / {len(MISS)} miss")