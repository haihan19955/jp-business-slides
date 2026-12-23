"""W12（日本語を入れるカッコ「(税込)」と「（税込）」の混在）が拾うべきものを拾い、片方だけの資料を拾わないことを確かめる。"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/japanese-business-slides/scripts"))
from jp_lint import PAREN_HALF_RE, PAREN_FULL_RE


def mixed(s):
    return bool(PAREN_HALF_RE.search(s) and PAREN_FULL_RE.search(s))


HIT = ["売上(税込)は100万円、費用（概算）は40万円", "担当（営業部） / 備考(参考資料あり)", "単位(百万円)\n注（出所は後述）"]
MISS = ["売上（税込）、費用（概算）", "売上(税込)、費用(概算)", "図(1)と(2)と（注）", "API(REST)と（概算）", "(株)サンプル と （税込）", "Python (3.11) と（税込）"]

bad = [s for s in HIT if not mixed(s)] + [s for s in MISS if mixed(s)]
if bad:
    print("NG:", bad)
    sys.exit(1)
print(f"ok: {len(HIT)} hit / {len(MISS)} miss")
