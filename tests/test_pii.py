"""W6（個人情報らしき文字列）が拾うべきものを拾い、普通の数字や表記を拾わないことを確かめる。"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/japanese-business-slides/scripts"))
from jp_lint import PII_RE

HIT = ["担当：03-1234-5678", "携帯 090-1234-5678 まで", "yamada.taro@corp-abc.co.jp", "連絡先 info@kaisha.jp", "番号 123456789012"]
MISS = ["売上 2024-12-01 時点", "2,345,678,901,234 円", "example@example.com", "03-0000-0000は例", "資料番号 R-2026-0012", "売上 1,234億円", "123456789 件"]

bad = [s for s in HIT if not PII_RE.search(s)] + [s for s in MISS if PII_RE.search(s)]
if bad:
    print("NG:", bad)
    sys.exit(1)
print(f"ok: {len(HIT)} hit / {len(MISS)} miss")
