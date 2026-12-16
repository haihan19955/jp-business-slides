"""W5（仮置き文字の消し忘れ）が拾うべきものを拾い、普通の表記を拾わないことを確かめる。"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/japanese-business-slides/scripts"))
from jp_lint import PLACEHOLDER_RE

HIT = ["〇〇株式会社", "担当：○○", "20XX年度", "公開日はTBD", "導入効果（仮）", "売上 ××円", "【要確認】単価"]
MISS = ["二〇〇五年の実績", "○ 対応　× 非対応　△ 一部", "仮説を検証する", "要確認事項は3件", "仮（かり）の置き場", "XXLサイズ"]

bad = [s for s in HIT if not PLACEHOLDER_RE.search(s)] + [s for s in MISS if PLACEHOLDER_RE.search(s)]
if bad:
    print("NG:", bad)
    sys.exit(1)
print(f"ok: {len(HIT)} hit / {len(MISS)} miss")
