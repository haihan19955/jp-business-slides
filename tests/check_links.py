"""README / SKILL.md / CHANGELOG に書いたファイルパスが実在するか確かめる（死んだリンク検出）。

考え方は ratchet (itsthecsguy/ratchet) の「stale paths / broken links」ルールから借りた（コードは使っていない）。
対象: Markdown の相対リンク ](path) と、バッククォート内の scripts/ tests/ examples/ docs/ 配下のパス。
外部 URL と #アンカーは見ない。失敗したら終了コード 1。
"""
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DOCS = [ROOT / "README.md", ROOT / "CHANGELOG.md", ROOT / "skills" / "japanese-business-slides" / "SKILL.md"]
BASES = [ROOT, ROOT / "skills" / "japanese-business-slides"]
LINK = re.compile(r"\]\(([^)\s]+)\)")
TICK = re.compile(r"`((?:\./)?(?:scripts|tests|examples|docs|images|skills)/[\w./\-]+\.\w+)`")


def exists(p: str) -> bool:
    p = p.split("#")[0]
    return any((b / p).exists() for b in BASES)


def main() -> int:
    bad, total = [], 0
    for doc in DOCS:
        if not doc.exists():
            continue
        text = doc.read_text(encoding="utf-8")
        refs = [m for m in LINK.findall(text) if not re.match(r"^(https?:|mailto:|#)", m)]
        refs += TICK.findall(text)
        for r in refs:
            total += 1
            if not exists(r):
                bad.append(f"{doc.relative_to(ROOT)}: {r}")
    for b in bad:
        print("NG  ", b)
    print(f"checked {total} references, {len(bad)} broken")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
