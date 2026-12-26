"""言語指定ごとの禁則処理の判定（PowerPoint 実機の結果）と、K2 が誤検出しないことを確かめる。"""
import sys
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.util import Pt

SCRIPTS = Path(__file__).resolve().parents[1] / "skills/japanese-business-slides/scripts"
sys.path.insert(0, str(SCRIPTS))
import subprocess

from jp_wrap_sim import ja_kinsoku

# (lang, altLang, 禁則処理が効くか)
CASES = [(None, None, False), ("en-US", None, False), ("en-US", "ja-JP", True),
         (None, "ja-JP", True), ("ja-JP", "en-US", True), ("ja-JP", None, True)]
bad = [c for c in CASES if ja_kinsoku(c[0], c[1]) != c[2]]


def lint_has_k2(lang, alt):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    run = slide.shapes.add_textbox(Pt(10), Pt(10), Pt(400), Pt(100)).text_frame.paragraphs[0].add_run()
    run.text = "請求書を確認し、承認します。"
    for key, value in (("lang", lang), ("altLang", alt)):
        if value:
            run._r.get_or_add_rPr().set(key, value)
    with tempfile.TemporaryDirectory() as d:
        path = Path(d) / "t.pptx"
        prs.save(path)
        r = subprocess.run([sys.executable, str(SCRIPTS / "jp_lint.py"), str(path), "--simulate"],
                           capture_output=True, text=True, encoding="utf-8", env={**__import__("os").environ, "PYTHONIOENCODING": "utf-8"})
    assert "Traceback" not in r.stderr, r.stderr
    return "K2" in r.stdout


bad += [("K2", lang, alt) for lang, alt, ok in CASES if lint_has_k2(lang, alt) == ok]
if bad:
    print("NG:", bad)
    sys.exit(1)
print(f"ok: {len(CASES)} cases")
