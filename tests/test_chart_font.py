#!/usr/bin/env python3
"""jpdeck.js で作ったグラフの文字が、指定した日本語フォントになっているかを確かめる

  python tests/test_chart_font.py    # node と pptxgenjs（npm install）が必要

pptxgenjs はグラフに欧文フォント（a:latin）しか書かないため、かな・漢字の軸ラベルが
別の書体になっていた（2026-12-15 に画像で確認）。同じことが起きないように XML を照合する。
"""
import os
import re
import subprocess
import sys
import tempfile
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
JPDECK = os.path.join(ROOT, "skills", "japanese-business-slides", "scripts", "jpdeck.js").replace(os.sep, "/")
FONT = "BIZ UDPGothic"

JS = """
const { createDeck } = require(%r);
const deck = createDeck({ font: %r });
deck.chartWithTakeaway({ title: "確認用", takeaways: ["その他が多い"], source: "出所：テスト用の架空データ",
  chart: { unit: "件", data: [{ name: "今年", labels: ["見積もり", "その他"], values: [1, 2] },
                              { name: "前年", labels: ["見積もり", "その他"], values: [2, 1] }] } });
deck.save(process.argv[2]);
""" % (JPDECK, FONT)

with tempfile.TemporaryDirectory() as tmp:
    out = os.path.join(tmp, "chart.pptx")
    env = dict(os.environ, NODE_PATH=os.path.join(ROOT, "node_modules"))
    subprocess.run(["node", "-", out], input=JS, text=True, encoding="utf-8", cwd=ROOT, env=env, check=True)
    with zipfile.ZipFile(out) as z:
        charts = [z.read(n).decode("utf-8") for n in z.namelist() if re.match(r"ppt/charts/chart\d+\.xml$", n)]

errs = []
if not charts:
    errs.append("グラフが作られていない")
for xml in charts:
    latin = len(re.findall(r"<a:latin ", xml))
    paired = len(re.findall(r'<a:latin [^>]*/><a:ea typeface="%s"/>' % FONT, xml))
    if latin == 0 or latin != paired:
        errs.append(f"a:ea のない文字指定がある: latin {latin} / ea つき {paired}")
    if 'lang="en-US"' in xml:
        errs.append("グラフの文字の言語が en-US のまま")
    print(f"chart: latin {latin} / ea {paired}")

for e in errs:
    print("NG: " + e)
sys.exit(1 if errs else 0)
