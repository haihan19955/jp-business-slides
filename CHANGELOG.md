# 変更履歴

新しい版を出すと、この表と [GitHub Releases](https://github.com/haihan19955/jp-business-slides/releases) に書きます。

## 未リリース（main のみ）

### できるようになったこと
- チェック項目 W6：電話番号・メールアドレス・12桁の連続数字（マイナンバー形式）が資料に残っていたら警告。`tests/test_pii.py` で拾う例と拾わない例を確かめます。公開予定の連絡先は無視してよい（2026-12-17）
- チェック項目 W5：仮置きの文字（〇〇、××、20XX、TBD、（仮）、【要確認】）の消し忘れを警告。`tests/test_placeholder.py` で拾う例と拾わない例を確かめます（2026-12-16）

### 直したこと
- `jpdeck.js` で作ったグラフの軸ラベル・凡例・データラベルのかな・漢字が、指定の書体ではなく游ゴシックなどになっていた問題（pptxgenjs がグラフに欧文フォントしか書かないため）。`tests/test_chart_font.py` で毎回確かめます。Release の zip にはまだ入っていません（2026-12-15）

## v0.1.1（2026-12-05）

### できるようになったこと
- Claude.ai・デスクトップアプリに「スキルをアップロード」で入れられる zip を Release に添付（`japanese-business-slides.zip`）。ターミナルを使わない人向けです

### 確かめ方
- zip の形式（直下のフォルダ、SKILL.md の `name` / `description` の決まり、ファイル数）を `tests/build_skill_zip.py` で確かめ、push のたびに GitHub Actions でも実行
- Release を公開すると、GitHub Actions が zip を作り直して自動で添付（`.github/workflows/release-zip.yml`）

### README
- Claude.ai での動作は未確認であること、日本語フォントがない環境では改行位置がずれうることを「苦手なこと」に追記

## v0.1.0（2026-12-04）

これまでの変更をまとめた最初のリリースです。

### できるようになったこと
- 泣き別れ・禁則違反の自動修正（`jp_fix_wrap.py`）。Windows は PowerPoint 実機の改行位置を使います（10/22）
- Mac / Linux 対応：フォントの文字幅と禁則規則から改行を再現する `--simulate`（10/23）
- 日本語の段落の言語を `ja-JP` に直す処理。pptxgenjs / python-pptx で作った資料で禁則処理が効かない問題への対応（10/23）
- `npx skills add` での導入と、Claude Code プラグインマーケットプレイスからの導入（10/28、10/30）
- 資料を作るとき、全ページを作る前に構成案と見本1枚を確認する手順（SKILL.md、11/13）

### 確かめ方
- 修正の前後で文字が1字も変わらないことを確かめるテスト（`tests/test_text_fidelity.py`、10/31）
- README に書いた数字と実測値が合っているかを確かめるテスト（11/03）
- サンプルで改行が変わった段落を全件 `examples/sample_fixes.md` に公開（11/18）
- push のたびに GitHub Actions で上の2つのテストを実行（12/03）

### README
- スクリプトが読むもの・書くもの・しないことを明記（11/17）
- 同じ Meiryo でもフォントのバージョンで改行が1字ずれる例を「苦手なこと」に追記（12/03）
