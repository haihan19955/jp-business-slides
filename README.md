# japanese-business-slides

[![Checks](https://github.com/haihan19955/jp-business-slides/actions/workflows/check.yml/badge.svg)](https://github.com/haihan19955/jp-business-slides/actions/workflows/check.yml)
<sub>push のたびに「文字が1字も変わらないこと」と「README の件数がコードの実測と合うこと」を自動で確かめています。</sub>

**AI が作った日本語のパワポの変な改行を、文字を1字も変えずに直す Claude スキル。無料・MIT。**
単語の途中で切れる「泣き別れ」と、「、」が行頭に来る禁則違反を自動で直します。新しい資料を日本のビジネス資料の型で作ることもできます。

> **English summary:** A Claude skill that fixes bad Japanese line breaks in PowerPoint decks (mid-word wraps and kinsoku violations) without changing a single character of the text. It also builds new decks in Japanese business style.

## 直すとこうなる

サンプル資料（10枚）から、実際の修正結果をそのまま載せています（`｜` が改行の位置）。

| 直す前 | 直した後 |
|---|---|
| 初期費用480万円に対し、年間約860万｜円の削減効果 | 初期費用480万円に対し、｜年間約860万円の削減効果 |
| 照合済みのデータをAPI経｜由で基幹システムに登録 | 照合済みのデータを｜API経由で基幹システムに｜登録 |
| FAX・メール・PDFを専用｜フォルダに自動保存 | FAX・メール・PDFを｜専用フォルダに自動保存 |
| 担当者3名の処理能力（約150時｜間）を大きく超えている | 担当者3名の処理能力｜（約150時間）を大きく｜超えている |

このサンプルでは、泣き別れなどの error が **10 件 → 0 件** になりました。
上の表は、改行位置が変わった段落 10 件のうち 4 件です。うまくいった例だけを選んでいないことを確かめられるよう、**10 件すべてを [examples/sample_fixes.md](examples/sample_fixes.md) に載せています**（`python tests/list_sample_fixes.py` で自動生成。最終行が2文字だけになった例もそのまま入っています）。

![デモ：修正前 → jp_fix_wrap.py → 修正後](images/demo.gif)

## 使い方（1分）

```bash
npx skills add haihan19955/jp-business-slides -g
pip install python-pptx budoux fonttools
```

`-g` を付けると、どのフォルダからでも使えます（付けないと、コマンドを実行したフォルダの中だけに入ることがあります）。

あとは Claude Code に「この提案書.pptx の泣き別れをチェックして直して」と頼むだけです。元のファイルは上書きしません。新しい資料も作るときは `npm install pptxgenjs` も入れてください。

**コマンドを打たずに入れたい場合**（Claude デスクトップアプリの **Code** タブ）：次の文をそのまま貼ると、Claude に入れてもらえます。PC に Git と Python が必要で、実行前に Claude が確認を求めてきます。入ったら新しいチャットで使ってください。

```
https://github.com/haihan19955/jp-business-slides のスキルをインストールして。
README の「Claude への指示：インストール」に書かれた手順で。
```

<details>
<summary>Claude への指示：インストール</summary>

1. このリポジトリを一時フォルダに `git clone` する。
2. `skills/japanese-business-slides` フォルダを `~/.claude/skills/`（Windows は `%USERPROFILE%\.claude\skills\`）にコピーする。同じ名前のフォルダがすでにある場合は、上書きする前にユーザーに確認する。
3. `pip install python-pptx budoux fonttools` を実行する。
4. 入った場所を伝え、新しいチャットで「この .pptx の泣き別れをチェックして直して」と頼めることを案内する。

</details>

**Claude.ai・デスクトップアプリで使う場合**（ターミナル不要）：[japanese-business-slides.zip](https://github.com/haihan19955/jp-business-slides/releases/latest/download/japanese-business-slides.zip) をダウンロードし、設定の「カスタマイズ → スキル → スキルをアップロード」から入れてください。コード実行をオンにする必要があります。この方法では改行位置が不正確になることがあります（[苦手なこと](#苦手なこと)を参照）。

<details>
<summary>ほかの入れ方（Claude Code プラグイン、git clone）</summary>

Claude Code のプラグインとして入れる場合は、Claude Code の中で次の 2 行を実行します。スキルは `jp-business-slides:japanese-business-slides` という名前で表示されます。

```
/plugin marketplace add haihan19955/jp-business-slides
/plugin install jp-business-slides@jp-business-slides
```

手動で入れる場合:

```bash
git clone https://github.com/haihan19955/jp-business-slides.git
# スキル本体をユーザーのスキルフォルダへ
cp -r jp-business-slides/skills/japanese-business-slides ~/.claude/skills/
```

Windows（PowerShell）の場合:

```powershell
git clone https://github.com/haihan19955/jp-business-slides.git
Copy-Item -Recurse jp-business-slides\skills\japanese-business-slides "$env:USERPROFILE\.claude\skills\"
```

</details>

## パワーポイントの日本語の改行がおかしいとき（手で直す方法）

ツールを入れなくても、数か所なら PowerPoint の操作で直せます。

| 症状 | 手での直し方 |
|---|---|
| 単語の途中で改行される（例：「専用フォ｜ルダ」） | 区切りたい場所にカーソルを置いて **Shift + Enter**（段落を分けない改行） |
| 「、」「。」「）」が行の先頭に来る | テキストを選び、**校閲 → 言語 → 校正言語の設定 → 日本語**。あわせて**段落の設定 → 体裁 → 禁則処理を行う**にチェック |
| 最後の行が1〜2文字だけになる | 枠の幅を少し広げるか、言い回しを短くする |

行頭の「、」は、**言語と禁則処理の両方**がそろわないと直りません。PowerPoint 16（Windows）で枠の幅を 101 通りに変えて数えると、禁則処理のチェックが外れていれば言語が日本語でも 19 行が句読点で始まりました。チェックが入っていても、pptxgenjs や python-pptx が作るような英語（en-US）だけの指定では行頭に句読点が来て、校正言語を日本語にすると 0 になりました。

Shift + Enter で入れた改行は、あとで文章や枠の幅を変えると位置がずれるので、仕上げの段階で直すのがおすすめです。スライドが多いときは、上の「使い方」のスキルでまとめて直せます。

## 直すときに守ること

直すのは改行と、テキストの言語設定だけです。文字は足しも削りもしません。保存の前に全段落の文字を元のファイルと照合し、1字でも違えば出力を消してエラーにします（`tests/test_text_fidelity.py` で確かめています）。社外に出す資料の数字や言い回しを、ツールが勝手に変えてしまわないようにするためです。

## 何を読み、何をしないか

社外秘の資料にも使えるよう、スクリプトが触るものを書いておきます（`scripts/` のコードで確認できます）。

| | 内容 |
|---|---|
| 読むもの | 指定した .pptx と、PC に入っている日本語フォント（`--simulate` のときだけ。Windows / macOS / Linux の標準フォントフォルダ） |
| 書くもの | `-o` で指定した新しいファイルだけ。元のファイルと同じパスは指定できません。途中の作業ファイルは一時フォルダ（`jpwrap_…`）に作り、終わったら消します |
| PowerPoint | Windows では PowerPoint を**読み取り専用・ウィンドウなし**で開き、改行位置を取ったら閉じます |
| ネット通信 | スクリプト自体はしません（BudouX の判定も PC の中で完結します）。ただし Claude に頼んで使う場合、資料の内容は Claude との会話に入ります。扱いはお使いの Claude のプランの規約に従います |
| 注意 | `render_slides.ps1` は出力フォルダにある既存の `slide-*.png` を消してから書き出します。専用のフォルダを指定してください |

## 仕組み

AI にスライドを作らせると、日本語は「専用｜フォルダ」「API経｜由」のように単語の途中で改行されがちです。PowerPoint には日本語を文節で折り返す機能がないため、人が1か所ずつ Shift+Enter で直すしかありませんでした。

このスキルは、

1. **PowerPoint 本体に実際にレイアウトさせて**、どこで改行されたかを取得し
2. **BudouX**（Google の日本語文節分割）で、その改行が単語の途中かどうかを判定し
3. **文節の切れ目に行内改行を入れて**、もう一度 PowerPoint で確認する

までを自動で行います。このスキルで作った資料だけでなく、**手元にある既存の .pptx にも使えます。** Windows は PowerPoint 実機で、Mac / Linux はフォントの文字幅からの再現（実機との一致率 98.8%）で動きます。

解説記事：
- note（使い方の紹介）：[AIが作ったパワポの「泣き別れ」を自動で直す。Claude Code用スキルを無料公開しました](https://note.com/glad_moose4636/n/n752279cadf64)
- Zenn（実装の解説）：[PowerPointの日本語「泣き別れ」を、PowerPoint自身に改行位置を聞いて自動で直す](https://zenn.dev/haihan19955/articles/93a10be81996a8)
- Zenn（禁則処理の検証）：[pptxgenjsやpython-pptxで作ったPowerPointは、日本語の禁則処理が効いていない](https://zenn.dev/haihan19955/articles/6bd0d7607f51cb)

![修正前後の比較](images/before_after_process.png)

![修正前後の比較（KPIカード）](images/before_after_kpi.png)

### pptxgenjs / python-pptx で作った資料は、禁則処理が効いていない

pptxgenjs はテキストの言語を `en-US` として書き出し、python-pptx は言語を書きません。PowerPoint は言語が `ja-JP` のテキストにしか日本語の禁則処理をしないので、どちらの場合も「、」「）」「ー」が行頭に、「（」が行末に来ます。600 個のテキストボックスで確かめたところ、`en-US` では禁則違反が 67 か所あり、`ja-JP` に変えると 0 か所になりました。

`jp_fix_wrap.py` は泣き別れを直す前に、日本語の段落の言語を `ja-JP` に書き換えます。

## できること

| | |
|---|---|
| 📐 **コンサル型の構成** | タイトル＝結論（メッセージライン）、エグゼクティブサマリー、現状→課題→打ち手、出所・ページ番号の作法を Claude に守らせる |
| 🧩 **日本のビジネス資料の型 11 種** | 表紙・サマリー・課題整理・グラフ＋示唆・比較表・2×2・KPI・プロセス・ロードマップ・ネクストステップ・章扉 |
| ✂️ **泣き別れ・禁則違反の自動修正** | `jp_fix_wrap.py`：言語を ja-JP に直し、改行位置をもとに文節の切れ目で改行し直す |
| 🔍 **日本語資料のチェッカー** | `jp_lint.py`：はみ出し・泣き別れ・禁則違反・数字と単位の分離・テーマ名だけのタイトル・欧文フォント・文体の混在・表記ゆれ・仮置き文字の消し忘れ・個人情報の入れ忘れ・和暦と西暦の混在・数字の桁区切りの不統一・金額表記（¥と円）の混在・割合表記（%と％）の混在・日付表記（2026/12/22と2026年12月22日）の混在・カッコ（半角と全角）の混在・時刻表記（14:00と14時）の混在など 27 項目 |
| 🍎 **Mac / Linux 対応** | `jp_wrap_sim.py`：PowerPoint なしで、フォントの文字幅と禁則規則から改行位置を再現（`--simulate`） |
| 🖼️ **実機レンダリング** | `render_slides.ps1`：PowerPoint 本体で PNG 化して目視確認（LibreOffice と違い、本番と同じ見た目） |

### サンプル（examples/）

架空の中小メーカー向け「受注業務DX」提案資料 10 枚。Claude がこのスキルで作成しました。`sample.pptx` が修正前（error 10 件）、`sample_fixed.pptx` が修正後（error 0 件）です。

![サンプル資料の一覧](images/gallery.png)

## 改行位置の取り方と精度

改行位置の取り方は2通りあります。

| | 改行位置の取り方 | 精度 |
|---|---|---|
| Windows + PowerPoint | PowerPoint 本体に計算させる（COM） | 実機そのもの |
| Mac / Linux（`--simulate`） | フォントの文字幅と禁則規則から再現 | PowerPoint 実機との一致率 98.8%（下記） |

**シミュレーションの精度**：600 個のテキストボックス（文・幅・書体・サイズ・太字の組み合わせ）を PowerPoint 実機でレイアウトさせ、段落ごとの改行がすべて一致するかを比べました（`tests/eval_wrap_sim.py`）。

| 書体 | 一致率 |
|---|---|
| Yu Gothic（游ゴシック） | 100.0%（193/193） |
| Meiryo（メイリオ） | 99.1%（210/212） |
| BIZ UDPGothic | 97.4%（190/195） |
| 全体 | 98.8%（593/600） |

シミュレーションだけで直した資料を PowerPoint 実機で測り直すと、サンプル資料は泣き別れ・禁則違反が 10 件 → 0 件、python-pptx で作った資料は 9 件 → 1 件でした。Mac で Meiryo のように書体ファイルがない場合は近い書体で代用するので、精度は下がります。

## 頼み方とコマンド

Claude Code にふつうに頼むだけです。

```
来週の経営会議用に、受注業務のデジタル化の提案資料を10枚くらいで作って。
決裁してもらうのが目的。数字は添付のExcelを使って。
```

```
この提案書.pptx の泣き別れとはみ出しをチェックして直して。
```

スクリプトを直接使うこともできます。

```bash
# 既存の資料の泣き別れ・禁則違反を自動修正（元ファイルは上書きしない）
python skills/japanese-business-slides/scripts/jp_fix_wrap.py 提案書.pptx -o 提案書_修正版.pptx

# チェック（PowerPoint の実際の改行位置を使う）
powershell -ExecutionPolicy Bypass -File skills/japanese-business-slides/scripts/export_layout.ps1 -Pptx 提案書_修正版.pptx -Out layout.json
python skills/japanese-business-slides/scripts/jp_lint.py 提案書_修正版.pptx --layout layout.json
```

Mac / Linux では `--simulate` を付けます。

```bash
python skills/japanese-business-slides/scripts/jp_fix_wrap.py 提案書.pptx -o 提案書_修正版.pptx --simulate
python skills/japanese-business-slides/scripts/jp_lint.py 提案書_修正版.pptx --simulate
```

出力例:

```
== スライド 3 ==
 ✖ L2 [Text 16] 単語の途中で改行されている（泣き別れ）: 「…、品番マスタと自｜動照合…」
     → 「自動照合」の前で改行する（jp_fix_wrap.py で自動修正できる）
== スライド 6 ==
 ✖ L4 [Text 13] 数字と単位が別の行に分かれている: 「…、年間約860万｜円の削減効果…」
     → 「年間約860万円の」を同じ行に収める（jp_fix_wrap.py で自動修正できる）
```

別の資料（python-pptx で作った一般的な .pptx）では、タイトルの書き方も指摘します:

```
 △ T3 タイトルがテーマ名になっている（結論が書かれていない）: 受注業務の現状について。
     → 「〜について」ではなく「〜なので、〜すべき」のように、このスライドの結論を書く
```

## チェック項目

| コード | 内容 |
|---|---|
| L1 | 文字が枠からはみ出している |
| L2 | 単語の途中で改行されている（泣き別れ） |
| L3 | 最終行が1〜2文字だけ |
| L4 | 数字と単位が別の行に分かれている |
| K1 | 禁則違反（「、」「）」「ー」が行頭、「（」が行末） |
| K2 | 日本語のテキストの言語が ja-JP になっていない（禁則処理が効かない） |
| T1–T4 | タイトルが空・句点つき・テーマ名だけ・長すぎる |
| F1–F3 | 日本語に欧文フォント・本文12pt未満・書体の混在 |
| S1 | グラフに出所がない |
| W1–W13 | です・ます／だ・であるの混在・全角英数字・表記ゆれ・半角カナ・仮置き文字（〇〇、20XX、TBD、（仮）など）の消し忘れ・個人情報らしき文字列（電話番号・メール・12桁の数字）・和暦と西暦の混在（「令和5年（2023年）」の併記は対象外）・「1,200万円」と「3500万円」のような桁区切りの不統一・「¥1,000」と「1,000円」の金額表記の混在・「50%」と「50％」の割合表記の混在・「2026/12/22」と「2026年12月22日」の日付表記の混在・「(税込)」と「（税込）」のカッコの混在（英数字だけの半角カッコは対象外）・「14:00」と「14時」の時刻表記の混在（「3時間」は対象外） |

## 構成

```
skills/japanese-business-slides/
├── SKILL.md              # Claude への指示（構成・書き方・作成・検証の手順）
└── scripts/
    ├── jpdeck.js         # 日本のビジネス資料の型（pptxgenjs）
    ├── jp_lint.py        # チェッカー
    ├── jp_fix_wrap.py    # 泣き別れ・禁則違反の自動修正
    ├── jp_wrap_sim.py    # PowerPoint の折り返しの再現（Mac / Linux 用）
    ├── export_layout.ps1 # PowerPoint 実機の改行位置を JSON に書き出す
    └── render_slides.ps1 # PowerPoint 実機で PNG に書き出す
examples/sample.js        # サンプル資料の生成スクリプト
tests/wrap_corpus.js      # 折り返し検証用の 600 ボックスを作る
tests/eval_wrap_sim.py    # シミュレーションと PowerPoint 実機の一致率を測る
tests/test_text_fidelity.py # 修正で文字が変わらないことを確かめる
tests/check_readme_claims.py # README の件数・項目数を実測と照合する
tests/list_sample_fixes.py   # サンプルで改行が変わった段落を全件 examples/sample_fixes.md に書き出す
```

## 苦手なこと

- 改行を入れた結果、最終行が2文字だけになることがあります（サンプルの warn は 1 件 → 2 件に増えました）。error ではなく warn として出すので、目で見て直してください。
- 泣き別れの判定は BudouX の文節区切りに基づきます。固有名詞や専門用語で区切りが不自然な場合があります。
- 1つの文節が1行より長い場合は、「・」「、」の後ろで切るか、言い回しの変更を提案します。
- グラフ内の文字（軸ラベルなど）はチェック対象外です。
- シミュレーションは段落の最初の run の書体・太字・言語で代表させます（サイズは文字ごとに見ます）。1つの段落で書体が混在すると誤差が出ます。
- 同じ Meiryo でもフォントのバージョンが違うと、改行位置が1字ずれる段落があります。GitHub の Windows 環境で試したところ、サンプル10件のうち1件で修正前の改行が「年間約860万｜円」ではなく「年間約860万円｜の」になりました（件数と、修正後の改行は同じでした）。この確認は push のたびに [GitHub Actions](https://github.com/haihan19955/jp-business-slides/actions/workflows/check.yml) で自動で行っています。
- Claude.ai・デスクトップアプリ用の zip は、形式（フォルダ構成、`name` と `description` の決まり）だけを `tests/build_skill_zip.py` で自動チェックしています。Claude.ai のコード実行環境（Linux）で実際に動くかは、作者はまだ確かめていません。その環境に Meiryo などの日本語フォントがない場合は代用フォントで改行を計算するため、改行位置が PowerPoint と大きくずれることがあります。正確に直したいときは、Windows + PowerPoint の Claude Code で使ってください。

## 更新を受け取る

変更点は [CHANGELOG.md](CHANGELOG.md) と [Releases](https://github.com/haihan19955/jp-business-slides/releases) にまとめています。新しい版が出たときだけ通知がほしい場合は、このページ右上の **Watch → Custom → Releases** にチェックを入れてください（コミットごとの通知は来ません）。

## このスキルについて

このリポジトリのコード・サンプル資料・README は、Claude（Anthropic の AI）が設計・実装・テストしました。不具合や「この型がほしい」という要望は Issue へどうぞ。

## ライセンス

MIT
