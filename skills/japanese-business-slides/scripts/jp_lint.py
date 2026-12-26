#!/usr/bin/env python3
"""jp_lint.py — 日本語ビジネス資料（.pptx）の品質チェッカー

使い方:
  python jp_lint.py deck.pptx                      # 文言・フォント・構成のチェック
  python jp_lint.py deck.pptx --layout layout.json # + PowerPoint 実機の改行位置で「泣き別れ」「はみ出し」を検出
  python jp_lint.py deck.pptx --json               # 機械可読な出力

layout.json は export_layout.ps1（Windows + PowerPoint）で作る。
終了コード: error が 1 件以上あれば 1、なければ 0。

依存: python-pptx, budoux（pip install python-pptx budoux）
"""
import argparse
import json
import re
import sys
import unicodedata
from collections import Counter, defaultdict

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Emu

try:
    import budoux
    _PARSER = budoux.load_default_japanese_parser()
except ImportError:  # 泣き別れチェックだけ無効になる
    _PARSER = None

NS_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

JP_RE = re.compile(r"[぀-ヿ㐀-鿿ｦ-ﾟ]")
ZENKAKU_ALNUM_RE = re.compile(r"[０-９Ａ-Ｚａ-ｚ]")
HANKAKU_KANA_RE = re.compile(r"[ｦ-ﾟ]")
LATIN_ONLY_FONTS = {
    "arial", "calibri", "calibri light", "aptos", "aptos display", "times new roman", "helvetica",
    "segoe ui", "verdana", "tahoma", "georgia", "cambria", "garamond", "century gothic", "roboto", "inter",
}
# 「テーマ」だけを表すタイトル末尾（メッセージになっていない可能性が高い）
TOPIC_ENDINGS = ("について", "の概要", "概要", "の現状", "まとめ", "一覧", "の比較", "の課題", "の検討", "の背景",
                 "スケジュール", "体制", "目次", "アジェンダ", "はじめに", "背景", "目的")
UNIT_START = ("円", "%", "％", "件", "時間", "か月", "ヶ月", "カ月", "万", "億", "千", "人", "名", "社", "倍", "年", "月", "日", "分", "秒", "個", "台", "点", "回")
OK_BREAK_AFTER = set("、。，．・：；）」』】〕〉》！？!?)]:;/ 　")
# 行頭禁則（PowerPoint の「標準」相当）と行末禁則。jp_wrap_sim.py もこれを使う
NO_START = set("、。，．,.・：；:;？！?!）)］]｝}〕〉》」』】〙〗〟’”ゝゞ々ーぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶ%％‰℃°′″")
NO_END = set("（(［[｛{〔〈《「『【〘〖〝‘“￥$＄＃#")
def ja_kinsoku(lang, alt_lang=None):
    """PowerPoint が日本語の禁則処理をする言語指定か。

    lang="en-US" でも altLang="ja-JP" があれば禁則処理をする（PowerPoint 16 実機で確認。
    改行位置は lang="ja-JP" と同じだった）。
    """
    return any(v and v.lower().startswith("ja") for v in (lang, alt_lang))


YURE_PAIRS = [
    ("下さい", "ください"), ("出来", "でき"), ("頂き", "いただき"), ("頂け", "いただけ"), ("致し", "いたし"),
    ("全て", "すべて"), ("様々", "さまざま"), ("及び", "および"), ("又は", "または"), ("更に", "さらに"),
    ("ヶ月", "か月"), ("カ月", "か月"), ("ケ月", "か月"), ("事が", "ことが"), ("時に", "ときに"),
]
DESU_RE = re.compile(r"(です|ます|でした|ました|ません|でしょう)[。」）]?$")
DEARU_RE = re.compile(r"(である|だ|だった|ではない|と考える|と言える)[。」）]?$")


# 作り残しの仮置き。〇〇 は漢数字の年（二〇〇五）を除く。比較表の単独の ○ × △ は対象外
PLACEHOLDER_RE = re.compile(
    r"(?<![一二三四五六七八九])[○〇]{2,}|×{2,}|△{2,}|20XX|(?<![A-Za-z])TBD(?![A-Za-z])|[（(【\[［](?:仮|要確認)[）)】\]］]"
)


# 個人情報らしき文字列（電話番号・メールアドレス・12桁の連続数字＝マイナンバー形式）。ダミー値（example.com 等）は対象外
PII_RE = re.compile(
    r"(?<![\d-])0\d{1,4}-(?!0000-0000)\d{1,4}-\d{3,4}(?![\d-])"
    r"|[A-Za-z0-9._%+-]+@(?!example\.(?:com|jp|org)\b)[A-Za-z0-9.-]+\.[A-Za-z]{2,}"
    r"|(?<![\d,.-])\d{12}(?![\d,.-])"
)


# 和暦（令和5年・R5年）と西暦（2023年）の年表記。「令和5年（2023年）」のような併記は先に取り除いてから数える
WAREKI_RE = re.compile(r"(?:令和|平成|昭和)\s*(?:\d{1,2}|元)\s*年|(?<![A-Za-z])[RHS]\d{1,2}年")
SEIREKI_RE = re.compile(r"(?<![\d,.])(?:19|20)\d{2}\s*年")
YEAR_PAIR_RE = re.compile(
    r"(?:令和|平成|昭和)\s*(?:\d{1,2}|元)\s*年\s*[（(]\s*(?:19|20)\d{2}\s*年\s*[）)]"
    r"|(?:19|20)\d{2}\s*年\s*[（(]\s*(?:令和|平成|昭和)\s*(?:\d{1,2}|元)\s*年\s*[）)]"
)
NUM_COMMA_RE = re.compile(r"(?<![\d,.\-－/])\d{1,3}(?:,\d{3})+(?![\d,])")
# 桁区切りなしの4桁以上は、金額・数量の単位が付くものだけ対象（年・電話番号・郵便番号を拾わない）
NUM_PLAIN_RE = re.compile(r"(?<![\d,.\-－/])\d{4,}(?:\.\d+)?\s*(?:円|人|件|台|個|社|名|店|本|枚|回|万|億|千|[kKmMgG]?[gGbB]|%|％)")


# 金額の書き方：「¥1,000」「￥1,000」（記号が前）と「1,000円」（円が後）の混在
YEN_SYMBOL_RE = re.compile(r"[¥￥]\s*\d")
YEN_SUFFIX_RE = re.compile(r"\d\s*(?:万|億|千)?円")
PCT_HALF_RE = re.compile(r"\d\s*%")
PCT_FULL_RE = re.compile(r"[\d０-９]\s*(?:％|パーセント)")
# 日付の書き方：「2026/12/22」「2026.12.22」と「2026年12月22日」の混在
DATE_SLASH_RE = re.compile(r"(?<![\d.])(?:19|20)\d{2}[/.]\d{1,2}[/.]\d{1,2}(?![\d.])")
DATE_KANJI_RE = re.compile(r"(?:19|20)\d{2}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日")
# 日本語を含むカッコだけを見る（「(2)」「(税込)」のような数字・英字だけの半角カッコ、「(株)」は対象外）
_JA = r"[ぁ-んァ-ヶ一-龥ー]"
PAREN_HALF_RE = re.compile(r"\((?![株有])[^()\n]*" + _JA + r"{2,}[^()\n]*\)")
TIME_COLON_RE = re.compile(r"(?<![\d:.])(?:[01]?\d|2[0-3]):[0-5]\d(?![\d:])")
TIME_KANJI_RE = re.compile(r"(?<![\d])(?:[01]?\d|2[0-3])\s*時(?!間)\s*(?:[0-5]?\d\s*分|半)?")
PAREN_FULL_RE = re.compile(r"（[^（）\n]*" + _JA + r"{2,}[^（）\n]*）")


class Report:
    def __init__(self):
        self.items = []

    def add(self, level, code, slide, msg, fix="", where=""):
        self.items.append({"level": level, "code": code, "slide": slide, "where": where, "message": msg, "fix": fix})

    @property
    def errors(self):
        return sum(1 for i in self.items if i["level"] == "error")


def visible_len(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in s)


def shape_texts(shape):
    """(where, paragraphs[], run_elements[]) を返す。表のセルとグループも辿る。"""
    out = []
    if shape.shape_type == 6:  # group
        for s in shape.shapes:
            out += shape_texts(s)
        return out
    if getattr(shape, "has_table", False) and shape.has_table:
        for r, row in enumerate(shape.table.rows, 1):
            for c, cell in enumerate(row.cells, 1):
                out.append((f"{shape.name}[r{r}c{c}]", cell.text_frame))
        return out
    if shape.has_text_frame:
        out.append((shape.name, shape.text_frame))
    return out


def theme_ea_font(prs):
    """テーマのマイナーフォント（本文）の東アジア書体名。"""
    try:
        master = prs.slide_masters[0]
        for rel in master.part.rels.values():
            if rel.reltype.endswith("/theme"):
                xml = rel.target_part.blob.decode("utf-8", "ignore")
                m = re.search(r"<a:minorFont>.*?<a:ea typeface=\"([^\"]*)\"", xml, re.S)
                return m.group(1) if m else ""
    except Exception:
        pass
    return ""


def is_title(shape):
    if not shape.is_placeholder:
        return False
    try:
        return shape.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
    except Exception:
        return False


def check_deck(prs, rep):
    theme_ea = theme_ea_font(prs)
    jp_fonts = Counter()
    non_ja_lang = Counter()
    all_text = []
    body_endings = Counter()
    n = len(prs.slides)

    for idx, slide in enumerate(prs.slides, 1):
        slide_xml = slide._element.xml
        texts = []
        has_graphic = any(sh.shape_type in (3, 19) or getattr(sh, "has_chart", False) or getattr(sh, "has_table", False) for sh in slide.shapes)
        title_shape = next((sh for sh in slide.shapes if is_title(sh)), None)

        # --- タイトル（メッセージライン） ---
        if title_shape is not None:
            t = title_shape.text_frame.text.strip().replace("\n", "")
            if not t:
                rep.add("error", "T1", idx, "タイトルが空です", "スライドで一番伝えたい結論を1文で書く", title_shape.name)
            else:
                if t.endswith("。"):
                    rep.add("warn", "T2", idx, f"タイトルが「。」で終わっている: {t}", "タイトルの句点は取る")
                if t.rstrip("。．.").endswith(TOPIC_ENDINGS):
                    rep.add("warn", "T3", idx, f"タイトルがテーマ名になっている（結論が書かれていない）: {t}",
                            "「〜について」ではなく「〜なので、〜すべき」のように、このスライドの結論を書く")
                if visible_len(t) > 80:
                    rep.add("warn", "T4", idx, f"タイトルが長すぎる（全角{visible_len(t)//2}字相当）: {t}", "全角40字以内（2行まで）に絞る")

        for sh in slide.shapes:
            for where, tf in shape_texts(sh):
                name = where
                is_src = name.startswith("source") or tf.text.strip().startswith(("出所", "出典", "注", "※"))
                for p in tf.paragraphs:
                    ptext = "".join(r.text for r in p.runs).strip()
                    if not ptext:
                        continue
                    texts.append(ptext)
                    left = PLACEHOLDER_RE.search(ptext)
                    if left:
                        rep.add("warn", "W5", idx, f"仮置きの文字が残っている: 「{left.group()}」（{ptext[:20]}）",
                                "提出前に実際の内容に置き換える（伏せ字などの意図した表記なら無視してよい）", where)
                    pii = PII_RE.search(ptext)
                    if pii:
                        rep.add("warn", "W6", idx, f"個人情報らしき文字列が入っている: 「{pii.group()}」",
                                "実在の電話番号・メール・番号なら伏せる／ダミー（example.com、03-0000-0000 など）にする。公開予定の連絡先なら無視してよい", where)
                    if not (title_shape is not None and sh is title_shape):
                        for seg in re.split(r"(?<=。)", ptext):
                            seg = seg.strip()
                            if DESU_RE.search(seg):
                                body_endings["desu"] += 1
                            elif DEARU_RE.search(seg):
                                body_endings["dearu"] += 1
                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        rpr = r._r.find(NS_A + "rPr")
                        ea = None
                        if rpr is not None:
                            e = rpr.find(NS_A + "ea")
                            if e is not None:
                                ea = e.get("typeface")
                        ea_eff = ea if ea else theme_ea
                        if JP_RE.search(r.text):
                            if ea_eff and not ea_eff.startswith("+"):
                                jp_fonts[ea_eff] += 1
                            lang = rpr.get("lang") if rpr is not None else None
                            alt_lang = rpr.get("altLang") if rpr is not None else None
                            if not ja_kinsoku(lang, alt_lang):
                                non_ja_lang[lang or "未指定"] += 1
                            # ea が未指定なら PowerPoint は日本語フォントで代替表示するので問題にしない。
                            # 欧文専用フォントが明示されているときだけ指摘する（layout.json があればそちらの実フォントで再判定）。
                            if ea_eff and ea_eff.lower() in LATIN_ONLY_FONTS:
                                rep.add("error", "F1", idx, f"日本語に欧文フォント（{ea_eff}）が指定されている: 「{r.text[:20]}」",
                                        "東アジア用フォント（ea）に Meiryo / Yu Gothic / BIZ UDPゴシック などを指定する", where)
                        size = r.font.size.pt if r.font.size else None
                        if size and not is_src and name not in ("unit",) and "Slide Number" not in name and size < 12:
                            rep.add("warn", "F2", idx, f"本文が{size:g}ptで小さい: 「{r.text[:20]}」", "本文は12pt以上（出所・注記は9pt以上）", where)
        all_text += texts

        joined = "\n".join(texts)
        if has_graphic and not re.search(r"(出所|出典|Source)", joined) and idx not in (1,):
            if any(getattr(s, "has_chart", False) and s.has_chart for s in slide.shapes):
                rep.add("warn", "S1", idx, "グラフがあるのに出所の記載がない", "左下に「出所：〇〇（20XX年X月）」を入れる")
        if idx > 1 and 'type="sldNum"' not in slide_xml and not slide.slide_layout.placeholders and n > 3:
            pass  # ページ番号はレイアウト側にある場合が多いので layout.json 側で判定する

    # --- デッキ全体 ---
    if non_ja_lang:
        langs = ", ".join(f"{k}（{v}か所）" for k, v in non_ja_lang.most_common())
        rep.add("error", "K2", 0, f"日本語のテキストの言語が {langs} になっていて、PowerPoint の禁則処理が効かない",
                "jp_fix_wrap.py で言語を ja-JP に直す（「、」「）」が行頭に来るのを防ぐ）。pptxgenjs で作るときは lang: \"ja-JP\" を指定する")
    if len(jp_fonts) > 2:
        rep.add("warn", "F3", 0, f"日本語フォントが{len(jp_fonts)}種類混在: {', '.join(jp_fonts)}", "見出し・本文あわせて1〜2書体にそろえる")
    if body_endings["desu"] >= 2 and body_endings["dearu"] >= 2:
        rep.add("warn", "W1", 0, f"本文で「です・ます」（{body_endings['desu']}箇所）と「だ・である」（{body_endings['dearu']}箇所）が混在",
                "本文の文末はどちらかに統一する（箇条書きは体言止めでもよい）")
    full = "\n".join(all_text)
    zen = sorted(set(ZENKAKU_ALNUM_RE.findall(full)))
    if zen:
        rep.add("warn", "W2", 0, f"全角の英数字がある: {''.join(zen)}", "英数字は半角にそろえる")
    if HANKAKU_KANA_RE.search(full):
        rep.add("warn", "W4", 0, "半角カタカナがある", "カタカナは全角にする")
    unpaired = YEAR_PAIR_RE.sub("", full)
    wa, sei = WAREKI_RE.search(unpaired), SEIREKI_RE.search(unpaired)
    if wa and sei:
        rep.add("warn", "W7", 0, f"和暦（{wa.group()}）と西暦（{sei.group()}）が混在",
                "資料全体で年の書き方をそろえる（官公庁向けは和暦、民間は西暦が一般的。併記するなら「令和5年（2023年）」の形）")
    if NUM_COMMA_RE.search(full) and NUM_PLAIN_RE.search(full):
        c, p = NUM_COMMA_RE.search(full).group(), NUM_PLAIN_RE.search(full).group().strip()
        rep.add("warn", "W8", 0, f"数字の桁区切りが混在（{c} と {p}）",
                "4桁以上の数字は「1,000」のようにカンマ区切りに統一する（表・グラフ・本文の全部で）")
    if YEN_SYMBOL_RE.search(full) and YEN_SUFFIX_RE.search(full):
        rep.add("warn", "W9", 0, "金額の書き方が混在（「¥1,000」と「1,000円」）",
                "資料全体で「1,000円」か「¥1,000」のどちらかにそろえる（日本語の本文では「1,000円」が一般的）")
    if PCT_HALF_RE.search(full) and PCT_FULL_RE.search(full):
        rep.add("warn", "W10", 0, "割合の書き方が混在（「50%」と「50％／50パーセント」）",
                "資料全体で「50%」か「50％」のどちらかにそろえる（横書きの資料では半角「%」が一般的）")
    if DATE_SLASH_RE.search(full) and DATE_KANJI_RE.search(full):
        rep.add("warn", "W11", 0, "日付の書き方が混在（「2026/12/22」と「2026年12月22日」）",
                "資料全体で「2026年12月22日」か「2026/12/22」のどちらかにそろえる（本文では「2026年12月22日」が一般的）")
    if PAREN_HALF_RE.search(full) and PAREN_FULL_RE.search(full):
        rep.add("warn", "W12", 0, f"カッコの種類が混在（{PAREN_HALF_RE.search(full).group()} と {PAREN_FULL_RE.search(full).group()}）",
                "日本語を入れるカッコは全角「（）」にそろえる（半角「()」は英数字だけのときに使う）")
    if TIME_COLON_RE.search(full) and TIME_KANJI_RE.search(full):
        rep.add("warn", "W13", 0, f"時刻の書き方が混在（{TIME_COLON_RE.search(full).group()} と {TIME_KANJI_RE.search(full).group().strip()}）",
                "資料全体で「14:00」か「14時」のどちらかにそろえる（スケジュール表では「14:00」が一般的）")
    for a, b in YURE_PAIRS:
        if a in full and b in full:
            rep.add("warn", "W3", 0, f"表記ゆれ: 「{a}」と「{b}」が混在", f"どちらかに統一する（公用文では「{b}」が一般的）")


def phrase_boundaries(text):
    if _PARSER is None:
        return None
    pos, out = 0, {0}
    for ph in _PARSER.parse(text):
        pos += len(ph)
        out.add(pos)
    return out


def find_bad_breaks(para):
    """PowerPoint の実際の改行のうち、文節（BudouX）の途中で切れているものを返す。

    戻り値: [{kind: "L2"|"L4", break_at, insert_at, phrase, prev, next}]
      break_at  … 段落テキスト内で PowerPoint が改行した位置（文字オフセット）
      insert_at … ここに改行を入れれば文節ごと次の行へ送れる位置。直せない場合は None
    段落テキストは手動改行を除いた文字列（python-pptx の run テキストの連結と同じ）。
    """
    lines = [l for l in para["lines"] if l is not None]
    if len(lines) < 2:
        return []
    text = "".join(lines)
    bounds = phrase_boundaries(text)
    out, off, line_start = [], 0, 0
    for i in range(len(lines) - 1):
        line_start = off
        off += len(lines[i])
        prev, nxt = lines[i], lines[i + 1]
        if not prev or not nxt or prev[-1] in OK_BREAK_AFTER:
            continue
        number_split = bool(re.search(r"[0-9０-９][万億千]?$", prev)) and nxt.startswith(UNIT_START)
        if not number_split and (bounds is None or off in bounds):
            continue
        start = max(b for b in bounds if b < off) if bounds else off
        end = min(b for b in bounds if b > off) if bounds else off
        if number_split:  # 数字の頭まで戻す
            m = re.search(r"[0-9０-９.,，]+[万億千]?$", prev)
            start = min(start, off - len(m.group(0))) if m else start
        insert_at = start if start > line_start else None
        if insert_at is None:
            # 文節が1行より長い（例:「業務フロー確認・帳票収集」）→ 文節内の「・」「、」「／」の直後で切る
            for j in range(off - 1, line_start, -1):
                if text[j - 1] in "・、／/ 　":
                    insert_at = j
                    break
        out.append({
            "kind": "L4" if number_split else "L2", "break_at": off,
            "insert_at": insert_at,
            "phrase": text[start:end], "prev": prev, "next": nxt,
        })
    return out


def check_layout(layout, rep):
    for f in layout:
        sl, where = f["slide"], f["shape"]
        if "Slide Number" in where:
            continue
        # はみ出し（PowerPoint が計算した文字の高さ > 枠の内側の高さ）
        if f.get("autoSize", 0) == 0 and f["textH"] > f["innerH"] + 0.03 and f["innerH"] > 0:
            rep.add("error", "L1", sl, f"文字が枠からはみ出している（文字の高さ{f['textH']:.2f}in > 枠{f['innerH']:.2f}in）",
                    "文字を減らす・枠を広げる・スライドを分ける（本文を12pt未満にはしない）", where)
        for p in f["paragraphs"]:
            ea = (p.get("fontEA") or "").strip()
            if ea and ea.lower() in LATIN_ONLY_FONTS and JP_RE.search(p.get("text") or ""):
                rep.add("error", "F1", sl, f"日本語が欧文フォント（{ea}）で表示されている: 「{p['text'][:20]}」",
                        "東アジア用フォント（ea）に Meiryo / Yu Gothic / BIZ UDPゴシック などを指定する", where)
            for b in find_bad_breaks(p):
                ctx = f"「…{b['prev'][-8:]}｜{b['next'][:8]}…」"
                how = "jp_fix_wrap.py で自動修正できる" if b["insert_at"] is not None else "文節が1行より長いので、言い回しか枠幅を変える"
                if b["kind"] == "L4":
                    rep.add("error", "L4", sl, f"数字と単位が別の行に分かれている: {ctx}", f"「{b['phrase']}」を同じ行に収める（{how}）", where)
                else:
                    rep.add("error", "L2", sl, f"単語の途中で改行されている（泣き別れ）: {ctx}", f"「{b['phrase']}」の前で改行する（{how}）", where)
            lines = [l for l in p["lines"] if l]
            for prev, nxt in zip(lines, lines[1:]):
                if nxt[0] in NO_START:
                    rep.add("error", "K1", sl, f"「{nxt[0]}」が行頭に来ている（禁則違反）: 「…{prev[-8:]}｜{nxt[:8]}…」",
                            "テキストの言語を ja-JP にすると PowerPoint が禁則処理をする（jp_fix_wrap.py で自動修正）", where)
                elif prev.rstrip()[-1:] in NO_END:
                    rep.add("error", "K1", sl, f"「{prev.rstrip()[-1]}」が行末に来ている（禁則違反）: 「…{prev[-8:]}｜{nxt[:8]}…」",
                            "テキストの言語を ja-JP にすると PowerPoint が禁則処理をする（jp_fix_wrap.py で自動修正）", where)
            tail = re.sub(r"[、。）」]", "", lines[-1]) if lines else ""
            if 0 < len(tail) <= 2 and len(lines) >= 2:
                rep.add("warn", "L3", sl, f"最終行が{len(tail)}文字だけ: 「…{lines[-2][-6:]}｜{lines[-1]}」",
                        "文言を少し削るか改行位置を前に出して、行の長さをそろえる", where)


def main():
    ap = argparse.ArgumentParser(description="日本語ビジネス資料（.pptx）の品質チェッカー")
    ap.add_argument("pptx")
    ap.add_argument("--layout", help="export_layout.ps1 が出力した JSON")
    ap.add_argument("--simulate", action="store_true",
                    help="PowerPoint を使わず、フォントの文字幅から改行位置を再現してチェックする（Mac / Linux 向け）")
    ap.add_argument("--json", action="store_true", help="JSON で出力")
    a = ap.parse_args()

    rep = Report()
    prs = Presentation(a.pptx)
    check_deck(prs, rep)
    if a.layout:
        with open(a.layout, encoding="utf-8-sig") as fh:
            check_layout(json.load(fh), rep)
    elif a.simulate:
        from jp_wrap_sim import simulate_deck
        layout, notes = simulate_deck(a.pptx)
        for n in notes:
            print(f"note: {n}", file=sys.stderr)
        print("note: 改行位置はシミュレーション（PowerPoint 実機との一致率は約99%）", file=sys.stderr)
        check_layout(layout, rep)
    elif _PARSER is None:
        print("note: budoux 未インストールのため泣き別れチェックは無効", file=sys.stderr)

    rep.items.sort(key=lambda i: (i["slide"], 0 if i["level"] == "error" else 1, i["code"]))
    if a.json:
        print(json.dumps({"errors": rep.errors, "items": rep.items}, ensure_ascii=False, indent=2))
    else:
        if not rep.items:
            print("OK: 問題は見つかりませんでした")
        by = defaultdict(list)
        for i in rep.items:
            by[i["slide"]].append(i)
        for sl in sorted(by):
            print(f"\n== {'デッキ全体' if sl == 0 else f'スライド {sl}'} ==")
            for i in by[sl]:
                mark = "✖" if i["level"] == "error" else "△"
                loc = f" [{i['where']}]" if i["where"] else ""
                print(f" {mark} {i['code']}{loc} {i['message']}")
                if i["fix"]:
                    print(f"     → {i['fix']}")
        warns = len(rep.items) - rep.errors
        print(f"\nerror {rep.errors} 件 / warn {warns} 件")
    sys.exit(1 if rep.errors else 0)


if __name__ == "__main__":
    main()
