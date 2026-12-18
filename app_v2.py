import datetime
import io
import json
import os
import re
import unicodedata
from copy import deepcopy

import streamlit as st
from google import genai
from google.genai import types
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# ==========================================
# 基本設定（カラー・フォント・テンプレート）
# ==========================================
st.set_page_config(
    page_title="W3 AutoSlide v2",
    page_icon="📊",
    layout="wide",
)

TEMPLATE_PATH = "資料作成テンプレート_A4横_2.pptx"
GEMINI_MODEL = "gemini-3.5-flash-lite"

COLOR_PRIMARY = RGBColor(0xDE, 0x07, 0x16)   # #de0716（赤）
COLOR_ACCENT = RGBColor(0x9F, 0x7D, 0x41)    # #9f7d41（ゴールド・茶系）
COLOR_TEXT = RGBColor(0x33, 0x33, 0x33)      # #333333（文字色）
COLOR_BG_BEIGE = RGBColor(0xF3, 0xF0, 0xEA)  # 淡いベージュ背景
COLOR_BG_ROSE = RGBColor(0xFC, 0xF2, 0xF2)   # After用の淡い赤系背景
COLOR_CONN = RGBColor(0xE5, 0xDF, 0xD5)      # ステップ接続ライン
COLOR_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_JP = "Meiryo"
FONT_EN = "Arial"

LAYOUT_OPTIONS = [
    "three_cols",
    "split_main_sub",
    "before_after",
    "horizontal_steps",
    "vertical_steps",
    "lead_summary",
    "grid_matrix",
]

LAYOUT_LABELS = {
    "three_cols": "01 キーメッセージ＋3カラム要点",
    "split_main_sub": "02 左右2カラム分割・主従型",
    "before_after": "03 Before / After 対比",
    "horizontal_steps": "04 横ステップ・スケジュール",
    "vertical_steps": "05 縦ステップ・スケジュール",
    "lead_summary": "06 結論・数字ハイライト＋補足",
    "grid_matrix": "07 マトリクス／2×2・比較リスト",
}

DEFAULT_MEMO = """・背景・課題：見積作成や定型業務が手作業や複数ツールに分散しており、作成リードタイムが長く、転記ミスや属人化が起きている
・提案の方向性：業務フローの整理・標準化とツール連携・自動化を組み合わせ、短期間で効果が出る領域から段階的に導入する
・期待される効果：見積・定型業務の所要時間短縮、入力ミスの削減、担当者ごとのばらつき解消
・進め方：現状ヒアリングと業務棚卸し（1〜2週目）→ 優先業務の選定と設計・試行（3〜6週目）→ 本番展開と運用定着（7週目以降）"""

SYSTEM_INSTRUCTION = """
あなたは優秀なビジネスコンサルタントであり、提案書スライドの構成・本文作成のプロです。
与えられた「顧客名」「資料タイトル」「バージョン」「更新日」「提案メモ」をもとに、
説得力があり読みやすい提案書スライドの構成JSONを作成してください。

【厳守ルール】
1. 出力は必ず有効なJSONオブジェクトのみとし、説明文やマークダウンのコードブロック記号（
```）は含めないでください。
2. 入力メモにない架空の数値・実績・金額・断定的な効果は捏造せず、メモの範囲内で論理的かつ分かりやすく構成してください。
3. スライド枚数は5〜7枚程度を目安に組み立ててください（表紙は別途生成されるため本文スライドのみ）。
4. 絵文字は一切使わないでください。番号・記号・枠線・タイポグラフィで整理してください。
5. "chapter" には先頭に「01 」などの番号を付けず、章の名称のみを入れてください（例：「現状の課題」「提案の全体像」「進め方」「期待される効果」）。
6. "pattern" はスライド内容に合わせて次の7種から選び、1つの提案書内で単調にならないよう使い分けてください：
   - "three_cols"：上部に大見出し＋リード文、中央に3列カード（番号01〜03＋見出し＋本文）、下部に補足見出し＋本文
   - "split_main_sub"：左に大見出し＋リード文＋箇条書き（3〜4項目）、右に補足パネル（見出し＋本文）
   - "before_after"：左にBefore枠、右にAfter枠（各見出し＋本文）、下部に補足見出し＋本文
   - "horizontal_steps"：横並びのステップカード（各項目は期間・フェーズや見出しをtitle、内容をdetailに入れる）
   - "vertical_steps"：縦並びのステップバー（各項目はtitle、detailを入れる）
   - "lead_summary"：中央に大きなキーメッセージ、下に補足見出し＋本文、最下部に「左ラベル＋右説明」の横並びブロック
   - "grid_matrix"：2×2（最大4個）の枠カードで見出し＋本文を整理する構成
7. 各スライドは以下のフィールドを持つオブジェクトにしてください：
   - "chapter": string（番号なしの章タイトル、14文字以内目安）
   - "pattern": "three_cols" | "split_main_sub" | "before_after" | "horizontal_steps" | "vertical_steps" | "lead_summary" | "grid_matrix"
   - "main_heading": string（大見出しまたはキーメッセージ、36文字以内目安）
   - "body": string（リード文や補足説明、100文字以内目安、改行\n可）
   - "items": list[{"title": string, "detail": string}]（patternに応じた項目リスト。各titleは18文字以内、detailは55文字以内目安）
   - "sub_heading": string（補足エリアの見出し、24文字以内目安）
   - "sub_body": string（補足エリアの本文、80文字以内目安、改行\n可）

JSONスキーマ：
{
  "slides": [
    {
      "chapter": "string",
      "pattern": "three_cols",
      "main_heading": "string",
      "body": "string",
      "items": [
        {"title": "string", "detail": "string"}
      ],
      "sub_heading": "string",
      "sub_body": "string"
    }
  ]
}
"""


# ==========================================
# ファイル探索・タイトル整形・改行処理・フォント
# ==========================================
def find_template_file(preferred_name: str) -> str | None:
    if preferred_name and os.path.exists(preferred_name):
        return preferred_name

    base_name = os.path.basename(preferred_name or "")
    targets = set()
    for candidate in (preferred_name, base_name):
        if candidate:
            targets.add(unicodedata.normalize("NFC", candidate))
            targets.add(unicodedata.normalize("NFD", candidate))

    for root, _, files in os.walk("."):
        for fname in files:
            if not fname.lower().endswith(".pptx"):
                continue
            nfc_name = unicodedata.normalize("NFC", fname)
            nfd_name = unicodedata.normalize("NFD", fname)
            if nfc_name in targets or nfd_name in targets or "A4横_2" in nfc_name:
                return os.path.join(root, fname)
    return None


def wrap_cover_title(title: str, max_line_len: int = 15) -> str:
    if not title or "\n" in title:
        return title or ""
    text = title.strip()
    if len(text) <= max_line_len:
        return text

    break_chars = ["・", "／", "/", "｜", "|", "：", ":", "、", " ", " "]
    search_window = text[: max_line_len + 3]
    best_idx = -1
    for ch in break_chars:
        pos = search_window.rfind(ch)
        if pos >= 4:
            best_idx = max(best_idx, pos + len(ch))

    if best_idx != -1 and best_idx < len(text):
        head = text[:best_idx].rstrip()
        tail = text[best_idx:].lstrip()
        if head and tail:
            if len(tail) > max_line_len + 4:
                tail = wrap_cover_title(tail, max_line_len=max_line_len)
            return f"{head}\n{tail}"

    split_at = min(len(text), max_line_len)
    return f"{text[:split_at]}\n{text[split_at:]}" if text[split_at:] else text


def clean_chapter_title(chapter: str) -> str:
    if not chapter:
        return ""
    return re.sub(r"^\s*\d{1,2}\s*[\|\｜:：．.\-－/／\s]+", "", chapter).strip()


def clean_item_title(title: str) -> str:
    if not title:
        return ""
    s = title.strip()
    s = re.sub(r"^\s*0?[1-9]\s*[\.．:：\-－/／\s]+", "", s).strip()
    s = re.sub(r"^\s*STEP\s*\d+\s*[:：\-－/／\s]*", "", s, flags=re.IGNORECASE).strip()
    return s


def wrap_natural_japanese(text: str, max_chars: int = 24) -> str:
    """PowerPointの枠幅に合わせて自然な位置で改行し、句読点や1文字行の孤立を防ぐ"""
    if not text:
        return ""
    if "\n" in text:
        parts = [wrap_natural_japanese(line, max_chars=max_chars) for line in text.split("\n") if line.strip()]
        return "\n".join(parts)

    s = re.sub(r"\s+", "", text.strip())
    if len(s) <= max_chars + 4:
        return s

    lines = []
    # 改行しやすい区切り文字（後ろで切る）
    break_after = set("。、．，）」』】〕〉》：:・/／")
    # 行頭に出さない文字
    no_head = set("。、．，）」』】〕〉》！？!?：:;；ー〜～")

    while len(s) > max_chars:
        if len(s) <= max_chars + 5:
            lines.append(s)
            s = ""
            break

        # max_chars 付近で自然な切れ目を探す
        cut = -1
        for pos in range(min(len(s) - 2, max_chars + 2), max(4, max_chars - 9), -1):
            if s[pos - 1] in break_after and (len(s) - pos) >= 3:
                cut = pos
                break

        if cut <= 0:
            for pos in range(min(len(s) - 2, max_chars + 1), max(4, max_chars - 7), -1):
                if s[pos - 1] in set("をにでがはとのもへや") and (len(s) - pos) >= 3:
                    cut = pos
                    break

        if cut <= 0:
            cut = min(len(s) - 1, max_chars)

        # 行頭禁則の調整
        while cut < len(s) and s[cut] in no_head:
            cut += 1

        # 残りが1〜2文字になる場合は手前で切る
        if 0 < (len(s) - cut) <= 2 and cut > 5:
            cut -= 2

        lines.append(s[:cut])
        s = s[cut:]

    if s:
        # 最終行が句読点1文字だけなら前へ結合
        if lines and s in {"、", "。"}:
            lines[-1] += s
        else:
            lines.append(s)

    # 途中の行が「、」「。」だけで終わらないよう調整
    cleaned = []
    for line in lines:
        if cleaned and line in {"、", "。"}:
            cleaned[-1] += line
        else:
            cleaned.append(line)

    return "\n".join(cleaned)


def is_ascii_or_alnum_only(text: str) -> bool:
    if not text:
        return False
    return not bool(re.search(r"[\u3000-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uff00-\uffef]", text))


def set_run_mixed_font(run, text: str, size_pt: float, color: RGBColor, bold: bool = False):
    run.text = text
    run.font.name = FONT_EN if is_ascii_or_alnum_only(text) else FONT_JP
    if size_pt:
        run.font.size = Pt(size_pt)
    if color:
        run.font.color.rgb = color
    run.font.bold = bold


def split_by_script(text: str):
    if not text:
        return []
    tokens = re.findall(
        r"[A-Za-z0-9\s\-\_\.\,\:\;\!\?\/\(\)\[\]\{\}\+\=\*\&\%\$\#\@\~\|\\]+|[^\x00-\x7F]+",
        text,
    )
    return [t for t in tokens if t != ""]


def write_rich_text_to_frame(
    text_frame,
    text: str,
    size_pt: float,
    color: RGBColor,
    bold: bool = False,
    line_spacing: float = 1.2,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    alignment: PP_ALIGN = PP_ALIGN.LEFT,
):
    if text_frame is None:
        return
    text_frame.word_wrap = True
    text_frame.vertical_anchor = vertical_anchor
    lines = (text or "").split("\n")

    for idx, line in enumerate(lines):
        p = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
        p.alignment = alignment
        p.line_spacing = line_spacing
        for r in list(p.runs):
            p._p.remove(r._r)

        chunks = split_by_script(line)
        if not chunks:
            r = p.add_run()
            set_run_mixed_font(r, "", size_pt, color, bold)
        else:
            for chunk in chunks:
                r = p.add_run()
                set_run_mixed_font(r, chunk, size_pt, color, bold)


def write_heading_and_body_to_frame(
    text_frame,
    heading: str,
    body: str,
    heading_size_pt: float = 13.5,
    body_size_pt: float = 11.5,
    heading_color: RGBColor = COLOR_TEXT,
    body_color: RGBColor = COLOR_TEXT,
    line_spacing: float = 1.2,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    alignment: PP_ALIGN = PP_ALIGN.LEFT,
):
    if text_frame is None:
        return
    text_frame.word_wrap = True
    text_frame.vertical_anchor = vertical_anchor

    while len(text_frame.paragraphs) > 1:
        p_elem = text_frame.paragraphs[-1]._p
        p_elem.getparent().remove(p_elem)

    p0 = text_frame.paragraphs[0]
    p0.alignment = alignment
    p0.line_spacing = line_spacing
    for r in list(p0.runs):
        p0._p.remove(r._r)

    if heading:
        for chunk in split_by_script(heading):
            r = p0.add_run()
            set_run_mixed_font(r, chunk, heading_size_pt, heading_color, True)

    if body:
        for b_idx, b_line in enumerate(body.split("\n")):
            target_p = p0 if (not heading and b_idx == 0) else text_frame.add_paragraph()
            target_p.alignment = alignment
            target_p.line_spacing = line_spacing
            for r in list(target_p.runs):
                target_p._p.remove(r._r)
            for chunk in split_by_script(b_line):
                r = target_p.add_run()
                set_run_mixed_font(r, chunk, body_size_pt, body_color, False)


def replace_placeholder_in_shape(
    shape,
    mapping: dict,
    default_size_pt: float = None,
    default_color: RGBColor = COLOR_TEXT,
    default_bold: bool = False,
):
    if not shape.has_text_frame:
        return False
    tf = shape.text_frame
    replaced = False

    for p in tf.paragraphs:
        full_text = "".join(r.text for r in p.runs) if p.runs else (p.text or "")
        if not any(ph in full_text for ph in mapping):
            for r in p.runs:
                if r.text:
                    cur_size = r.font.size.pt if r.font.size else (default_size_pt or 12)
                    cur_bold = r.font.bold if r.font.bold is not None else default_bold
                    set_run_mixed_font(r, r.text, cur_size, default_color, cur_bold)
            continue

        replaced = True
        new_line = full_text
        for ph, val in mapping.items():
            if ph in new_line:
                new_line = new_line.replace(ph, str(val))

        base_size = default_size_pt
        base_bold = default_bold
        base_color = default_color
        if p.runs:
            first_run = p.runs[0]
            if base_size is None and first_run.font.size:
                base_size = first_run.font.size.pt
            if first_run.font.bold is not None:
                base_bold = first_run.font.bold
            try:
                if first_run.font.color and first_run.font.color.type is not None and first_run.font.color.rgb:
                    base_color = first_run.font.color.rgb
            except Exception:
                pass

        split_lines = new_line.split("\n")
        for r in list(p.runs):
            p._p.remove(r._r)

        for line_i, line_str in enumerate(split_lines):
            target_p = p if line_i == 0 else tf.add_paragraph()
            target_p.alignment = p.alignment
            target_p.line_spacing = 1.2
            for chunk in split_by_script(line_str):
                r = target_p.add_run()
                set_run_mixed_font(r, chunk, size_pt=base_size or 12, color=base_color, bold=base_bold)

    return replaced


# ==========================================
# スライド複製・不要要素除去・7パターン描画
# ==========================================
def clone_slide_preserving_layout(prs: Presentation, source_slide):
    new_slide = prs.slides.add_slide(source_slide.slide_layout)
    for shape in list(new_slide.shapes):
        sp = shape._element
        sp.getparent().remove(sp)
    for child in source_slide.shapes._spTree:
        tag = child.tag.split("}")[-1]
        if tag in ("nvGrpSpPr", "grpSpPr"):
            continue
        new_slide.shapes._spTree.append(deepcopy(child))
    return new_slide


def populate_cover_slide(slide, title: str, client: str, version: str, update_date: str):
    formatted_title = wrap_cover_title(title, max_line_len=15)
    mapping = {
        "[[資料タイトル]]": formatted_title,
        "[[顧客名]]": client,
        "[[バージョン]]": version,
        "[[更新日]]": update_date,
    }
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        txt = shape.text_frame.text or ""
        if "[[資料タイトル]]" in txt:
            replace_placeholder_in_shape(shape, mapping, default_size_pt=26, default_color=COLOR_TEXT, default_bold=True)
        elif "[[顧客名]]" in txt:
            replace_placeholder_in_shape(shape, mapping, default_size_pt=16, default_color=COLOR_PRIMARY, default_bold=True)
        else:
            replace_placeholder_in_shape(shape, mapping, default_size_pt=11, default_color=COLOR_TEXT, default_bold=False)


def sanitize_content_slide(slide, slide_h: float):
    placeholder_tokens = [
        "[[章タイトル]]", "[[主要項目]]", "[[本文]]", "[[補助項目]]", "[[補助項目の本文]]", "[[ページ番号]]",
        "章タイトル", "主要項目", "補助項目", "補助項目の本文", "ページ番号",
    ]
    footer_top_threshold = slide_h * 0.85

    for shape in list(slide.shapes):
        top = shape.top or 0
        w = shape.width or 0
        h = shape.height or 0

        if top < footer_top_threshold and w <= Inches(0.22) and h >= Inches(0.22):
            sp = shape._element
            sp.getparent().remove(sp)
            continue

        if shape.has_text_frame and top < footer_top_threshold:
            normalized = "".join(p.text or "" for p in shape.text_frame.paragraphs).replace("\r\n", "\n").strip()
            if any(tok in normalized for tok in placeholder_tokens) or "[[" in normalized or re.fullmatch(r"\d{1,2}", normalized):
                sp = shape._element
                sp.getparent().remove(sp)


def add_header_number_and_title(slide, page_num: int, chapter_title: str, slide_w: float):
    num_str = f"{page_num:02d}"
    clean_title = clean_chapter_title(chapter_title)

    margin_x = Inches(0.75)
    num_w = Inches(0.95)
    gap_x = Inches(0.15)
    title_left = margin_x + num_w + gap_x
    title_w = max(Inches(3.0), slide_w - title_left - Inches(1.45))

    num_box = slide.shapes.add_textbox(margin_x, Inches(0.72), num_w, Inches(0.78))
    write_rich_text_to_frame(num_box.text_frame, num_str, size_pt=36, color=COLOR_PRIMARY, bold=True, line_spacing=1.0)

    title_box = slide.shapes.add_textbox(title_left, Inches(0.84), title_w, Inches(0.65))
    title_size = 28 if len(clean_title) <= 18 else 24
    write_rich_text_to_frame(title_box.text_frame, clean_title, size_pt=title_size, color=COLOR_TEXT, bold=True, line_spacing=1.05)


def normalize_items(slide_data: dict) -> list[dict]:
    raw_items = slide_data.get("items") or []
    result = []
    for it in raw_items:
        if isinstance(it, dict):
            t = str(it.get("title", "")).strip()
            d = str(it.get("detail", "")).strip()
            if t or d:
                result.append({"title": t, "detail": d})
        elif isinstance(it, str) and it.strip():
            result.append({"title": it.strip(), "detail": ""})

    if not result:
        result.append({
            "title": slide_data.get("sub_heading") or "主なポイント",
            "detail": slide_data.get("body") or slide_data.get("sub_body") or "",
        })
    return result


def render_pattern_body(slide, slide_data: dict, slide_w: float, slide_h: float):
    pattern = slide_data.get("pattern", "three_cols")
    main_heading = str(slide_data.get("main_heading") or "").strip()
    body = str(slide_data.get("body") or "").strip()
    sub_heading = str(slide_data.get("sub_heading") or "").strip()
    sub_body = str(slide_data.get("sub_body") or "").strip()
    items = normalize_items(slide_data)

    margin_x = Inches(0.75)
    usable_w = slide_w - margin_x * 2
    content_bottom = slide_h * 0.81
    top_start = Inches(1.78)
    area_h = max(Inches(2.4), content_bottom - top_start)

    # 01 キーメッセージ＋3カラム要点
    if pattern == "three_cols":
        h_box = slide.shapes.add_textbox(margin_x, top_start, usable_w, Inches(0.46))
        write_rich_text_to_frame(h_box.text_frame, main_heading, size_pt=17, color=COLOR_TEXT, bold=True, line_spacing=1.15)

        cur_y = top_start + Inches(0.5)
        if body:
            b_box = slide.shapes.add_textbox(margin_x, cur_y, usable_w, Inches(0.54))
            write_rich_text_to_frame(b_box.text_frame, wrap_natural_japanese(body, max_chars=64), size_pt=11.5, color=COLOR_TEXT, bold=False, line_spacing=1.15)
            cur_y += Inches(0.58)

        has_footer_note = bool(sub_heading or sub_body)
        footer_h = Inches(0.78) if has_footer_note else Inches(0)
        cols_top = cur_y + Inches(0.24)
        cols_h = max(Inches(1.65), content_bottom - cols_top - footer_h - (Inches(0.16) if has_footer_note else Inches(0)))

        three_items = items[:3]
        while len(three_items) < 3:
            three_items.append({"title": "", "detail": ""})

        gap = Inches(0.32)
        col_w = (usable_w - gap * 2) / 3

        for idx, it in enumerate(three_items):
            x = margin_x + idx * (col_w + gap)
            clean_t = clean_item_title(it["title"])
            wrapped_t = wrap_natural_japanese(clean_t, max_chars=18)
            wrapped_d = wrap_natural_japanese(it["detail"], max_chars=26)

            card_top = cols_top + Inches(0.16)
            card_h = max(Inches(1.3), cols_h - Inches(0.16))
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, card_top, col_w, card_h)
            card.adjustments[0] = 0.06
            card.fill.solid()
            card.fill.fore_color.rgb = COLOR_BG_BEIGE
            card.line.fill.background()

            num_lbl = slide.shapes.add_textbox(x + Inches(0.12), cols_top - Inches(0.06), Inches(1.1), Inches(0.46))
            write_rich_text_to_frame(num_lbl.text_frame, f"{idx + 1:02d}", size_pt=24, color=COLOR_ACCENT, bold=True, line_spacing=1.0)

            t_box = slide.shapes.add_textbox(x + Inches(0.2), card_top + Inches(0.32), col_w - Inches(0.4), Inches(0.58))
            write_rich_text_to_frame(t_box.text_frame, wrapped_t, size_pt=12.5, color=COLOR_TEXT, bold=True, line_spacing=1.15, vertical_anchor=MSO_ANCHOR.MIDDLE)

            line_y = card_top + Inches(0.96)
            rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x + Inches(0.2), line_y, col_w - Inches(0.4), Inches(0.015))
            rule.fill.solid()
            rule.fill.fore_color.rgb = COLOR_ACCENT
            rule.line.fill.background()

            d_box = slide.shapes.add_textbox(x + Inches(0.2), line_y + Inches(0.1), col_w - Inches(0.4), max(Inches(0.45), card_h - (line_y - card_top) - Inches(0.16)))
            write_rich_text_to_frame(d_box.text_frame, wrapped_d, size_pt=11, color=COLOR_TEXT, bold=False, line_spacing=1.2)

        if has_footer_note:
            fn_top = cols_top + cols_h + Inches(0.14)
            fn_box = slide.shapes.add_textbox(margin_x, fn_top, usable_w, footer_h)
            write_heading_and_body_to_frame(fn_box.text_frame, heading=sub_heading, body=wrap_natural_japanese(sub_body, max_chars=66), heading_size_pt=13.5, body_size_pt=11.5)

    # 02 左右2カラム分割・主従型
    elif pattern == "split_main_sub":
        left_w = usable_w * 0.62
        right_w = usable_w - left_w - Inches(0.32)
        right_x = margin_x + left_w + Inches(0.32)

        h_box = slide.shapes.add_textbox(margin_x, top_start, left_w, Inches(0.72))
        write_rich_text_to_frame(h_box.text_frame, main_heading, size_pt=17, color=COLOR_TEXT, bold=True, line_spacing=1.2)

        cur_y = top_start + Inches(0.78)
        if body:
            b_box = slide.shapes.add_textbox(margin_x, cur_y, left_w, Inches(0.62))
            write_rich_text_to_frame(b_box.text_frame, wrap_natural_japanese(body, max_chars=54), size_pt=11.5, color=COLOR_TEXT, bold=False, line_spacing=1.18)
            cur_y += Inches(0.68)

        list_items = items[:4]
        item_gap = Inches(0.1)
        row_h = Inches(0.58)
        for idx, it in enumerate(list_items):
            ry = cur_y + idx * (row_h + item_gap)
            if ry + row_h > content_bottom - Inches(0.95):
                break
            sq = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, margin_x, ry + Inches(0.08), Inches(0.13), Inches(0.13))
            sq.fill.solid()
            sq.fill.fore_color.rgb = COLOR_PRIMARY
            sq.line.fill.background()

            txt_box = slide.shapes.add_textbox(margin_x + Inches(0.24), ry, left_w - Inches(0.24), row_h)
            raw_t = clean_item_title(it["title"])
            raw_d = it["detail"]
            if raw_t and raw_d:
                write_heading_and_body_to_frame(txt_box.text_frame, heading=f"{raw_t}：", body=wrap_natural_japanese(raw_d, max_chars=44), heading_size_pt=11.5, body_size_pt=11.5)
            else:
                write_rich_text_to_frame(txt_box.text_frame, wrap_natural_japanese(raw_t or raw_d, max_chars=52), size_pt=11.5, color=COLOR_TEXT, bold=bool(raw_t and not raw_d))

        p_note_y = content_bottom - Inches(0.82)
        p_note_box = slide.shapes.add_textbox(margin_x, p_note_y, left_w, Inches(0.82))
        write_heading_and_body_to_frame(p_note_box.text_frame, heading="効果のポイント", body=wrap_natural_japanese("導入効果の最大化に向けて、現場の業務負荷を抑えながら着実に定着させます。", max_chars=54), heading_size_pt=13.5, body_size_pt=11)

        wrapped_sub_body = wrap_natural_japanese(sub_body, max_chars=28)
        sub_line_count = len((wrapped_sub_body or "").splitlines())
        panel_top = top_start + Inches(0.68)
        max_panel_h = max(Inches(1.6), content_bottom - panel_top)
        est_panel_h = max(Inches(1.65), min(max_panel_h, Inches(0.95 + sub_line_count * 0.26)))

        panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, right_x, panel_top, right_w, est_panel_h)
        panel.adjustments[0] = 0.05
        panel.fill.solid()
        panel.fill.fore_color.rgb = COLOR_BG_BEIGE
        panel.line.fill.background()

        tf = panel.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.22)
        tf.margin_right = Inches(0.22)
        tf.margin_top = Inches(0.2)
        tf.margin_bottom = Inches(0.18)
        write_heading_and_body_to_frame(tf, heading=sub_heading or "アプローチのポイント", body=wrapped_sub_body, heading_size_pt=14, body_size_pt=11.5)

    # 03 Before / After 対比（ラベルをカードより前面に配置）
    elif pattern == "before_after":
        has_footer_note = bool(sub_heading or sub_body)
        footer_h = Inches(0.75) if has_footer_note else Inches(0)

        arrow_w = Inches(0.55)
        col_w = (usable_w - arrow_w - Inches(0.24)) / 2
        left_x = margin_x
        arrow_x = left_x + col_w + Inches(0.12)
        right_x = arrow_x + arrow_w + Inches(0.12)

        before_item = items[0] if len(items) >= 1 else {"title": "", "detail": body}
        after_item = items[1] if len(items) >= 2 else {"title": "", "detail": sub_body}

        b_wrapped = wrap_natural_japanese(before_item["detail"], max_chars=34)
        a_wrapped = wrap_natural_japanese(after_item["detail"], max_chars=34)

        max_lines = max(len((b_wrapped or "").splitlines()), len((a_wrapped or "").splitlines()), 2)

        lbl_y = top_start
        box_top = lbl_y + Inches(0.22)
        max_box_h = max(Inches(1.5), content_bottom - box_top - (footer_h + Inches(0.16) if has_footer_note else Inches(0)))
        dyn_box_h = max(Inches(1.55), min(max_box_h, Inches(0.75 + max_lines * 0.34)))

        for x, item_obj, wrapped_d, bg_col, line_col in [
            (left_x, before_item, b_wrapped, COLOR_BG_BEIGE, COLOR_ACCENT),
            (right_x, after_item, a_wrapped, COLOR_BG_ROSE, COLOR_PRIMARY),
        ]:
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, box_top, col_w, dyn_box_h)
            card.adjustments[0] = 0.06
            card.fill.solid()
            card.fill.fore_color.rgb = bg_col
            card.line.fill.background()

            raw_t = clean_item_title(item_obj["title"])
            if re.fullmatch(r"(before|after)(\s*[（\(].*[）\)])?", raw_t, flags=re.IGNORECASE):
                raw_t = ""

            cur_inner_y = box_top + Inches(0.32)
            if raw_t:
                t_box = slide.shapes.add_textbox(x + Inches(0.22), cur_inner_y, col_w - Inches(0.44), Inches(0.52))
                write_rich_text_to_frame(t_box.text_frame, wrap_natural_japanese(raw_t, max_chars=24), size_pt=13.5, color=COLOR_TEXT, bold=True)
                cur_inner_y += Inches(0.58)

                rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x + Inches(0.24), cur_inner_y, col_w - Inches(0.48), Inches(0.015))
                rule.fill.solid()
                rule.fill.fore_color.rgb = line_col
                rule.line.fill.background()
                cur_inner_y += Inches(0.14)

            d_box = slide.shapes.add_textbox(x + Inches(0.22), cur_inner_y, col_w - Inches(0.44), max(Inches(0.55), dyn_box_h - (cur_inner_y - box_top) - Inches(0.18)))
            write_rich_text_to_frame(d_box.text_frame, wrapped_d, size_pt=12, color=COLOR_TEXT, bold=False)

        # カード描画後に Before / After を追加して最前面に表示
        b_lbl = slide.shapes.add_textbox(left_x + Inches(0.1), lbl_y, col_w, Inches(0.44))
        write_rich_text_to_frame(b_lbl.text_frame, "Before", size_pt=24, color=COLOR_ACCENT, bold=True, line_spacing=1.0)

        a_lbl = slide.shapes.add_textbox(right_x + Inches(0.1), lbl_y, col_w, Inches(0.44))
        write_rich_text_to_frame(a_lbl.text_frame, "After", size_pt=24, color=COLOR_PRIMARY, bold=True, line_spacing=1.0)

        arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, arrow_x, box_top + dyn_box_h * 0.42, arrow_w, Inches(0.5))
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = COLOR_PRIMARY
        arrow.line.fill.background()

        if has_footer_note:
            fn_top = box_top + dyn_box_h + Inches(0.18)
            if fn_top + footer_h <= content_bottom + Inches(0.15):
                fn_box = slide.shapes.add_textbox(margin_x, fn_top, usable_w, footer_h)
                write_heading_and_body_to_frame(fn_box.text_frame, heading=sub_heading, body=wrap_natural_japanese(sub_body, max_chars=66), heading_size_pt=13.5, body_size_pt=11.5)

    # 04 横ステップ・スケジュール
    elif pattern == "horizontal_steps":
        step_items = items[:5]
        count = max(1, len(step_items))
        gap = Inches(0.22)
        col_w = (usable_w - gap * (count - 1)) / count
        card_h = min(Inches(2.35), max(Inches(1.95), area_h * 0.62))
        hdr_h = Inches(0.44)

        if count > 1:
            conn_y = top_start + card_h * 0.52
            conn = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, margin_x + col_w * 0.5, conn_y, usable_w - col_w, Inches(0.08))
            conn.fill.solid()
            conn.fill.fore_color.rgb = COLOR_CONN
            conn.line.fill.background()

        for idx, it in enumerate(step_items):
            x = margin_x + idx * (col_w + gap)
            raw_t = clean_item_title(it["title"])
            raw_d = it["detail"]

            period_match = re.search(r"[（\(]([^）\)]+)[）\)]", raw_t)
            if period_match:
                step_heading = period_match.group(1).strip()
                main_step_body = re.sub(r"[（\(][^）\)]+[）\)]", "", raw_t).strip()
                if raw_d:
                    main_step_body = f"{main_step_body}：{raw_d}".strip("：")
            else:
                step_heading = raw_t
                main_step_body = raw_d

            base_card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, top_start + Inches(0.12), col_w, card_h - Inches(0.12))
            base_card.fill.solid()
            base_card.fill.fore_color.rgb = COLOR_WHITE
            base_card.line.color.rgb = COLOR_ACCENT
            base_card.line.width = Pt(1.25)

            top_round_h = hdr_h + Inches(0.12)
            hdr = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, top_start, col_w, top_round_h)
            hdr.adjustments[0] = 0.25
            hdr.fill.solid()
            hdr.fill.fore_color.rgb = COLOR_ACCENT
            hdr.line.fill.background()
            write_rich_text_to_frame(hdr.text_frame, f"STEP {idx + 1}", size_pt=12, color=COLOR_WHITE, bold=True, line_spacing=1.0, vertical_anchor=MSO_ANCHOR.MIDDLE, alignment=PP_ALIGN.CENTER)

            flat_seam = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, top_start + hdr_h - Inches(0.06), col_w, Inches(0.18))
            flat_seam.fill.solid()
            flat_seam.fill.fore_color.rgb = COLOR_ACCENT
            flat_seam.line.fill.background()

            body_area_top = top_start + top_round_h + Inches(0.08)
            body_area_h = max(Inches(0.9), card_h - top_round_h - Inches(0.16))
            inner_box = slide.shapes.add_textbox(x + Inches(0.14), body_area_top, col_w - Inches(0.28), body_area_h)
            write_heading_and_body_to_frame(inner_box.text_frame, heading=step_heading, body=wrap_natural_japanese(main_step_body, max_chars=20), heading_size_pt=13.5, body_size_pt=11.5, vertical_anchor=MSO_ANCHOR.MIDDLE, alignment=PP_ALIGN.CENTER)

    # 05 縦ステップ・スケジュール
    elif pattern == "vertical_steps":
        step_items = items[:5]
        count = max(1, len(step_items))
        gap = Inches(0.14)
        row_h = (area_h - gap * (count - 1)) / count
        badge_w = Inches(1.35)

        if count > 1:
            v_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, margin_x + badge_w * 0.45, top_start + row_h * 0.5, Inches(0.1), area_h - row_h)
            v_line.fill.solid()
            v_line.fill.fore_color.rgb = COLOR_CONN
            v_line.line.fill.background()

        for idx, it in enumerate(step_items):
            y = top_start + idx * (row_h + gap)
            badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, y, badge_w, row_h)
            badge.adjustments[0] = 0.15
            badge.fill.solid()
            badge.fill.fore_color.rgb = COLOR_ACCENT
            badge.line.fill.background()
            write_rich_text_to_frame(badge.text_frame, f"STEP {idx + 1}", size_pt=12.5, color=COLOR_WHITE, bold=True, line_spacing=1.0, vertical_anchor=MSO_ANCHOR.MIDDLE, alignment=PP_ALIGN.CENTER)

            box_x = margin_x + badge_w + Inches(0.14)
            box_w = max(Inches(3.0), usable_w - badge_w - Inches(0.14))
            box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, box_x, y, box_w, row_h)
            box.adjustments[0] = 0.12
            box.fill.solid()
            box.fill.fore_color.rgb = COLOR_BG_BEIGE
            box.line.color.rgb = COLOR_ACCENT
            box.line.width = Pt(1.0)

            tf = box.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.22)
            tf.margin_right = Inches(0.22)
            tf.margin_top = Inches(0.08)
            tf.margin_bottom = Inches(0.08)
            write_heading_and_body_to_frame(tf, heading=clean_item_title(it["title"]), body=wrap_natural_japanese(it["detail"], max_chars=56), heading_size_pt=12.5, body_size_pt=11.5, vertical_anchor=MSO_ANCHOR.MIDDLE)

    # 06 結論・数字ハイライト＋補足
    elif pattern == "lead_summary":
        lead_h = Inches(0.95)
        lead_box = slide.shapes.add_textbox(margin_x, top_start + Inches(0.1), usable_w, lead_h)
        write_rich_text_to_frame(lead_box.text_frame, wrap_natural_japanese(main_heading, max_chars=32), size_pt=20, color=COLOR_TEXT, bold=True, vertical_anchor=MSO_ANCHOR.MIDDLE, alignment=PP_ALIGN.CENTER)

        if body:
            mid_y = top_start + lead_h + Inches(0.18)
            mid_box = slide.shapes.add_textbox(margin_x, mid_y, usable_w, Inches(0.75))
            write_rich_text_to_frame(mid_box.text_frame, wrap_natural_japanese(body, max_chars=66), size_pt=11.5, color=COLOR_TEXT, bold=False)

        first_item = items[0] if items else {"title": sub_heading or "補足", "detail": sub_body}
        bot_h = Inches(0.95)
        bot_y = content_bottom - bot_h
        lbl_w = usable_w * 0.28
        desc_x = margin_x + lbl_w + Inches(0.24)
        desc_w = max(Inches(3.0), usable_w - lbl_w - Inches(0.24))

        lbl_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, bot_y, lbl_w, bot_h)
        lbl_box.adjustments[0] = 0.2
        lbl_box.fill.solid()
        lbl_box.fill.fore_color.rgb = COLOR_BG_BEIGE
        lbl_box.line.fill.background()
        write_rich_text_to_frame(lbl_box.text_frame, first_item["title"] or sub_heading, size_pt=12.5, color=COLOR_TEXT, bold=True, vertical_anchor=MSO_ANCHOR.MIDDLE, alignment=PP_ALIGN.CENTER)

        desc_box = slide.shapes.add_textbox(desc_x, bot_y, desc_w, bot_h)
        write_rich_text_to_frame(desc_box.text_frame, wrap_natural_japanese(first_item["detail"] or sub_body, max_chars=54), size_pt=11.5, color=COLOR_TEXT, bold=False, vertical_anchor=MSO_ANCHOR.MIDDLE)

    # 07 マトリクス／2×2・比較リスト
    else:
        four_items = items[:4]
        while len(four_items) < 4:
            four_items.append({"title": "", "detail": ""})

        col_gap = Inches(0.32)
        row_gap = Inches(0.22)
        cell_w = (usable_w - col_gap) / 2
        cell_h = (area_h - row_gap) / 2

        for idx, it in enumerate(four_items):
            r_idx = idx // 2
            c_idx = idx % 2
            x = margin_x + c_idx * (cell_w + col_gap)
            y = top_start + r_idx * (cell_h + row_gap)

            cell = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cell_w, cell_h)
            cell.adjustments[0] = 0.06
            cell.fill.solid()
            cell.fill.fore_color.rgb = COLOR_WHITE
            cell.line.color.rgb = COLOR_ACCENT
            cell.line.width = Pt(1.25)

            tf = cell.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.24)
            tf.margin_right = Inches(0.24)
            tf.margin_top = Inches(0.18)
            tf.margin_bottom = Inches(0.18)
            write_heading_and_body_to_frame(tf, heading=clean_item_title(it["title"]), body=wrap_natural_japanese(it["detail"], max_chars=34), heading_size_pt=13, body_size_pt=11.5)


def populate_content_slide(slide, slide_data: dict, page_num: int, slide_w: float, slide_h: float):
    sanitize_content_slide(slide, slide_h=slide_h)
    add_header_number_and_title(slide, page_num=page_num, chapter_title=slide_data.get("chapter", ""), slide_w=slide_w)
    render_pattern_body(slide, slide_data, slide_w=slide_w, slide_h=slide_h)


def build_presentation_bytes(template_path: str, title: str, client: str, version: str, update_date: str, slides_data: list) -> bytes:
    resolved_path = find_template_file(template_path)
    if not resolved_path:
        raise FileNotFoundError(f"テンプレート '{template_path}' が見つかりませんでした。")

    prs = Presentation(resolved_path)
    if len(prs.slides) < 1:
        raise ValueError("テンプレートにスライドが含まれていません。")

    slide_w = prs.slide_width or Inches(11.693)
    slide_h = prs.slide_height or Inches(8.268)

    cover_slide = prs.slides[0]
    content_template_slide = prs.slides[1] if len(prs.slides) >= 2 else prs.slides[0]

    populate_cover_slide(cover_slide, title, client, version, update_date)

    for idx, s_data in enumerate(slides_data, start=1):
        new_slide = clone_slide_preserving_layout(prs, content_template_slide)
        populate_content_slide(new_slide, s_data, page_num=idx, slide_w=slide_w, slide_h=slide_h)

    if len(prs.slides) >= 2 and len(slides_data) >= 1:
        xml_slides = prs.slides._sldIdLst
        template_content_sld_id = xml_slides[1]
        prs.part.drop_rel(template_content_sld_id.rId)
        xml_slides.remove(template_content_sld_id)

    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out.getvalue()


# ==========================================
# Gemini AI 構成生成
# ==========================================
def generate_slides_with_gemini(api_key: str, title: str, client: str, version: str, update_date: str, memo: str) -> list:
    client_genai = genai.Client(api_key=api_key)
    prompt = f"""
以下の情報をもとに、提案書スライドの構成JSONを作成してください。

【顧客名】{client or "未指定"}
【資料タイトル】{title or "業務改善のご提案"}
【バージョン】{version or "1.0"}
【更新日】{update_date}

【提案メモ】
{memo}
"""
    response = client_genai.models.generate_content(
        model=GEMINI_MODEL,
        contents=prompt,
        config=types.GenerateContentConfig(
            system_instruction=SYSTEM_INSTRUCTION,
            response_mime_type="application/json",
            temperature=0.5,
        ),
    )

    raw_text = (response.text or "").strip()
    raw_text = re.sub(r"^
```(?:json)?\s*|\s*```\$", "", raw_text, flags=re.MULTILINE).strip()
    data = json.loads(raw_text)
    slides = data.get("slides", [])
    if not isinstance(slides, list) or len(slides) == 0:
        raise ValueError("AIから有効なスライド構成が返されませんでした。")
    return slides


# ==========================================
# Streamlit UI
# ==========================================
st.title("W3 AutoSlide v2")

with st.sidebar:
    st.header("API設定")
    default_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    api_key = st.text_input("GEMINI_API_KEY", value=default_key, type="password")

    st.header("表紙・基本情報")
    client_name = st.text_input("顧客名", value="株式会社サンプル御中")
    doc_title = st.text_input("資料タイトル", value="定型業務DX・リードタイム短縮のご提案")
    doc_version = st.text_input("バージョン", value="1.0")
    doc_date = st.text_input("更新日", value=datetime.date.today().strftime("%Y/%m/%d"))

st.subheader("1. 提案メモの入力")
memo_input = st.text_area("伝えたい背景・課題・提案内容・進め方・効果などを自由にメモしてください", value=DEFAULT_MEMO, height=180)

if st.button("🔍 AIで構成案を作成する", type="primary"):
    if not api_key:
        st.error("GEMINI_API_KEY が設定されていません。")
    elif not memo_input.strip():
        st.warning("提案メモを入力してください。")
    else:
        with st.spinner("Gemini が提案書構成を作成中..."):
            try:
                generated = generate_slides_with_gemini(api_key, doc_title, client_name, doc_version, doc_date, memo_input)
                st.session_state["slides_data"] = generated
                st.success(f"{len(generated)} 枚のスライド構成案を作成しました。")
            except Exception as e:
                st.error(f"構成生成中にエラーが発生しました: {e}")

if "slides_data" in st.session_state and st.session_state["slides_data"]:
    st.divider()
    st.subheader("2. スライド構成の確認・微調整")

    slides_list = st.session_state["slides_data"]
    for i, s in enumerate(slides_list):
        clean_chap = clean_chapter_title(s.get("chapter", ""))
        cur_pat = s.get("pattern", "three_cols")
        with st.expander(f"スライド {i+1:02d}：{clean_chap} — {s.get('main_heading', '')}", expanded=(i < 2)):
            c1, c2 = st.columns([2, 1.3])
            with c1:
                s["chapter"] = st.text_input("タイトル", value=clean_chap, key=f"chap_{i}")
            with c2:
                s["pattern"] = st.selectbox(
                    "レイアウトパターン",
                    options=LAYOUT_OPTIONS,
                    index=LAYOUT_OPTIONS.index(cur_pat) if cur_pat in LAYOUT_OPTIONS else 0,
                    format_func=lambda x: LAYOUT_LABELS.get(x, x),
                    key=f"pat_{i}",
                )

            s["main_heading"] = st.text_input("見出し／キーメッセージ", value=s.get("main_heading", ""), key=f"main_{i}")
            s["body"] = st.text_area("本文・リード文", value=s.get("body", ""), height=80, key=f"body_{i}")

            cur_items = normalize_items(s)
            item_lines = [f"{it['title']} | {it['detail']}".rstrip(" |") for it in cur_items]
            edited_items_txt = st.text_area("項目（1行1項目：「項目タイトル | 詳細」形式で編集可能）", value="\n".join(item_lines), height=105, key=f"items_{i}")
            parsed_items = []
            for raw_l in edited_items_txt.splitlines():
                if not raw_l.strip():
                    continue
                parts = [p.strip() for p in raw_l.split("|")]
                if len(parts) >= 2:
                    parsed_items.append({"title": parts[0], "detail": " | ".join(parts[1:])})
                else:
                    parsed_items.append({"title": parts[0], "detail": ""})
            s["items"] = parsed_items

            sc1, sc2 = st.columns([1, 2])
            with sc1:
                s["sub_heading"] = st.text_input("補足見出し", value=s.get("sub_heading", ""), key=f"subh_{i}")
            with sc2:
                s["sub_body"] = st.text_area("補足内容", value=s.get("sub_body", ""), height=75, key=f"subb_{i}")

    st.divider()
    st.subheader("3. PowerPoint（.pptx）の出力")

    if st.button("📥 PowerPoint ファイルを生成する", type="primary"):
        with st.spinner("テンプレートに反映して .pptx を生成中..."):
            try:
                pptx_bytes = build_presentation_bytes(
                    template_path=TEMPLATE_PATH,
                    title=doc_title,
                    client=client_name,
                    version=doc_version,
                    update_date=doc_date,
                    slides_data=st.session_state["slides_data"],
                )
                safe_name = re.sub(r'[\\/:*?"<>|]+', "_", doc_title or "提案書")
                st.download_button(
                    label="⬇️ 提案書（.pptx）をダウンロード",
                    data=pptx_bytes,
                    file_name=f"{safe_name}_v{doc_version}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                )
                st.success("PowerPoint ファイルの準備ができました！")
            except Exception as e:
                st.error(f"PPTX 生成中にエラーが発生しました: {e}")
