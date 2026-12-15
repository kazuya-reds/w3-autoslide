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

COLOR_PRIMARY = RGBColor(0xDE, 0x07, 0x16)  # #de0716（赤）
COLOR_ACCENT = RGBColor(0x9F, 0x7D, 0x41)   # #9f7d41（ゴールド）
COLOR_TEXT = RGBColor(0x33, 0x33, 0x33)     # #333333（文字色）
COLOR_BG_SOFT = RGBColor(0xFA, 0xF8, 0xF5)
COLOR_BG_TINT = RGBColor(0xFD, 0xF4, 0xF4)
COLOR_LINE = RGBColor(0xE2, 0xDC, 0xD2)
COLOR_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_JP = "Meiryo"
FONT_EN = "Arial"

DEFAULT_MEMO = """・背景・課題：見積作成や定型業務が手作業や複数ツールに分散しており、作成リードタイムが長く、転記ミスや属人化が起きている
・提案の方向性：業務フローの整理・標準化とツール連携・自動化を組み合わせ、短期間で効果が出る領域から段階的に導入する
・期待される効果：見積・定型業務の所要時間短縮、入力ミスの削減、担当者ごとのばらつき解消
・進め方：現状ヒアリングと業務棚卸し（1〜2週目）→ 優先業務の選定と設計・試行（3〜6週目）→ 本番展開と運用定着（7週目以降）"""

SYSTEM_INSTRUCTION = """
あなたは優秀なビジネスコンサルタントであり、提案書スライドの構成・本文作成のプロです。
与えられた「顧客名」「資料タイトル」「バージョン」「更新日」「提案メモ」をもとに、
説得力があり読みやすい提案書スライドの構成JSONを作成してください。

【厳守ルール】
1. 出力は必ず有効なJSONオブジェクトのみとし、説明文やマークダウンのコードブロック記号（```）は含めないでください。
2. 入力メモにない架空の数値・実績・金額・断定的な効果は捏造せず、メモの範囲内で論理的かつ分かりやすく構成してください。
3. スライド枚数は5〜6枚程度を目安に組み立ててください（表紙は別途生成されるため本文スライドのみ）。
4. "chapter" には先頭に「01 | 」などの番号を付けず、章の名称のみを入れてください（例：「現状の課題」「提案の全体像」「進め方」「期待される効果」）。番号はシステム側で自動付与します。
5. スライドの内容に応じて "layout_type" を variably 使い分けてください（全スライド同じにしない）：
   - "cards"：複数の要点・メリットをアイコン付きカードで並べる構成
   - "steps"：順序・スケジュール・導入ステップをアイコンと流れで示す構成
   - "split"：左にアイコン付き箇条書き、右に補足カードを出す2カラム構成
   - "comparison"：現状（Before）と提案後（After）の対比を見せる構成
6. アイコン（"icon"）には内容に合う絵文字や記号を1〜2文字入れてください（例："⚠️", "🔄", "⚡", "🎯", "🛠️", "📈", "⏱️", "📌", "✅", "🚀"）。
7. 各スライドは以下のフィールドを持つオブジェクトにしてください：
   - "chapter": string（番号なしの章タイトル、12文字以内目安）
   - "layout_type": "cards" | "steps" | "split" | "comparison"
   - "icon": string（スライドのテーマを表すアイコン）
   - "main_heading": string（スライドの核心となる見出し、30文字以内目安）
   - "body": string（簡潔な説明文、95文字以内目安、改行\n可）
   - "items": list[{"icon": string, "title": string, "detail": string}]（2〜4個の項目。各titleは14文字以内、detailは35文字以内目安）
   - "sub_heading": string（補足エリアの見出し、14文字以内目安）
   - "sub_body": string（補足エリアの簡潔な内容、80文字以内目安、改行\n可）

JSONスキーマ：
{
  "slides": [
    {
      "chapter": "string",
      "layout_type": "cards",
      "icon": "📌",
      "main_heading": "string",
      "body": "string",
      "items": [
        {"icon": "✅", "title": "string", "detail": "string"}
      ],
      "sub_heading": "string",
      "sub_body": "string"
    }
  ]
}
"""


# ==========================================
# ファイル探索・タイトル整形・フォント/カラー
# ==========================================
def find_template_file(preferred_name: str) -> str | None:
    """NFC/NFDの違いやサブフォルダを考慮してテンプレートPPTXを探す"""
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
    """表紙タイトルを読みやすい区切りで自動改行する（既存改行は尊重）"""
    if not title:
        return ""
    if "\n" in title:
        return title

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
    head = text[:split_at]
    tail = text[split_at:]
    return f"{head}\n{tail}" if tail else head


def clean_chapter_title(chapter: str) -> str:
    """先頭に重複する番号があれば除去する"""
    if not chapter:
        return ""
    return re.sub(r"^\s*\d{1,2}\s*[\|\｜:：．.\-－/／]\s*", "", chapter).strip()


def is_ascii_or_alnum_only(text: str) -> bool:
    if not text:
        return False
    has_jp = bool(re.search(r"[\u3000-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uff00-\uffef]", text))
    return not has_jp


def set_run_mixed_font(run, text: str, size_pt: float, color: RGBColor, bold: bool = False):
    """日本語はMeiryo、英数字・記号はArialを設定する"""
    run.text = text
    font_name = FONT_EN if is_ascii_or_alnum_only(text) else FONT_JP
    run.font.name = font_name
    if size_pt:
        run.font.size = Pt(size_pt)
    if color:
        run.font.color.rgb = color
    run.font.bold = bold


def split_by_script(text: str):
    """文字列を「英数字・記号の連続」と「それ以外（日本語・絵文字など）」に分割する"""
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
    line_spacing: float = 1.15,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    alignment: PP_ALIGN = PP_ALIGN.LEFT,
):
    """テキストフレームを書き換え、英数字はArial・日本語はMeiryoを適用する"""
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


def replace_placeholder_in_shape(
    shape,
    mapping: dict,
    default_size_pt: float = None,
    default_color: RGBColor = COLOR_TEXT,
    default_bold: bool = False,
):
    """図形内の [[プレースホルダー]] を置換しつつフォント・色を適用する"""
    if not shape.has_text_frame:
        return False
    tf = shape.text_frame
    replaced = False

    for p in tf.paragraphs:
        full_text = "".join(r.text for r in p.runs) if p.runs else (p.text or "")
        matched_key = None
        for ph, val in mapping.items():
            if ph in full_text:
                matched_key = ph
                break

        if matched_key is not None:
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
                    if (
                        first_run.font.color
                        and first_run.font.color.type is not None
                        and first_run.font.color.rgb
                    ):
                        base_color = first_run.font.color.rgb
                except Exception:
                    pass

            split_lines = new_line.split("\n")
            first_p = p
            for r in list(first_p.runs):
                first_p._p.remove(r._r)

            for line_i, line_str in enumerate(split_lines):
                target_p = first_p if line_i == 0 else tf.add_paragraph()
                target_p.alignment = first_p.alignment
                target_p.line_spacing = 1.2
                for chunk in split_by_script(line_str):
                    r = target_p.add_run()
                    set_run_mixed_font(
                        r,
                        chunk,
                        size_pt=base_size or 12,
                        color=base_color,
                        bold=base_bold,
                    )
        else:
            for r in p.runs:
                if r.text:
                    cur_size = r.font.size.pt if r.font.size else (default_size_pt or 12)
                    cur_bold = r.font.bold if r.font.bold is not None else default_bold
                    cur_color = default_color
                    try:
                        if (
                            r.font.color
                            and r.font.color.type is not None
                            and r.font.color.rgb
                        ):
                            cur_color = r.font.color.rgb
                    except Exception:
                        pass
                    set_run_mixed_font(r, r.text, cur_size, cur_color, cur_bold)

    return replaced


# ==========================================
# スライド複製・不要要素除去・図形＋アイコン描画
# ==========================================
def clone_slide_preserving_layout(prs: Presentation, source_slide):
    """元のスライドレイアウトと図形・背景を保持して複製し、末尾に追加する"""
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
    """1枚目（表紙）のみに表紙フォーマットの値を流し込む"""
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
            replace_placeholder_in_shape(
                shape, mapping, default_size_pt=26, default_color=COLOR_TEXT, default_bold=True
            )
        elif "[[顧客名]]" in txt:
            replace_placeholder_in_shape(
                shape, mapping, default_size_pt=16, default_color=COLOR_PRIMARY, default_bold=True
            )
        else:
            replace_placeholder_in_shape(
                shape, mapping, default_size_pt=11, default_color=COLOR_TEXT, default_bold=False
            )


def sanitize_content_slide(slide, slide_h: float):
    """
    テンプレートの背景・外枠・フッターなどは残しつつ、
    コンテンツ領域内の「見出し横の縦線」や「プレースホルダー・不要テキスト」を確実に除去する
    """
    placeholder_tokens = [
        "[[章タイトル]]",
        "[[主要項目]]",
        "[[本文]]",
        "[[補助項目]]",
        "[[補助項目の本文]]",
        "[[ページ番号]]",
        "章タイトル",
        "主要項目",
        "補助項目",
        "補助項目の本文",
        "ページ番号",
    ]
    footer_top_threshold = slide_h * 0.85

    for shape in list(slide.shapes):
        top = shape.top or 0
        w = shape.width or 0
        h = shape.height or 0

        is_vertical_bar = (
            top < footer_top_threshold
            and w <= Inches(0.22)
            and h >= Inches(0.22)
        )
        if is_vertical_bar:
            sp = shape._element
            sp.getparent().remove(sp)
            continue

        if shape.has_text_frame:
            if top >= footer_top_threshold:
                continue

            all_text = "".join(p.text or "" for p in shape.text_frame.paragraphs).strip()
            normalized = all_text.replace("\r\n", "\n").strip()

            if any(tok in normalized for tok in placeholder_tokens) or "[[" in normalized:
                sp = shape._element
                sp.getparent().remove(sp)
                continue

            if re.fullmatch(r"\d{1,2}", normalized):
                sp = shape._element
                sp.getparent().remove(sp)
                continue


def add_icon_badge(slide, left, top, size, icon_str: str, bg_color: RGBColor, border_color: RGBColor = None):
    """丸型・角丸バッジ内にアイコンを配置する"""
    badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, size, size)
    badge.adjustments[0] = 0.25
    badge.fill.solid()
    badge.fill.fore_color.rgb = bg_color
    if border_color:
        badge.line.color.rgb = border_color
        badge.line.width = Pt(1.25)
    else:
        badge.line.fill.background()

    tf = badge.text_frame
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    write_rich_text_to_frame(
        tf,
        icon_str or "📌",
        size_pt=16,
        color=COLOR_TEXT,
        bold=True,
        line_spacing=1.0,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
        alignment=PP_ALIGN.CENTER,
    )
    return badge


def add_header_number_and_title(slide, page_num: int, chapter_title: str, slide_w: float):
    """番号（36pt・赤）とタイトル（28pt・文字色）を1つずつ配置する"""
    num_str = f"{page_num:02d}"
    clean_title = clean_chapter_title(chapter_title)

    margin_x = Inches(0.75)
    num_w = Inches(0.95)
    gap_x = Inches(0.15)
    title_left = margin_x + num_w + gap_x
    title_w = max(Inches(3.0), slide_w - title_left - Inches(1.45))

    num_box = slide.shapes.add_textbox(margin_x, Inches(0.72), num_w, Inches(0.78))
    write_rich_text_to_frame(
        num_box.text_frame, num_str, size_pt=36, color=COLOR_PRIMARY, bold=True, line_spacing=1.0
    )

    title_box = slide.shapes.add_textbox(title_left, Inches(0.84), title_w, Inches(0.65))
    title_size = 28 if len(clean_title) <= 18 else 24
    write_rich_text_to_frame(
        title_box.text_frame, clean_title, size_pt=title_size, color=COLOR_TEXT, bold=True, line_spacing=1.05
    )


def normalize_items(slide_data: dict) -> list[dict]:
    """AI出力の items（またはフォールバック用の points/body）を整形する"""
    raw_items = slide_data.get("items") or []
    result = []
    for it in raw_items:
        if isinstance(it, dict):
            title = str(it.get("title", "")).strip()
            detail = str(it.get("detail", "")).strip()
            icon = str(it.get("icon", "")).strip() or "📌"
            if title or detail:
                result.append({"icon": icon, "title": title, "detail": detail})
        elif isinstance(it, str) and it.strip():
            result.append({"icon": "📌", "title": it.strip(), "detail": ""})

    if not result:
        pts = slide_data.get("points") or []
        for idx, p in enumerate(pts):
            if str(p).strip():
                result.append({"icon": f"0{idx+1}", "title": str(p).strip(), "detail": ""})

    if not result:
        result.append(
            {
                "icon": "📌",
                "title": slide_data.get("sub_heading") or "主なポイント",
                "detail": slide_data.get("body") or slide_data.get("sub_body") or "",
            }
        )
    return result


def render_visual_body(slide, slide_data: dict, slide_w: float, slide_h: float):
    """茶色の線から間隔を空け、図形＋アイコンでレイアウトを組み立てる"""
    layout_type = slide_data.get("layout_type", "cards")
    main_icon = str(slide_data.get("icon") or "📌").strip()
    main_heading = str(slide_data.get("main_heading") or "").strip()
    body = str(slide_data.get("body") or "").strip()
    sub_heading = str(slide_data.get("sub_heading") or "").strip()
    sub_body = str(slide_data.get("sub_body") or "").strip()
    items = normalize_items(slide_data)

    margin_x = Inches(0.75)
    usable_w = slide_w - margin_x * 2
    content_bottom = slide_h * 0.81

    # 茶色の線の下に余白を取り、アイコン＋見出しを配置
    h_top = Inches(1.78)
    icon_sz = Inches(0.46)
    add_icon_badge(
        slide,
        margin_x,
        h_top,
        icon_sz,
        main_icon,
        bg_color=COLOR_BG_TINT,
        border_color=COLOR_PRIMARY,
    )
    h_box = slide.shapes.add_textbox(
        margin_x + icon_sz + Inches(0.14),
        h_top + Inches(0.03),
        usable_w - icon_sz - Inches(0.14),
        Inches(0.5),
    )
    write_rich_text_to_frame(
        h_box.text_frame, main_heading, size_pt=17, color=COLOR_TEXT, bold=True, line_spacing=1.15
    )

    area_top = h_top + Inches(0.66)
    area_h = max(Inches(2.2), content_bottom - area_top)

    if layout_type == "steps":
        # 左：導入説明＋補足カード、右：ステップ図形（番号＋アイコン＋内容）
        left_w = usable_w * 0.35
        right_left = margin_x + left_w + Inches(0.28)
        right_w = max(Inches(3.2), usable_w - left_w - Inches(0.28))

        if body:
            b_box = slide.shapes.add_textbox(margin_x, area_top, left_w, Inches(1.35))
            write_rich_text_to_frame(
                b_box.text_frame, body, size_pt=12, color=COLOR_TEXT, bold=False, line_spacing=1.2
            )

        if sub_heading or sub_body:
            note_top = area_top + (Inches(1.45) if body else Inches(0))
            note_h = max(Inches(1.1), content_bottom - note_top)
            note = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, note_top, left_w, note_h)
            note.adjustments[0] = 0.08
            note.fill.solid()
            note.fill.fore_color.rgb = COLOR_BG_SOFT
            note.line.color.rgb = COLOR_ACCENT
            note.line.width = Pt(1.25)
            tf = note.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.18)
            tf.margin_right = Inches(0.18)
            tf.margin_top = Inches(0.14)
            write_rich_text_to_frame(
                tf,
                f"💡 {sub_heading}\n{sub_body}".strip(),
                size_pt=11.5,
                color=COLOR_TEXT,
                bold=False,
                line_spacing=1.2,
            )

        step_items = items[:4]
        s_count = max(1, len(step_items))
        s_gap = Inches(0.14)
        row_h = (area_h - s_gap * (s_count - 1)) / s_count

        for idx, it in enumerate(step_items):
            y = area_top + idx * (row_h + s_gap)
            accent = COLOR_PRIMARY if idx % 2 == 0 else COLOR_ACCENT

            # ステップ番号ピル
            pill_w = Inches(0.82)
            pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, right_left, y, pill_w, row_h)
            pill.adjustments[0] = 0.2
            pill.fill.solid()
            pill.fill.fore_color.rgb = accent
            pill.line.fill.background()
            write_rich_text_to_frame(
                pill.text_frame,
                f"STEP {idx + 1}",
                size_pt=11,
                color=COLOR_WHITE,
                bold=True,
                line_spacing=1.0,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
                alignment=PP_ALIGN.CENTER,
            )

            # ステップ本文カード
            card_left = right_left + pill_w + Inches(0.12)
            card_w = max(Inches(2.2), right_w - pill_w - Inches(0.12))
            box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, card_left, y, card_w, row_h)
            box.adjustments[0] = 0.12
            box.fill.solid()
            box.fill.fore_color.rgb = COLOR_BG_SOFT
            box.line.color.rgb = COLOR_LINE
            box.line.width = Pt(1.0)

            tf = box.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.18)
            tf.margin_right = Inches(0.18)
            tf.margin_top = Inches(0.08)
            tf.margin_bottom = Inches(0.08)
            line_text = f"{it['icon']}  {it['title']}"
            if it["detail"]:
                line_text += f" — {it['detail']}"
            write_rich_text_to_frame(
                tf,
                line_text,
                size_pt=11.5,
                color=COLOR_TEXT,
                bold=False,
                line_spacing=1.15,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            )

    elif layout_type == "comparison":
        # リード文＋左右2つの対比パネル＋下部に補足帯
        banner_h = Inches(0.68) if (sub_heading or sub_body) else Inches(0)
        body_h = Inches(0.58) if body else Inches(0)
        if body:
            b_box = slide.shapes.add_textbox(margin_x, area_top, usable_w, body_h)
            write_rich_text_to_frame(
                b_box.text_frame, body, size_pt=12, color=COLOR_TEXT, bold=False, line_spacing=1.15
            )

        panels_top = area_top + body_h + (Inches(0.12) if body else Inches(0))
        panels_h = max(Inches(1.8), content_bottom - panels_top - banner_h - (Inches(0.14) if banner_h else Inches(0)))

        half_w = (usable_w - Inches(0.32)) / 2
        mid_x = margin_x + half_w + Inches(0.32)

        mid_item = items[0] if len(items) >= 1 else {"icon": "⚠️", "title": "現状の課題", "detail": ""}
        right_item = items[1] if len(items) >= 2 else {"icon": "🚀", "title": "提案後の姿", "detail": ""}

        for p_idx, (p_left, p_item, p_color, p_bg) in enumerate(
            [
                (margin_x, mid_item, COLOR_ACCENT, COLOR_BG_SOFT),
                (mid_x, right_item, COLOR_PRIMARY, COLOR_BG_TINT),
            ]
        ):
            panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, p_left, panels_top, half_w, panels_h)
            panel.adjustments[0] = 0.06
            panel.fill.solid()
            panel.fill.fore_color.rgb = p_bg
            panel.line.color.rgb = p_color
            panel.line.width = Pt(1.5)

            tf = panel.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.22)
            tf.margin_right = Inches(0.22)
            tf.margin_top = Inches(0.18)
            content = f"{p_item['icon']}  {p_item['title']}\n\n{p_item['detail']}".strip()
            write_rich_text_to_frame(
                tf, content, size_pt=12, color=COLOR_TEXT, bold=False, line_spacing=1.25
            )

        if banner_h > 0:
            b_top = panels_top + panels_h + Inches(0.14)
            bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, b_top, usable_w, banner_h)
            bar.adjustments[0] = 0.15
            bar.fill.solid()
            bar.fill.fore_color.rgb = COLOR_BG_SOFT
            bar.line.color.rgb = COLOR_ACCENT
            bar.line.width = Pt(1.25)
            txt = f"🔑 {sub_heading}：{sub_body}" if (sub_heading and sub_body) else f"🔑 {sub_heading or sub_body}"
            write_rich_text_to_frame(
                bar.text_frame,
                txt,
                size_pt=11.5,
                color=COLOR_TEXT,
                bold=True,
                line_spacing=1.15,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            )

    elif layout_type == "split":
        # 左：アイコン付き項目リスト、右：補足カード
        left_w = usable_w * 0.62
        right_left = margin_x + left_w + Inches(0.28)
        right_w = max(Inches(2.6), usable_w - left_w - Inches(0.28))

        cur_y = area_top
        if body:
            b_box = slide.shapes.add_textbox(margin_x, cur_y, left_w, Inches(0.68))
            write_rich_text_to_frame(
                b_box.text_frame, body, size_pt=12, color=COLOR_TEXT, bold=False, line_spacing=1.2
            )
            cur_y += Inches(0.76)

        list_items = items[:4]
        rem_h = max(Inches(1.4), content_bottom - cur_y)
        row_h = (rem_h - Inches(0.1) * max(0, len(list_items) - 1)) / max(1, len(list_items))

        for idx, it in enumerate(list_items):
            ry = cur_y + idx * (row_h + Inches(0.1))
            add_icon_badge(
                slide,
                margin_x,
                ry + Inches(0.04),
                Inches(0.38),
                it["icon"],
                bg_color=COLOR_BG_SOFT,
                border_color=COLOR_ACCENT if idx % 2 else COLOR_PRIMARY,
            )
            t_box = slide.shapes.add_textbox(
                margin_x + Inches(0.48),
                ry,
                left_w - Inches(0.48),
                row_h,
            )
            line_str = f"{it['title']}：{it['detail']}" if (it["title"] and it["detail"]) else (it["title"] or it["detail"])
            write_rich_text_to_frame(
                t_box.text_frame, line_str, size_pt=11.5, color=COLOR_TEXT, bold=False, line_spacing=1.15
            )

        panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, right_left, area_top, right_w, area_h)
        panel.adjustments[0] = 0.08
        panel.fill.solid()
        panel.fill.fore_color.rgb = COLOR_BG_SOFT
        panel.line.color.rgb = COLOR_ACCENT
        panel.line.width = Pt(1.25)
        tf = panel.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.2)
        tf.margin_right = Inches(0.2)
        tf.margin_top = Inches(0.18)
        write_rich_text_to_frame(
            tf,
            f"📌 {sub_heading}\n\n{sub_body}".strip(),
            size_pt=11.5,
            color=COLOR_TEXT,
            bold=False,
            line_spacing=1.25,
        )

    else:
        # "cards"：上部に本文＋補足帯、下部にアイコン付きカードを横並び
        body_h = Inches(0.62) if body else Inches(0)
        if body:
            b_box = slide.shapes.add_textbox(margin_x, area_top, usable_w, body_h)
            write_rich_text_to_frame(
                b_box.text_frame, body, size_pt=12, color=COLOR_TEXT, bold=False, line_spacing=1.2
            )

        has_sub = bool(sub_heading or sub_body)
        sub_h = Inches(0.56) if has_sub else Inches(0)
        cards_top = area_top + body_h + (Inches(0.12) if body else Inches(0))
        cards_h = max(
            Inches(1.5),
            content_bottom - cards_top - sub_h - (Inches(0.14) if has_sub else Inches(0)),
        )

        card_items = items[:3]
        count = max(1, len(card_items))
        gap = Inches(0.22)
        card_w = (usable_w - gap * (count - 1)) / count

        for idx, it in enumerate(card_items):
            left = margin_x + idx * (card_w + gap)
            accent = COLOR_PRIMARY if idx == 0 else COLOR_ACCENT

            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, cards_top, card_w, cards_h)
            card.adjustments[0] = 0.08
            card.fill.solid()
            card.fill.fore_color.rgb = COLOR_BG_SOFT
            card.line.color.rgb = accent
            card.line.width = Pt(1.25)

            add_icon_badge(
                slide,
                left + Inches(0.18),
                cards_top + Inches(0.16),
                Inches(0.42),
                it["icon"],
                bg_color=COLOR_WHITE,
                border_color=accent,
            )

            tf = card.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.18)
            tf.margin_right = Inches(0.18)
            tf.margin_top = Inches(0.68)
            tf.margin_bottom = Inches(0.14)
            card_txt = f"{it['title']}\n{it['detail']}".strip()
            write_rich_text_to_frame(
                tf, card_txt, size_pt=11.5, color=COLOR_TEXT, bold=False, line_spacing=1.2
            )

        if has_sub:
            s_top = cards_top + cards_h + Inches(0.14)
            s_bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, s_top, usable_w, sub_h)
            s_bar.adjustments[0] = 0.15
            s_bar.fill.solid()
            s_bar.fill.fore_color.rgb = COLOR_BG_TINT
            s_bar.line.color.rgb = COLOR_PRIMARY
            s_bar.line.width = Pt(1.0)
            s_txt = f"✨ {sub_heading}：{sub_body}" if (sub_heading and sub_body) else f"✨ {sub_heading or sub_body}"
            write_rich_text_to_frame(
                s_bar.text_frame,
                s_txt,
                size_pt=11.5,
                color=COLOR_TEXT,
                bold=False,
                line_spacing=1.15,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            )


def populate_content_slide(slide, slide_data: dict, page_num: int, slide_w: float, slide_h: float):
    """2枚目以降のコンテンツスライドを描画する"""
    sanitize_content_slide(slide, slide_h=slide_h)
    add_header_number_and_title(
        slide, page_num=page_num, chapter_title=slide_data.get("chapter", ""), slide_w=slide_w
    )
    render_visual_body(slide, slide_data, slide_w=slide_w, slide_h=slide_h)


def build_presentation_bytes(
    template_path: str,
    title: str,
    client: str,
    version: str,
    update_date: str,
    slides_data: list,
) -> bytes:
    """1枚目のみ表紙フォーマットを使い、2枚目以降はコンテンツフォーマットを複製して生成する"""
    resolved_path = find_template_file(template_path)
    if not resolved_path:
        raise FileNotFoundError(
            f"テンプレート '{template_path}' が見つかりませんでした。リポジトリに配置されているか確認してください。"
        )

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
def generate_slides_with_gemini(
    api_key: str,
    title: str,
    client: str,
    version: str,
    update_date: str,
    memo: str,
) -> list:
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
    raw_text = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_text, flags=re.MULTILINE).strip()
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
    api_key = st.text_input(
        "GEMINI_API_KEY",
        value=default_key,
        type="password",
        help="Streamlit Secrets またはここにAPIキーを入力してください",
    )

    st.header("表紙・基本情報")
    client_name = st.text_input("顧客名", value="株式会社サンプル御中")
    doc_title = st.text_input("資料タイトル", value="定型業務DX・リードタイム短縮のご提案")
    doc_version = st.text_input("バージョン", value="1.0")
    doc_date = st.text_input("更新日", value=datetime.date.today().strftime("%Y/%m/%d"))

st.subheader("1. 提案メモの入力")
memo_input = st.text_area(
    "伝えたい背景・課題・提案内容・進め方・効果などを自由にメモしてください",
    value=DEFAULT_MEMO,
    height=180,
)

if st.button("🔍 AIで構成案を作成する", type="primary"):
    if not api_key:
        st.error("GEMINI_API_KEY が設定されていません。サイドバーまたは Streamlit Secrets に設定してください。")
    elif not memo_input.strip():
        st.warning("提案メモを入力してください。")
    else:
        with st.spinner("Gemini が提案書構成を作成中..."):
            try:
                generated = generate_slides_with_gemini(
                    api_key=api_key,
                    title=doc_title,
                    client=client_name,
                    version=doc_version,
                    update_date=doc_date,
                    memo=memo_input,
                )
                st.session_state["slides_data"] = generated
                st.success(f"{len(generated)} 枚のスライド構成案を作成しました。下で内容を確認・調整できます。")
            except Exception as e:
                st.error(f"構成生成中にエラーが発生しました: {e}")

if "slides_data" in st.session_state and st.session_state["slides_data"]:
    st.divider()
    st.subheader("2. スライド構成の確認・微調整")

    slides_list = st.session_state["slides_data"]
    for i, s in enumerate(slides_list):
        clean_chap = clean_chapter_title(s.get("chapter", ""))
        with st.expander(
            f"スライド {i+1:02d}：{s.get('icon', '📌')} {clean_chap} — {s.get('main_heading', '')}",
            expanded=(i < 2),
        ):
            c1, c2, c3 = st.columns([2, 1, 0.7])
            with c1:
                s["chapter"] = st.text_input("タイトル", value=clean_chap, key=f"chap_{i}")
            with c2:
                layout_options = ["cards", "steps", "split", "comparison"]
                layout_labels = {
                    "cards": "カード並び",
                    "steps": "ステップ流れ",
                    "split": "2カラム分割",
                    "comparison": "現状→提案対比",
                }
                cur_layout = s.get("layout_type", "cards")
                s["layout_type"] = st.selectbox(
                    "レイアウト",
                    options=layout_options,
                    index=layout_options.index(cur_layout) if cur_layout in layout_options else 0,
                    format_func=lambda x: layout_labels.get(x, x),
                    key=f"lay_{i}",
                )
            with c3:
                s["icon"] = st.text_input("アイコン", value=s.get("icon", "📌"), key=f"ico_{i}")

            s["main_heading"] = st.text_input("見出し", value=s.get("main_heading", ""), key=f"main_{i}")
            s["body"] = st.text_area("本文", value=s.get("body", ""), height=80, key=f"body_{i}")

            cur_items = normalize_items(s)
            item_lines = []
            for it in cur_items:
                line = f"{it['icon']} | {it['title']} | {it['detail']}"
                item_lines.append(line.rstrip(" |"))
            edited_items_txt = st.text_area(
                "項目（1行1項目：「アイコン | 項目名 | 説明」形式で編集可能）",
                value="\n".join(item_lines),
                height=105,
                key=f"items_{i}",
            )
            parsed_items = []
            for raw_l in edited_items_txt.splitlines():
                if not raw_l.strip():
                    continue
                parts = [p.strip() for p in raw_l.split("|")]
                if len(parts) >= 3:
                    parsed_items.append({"icon": parts[0] or "📌", "title": parts[1], "detail": " | ".join(parts[2:])})
                elif len(parts) == 2:
                    parsed_items.append({"icon": "📌", "title": parts[0], "detail": parts[1]})
                else:
                    parsed_items.append({"icon": "📌", "title": parts[0], "detail": ""})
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
