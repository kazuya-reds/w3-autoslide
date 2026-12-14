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
from pptx.enum.text import MSO_ANCHOR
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
COLOR_ACCENT = RGBColor(0x9F, 0x7D, 0x41)   # #9f7d41（ゴールド・茶系）
COLOR_TEXT = RGBColor(0x33, 0x33, 0x33)     # #333333（文字色）
COLOR_BG_SOFT = RGBColor(0xFA, 0xF8, 0xF5)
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
3. スライド枚数は5〜7枚程度を目安に組み立ててください（表紙は別途生成されるため本文スライドのみ）。
4. "chapter" には先頭に「01 | 」などの番号を付けず、章の名称のみを入れてください（例：「現状の課題」「提案の全体像」「進め方」「期待される効果」）。番号はシステム側で自動付与します。
5. "layout_type" はスライドの内容に合わせて次から選んでください：
   - "split"：左に本文・要点、右に補足ボックスを配置する2カラム構成
   - "cards"：複数のポイントをカード・ブロックに分けて並べる構成
   - "steps"：順番・スケジュール・導入ステップを段階的に示す構成
   - "focus"：核心メッセージと要点をすっきり見せる構成
6. 各スライドは以下のフィールドを持つオブジェクトにしてください：
   - "chapter": string（番号なしの章タイトル、12文字以内目安）
   - "layout_type": "split" | "cards" | "steps" | "focus"
   - "main_heading": string（スライドの核心となる見出し、30文字以内目安）
   - "body": string（簡潔な説明・要点、110文字以内目安、改行\n可）
   - "points": list[string]（2〜4個の短い箇条書き・カード項目・ステップ項目、各35文字以内目安）
   - "sub_heading": string（補足エリアの見出し、16文字以内目安）
   - "sub_body": string（補足エリアの簡潔な内容、85文字以内目安、改行\n可）

JSONスキーマ：
{
  "slides": [
    {
      "chapter": "string",
      "layout_type": "split",
      "main_heading": "string",
      "body": "string",
      "points": ["string", "string"],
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
    """文字列を「英数字・記号の連続」と「それ以外（日本語など）」に分割する"""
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
):
    """テキストフレームを書き換え、英数字はArial・日本語はMeiryoを適用する"""
    if text_frame is None:
        return
    text_frame.word_wrap = True
    text_frame.vertical_anchor = vertical_anchor
    lines = (text or "").split("\n")

    for idx, line in enumerate(lines):
        p = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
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
# スライド複製・不要要素除去・レイアウト描画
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


def sanitize_content_slide(slide, slide_w: float, slide_h: float):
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

        # フッター帯より上にある「見出し横の縦線」を除去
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

            # [[...]] やテンプレートラベルを含む図形は削除して重複・重なりを防ぐ
            if any(tok in normalized for tok in placeholder_tokens) or "[[" in normalized:
                sp = shape._element
                sp.getparent().remove(sp)
                continue

            # 単独の数字ラベル（"00", "01" など）も除去
            if re.fullmatch(r"\d{1,2}", normalized):
                sp = shape._element
                sp.getparent().remove(sp)
                continue


def add_header_number_and_title(slide, page_num: int, chapter_title: str, slide_w: float):
    """番号（36pt・赤）とタイトル（28pt・文字色）を少し下げて配置する"""
    num_str = f"{page_num:02d}"
    clean_title = clean_chapter_title(chapter_title)

    margin_x = Inches(0.75)
    num_w = Inches(0.95)
    gap_x = Inches(0.15)
    title_left = margin_x + num_w + gap_x
    title_w = max(Inches(3.0), slide_w - title_left - Inches(1.45))

    # 番号（36pt / #de0716）— 前回より少し下に配置
    num_box = slide.shapes.add_textbox(margin_x, Inches(0.72), num_w, Inches(0.78))
    write_rich_text_to_frame(
        num_box.text_frame, num_str, size_pt=36, color=COLOR_PRIMARY, bold=True, line_spacing=1.0
    )

    # タイトル（28pt / #333333）— 番号に合わせて少し下に配置
    title_box = slide.shapes.add_textbox(title_left, Inches(0.84), title_w, Inches(0.65))
    title_size = 28 if len(clean_title) <= 18 else 24
    write_rich_text_to_frame(
        title_box.text_frame, clean_title, size_pt=title_size, color=COLOR_TEXT, bold=True, line_spacing=1.05
    )


def render_flexible_body(slide, slide_data: dict, slide_w: float, slide_h: float):
    """茶色の線から間隔を空け、layout_type に応じて見やすく配置する"""
    layout_type = slide_data.get("layout_type", "split")
    main_heading = slide_data.get("main_heading", "")
    body = slide_data.get("body", "")
    points = [str(p).strip() for p in (slide_data.get("points") or []) if str(p).strip()]
    sub_heading = slide_data.get("sub_heading", "")
    sub_body = slide_data.get("sub_body", "")

    margin_x = Inches(0.75)
    usable_w = slide_w - margin_x * 2
    content_bottom = slide_h * 0.81

    # 茶色の水平線の下にしっかり余白を取り、見出しとその下の文字を離す
    h_top = Inches(1.78)
    h_h = Inches(0.52)
    h_box = slide.shapes.add_textbox(margin_x, h_top, usable_w, h_h)
    write_rich_text_to_frame(
        h_box.text_frame, main_heading, size_pt=17, color=COLOR_TEXT, bold=True, line_spacing=1.15
    )

    area_top = h_top + h_h + Inches(0.28)
    area_h = max(Inches(2.2), content_bottom - area_top)

    if layout_type == "cards":
        body_h = Inches(0.72) if body else Inches(0)
        if body:
            b_box = slide.shapes.add_textbox(margin_x, area_top, usable_w, body_h)
            write_rich_text_to_frame(
                b_box.text_frame, body, size_pt=12, color=COLOR_TEXT, bold=False, line_spacing=1.2
            )

        items = points[:3] if points else [sub_body or ""]
        count = max(1, len(items))
        gap = Inches(0.24)
        card_w = (usable_w - gap * (count - 1)) / count
        card_top = area_top + body_h + (Inches(0.18) if body else Inches(0))
        card_h = min(Inches(2.25), max(Inches(1.65), content_bottom - card_top))

        for idx, item_text in enumerate(items):
            left = margin_x + idx * (card_w + gap)
            accent = COLOR_PRIMARY if idx == 0 else COLOR_ACCENT

            card = slide.shapes.add_shape(1, left, card_top, card_w, card_h)
            card.fill.solid()
            card.fill.fore_color.rgb = COLOR_BG_SOFT
            card.line.color.rgb = accent
            card.line.width = Pt(1.25)

            # 上部カラーバー
            bar = slide.shapes.add_shape(1, left, card_top, card_w, Inches(0.1))
            bar.fill.solid()
            bar.fill.fore_color.rgb = accent
            bar.line.fill.background()

            # 番号バッジ + テキスト
            tf = card.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.2)
            tf.margin_right = Inches(0.2)
            tf.margin_top = Inches(0.22)
            tf.margin_bottom = Inches(0.16)
            write_rich_text_to_frame(
                tf, f"0{idx + 1}  {item_text}", size_pt=12, color=COLOR_TEXT, bold=False, line_spacing=1.25
            )

    elif layout_type == "steps":
        left_w = usable_w * 0.36
        right_left = margin_x + left_w + Inches(0.28)
        right_w = max(Inches(3.0), usable_w - left_w - Inches(0.28))

        left_box = slide.shapes.add_textbox(margin_x, area_top, left_w, area_h)
        combined_left = body
        if sub_heading or sub_body:
            extra = f"{sub_heading}：{sub_body}" if (sub_heading and sub_body) else (sub_heading or sub_body)
            combined_left = f"{combined_left}\n\n{extra}".strip()
        write_rich_text_to_frame(
            left_box.text_frame, combined_left, size_pt=12, color=COLOR_TEXT, bold=False, line_spacing=1.25
        )

        step_items = points[:4] if points else [sub_body or body]
        s_count = max(1, len(step_items))
        s_gap = Inches(0.14)
        step_h = (area_h - s_gap * (s_count - 1)) / s_count
        badge_w = Inches(0.55)
        badge_gap = Inches(0.12)
        txt_w = max(Inches(2.0), right_w - badge_w - badge_gap)

        for s_idx, st_text in enumerate(step_items):
            y = area_top + s_idx * (step_h + s_gap)
            badge_color = COLOR_PRIMARY if s_idx % 2 == 0 else COLOR_ACCENT

            badge = slide.shapes.add_shape(1, right_left, y, badge_w, step_h)
            badge.fill.solid()
            badge.fill.fore_color.rgb = badge_color
            badge.line.fill.background()
            write_rich_text_to_frame(
                badge.text_frame,
                f"{s_idx + 1}",
                size_pt=13,
                color=COLOR_WHITE,
                bold=True,
                line_spacing=1.0,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            )

            txt_box = slide.shapes.add_shape(1, right_left + badge_w + badge_gap, y, txt_w, step_h)
            txt_box.fill.solid()
            txt_box.fill.fore_color.rgb = COLOR_BG_SOFT
            txt_box.line.color.rgb = COLOR_LINE
            txt_box.line.width = Pt(1.0)
            tf = txt_box.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.18)
            tf.margin_right = Inches(0.18)
            tf.margin_top = Inches(0.1)
            tf.margin_bottom = Inches(0.1)
            write_rich_text_to_frame(
                tf,
                st_text,
                size_pt=11.5,
                color=COLOR_TEXT,
                bold=False,
                line_spacing=1.2,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            )

    elif layout_type == "focus":
        banner_h = Inches(0.85) if (sub_heading or sub_body) else Inches(0)
        main_h = max(Inches(1.5), area_h - banner_h - (Inches(0.18) if banner_h else Inches(0)))

        bullet_lines = "\n".join(f"・{p}" for p in points) if points else ""
        main_content = f"{body}\n\n{bullet_lines}".strip()
        f_box = slide.shapes.add_textbox(margin_x, area_top, usable_w, main_h)
        write_rich_text_to_frame(
            f_box.text_frame, main_content, size_pt=12.5, color=COLOR_TEXT, bold=False, line_spacing=1.25
        )

        if banner_h > 0:
            banner_top = area_top + main_h + Inches(0.18)
            banner = slide.shapes.add_shape(1, margin_x, banner_top, usable_w, banner_h)
            banner.fill.solid()
            banner.fill.fore_color.rgb = COLOR_BG_SOFT
            banner.line.color.rgb = COLOR_ACCENT
            banner.line.width = Pt(1.5)
            tf = banner.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.22)
            tf.margin_right = Inches(0.22)
            banner_txt = f"{sub_heading}：{sub_body}" if (sub_heading and sub_body) else (sub_heading or sub_body)
            write_rich_text_to_frame(
                tf,
                banner_txt,
                size_pt=11.5,
                color=COLOR_TEXT,
                bold=True,
                line_spacing=1.2,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            )

    else:
        left_w = usable_w * 0.62
        panel_gap = Inches(0.25)
        panel_w = max(Inches(2.5), usable_w - left_w - panel_gap)
        panel_left = margin_x + left_w + panel_gap

        bullet_lines = "\n".join(f"・{p}" for p in points) if points else ""
        left_txt = f"{body}\n\n{bullet_lines}".strip()
        l_box = slide.shapes.add_textbox(margin_x, area_top, left_w, area_h)
        write_rich_text_to_frame(
            l_box.text_frame, left_txt, size_pt=12, color=COLOR_TEXT, bold=False, line_spacing=1.25
        )

        panel = slide.shapes.add_shape(1, panel_left, area_top, panel_w, area_h)
        panel.fill.solid()
        panel.fill.fore_color.rgb = COLOR_BG_SOFT
        panel.line.color.rgb = COLOR_ACCENT
        panel.line.width = Pt(1.25)
        tf = panel.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.2)
        tf.margin_right = Inches(0.2)
        tf.margin_top = Inches(0.2)
        tf.margin_bottom = Inches(0.2)
        panel_txt = f"{sub_heading}\n\n{sub_body}".strip()
        write_rich_text_to_frame(
            tf, panel_txt, size_pt=11.5, color=COLOR_TEXT, bold=False, line_spacing=1.25
        )


def populate_content_slide(slide, slide_data: dict, page_num: int, slide_w: float, slide_h: float):
    """2枚目以降のコンテンツスライドを描画する"""
    sanitize_content_slide(slide, slide_w=slide_w, slide_h=slide_h)
    add_header_number_and_title(
        slide, page_num=page_num, chapter_title=slide_data.get("chapter", ""), slide_w=slide_w
    )
    render_flexible_body(slide, slide_data, slide_w=slide_w, slide_h=slide_h)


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
            f"スライド {i+1:02d}：{clean_chap} — {s.get('main_heading', '')}",
            expanded=(i < 2),
        ):
            c1, c2 = st.columns([2, 1])
            with c1:
                s["chapter"] = st.text_input("タイトル", value=clean_chap, key=f"chap_{i}")
                s["main_heading"] = st.text_input("見出し", value=s.get("main_heading", ""), key=f"main_{i}")
            with c2:
                layout_options = ["split", "cards", "steps", "focus"]
                layout_labels = {
                    "split": "2カラム分割",
                    "cards": "カード並び",
                    "steps": "ステップ・流れ",
                    "focus": "要点＋まとめ帯",
                }
                cur_layout = s.get("layout_type", "split")
                s["layout_type"] = st.selectbox(
                    "レイアウト",
                    options=layout_options,
                    index=layout_options.index(cur_layout) if cur_layout in layout_options else 0,
                    format_func=lambda x: layout_labels.get(x, x),
                    key=f"lay_{i}",
                )

            s["body"] = st.text_area("本文", value=s.get("body", ""), height=90, key=f"body_{i}")

            pts = s.get("points") or []
            pts_text = st.text_area(
                "ポイント・項目（1行1項目）",
                value="\n".join(str(p) for p in pts),
                height=85,
                key=f"pts_{i}",
            )
            s["points"] = [line.strip() for line in pts_text.splitlines() if line.strip()]

            sc1, sc2 = st.columns([1, 2])
            with sc1:
                s["sub_heading"] = st.text_input("補足見出し", value=s.get("sub_heading", ""), key=f"subh_{i}")
            with sc2:
                s["sub_body"] = st.text_area("補足内容", value=s.get("sub_body", ""), height=80, key=f"subb_{i}")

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
