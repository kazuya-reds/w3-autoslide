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
from pptx.util import Inches, Pt

# ==========================================
# 基本設定（カラー・フォント・テンプレート）
# ==========================================
st.set_page_config(
    page_title="W3 AutoSlide v2（提案書ジェネレーター）",
    page_icon="📊",
    layout="wide",
)

TEMPLATE_PATH = "資料作成テンプレート_A4横_2.pptx"
GEMINI_MODEL = "gemini-3.5-flash-lite"

COLOR_PRIMARY = RGBColor(0xDE, 0x07, 0x16)  # #de0716
COLOR_ACCENT = RGBColor(0x9F, 0x7D, 0x41)   # #9f7d41
COLOR_TEXT = RGBColor(0x33, 0x33, 0x33)     # #333333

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
3. スライド枚数は5〜7枚程度を目安に、提案の流れ（表紙は別途生成されるため本文スライドとして：背景・課題、提案の全体像・解決策、具体的な進め方・効果、次のステップなど）を組み立ててください。
4. 各スライドは以下のフィールドを持つオブジェクトにしてください：
   - "chapter": 章タイトル（短く明確に。例：「01 | 現状の課題」「02 | 提案内容」「03 | 導入ステップ」「04 | 期待される効果」）
   - "main_heading": 主要項目（スライドの核心となるメッセージ・見出し）
   - "body": 本文（2〜4行程度の簡潔な説明・要点。改行\n可）
   - "sub_heading": 補助項目（補足枠の見出し。例：「ポイント」「進め方の目安」「留意点」）
   - "sub_body": 補助項目の本文（補助枠の簡潔な内容。改行\n可）
   - "accent_mode": "primary" または "accent"（強調色の使い分け。基本は交互や要所に応じて指定）

JSONスキーマ：
{
  "slides": [
    {
      "chapter": "string",
      "main_heading": "string",
      "body": "string",
      "sub_heading": "string",
      "sub_body": "string",
      "accent_mode": "primary"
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


def wrap_cover_title(title: str, max_line_len: int = 16) -> str:
    """表紙タイトルを読みやすい区切りで自動改行する（既存改行は尊重）"""
    if not title:
        return ""
    if "\n" in title:
        return title

    text = title.strip()
    if len(text) <= max_line_len:
        return text

    # 句読点・記号・助詞の後ろなど自然な区切り位置を探す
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
            # 後半がさらに長すぎる場合はもう一段だけ改行
            if len(tail) > max_line_len + 4:
                tail = wrap_cover_title(tail, max_line_len=max_line_len)
            return f"{head}\n{tail}"

    # 区切り記号がない場合は max_line_len 付近で分割
    split_at = min(len(text), max_line_len)
    head = text[:split_at]
    tail = text[split_at:]
    return f"{head}\n{tail}" if tail else head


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
):
    """テキストフレームを書き換え、英数字はArial・日本語はMeiryoを適用する"""
    if text_frame is None:
        return
    text_frame.word_wrap = True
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

            # 改行（\n）を含む場合は段落を分割して描画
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
# スライド複製・PPTX生成ロジック
# ==========================================
def clone_slide_preserving_layout(prs: Presentation, source_slide):
    """元のスライドレイアウトと図形・背景を保持して複製し、末尾に追加する"""
    new_slide = prs.slides.add_slide(source_slide.slide_layout)

    # レイアウト由来のプレースホルダー図形を一旦整理し、source_slideの図形ツリーを複製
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
    formatted_title = wrap_cover_title(title, max_line_len=16)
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


def populate_content_slide(slide, slide_data: dict, page_num: int):
    """2枚目以降（コンテンツ枠）にAI生成内容を流し込む（タイトル・ページ数位置は維持）"""
    accent_color = COLOR_ACCENT if slide_data.get("accent_mode") == "accent" else COLOR_PRIMARY

    chapter = slide_data.get("chapter", "")
    main_heading = slide_data.get("main_heading", "")
    body = slide_data.get("body", "")
    sub_heading = slide_data.get("sub_heading", "")
    sub_body = slide_data.get("sub_body", "")

    page_str = f"{page_num:02d}"
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        raw = shape.text_frame.text or ""
        if "[[ページ番号]]" in raw:
            replace_placeholder_in_shape(
                shape,
                {"[[ページ番号]]": page_str},
                default_size_pt=11,
                default_color=COLOR_ACCENT,
                default_bold=True,
            )
        elif raw.strip() in ("00", "##", "PAGE"):
            write_rich_text_to_frame(shape.text_frame, page_str, size_pt=11, color=COLOR_ACCENT, bold=True)

    placeholder_map = {
        "[[章タイトル]]": (chapter, 12, accent_color, True),
        "[[主要項目]]": (main_heading, 18, COLOR_TEXT, True),
        "[[本文]]": (body, 12.5, COLOR_TEXT, False),
        "[[補助項目]]": (sub_heading, 13, accent_color, True),
        "[[補助項目の本文]]": (sub_body, 11.5, COLOR_TEXT, False),
    }

    matched_placeholders = set()
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        raw = shape.text_frame.text or ""
        for ph, (val, sz, col, bld) in placeholder_map.items():
            if ph in raw:
                write_rich_text_to_frame(shape.text_frame, val, size_pt=sz, color=col, bold=bld)
                matched_placeholders.add(ph)

    missing = [ph for ph in placeholder_map if ph not in matched_placeholders]
    if missing:
        fallback_positions = {
            "[[章タイトル]]": (Inches(0.6), Inches(0.35), Inches(10.0), Inches(0.45)),
            "[[主要項目]]": (Inches(0.6), Inches(1.0), Inches(10.5), Inches(0.6)),
            "[[本文]]": (Inches(0.6), Inches(1.75), Inches(6.5), Inches(4.5)),
            "[[補助項目]]": (Inches(7.4), Inches(1.75), Inches(3.7), Inches(0.5)),
            "[[補助項目の本文]]": (Inches(7.4), Inches(2.35), Inches(3.7), Inches(3.8)),
        }
        for ph in missing:
            left, top, width, height = fallback_positions[ph]
            val, sz, col, bld = placeholder_map[ph]
            tb = slide.shapes.add_textbox(left, top, width, height)
            write_rich_text_to_frame(tb.text_frame, val, size_pt=sz, color=col, bold=bld)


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

    # 1枚目＝表紙用、2枚目＝コンテンツ用ひな形
    cover_slide = prs.slides[0]
    content_template_slide = prs.slides[1] if len(prs.slides) >= 2 else prs.slides[0]

    # 表紙（1枚目）のみ更新
    populate_cover_slide(cover_slide, title, client, version, update_date)

    # コンテンツスライド（2枚目以降）は content_template_slide を複製して作成
    for idx, s_data in enumerate(slides_data, start=1):
        new_slide = clone_slide_preserving_layout(prs, content_template_slide)
        populate_content_slide(new_slide, s_data, page_num=idx)

    # テンプレートの2枚目（コンテンツひな形そのもの）が先頭側に残っている場合は削除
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
            temperature=0.4,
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
st.title("📊 W3 AutoSlide v2 — 提案書ジェネレーター")
st.caption("ベースフォーマット（タイトル・ページ数位置固定）× #de0716 / #9f7d41 / #333333 × Meiryo / Arial")

with st.sidebar:
    st.header("🔑 API設定")
    default_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    api_key = st.text_input(
        "GEMINI_API_KEY",
        value=default_key,
        type="password",
        help="Streamlit Secrets またはここにAPIキーを入力してください",
    )

    st.header("📄 表紙・基本情報")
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
        with st.expander(
            f"スライド {i+1:02d}：{s.get('chapter', '')} — {s.get('main_heading', '')}",
            expanded=(i < 2),
        ):
            c1, c2 = st.columns([2, 1])
            with c1:
                s["chapter"] = st.text_input("章タイトル", value=s.get("chapter", ""), key=f"chap_{i}")
                s["main_heading"] = st.text_input("主要項目", value=s.get("main_heading", ""), key=f"main_{i}")
            with c2:
                s["accent_mode"] = st.selectbox(
                    "強調カラー",
                    options=["primary", "accent"],
                    index=0 if s.get("accent_mode", "primary") == "primary" else 1,
                    format_func=lambda x: "赤（#de0716）" if x == "primary" else "ゴールド（#9f7d41）",
                    key=f"acc_{i}",
                )

            s["body"] = st.text_area("本文", value=s.get("body", ""), height=90, key=f"body_{i}")

            sc1, sc2 = st.columns([1, 2])
            with sc1:
                s["sub_heading"] = st.text_input("補助項目", value=s.get("sub_heading", ""), key=f"subh_{i}")
            with sc2:
                s["sub_body"] = st.text_area("補助項目の本文", value=s.get("sub_body", ""), height=80, key=f"subb_{i}")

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
