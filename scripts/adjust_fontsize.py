#!/usr/bin/env python3
"""
PPTX スライドXMLのテキスト抽出・翻訳適用・フォントサイズ自動調整ツール。

Usage:
  # スライドからテキストフレーム情報を抽出（翻訳前）
  python adjust_fontsize.py extract unpacked/ppt/slides/slide1.xml

  # 全スライドのテキストをJSONとして出力（翻訳データ準備）
  python adjust_fontsize.py extract-all unpacked/

  # 翻訳済みJSONを元にテキストを置換し、フォントサイズを調整してXMLを更新
  python adjust_fontsize.py adjust unpacked/ppt/slides/slide1.xml translations.json

  # 全スライドを一括処理
  python adjust_fontsize.py adjust-all unpacked/ translations.json
"""

import json
import re
import sys
from pathlib import Path


# 文字の視覚的な幅係数（フォントサイズに対する比率）
def char_visual_width(ch: str) -> float:
    """文字の視覚的な幅係数を返す（フォントサイズ1ptあたり）。"""
    cp = ord(ch)
    # CJK統合漢字、ひらがな、カタカナ、全角記号
    if (0x4E00 <= cp <= 0x9FFF or   # CJK統合漢字
        0x3040 <= cp <= 0x309F or   # ひらがな
        0x30A0 <= cp <= 0x30FF or   # カタカナ
        0xFF00 <= cp <= 0xFFEF or   # 全角英数
        0x3000 <= cp <= 0x303F or   # CJK記号・句読点
        0xAC00 <= cp <= 0xD7AF or   # ハングル
        0x3400 <= cp <= 0x4DBF):    # CJK拡張A
        return 1.0
    elif ch == ' ':
        return 0.25
    else:
        return 0.55  # 欧文（平均的な幅）


def visual_length(text: str) -> float:
    """テキストの視覚的な長さを返す（フォントサイズ1pt換算）。"""
    return sum(char_visual_width(c) for c in text)


def extract_text_frames(xml_path: Path) -> list[dict]:
    """
    スライドXMLからテキストフレーム情報を抽出する。

    Returns:
        [
          {
            "shape_id": "2",
            "shape_name": "Title 1",
            "box_width_emu": 8229600,
            "box_height_emu": 1143000,
            "autofit": "normAutofit" | "spAutoFit" | "noAutofit",
            "paragraphs": [
              {
                "runs": [
                  {
                    "sz": 2400,      # 百分の一ポイント
                    "text": "Hello",
                    "bold": true
                  }
                ]
              }
            ],
            "full_text": "Hello"
          }
        ]
    """
    content = xml_path.read_text(encoding="utf-8")
    frames = []

    # <p:sp> ブロックを抽出
    sp_pattern = re.compile(r'<p:sp\b[^>]*>.*?</p:sp>', re.DOTALL)
    for sp_match in sp_pattern.finditer(content):
        sp_xml = sp_match.group()

        # txBodyがあるものだけ処理
        if '<p:txBody>' not in sp_xml:
            continue

        # Shape ID と名前
        nvsp_id = re.search(r'<p:cNvPr\s[^>]*id="(\d+)"[^>]*name="([^"]*)"', sp_xml)
        shape_id = nvsp_id.group(1) if nvsp_id else "?"
        shape_name = nvsp_id.group(2) if nvsp_id else "?"

        # ボックスサイズ（EMU）
        ext_match = re.search(r'<a:ext\s+cx="(\d+)"\s+cy="(\d+)"', sp_xml)
        box_width = int(ext_match.group(1)) if ext_match else 0
        box_height = int(ext_match.group(2)) if ext_match else 0

        # autofit 設定
        if '<a:spAutoFit' in sp_xml:
            autofit = "spAutoFit"
        elif '<a:normAutofit' in sp_xml:
            autofit = "normAutofit"
        else:
            autofit = "noAutofit"

        # テキストフレーム（<p:txBody>）を抽出
        txbody_match = re.search(r'<p:txBody>.*?</p:txBody>', sp_xml, re.DOTALL)
        if not txbody_match:
            continue
        txbody_xml = txbody_match.group()

        # 段落（<a:p>）を抽出
        paragraphs = []
        all_texts = []
        para_pattern = re.compile(r'<a:p\b[^>]*>.*?</a:p>', re.DOTALL)
        for para_match in para_pattern.finditer(txbody_xml):
            para_xml = para_match.group()
            runs = []
            # テキストラン（<a:r>）を抽出
            run_pattern = re.compile(r'<a:r\b[^>]*>.*?</a:r>', re.DOTALL)
            for run_match in run_pattern.finditer(para_xml):
                run_xml = run_match.group()
                # フォントサイズ
                sz_match = re.search(r'<a:rPr[^>]+\bsz="(\d+)"', run_xml)
                sz = int(sz_match.group(1)) if sz_match else 1800
                # 太字
                bold = bool(re.search(r'<a:rPr[^>]+\bb="1"', run_xml))
                # テキスト
                t_match = re.search(r'<a:t[^>]*>(.*?)</a:t>', run_xml, re.DOTALL)
                text = t_match.group(1) if t_match else ""
                # XMLエンティティをデコード
                text = (text.replace('&amp;', '&').replace('&lt;', '<')
                            .replace('&gt;', '>').replace('&quot;', '"')
                            .replace('&#x201C;', '"').replace('&#x201D;', '"')
                            .replace('&#x2018;', "'").replace('&#x2019;', "'"))
                if text:
                    runs.append({"sz": sz, "text": text, "bold": bold})
                    all_texts.append(text)
            if runs:
                paragraphs.append({"runs": runs})

        full_text = "\n".join(
            " ".join(r["text"] for r in p["runs"])
            for p in paragraphs
        )

        if paragraphs:
            frames.append({
                "shape_id": shape_id,
                "shape_name": shape_name,
                "box_width_emu": box_width,
                "box_height_emu": box_height,
                "autofit": autofit,
                "paragraphs": paragraphs,
                "full_text": full_text,
            })

    return frames


def calculate_scale_factor(
    original_text: str,
    translated_text: str,
    box_width_emu: int,
    box_height_emu: int,
    font_size_pt: float,
) -> float:
    """
    翻訳後テキストが元のテキストボックスに収まるよう、
    フォントサイズのスケール係数を計算する。

    Returns:
        1.0 以下のスケール係数（縮小が必要な場合）、
        縮小不要なら 1.0 を返す。
    """
    EMU_PER_PT = 12700
    box_width_pt = box_width_emu / EMU_PER_PT
    box_height_pt = box_height_emu / EMU_PER_PT

    if box_width_pt <= 0 or box_height_pt <= 0:
        return 1.0

    def estimate_lines(text: str, sz_pt: float) -> float:
        """テキストが指定幅に何行必要か推定する。"""
        if sz_pt <= 0:
            return 1.0
        # 1行あたりの文字数（視覚幅ベース）
        chars_per_line = box_width_pt / sz_pt
        lines = 0
        for para in text.split("\n"):
            para_width = visual_length(para)
            lines += max(1.0, para_width / chars_per_line)
        return max(1.0, lines)

    LINE_HEIGHT_RATIO = 1.3  # 行間係数

    orig_lines = estimate_lines(original_text, font_size_pt)
    orig_height_needed = orig_lines * font_size_pt * LINE_HEIGHT_RATIO

    # 元テキストが収まるなら、翻訳後も同じ高さ制約を使う
    available_height = max(orig_height_needed, box_height_pt)

    trans_lines = estimate_lines(translated_text, font_size_pt)
    trans_height_needed = trans_lines * font_size_pt * LINE_HEIGHT_RATIO

    if trans_height_needed <= available_height:
        return 1.0

    # 必要な縮小率を計算（高さベース）
    scale = available_height / trans_height_needed
    # 最小65%まで（それ以下は可読性を損なう）
    return max(scale, 0.65)


def _replace_para_text(para_xml: str, new_text: str, scale: float, runs: list[dict]) -> str:
    """
    段落XMLのrunを翻訳テキストに置き換え、フォントサイズを調整する。

    OOXML仕様に従い、<a:r> は <a:endParaRPr> の前に挿入する。
    """
    # 最初のrunからrPrを取得（書式を引き継ぐ）
    first_run_match = re.search(r'<a:r\b[^>]*>.*?</a:r>', para_xml, re.DOTALL)
    if not first_run_match:
        return para_xml
    first_run = first_run_match.group()
    rpr_match = re.search(r'(<a:rPr\b[^>]*/?>(?:.*?</a:rPr>)?)', first_run, re.DOTALL)
    rpr = rpr_match.group(1) if rpr_match else ""

    # フォントサイズを縮小する場合はrPrのsz属性を更新
    if scale < 0.98 and rpr and runs:
        for run in runs:
            new_sz = max(int(run["sz"] * scale), int(run["sz"] * 0.65))
            rpr = rpr.replace(f'sz="{run["sz"]}"', f'sz="{new_sz}"', 1)

    escaped = new_text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    new_run = (
        f'<a:r>{rpr}<a:t xml:space="preserve">{escaped}</a:t></a:r>'
        if rpr else
        f'<a:r><a:t xml:space="preserve">{escaped}</a:t></a:r>'
    )

    # 既存の全runを削除
    result = re.sub(r'<a:r\b[^>]*>.*?</a:r>', '', para_xml, flags=re.DOTALL)

    # <a:endParaRPr>の前に挿入（なければ</a:p>の前）— OOXML仕様の正しい順序
    if '<a:endParaRPr' in result:
        result = re.sub(r'(<a:endParaRPr)', new_run + r'\1', result, count=1)
    else:
        result = result.replace('</a:p>', new_run + '</a:p>', 1)

    return result


def adjust_slide_xml(slide_xml_path: Path, translations: dict[str, str]) -> None:
    """
    スライドXMLのテキストを翻訳済みテキストに置き換え、
    必要に応じてフォントサイズを調整する。

    translations: {"shape_id|paragraph_index": "翻訳済みテキスト", ...}

    処理の流れ:
    1. テキスト置換: 各段落のrunを翻訳テキストで置き換える
       - 複数runは1つにまとめ、最初のrunの書式(rPr)を引き継ぐ
       - <a:r> は <a:endParaRPr> の前に挿入（OOXML仕様）
    2. フォントサイズ調整: 翻訳後テキストがはみ出す場合に縮小
    """
    frames = extract_text_frames(slide_xml_path)
    content = slide_xml_path.read_text(encoding="utf-8")

    # (shape_id, para_idx) -> (frame, para) のルックアップ
    frame_para_lookup: dict[tuple[str, int], tuple[dict, dict]] = {}
    for frame in frames:
        for para_idx, para in enumerate(frame["paragraphs"]):
            frame_para_lookup[(frame["shape_id"], para_idx)] = (frame, para)

    # --- パス1: テキスト置換 ---
    sp_pattern = re.compile(r'(<p:sp\b[^>]*>.*?</p:sp>)', re.DOTALL)

    def replace_sp(m: re.Match) -> str:
        sp_xml = m.group(1)
        if '<p:txBody>' not in sp_xml:
            return sp_xml
        nvsp_id = re.search(r'<p:cNvPr\s[^>]*id="(\d+)"', sp_xml)
        if not nvsp_id:
            return sp_xml
        shape_id = nvsp_id.group(1)

        para_pattern = re.compile(r'(<a:p\b[^>]*>.*?</a:p>)', re.DOTALL)
        para_run_idx = 0  # runsがある段落のみカウント（extract_text_framesと同じ）

        def replace_para(pm: re.Match) -> str:
            nonlocal para_run_idx
            para_xml = pm.group(1)
            if not re.search(r'<a:r\b', para_xml):
                return para_xml  # 空段落はスキップ・インデックスも増やさない

            key = f"{shape_id}|{para_run_idx}"
            para_run_idx += 1

            if key not in translations:
                return para_xml

            new_text = translations[key]
            if not new_text.strip():
                return para_xml

            fp = frame_para_lookup.get((shape_id, para_run_idx - 1))
            if fp:
                frame, para = fp
                autofit = frame["autofit"]
                orig_text = " ".join(r["text"] for r in para["runs"])
                font_size_pt = max((r["sz"] for r in para["runs"]), default=1800) / 100.0
                if autofit != "spAutoFit":
                    scale = calculate_scale_factor(
                        original_text=orig_text,
                        translated_text=new_text,
                        box_width_emu=frame["box_width_emu"],
                        box_height_emu=frame["box_height_emu"],
                        font_size_pt=font_size_pt,
                    )
                    if scale < 0.98:
                        print(
                            f"  Shape {shape_id} para {para_run_idx - 1}: "
                            f"フォントサイズを {scale:.0%} に縮小",
                            file=sys.stderr,
                        )
                else:
                    scale = 1.0
                runs = para["runs"]
            else:
                scale = 1.0
                runs = []

            return _replace_para_text(para_xml, new_text, scale, runs)

        return para_pattern.sub(replace_para, sp_xml)

    content = sp_pattern.sub(replace_sp, content)

    slide_xml_path.write_text(content, encoding="utf-8")
    print(f"更新: {slide_xml_path}", file=sys.stderr)


def cmd_extract(xml_path_str: str) -> None:
    """スライドXMLからテキストフレーム情報をJSON出力。"""
    path = Path(xml_path_str)
    frames = extract_text_frames(path)
    output = {"file": str(path), "frames": []}
    for frame in frames:
        frame_out = {
            "shape_id": frame["shape_id"],
            "shape_name": frame["shape_name"],
            "autofit": frame["autofit"],
            "box_width_emu": frame["box_width_emu"],
            "box_height_emu": frame["box_height_emu"],
            "texts": {},
        }
        for para_idx, para in enumerate(frame["paragraphs"]):
            key = f"{frame['shape_id']}|{para_idx}"
            text = " ".join(r["text"] for r in para["runs"])
            frame_out["texts"][key] = text
        output["frames"].append(frame_out)
    print(json.dumps(output, ensure_ascii=False, indent=2))


def cmd_extract_all(unpacked_dir: str) -> None:
    """
    アンパックされたPPTXディレクトリの全スライドからテキストを抽出。
    翻訳用JSONを出力する。
    """
    slides_dir = Path(unpacked_dir) / "ppt" / "slides"
    if not slides_dir.exists():
        print(f"エラー: {slides_dir} が見つかりません", file=sys.stderr)
        sys.exit(1)

    all_texts = {}  # key -> original_text
    slide_files = sorted(slides_dir.glob("slide*.xml"))

    for slide_path in slide_files:
        frames = extract_text_frames(slide_path)
        for frame in frames:
            for para_idx, para in enumerate(frame["paragraphs"]):
                key = f"{slide_path.name}::{frame['shape_id']}|{para_idx}"
                text = " ".join(r["text"] for r in para["runs"])
                if text.strip():
                    all_texts[key] = text

    output = {
        "_instructions": "各keyのvalue（原文）を翻訳したテキストに置き換えてください。keyは変更しないでください。",
        "translations": all_texts,
    }
    print(json.dumps(output, ensure_ascii=False, indent=2))


def cmd_adjust(slide_xml_str: str, translations_json_str: str) -> None:
    """翻訳済みJSONを元にスライドXMLを更新。"""
    slide_path = Path(slide_xml_str)
    translations_path = Path(translations_json_str)

    with open(translations_path, encoding="utf-8") as f:
        data = json.load(f)

    # キーから slide ファイル名部分を除去
    slide_name = slide_path.name
    translations = {}
    raw = data.get("translations", data)
    for key, text in raw.items():
        if "::" in key:
            parts = key.split("::", 1)
            if parts[0] == slide_name:
                translations[parts[1]] = text
        else:
            translations[key] = text

    adjust_slide_xml(slide_path, translations)


def cmd_adjust_all(unpacked_dir: str, translations_json_str: str) -> None:
    """全スライドを一括調整。"""
    slides_dir = Path(unpacked_dir) / "ppt" / "slides"
    translations_path = Path(translations_json_str)

    with open(translations_path, encoding="utf-8") as f:
        data = json.load(f)
    raw = data.get("translations", data)

    for slide_path in sorted(slides_dir.glob("slide*.xml")):
        slide_name = slide_path.name
        translations = {}
        for key, text in raw.items():
            if "::" in key:
                parts = key.split("::", 1)
                if parts[0] == slide_name:
                    translations[parts[1]] = text
            else:
                translations[key] = text
        if translations:
            adjust_slide_xml(slide_path, translations)


def main() -> None:
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    command = sys.argv[1]

    if command == "extract":
        cmd_extract(sys.argv[2])
    elif command == "extract-all":
        cmd_extract_all(sys.argv[2])
    elif command == "adjust":
        if len(sys.argv) < 4:
            print("Usage: adjust_fontsize.py adjust <slide.xml> <translations.json>")
            sys.exit(1)
        cmd_adjust(sys.argv[2], sys.argv[3])
    elif command == "adjust-all":
        if len(sys.argv) < 4:
            print("Usage: adjust_fontsize.py adjust-all <unpacked_dir/> <translations.json>")
            sys.exit(1)
        cmd_adjust_all(sys.argv[2], sys.argv[3])
    else:
        print(f"不明なコマンド: {command}")
        sys.exit(1)


if __name__ == "__main__":
    main()
