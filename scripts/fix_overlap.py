#!/usr/bin/env python3
"""
PPTX スライドにおけるテキスト・画像オーバーラップ検出・自動修正ツール。

テキスト形状が隣接する画像と重なる場合にフォントサイズを縮小して修正する。
縦方向（テキスト行が下の画像に重なる）と横方向（テキストが右の画像に食い込む）
の両方のケースを検出する。

Usage:
  # オーバーラップを検出してレポート（XMLは変更しない）
  python fix_overlap.py check <unpacked_dir>

  # フォントサイズ調整でオーバーラップを自動修正
  python fix_overlap.py fix <unpacked_dir>
"""

import re
import sys
from pathlib import Path

EMU_PER_PT = 12700
DEFAULT_LINS = 91440    # 7.2pt
DEFAULT_RINS = 91440    # 7.2pt
LINE_HEIGHT_RATIO = 1.35
MIN_FONT_SCALE = 0.65
OVERLAP_TOLERANCE_EMU = 50800  # 4pt — これ以下の超過は許容する


def char_visual_width(ch: str) -> float:
    cp = ord(ch)
    if (0x4E00 <= cp <= 0x9FFF or 0x3040 <= cp <= 0x309F or
            0x30A0 <= cp <= 0x30FF or 0xFF00 <= cp <= 0xFFEF or
            0x3000 <= cp <= 0x303F or 0xAC00 <= cp <= 0xD7AF or
            0x3400 <= cp <= 0x4DBF):
        return 1.0
    elif ch == ' ':
        return 0.25
    return 0.55


def visual_length(text: str) -> float:
    return sum(char_visual_width(c) for c in text)


def parse_xfrm(xml: str) -> dict | None:
    m = re.search(
        r'<a:xfrm(?:[^>]*)>\s*<a:off x="(\d+)" y="(\d+)"/>\s*<a:ext cx="(\d+)" cy="(\d+)"/>',
        xml, re.DOTALL
    )
    if m:
        return dict(x=int(m.group(1)), y=int(m.group(2)),
                    cx=int(m.group(3)), cy=int(m.group(4)))
    return None


def load_layout_xfrm(slide_xml_path: Path) -> dict[str, dict]:
    """スライドのレイアウトから ph_type/idx → xfrm のマッピングを返す。"""
    rels_path = slide_xml_path.parent / '_rels' / (slide_xml_path.name + '.rels')
    if not rels_path.exists():
        return {}

    rels = rels_path.read_text(encoding='utf-8')
    m = re.search(r'Type="[^"]*slideLayout[^"]*"\s+Target="([^"]+)"', rels)
    if not m:
        return {}

    layout_path = (slide_xml_path.parent / m.group(1)).resolve()
    if not layout_path.exists():
        return {}

    layout_xml = layout_path.read_text(encoding='utf-8')
    result: dict[str, dict] = {}

    for sp_xml in re.findall(r'<p:sp\b[^>]*>.*?</p:sp>', layout_xml, re.DOTALL):
        ph_m = re.search(r'<p:ph\s([^/]*)/?>', sp_xml)
        if not ph_m:
            continue
        ph_attrs = ph_m.group(1)
        tm = re.search(r'\btype="([^"]+)"', ph_attrs)
        im = re.search(r'\bidx="([^"]+)"', ph_attrs)
        ph_type = tm.group(1) if tm else 'body'
        ph_idx = im.group(1) if im else None

        sppr_m = re.search(r'<p:spPr\b[^>]*>(.*?)</p:spPr>', sp_xml, re.DOTALL)
        if not sppr_m:
            continue
        xfrm = parse_xfrm(sppr_m.group(1))
        if xfrm is None or (xfrm['cx'] == 0 and xfrm['cy'] == 0):
            continue

        key = f"{ph_type}|{ph_idx}" if ph_idx else ph_type
        result[key] = xfrm

    return result


def extract_images(slide_xml: str) -> list[dict]:
    images = []
    for pic_xml in re.findall(r'<p:pic\b[^>]*>.*?</p:pic>', slide_xml, re.DOTALL):
        sppr_m = re.search(r'<p:spPr\b[^>]*>(.*?)</p:spPr>', pic_xml, re.DOTALL)
        if sppr_m:
            xfrm = parse_xfrm(sppr_m.group(1))
            if xfrm:
                images.append(xfrm)
    return images


def extract_text_shapes(slide_xml: str, layout_xfrm: dict) -> list[dict]:
    shapes = []

    for sp_xml in re.findall(r'<p:sp\b[^>]*>.*?</p:sp>', slide_xml, re.DOTALL):
        if '<p:txBody>' not in sp_xml:
            continue

        id_m = re.search(r'<p:cNvPr\s[^>]*id="(\d+)"[^>]*name="([^"]*)"', sp_xml)
        sh_id = id_m.group(1) if id_m else "?"
        sh_name = id_m.group(2) if id_m else "?"

        ph_m = re.search(r'<p:ph\s([^/]*)/?>', sp_xml)
        ph_type = ph_idx = None
        if ph_m:
            tm = re.search(r'\btype="([^"]+)"', ph_m.group(1))
            im = re.search(r'\bidx="([^"]+)"', ph_m.group(1))
            ph_type = tm.group(1) if tm else 'body'
            ph_idx = im.group(1) if im else None

        # 位置: spPr の xfrm 優先、なければレイアウト継承
        sppr_m = re.search(r'<p:spPr\b[^>]*>(.*?)</p:spPr>', sp_xml, re.DOTALL)
        xfrm = None
        if sppr_m:
            xfrm = parse_xfrm(sppr_m.group(1))

        if (xfrm is None or xfrm['cx'] == 0) and ph_type is not None:
            key = f"{ph_type}|{ph_idx}" if ph_idx else ph_type
            xfrm = layout_xfrm.get(key) or layout_xfrm.get(ph_type)

        if xfrm is None or xfrm['cx'] == 0:
            continue

        txb_m = re.search(r'<p:txBody>.*?</p:txBody>', sp_xml, re.DOTALL)
        txb = txb_m.group() if txb_m else ''

        autofit = ('spAutoFit' if '<a:spAutoFit' in txb else
                   'normAutofit' if '<a:normAutofit' in txb else
                   'noAutofit')

        bpr_m = re.search(r'<a:bodyPr([^>]*)>', txb)
        lins = DEFAULT_LINS
        rins = DEFAULT_RINS
        if bpr_m:
            lm = re.search(r'\blIns="(\d+)"', bpr_m.group(1))
            rm = re.search(r'\brIns="(\d+)"', bpr_m.group(1))
            if lm:
                lins = int(lm.group(1))
            if rm:
                rins = int(rm.group(1))

        paragraphs = []
        for p_xml in re.findall(r'<a:p\b[^>]*>.*?</a:p>', txb, re.DOTALL):
            ppr_m = re.search(r'<a:pPr([^>]*)>', p_xml)
            marl = 0
            if ppr_m:
                ml = re.search(r'\bmarL="(\d+)"', ppr_m.group(1))
                if ml:
                    marl = int(ml.group(1))

            runs = []
            for r_xml in re.findall(r'<a:r\b[^>]*>.*?</a:r>', p_xml, re.DOTALL):
                sz_m = re.search(r'<a:rPr[^>]*\bsz="(\d+)"', r_xml)
                t_m = re.search(r'<a:t[^>]*>(.*?)</a:t>', r_xml, re.DOTALL)
                if t_m and t_m.group(1).strip():
                    sz = int(sz_m.group(1)) if sz_m else 1800
                    runs.append({'sz': sz, 'text': t_m.group(1)})

            if runs:
                paragraphs.append({'runs': runs, 'marl': marl})

        if paragraphs:
            shapes.append({
                'id': sh_id, 'name': sh_name,
                'x': xfrm['x'], 'y': xfrm['y'],
                'cx': xfrm['cx'], 'cy': xfrm['cy'],
                'autofit': autofit,
                'lins': lins, 'rins': rins,
                'paragraphs': paragraphs,
                'sp_xml': sp_xml,
            })

    return shapes


def rect_overlap_x(ax: int, acx: int, bx: int, bcx: int) -> bool:
    return ax < bx + bcx and ax + acx > bx


def compute_constraints(shape: dict, images: list[dict]) -> dict:
    """
    画像の位置を考慮してテキスト形状の有効な幅・高さ制約を計算する。

    2パスで計算：
      Pass 1: 横方向制約（画像が体の中に右から食い込む）
      Pass 2: 縦方向制約（画像が下にある）—Pass 1 で絞り込んだ幅を使う
    """
    sx, sy, scx, scy = shape['x'], shape['y'], shape['cx'], shape['cy']
    lins, rins = shape['lins'], shape['rins']

    # Pass 1: 横方向制約
    # 画像左端がテキストコンテンツ領域内に明確に入っている場合のみ適用
    # (lIns+rIns より大きい距離 = テキスト開始位置よりも右)
    effective_right = sx + scx
    # lIns+rIns だけだと ~14pt と小さすぎるため、ボディ幅の10% を下限にする
    # また、ボディ高さの30%未満しか縦に重ならない画像は横幅制約の対象外とする
    # （上部のロゴなど一部にしかかからない画像による誤検出防止）
    horiz_threshold = sx + max(lins + rins, scx // 10)
    for img in images:
        ix, iy, icx, icy = img['x'], img['y'], img['cx'], img['cy']
        if horiz_threshold < ix < sx + scx:
            overlap_h = min(iy + icy, sy + scy) - max(iy, sy)
            if overlap_h > scy * 0.3:
                effective_right = min(effective_right, ix)

    # Pass 2: 縦方向制約
    # Pass 1 で絞り込んだ幅のコンテンツ領域（lIns/rIns 除外）内を横切る画像のみ対象
    text_content_left = sx + lins
    text_content_right = max(effective_right - rins, text_content_left + 1)
    text_content_width = text_content_right - text_content_left

    available_bottom = sy + scy
    for img in images:
        ix, iy, icx, icy = img['x'], img['y'], img['cx'], img['cy']
        if iy > sy and rect_overlap_x(text_content_left, text_content_width, ix, icx):
            available_bottom = min(available_bottom, iy)

    effective_width = max(effective_right - sx - lins - rins, 0)
    available_height = available_bottom - sy
    constrained = (effective_right < sx + scx or available_bottom < sy + scy)

    return {
        'effective_width_emu': effective_width,
        'available_height_emu': available_height,
        'constrained': constrained,
    }


def compute_required_height(paragraphs: list[dict], effective_width_emu: int) -> float:
    """段落リストが指定幅に収まるときの推定高さ（EMU）を返す。"""
    ew_pt = effective_width_emu / EMU_PER_PT
    total_pt = 0.0

    for para in paragraphs:
        marl_pt = para['marl'] / EMU_PER_PT
        avail_pt = max(ew_pt - marl_pt, 1.0)

        # 段落内テキストを連結し最大フォントサイズで計算（保守的）
        para_text = "".join(r['text'] for r in para['runs'])
        max_sz_pt = max(r['sz'] for r in para['runs']) / 100.0
        if max_sz_pt <= 0 or not para_text.strip():
            continue

        vl = visual_length(para_text)
        chars_per_line = avail_pt / max_sz_pt if avail_pt > 0 else 1.0
        lines = max(1.0, vl / chars_per_line) if chars_per_line > 0 else 1.0
        total_pt += lines * max_sz_pt * LINE_HEIGHT_RATIO

    return total_pt * EMU_PER_PT


def snap_sz(sz: int) -> int:
    """フォントサイズを整数ポイント（100の倍数）に丸める。"""
    return (sz // 100) * 100


def _should_skip(shape: dict, constraints: dict) -> bool:
    """
    修正をスキップすべき形状かどうかを判定する。

    - spAutoFit: ボックスが自動拡張するので制約不要
    - normAutofit + 画像制約なし: PowerPoint が自動縮小するので不要
    """
    if shape['autofit'] == 'spAutoFit':
        return True
    # normAutofit で画像による縦制約がない（available_height >= body_cy）場合は
    # PowerPoint の自動縮小に任せる
    if (shape['autofit'] == 'normAutofit' and
            constraints['available_height_emu'] + OVERLAP_TOLERANCE_EMU >= shape['cy']):
        return True
    return False


def analyze_slide(slide_xml_path: Path) -> list[dict]:
    """
    スライドのオーバーラップを分析し、問題のある形状のリストを返す。
    各エントリ: {shape, constraints, required, scale}
    """
    content = slide_xml_path.read_text(encoding='utf-8')
    layout_xfrm = load_layout_xfrm(slide_xml_path)
    images = extract_images(content)

    if not images:
        return []

    shapes = extract_text_shapes(content, layout_xfrm)
    issues = []

    for shape in shapes:
        constraints = compute_constraints(shape, images)

        if _should_skip(shape, constraints):
            continue

        if not constraints['constrained']:
            continue

        ew = constraints['effective_width_emu']
        ah = constraints['available_height_emu']

        if ew <= 0 or ah <= 0:
            continue

        required = compute_required_height(shape['paragraphs'], ew)

        if required <= ah + OVERLAP_TOLERANCE_EMU:
            continue

        scale = max(ah / required, MIN_FONT_SCALE)

        issues.append({
            'shape': shape,
            'constraints': constraints,
            'required_emu': required,
            'available_emu': ah,
            'scale': scale,
        })

    return issues


def fix_overlaps_in_slide(slide_xml_path: Path) -> tuple[bool, list[str]]:
    """スライドXMLのオーバーラップを検出・修正する。"""
    issues = analyze_slide(slide_xml_path)
    if not issues:
        return False, []

    content = slide_xml_path.read_text(encoding='utf-8')
    modified = content
    msgs = []

    for issue in issues:
        shape = issue['shape']
        scale = issue['scale']
        req_pt = issue['required_emu'] / EMU_PER_PT
        av_pt = issue['available_emu'] / EMU_PER_PT

        msg = (f"  shape {shape['id']} ({shape['name']}): "
               f"縮小率 {scale:.0%}  "
               f"(必要高さ {req_pt:.0f}pt > 利用可能 {av_pt:.0f}pt)")
        msgs.append(msg)

        old_sp = shape['sp_xml']
        new_sp = old_sp
        for para in shape['paragraphs']:
            for run in para['runs']:
                old_sz = run['sz']
                new_sz = snap_sz(max(int(old_sz * scale), int(old_sz * MIN_FONT_SCALE)))
                if new_sz != old_sz:
                    new_sp = new_sp.replace(f'sz="{old_sz}"', f'sz="{new_sz}"', 1)

        if new_sp != old_sp:
            modified = modified.replace(old_sp, new_sp, 1)

    if modified != content:
        slide_xml_path.write_text(modified, encoding='utf-8')
        return True, msgs

    return False, msgs


def cmd_check(unpacked_dir: str) -> None:
    slides_dir = Path(unpacked_dir) / "ppt" / "slides"
    total = 0

    for slide_path in sorted(slides_dir.glob("slide*.xml")):
        issues = analyze_slide(slide_path)
        if issues:
            print(f"\n{slide_path.name}:")
            for issue in issues:
                s = issue['shape']
                r = issue['required_emu'] / EMU_PER_PT
                a = issue['available_emu'] / EMU_PER_PT
                print(f"  shape {s['id']} ({s['name']}): "
                      f"必要高さ {r:.0f}pt > 利用可能 {a:.0f}pt "
                      f"→ {issue['scale']:.0%} 縮小が必要")
            total += len(issues)

    if total == 0:
        print("オーバーラップなし: 問題は検出されませんでした。")
    else:
        print(f"\n合計 {total} 件のオーバーラップが検出されました。")
        print("修正するには: python fix_overlap.py fix <unpacked_dir>")


def cmd_fix(unpacked_dir: str) -> None:
    slides_dir = Path(unpacked_dir) / "ppt" / "slides"
    total = 0

    for slide_path in sorted(slides_dir.glob("slide*.xml")):
        changed, msgs = fix_overlaps_in_slide(slide_path)
        if msgs:
            print(f"\n{slide_path.name}:")
            for msg in msgs:
                print(msg)
            total += len(msgs)

    if total == 0:
        print("修正不要: オーバーラップは検出されませんでした。")
    else:
        print(f"\n合計 {total} 件のオーバーラップを修正しました。")


def main() -> None:
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    command = sys.argv[1]
    unpacked_dir = sys.argv[2]

    if command == 'check':
        cmd_check(unpacked_dir)
    elif command == 'fix':
        cmd_fix(unpacked_dir)
    else:
        print(f"不明なコマンド: {command}")
        sys.exit(1)


if __name__ == '__main__':
    main()
