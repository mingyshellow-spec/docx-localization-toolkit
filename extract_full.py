"""
Word (.docx) → 전체 세그먼트 추출 → XLSX 출력
-----------------------------------------------
- 문서 전체 구조 그대로 (헤딩 포함)
- shift+enter(w:br) 기준으로 개별 행 분리
- 잘린 문장(이전 part가 문장부호로 안 끝남)은 다음 part와 합치기
- 빈 part 스킵
- 영문만 있는 행도 포함
- 이미지 단락 → [이미지] 행으로 위치 유지
- TOC 제외
"""

import re, sys, zipfile, html
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

SKIP_STYLES = {'TOC1','TOC2','TOC3','TOCHeading','TableofFigures'}

def is_sentence_end(text):
    """텍스트가 완결된 문장으로 끝나는지 확인"""
    t = text.rstrip()
    if not t:
        return False
    # 한국어 문장 끝
    if re.search(r'[다요함됨임음짐킴]\.?\s*$', t):
        return True
    # 영문/공통 문장부호
    if re.search(r'[.!?)\]】]\s*$', t):
        return True
    # 괄호 닫힘 (왼쪽부터 ...) 패턴)
    if t.endswith(')') or t.endswith(')'):
        return True
    return False

def get_clean_parts(para):
    """
    단락에서 w:br 기준으로 parts 추출 후:
    1. 빈 part 제거
    2. 잘린 문장은 다음 part와 합치기
    → 최종 완결된 세그먼트 리스트 반환
    """
    runs = re.findall(r'<w:r[ >].*?</w:r>', para, re.DOTALL)
    raw_parts = []
    current = []

    for run in runs:
        if '<w:br' in run:
            pre = re.findall(r'<w:t[^>]*>(.*?)</w:t>', run, re.DOTALL)
            current.extend(pre)
            raw_parts.append(html.unescape(''.join(current).strip()))
            current = []
        else:
            current.extend(re.findall(r'<w:t[^>]*>(.*?)</w:t>', run, re.DOTALL))
    if current:
        raw_parts.append(html.unescape(''.join(current).strip()))

    # 빈 part 제거
    raw_parts = [p for p in raw_parts if p]
    if not raw_parts:
        return []

    # 잘린 문장 합치기
    merged = []
    buffer = raw_parts[0]

    for part in raw_parts[1:]:
        if not is_sentence_end(buffer):
            # 이전 버퍼가 문장 미완결 → 공백으로 이어붙이기
            buffer = buffer + ' ' + part
        else:
            merged.append(buffer)
            buffer = part

    merged.append(buffer)
    return merged


def extract_segments(docx_path):
    with zipfile.ZipFile(docx_path, 'r') as z:
        with z.open('word/document.xml') as f:
            content = f.read().decode('utf-8')

    raw_paras = re.findall(r'<w:p[ >].*?</w:p>', content, re.DOTALL)
    results = []
    current_section = ""
    seg_counter = 0

    for para in raw_paras:
        style_m = re.search(r'<w:pStyle w:val="([^"]+)"', para)
        style = style_m.group(1) if style_m else 'Normal'

        if style in SKIP_STYLES:
            continue

        is_heading = bool(re.match(r'[Hh]eading\d*', style))
        has_image = 'w:drawing' in para or 'w:picture' in para

        # 헤딩 처리
        if is_heading:
            texts = re.findall(r'<w:t[^>]*>(.*?)</w:t>', para, re.DOTALL)
            heading = html.unescape(''.join(texts).strip())
            if heading:
                current_section = heading
                seg_counter = 0
                seg_counter += 1
                results.append({
                    'id': f"{current_section}.{seg_counter:03d}",
                    'section': current_section,
                    'style': style,
                    'text': heading,
                    'row_type': 'heading',
                    'has_image': False,
                })
            continue

        # 이미지만 있는 빈 단락
        parts = get_clean_parts(para)
        if not parts:
            if has_image:
                seg_counter += 1
                results.append({
                    'id': f"{current_section}.{seg_counter:03d}",
                    'section': current_section,
                    'style': style,
                    'text': '[이미지]',
                    'row_type': 'image',
                    'has_image': True,
                })
            continue

        # 각 part를 개별 행으로
        for part in parts:
            if not part:
                continue
            seg_counter += 1
            row_type = 'ko' if re.search(r'[가-힣]', part) else 'en'
            results.append({
                'id': f"{current_section}.{seg_counter:03d}",
                'section': current_section,
                'style': style,
                'text': part,
                'row_type': row_type,
                'has_image': has_image,
            })

    return results


def write_xlsx(segments, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Segments"

    thin = Side(style='thin', color='CCCCCC')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ['Segment ID', 'Section', '원문 (KO/EN)', '영어 번역', '타입', '메모']
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = Font(name='Arial', bold=True, color='FFFFFF', size=10)
        cell.fill = PatternFill("solid", fgColor="1F4E79")
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border
    ws.row_dimensions[1].height = 22

    fill_h1    = PatternFill("solid", fgColor="2E5F8A")
    fill_h2    = PatternFill("solid", fgColor="4A7BAF")
    fill_h3    = PatternFill("solid", fgColor="7BA7CE")
    fill_white = PatternFill("solid", fgColor="FFFFFF")
    fill_alt   = PatternFill("solid", fgColor="F5F5F5")
    fill_img   = PatternFill("solid", fgColor="FFF2CC")
    fill_en    = PatternFill("solid", fgColor="EAF3E0")

    data_row = 2
    for idx, seg in enumerate(segments):
        rt    = seg['row_type']
        style = seg.get('style', '')

        if rt == 'heading':
            if '1' in style: row_fill, tf = fill_h1, Font(name='Arial', bold=True, color='FFFFFF', size=11)
            elif '2' in style: row_fill, tf = fill_h2, Font(name='Arial', bold=True, color='FFFFFF', size=10)
            else:              row_fill, tf = fill_h3, Font(name='Arial', bold=True, color='DDEEFF', size=10)
        elif rt == 'image':
            row_fill, tf = fill_img, Font(name='Arial', size=10, color='999999', italic=True)
        elif rt == 'en':
            row_fill, tf = fill_en, Font(name='Arial', size=10, color='2E7D32')
        else:
            row_fill = fill_alt if idx % 2 == 0 else fill_white
            tf = Font(name='Arial', size=10)

        vals = [seg['id'], seg['section'], seg['text'], '', rt, '']
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=data_row, column=c, value=v)
            cell.fill = row_fill
            cell.alignment = Alignment(vertical='top', wrap_text=True)
            cell.border = border
            if c == 3:
                cell.font = tf
            elif c == 1:
                cell.font = Font(name='Arial', size=9,
                                  color='AAAAAA' if rt == 'heading' else '777777')
            elif c == 2:
                cell.font = Font(name='Arial', size=9,
                                  color='CCDDEE' if rt == 'heading' else '1F4E79')
            elif c == 5:
                cell.font = Font(name='Arial', size=9,
                                  color='FFFFFF' if rt == 'heading' else
                                        '999999' if rt == 'image' else
                                        '2E7D32' if rt == 'en' else '888888')
            else:
                cell.font = Font(name='Arial', size=10,
                                  color='FFFFFF' if rt == 'heading' else '000000')
        data_row += 1

    ws.column_dimensions['A'].width = 25
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 60
    ws.column_dimensions['D'].width = 60
    ws.column_dimensions['E'].width = 8
    ws.column_dimensions['F'].width = 18
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = "A1:F1"
    wb.save(output_path)


if __name__ == '__main__':
    docx_path   = sys.argv[1] if len(sys.argv) > 1 else '/mnt/user-data/uploads/QUAXAR_USER_GUIDE_V_4_3__2_.docx'
    output_path = sys.argv[2] if len(sys.argv) > 2 else '/mnt/user-data/outputs/QUAXAR_full_segments.xlsx'

    segments = extract_segments(docx_path)
    ko  = sum(1 for s in segments if s['row_type'] == 'ko')
    en  = sum(1 for s in segments if s['row_type'] == 'en')
    hdg = sum(1 for s in segments if s['row_type'] == 'heading')
    img = sum(1 for s in segments if s['row_type'] == 'image')
    print(f"추출 완료 — 총 {len(segments)}행")
    print(f"  헤딩: {hdg}  |  한글: {ko}  |  영문: {en}  |  이미지: {img}")
    write_xlsx(segments, output_path)
    print(f"저장: {output_path}")
