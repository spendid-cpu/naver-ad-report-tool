"""
쇼핑그룹 시트(00.자사몰 ~ 9.기타) writer
구조:
  행2: 타이틀
  행4: 헤더 (캠페인명, 기간, 노출...)
  행5~24: 캠페인 누적 주간(20주)
  행25~26: 전전주/전주 반복
  행27: 증감율
  행30: ■ 그룹별 데이터
  행31: 헤더 (그룹명, 기간, 노출...)
  행32~: 그룹별 23행 블록 반복 (20주 누적+전전주/전주+증감율)
  (이후 전환발생/미발생 검색어 섹션은 별도 처리)
"""
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill('solid', fgColor='002060')
HEADER_FONT = Font(bold=True, color='FFFFFF', size=11)
RATE_FILL   = PatternFill('solid', fgColor='D9E1F2')
RATE_FONT   = Font(bold=True, size=11)
HL_FILL     = PatternFill('solid', fgColor='FFF2CC')
HL_FONT     = Font(bold=True, size=11)
NORMAL_FONT = Font(size=11)

DATA_KEYS = [
    'imp', 'click', 'ctr', 'cpc', 'cost',
    'conv', 'conv_revenue', 'conv_rate', 'conv_cost', 'roas',
    'pur_conv', 'pur_revenue', 'pur_roas',
]

CAMPAIGN_DATA_COL = 4   # D열 (캠페인 섹션: B=캠페인명, C=기간, D~P=지표)
GROUP_DATA_COL    = 4   # D열 (그룹 섹션도 동일 구조)


def _w(ws, r, col, val, font=None, fill=None):
    try:
        cell = ws.cell(r, col)
        cell.value = val
        if font: cell.font = font
        if fill: cell.fill = fill
    except AttributeError:
        pass


def _clear_row(ws, r):
    for col in range(1, 18):
        try:
            ws.cell(r, col).value = None
        except AttributeError:
            pass


def _find_row(ws, marker, start=1, end=2000):
    for r in range(start, end):
        v = ws.cell(r, 2).value
        if v and marker in str(v):
            return r
    return None


def _write_block(ws, data_start, rate_r, weekly_rows, month_yr, month_mo,
                 label=None, write_label=False):
    """
    단일 블록(캠페인 또는 그룹 1개) 업데이트
    data_start: 첫 누적 행, rate_r: 증감율 행(고정)
    구조: C=기간, D~P=지표(13개)
    """
    COL_PERIOD = 3
    COL_DATA   = 4

    # 당월 시작 행 찾기
    month_start = None
    for r in range(data_start, rate_r):
        v = ws.cell(r, COL_PERIOD).value
        if v and str(v).startswith(f'{month_yr}.{month_mo}'):
            month_start = r
            break
    prev_month_end = (month_start - 1) if month_start else (rate_r - 1)

    # 당월 ~ 증감율 클리어
    for r in range(prev_month_end + 1, rate_r + 1):
        _clear_row(ws, r)

    # 신규 데이터 (당월 주간, 시작일 기준)
    new_rows = [r for r in weekly_rows
                if r['period'].split('~')[0].strip().startswith(f'{month_yr}.{month_mo}')]
    new_rows.sort(key=lambda x: x['period'])

    r = prev_month_end + 1
    for i, row_data in enumerate(new_rows):
        if write_label and i == 0 and label and not ws.cell(data_start, 2).value:
            _w(ws, data_start, 2, label, NORMAL_FONT)
        _w(ws, r, COL_PERIOD, row_data['period'], NORMAL_FONT)
        for j, key in enumerate(DATA_KEYS):
            _w(ws, r, COL_DATA + j, row_data.get(key, 0), NORMAL_FONT)
        r += 1

    new_last = r - 1
    if new_last < prev_month_end + 1:
        return

    # 직전주 하이라이트
    for col in range(COL_PERIOD, COL_DATA + len(DATA_KEYS)):
        try:
            ws.cell(new_last, col).font = HL_FONT
            ws.cell(new_last, col).fill = HL_FILL
        except AttributeError:
            pass

    # 증감율 (고정 위치)
    prev_prev_r = new_last - 1 if new_last > prev_month_end + 1 else new_last
    _w(ws, rate_r, 2, '증감율', RATE_FONT, RATE_FILL)
    for i in range(len(DATA_KEYS)):
        col = COL_DATA + i
        L   = get_column_letter(col)
        _w(ws, rate_r, col,
           f'=IFERROR({L}{new_last}/{L}{prev_prev_r}-1,0)',
           RATE_FONT, RATE_FILL)


def find_group_blocks(ws, group_section_start=30):
    """
    그룹별 데이터 섹션에서 각 그룹의 (시작행, 증감율행, 그룹명) 목록 반환
    그룹 블록은 보통 23행 간격(20주+전전주/전주+증감율)이지만
    실제 파일마다 조금씩 다를 수 있어 '증감율' 텍스트를 기준으로 탐색
    """
    header_r = _find_row(ws, '■ 그룹별', group_section_start, group_section_start + 5)
    if header_r is None:
        return []

    data_start = header_r + 2  # 헤더 다음 다음 행 (헤더행 바로 다음이 첫 그룹명행)
    blocks = []
    r = data_start
    max_search = ws.max_row + 1

    while r < max_search:
        label = ws.cell(r, 2).value
        if label is None:
            break
        if '■' in str(label):  # 다음 섹션(전환발생 검색어 등) 도달
            break
        # 이 그룹의 증감율 행 찾기
        rate_r = None
        for rr in range(r, r + 30):
            v = ws.cell(rr, 2).value
            if v and '증감율' in str(v):
                rate_r = rr
                break
            if v and '■' in str(v):
                break
        if rate_r is None:
            break
        blocks.append((r, rate_r, str(label)))
        r = rate_r + 1

    return blocks


def write_group_sheet(wb, sheet_name: str, campaign_rows: list[dict],
                      group_data: dict, report_month: str):
    """
    쇼핑그룹 시트 갱신 (캠페인 섹션 + 그룹별 섹션)

    campaign_rows: [{'period':..., 'imp':..., ...}, ...] — 이 시트의 캠페인 전체 합산 주간
    group_data: {그룹명: [{'period':..., 'imp':..., ...}, ...]}
    """
    ws = wb[sheet_name]
    month_yr, month_mo = report_month.split('.')

    # ── 캠페인 섹션 (행5~27 고정) ───────────────────────────
    rate_r = _find_row(ws, '증감율', 5, 30)
    if rate_r:
        _write_block(ws, 5, rate_r, campaign_rows, month_yr, month_mo)

    # ── 그룹별 섹션 ───────────────────────────────────────────
    blocks = find_group_blocks(ws)
    for data_start, group_rate_r, group_label in blocks:
        # 그룹명 정규화 매칭 (앞 번호 포함/제외 모두 시도)
        rows = group_data.get(group_label)
        if rows is None:
            # 번호 제거 후 매칭 시도 ('1. 과일자석젤' → '과일자석젤')
            stripped = group_label.split('.', 1)[-1].strip() if '.' in group_label else group_label
            for k in group_data:
                k_stripped = k.split('.', 1)[-1].strip() if '.' in k else k
                if k_stripped == stripped:
                    rows = group_data[k]
                    break
        if rows is None:
            continue
        _write_block(ws, data_start, group_rate_r, rows, month_yr, month_mo)
