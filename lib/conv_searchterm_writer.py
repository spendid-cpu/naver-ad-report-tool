"""
쇼핑그룹 시트 — ■ 전환발생/미발생 검색어 데이터 섹션 writer

구조:
  ■ 전환발생 검색어 데이터(광고비기준 내림차순)
  2026.05.
  검색어 / 노출 / 클릭수 / 클릭률 / CPC / 광고비 / 전환수 / 전환금액   (8컬럼)
  =COUNTA / =SUM... (합계 수식행)
  데이터행... (전환수>0, 광고비 내림차순)

  ■ 전환 미발생 검색어 데이터(광고비기준 내림차순)
  2026.05.
  검색어 / 노출 / 클릭수 / 클릭률 / CPC / 광고비                      (6컬럼, 전환 없음)
  합계 수식행
  데이터행... (전환수=0, 광고비 내림차순)
"""
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HEADER_FONT = Font(bold=True, size=11)
NORMAL_FONT = Font(size=11)
SUM_FONT    = Font(bold=True, size=11)

COL_KEYWORD = 2  # B
COL_IMP     = 3  # C
COL_CLICK   = 4  # D
COL_CTR     = 5  # E
COL_CPC     = 6  # F
COL_COST    = 7  # G
COL_CONV    = 8  # H (전환발생 섹션만)
COL_REVENUE = 9  # I (전환발생 섹션만)


def _w(ws, r, c, val, font=None):
    try:
        cell = ws.cell(r, c)
        cell.value = val
        if font: cell.font = font
    except AttributeError:
        pass


def _clear_row(ws, r, max_col=10):
    for c in range(1, max_col + 1):
        try:
            ws.cell(r, c).value = None
        except AttributeError:
            pass


def _find_row(ws, marker, start=1, end=2000):
    for r in range(start, end):
        v = ws.cell(r, 2).value
        if v and marker in str(v):
            return r
    return None


def write_conversion_searchterm_sections(wb, sheet_name: str,
                                         group_searchterm_data: dict,
                                         report_month: str):
    """
    그룹별 전환검색어 섹션 갱신

    group_searchterm_data: {그룹명: [{'searchterm':..., 'imp':..., 'click':...,
                                       'ctr':..., 'cpc':..., 'cost':...,
                                       'conv':..., 'conv_revenue':...}, ...]}
                            이미 해당 월(5월) 전체 합산된 검색어별 데이터
    """
    ws = wb[sheet_name]
    month_yr, month_mo = report_month.split('.')
    month_label = f'{month_yr}.{month_mo}.'

    # ── 전환발생 검색어 섹션 ────────────────────────────────
    conv_header_r = _find_row(ws, '전환발생 검색어', 1, ws.max_row + 1)
    if conv_header_r:
        _write_one_section(ws, conv_header_r, group_searchterm_data,
                           month_label, has_conversion=True)

    # ── 전환 미발생 검색어 섹션 ──────────────────────────────
    noconv_header_r = _find_row(ws, '전환 미발생 검색어', 1, ws.max_row + 1)
    if noconv_header_r:
        _write_one_section(ws, noconv_header_r, group_searchterm_data,
                           month_label, has_conversion=False)


def _write_one_section(ws, header_r, group_data, month_label, has_conversion):
    """단일 섹션(전환발생 또는 미발생) 작성 — 그룹별로 이어붙임"""
    # 모든 그룹의 검색어를 합쳐서 전환유무로 필터링
    all_rows = []
    for group_name, rows in group_data.items():
        for r in rows:
            has_conv = (r.get('conv', 0) or 0) > 0
            if has_conv == has_conversion:
                all_rows.append(r)

    # 광고비(cost) 내림차순 정렬
    all_rows.sort(key=lambda x: -(x.get('cost', 0) or 0))

    # 기존 영역 클리어 (헤더 다음 ~ 다음 섹션 또는 시트 끝까지, 넉넉하게)
    clear_end = header_r + 2000
    for r in range(header_r, min(clear_end, ws.max_row + 2000)):
        v = ws.cell(r, 2).value
        if r > header_r + 5 and v is None and ws.cell(r+1, 2).value is None:
            break
        _clear_row(ws, r)

    if not all_rows:
        # 데이터 없음 표기
        _w(ws, header_r, 2, ws.cell(header_r, 2).value, HEADER_FONT)  # 헤더 유지
        label = '* 전환발생 데이터 없음' if has_conversion else '* 전환 미발생 데이터 없음'
        _w(ws, header_r + 1, 2, label, NORMAL_FONT)
        return

    # 헤더 재작성
    _w(ws, header_r, 2, ws.cell(header_r, 2).value or
       ('■ 전환발생 검색어 데이터(광고비기준 내림차순)' if has_conversion
        else '■ 전환 미발생 검색어 데이터(광고비기준 내림차순)'), HEADER_FONT)
    _w(ws, header_r + 1, 2, month_label, NORMAL_FONT)

    col_headers = ['검색어', '노출', '클릭수', '클릭률', 'CPC', '광고비']
    if has_conversion:
        col_headers += ['전환수', '전환금액']
    for i, h in enumerate(col_headers):
        _w(ws, header_r + 2, COL_KEYWORD + i, h, HEADER_FONT)

    data_start = header_r + 4
    data_end   = data_start + len(all_rows) - 1
    sum_row    = header_r + 3

    # 합계 수식행
    _w(ws, sum_row, COL_KEYWORD,
       f'=COUNTA(B{data_start}:B{data_end})', SUM_FONT)
    _w(ws, sum_row, COL_IMP,
       f'=SUM(C{data_start}:C{data_end})', SUM_FONT)
    _w(ws, sum_row, COL_CLICK,
       f'=SUM(D{data_start}:D{data_end})', SUM_FONT)
    _w(ws, sum_row, COL_CTR,
       f'=IFERROR(D{sum_row}/C{sum_row},0)', SUM_FONT)
    _w(ws, sum_row, COL_CPC,
       f'=G{sum_row}/D{sum_row}', SUM_FONT)
    _w(ws, sum_row, COL_COST,
       f'=SUM(G{data_start}:G{data_end})', SUM_FONT)
    if has_conversion:
        _w(ws, sum_row, COL_CONV,
           f'=SUM(H{data_start}:H{data_end})', SUM_FONT)
        _w(ws, sum_row, COL_REVENUE,
           f'=SUM(I{data_start}:I{data_end})', SUM_FONT)

    # 데이터 쓰기
    for i, row_data in enumerate(all_rows):
        r = data_start + i
        _w(ws, r, COL_KEYWORD, row_data.get('searchterm', ''), NORMAL_FONT)
        _w(ws, r, COL_IMP,   row_data.get('imp', 0), NORMAL_FONT)
        _w(ws, r, COL_CLICK, row_data.get('click', 0), NORMAL_FONT)
        _w(ws, r, COL_CTR,   row_data.get('ctr', 0), NORMAL_FONT)
        _w(ws, r, COL_CPC,   row_data.get('cpc', 0), NORMAL_FONT)
        _w(ws, r, COL_COST,  row_data.get('cost', 0), NORMAL_FONT)
        if has_conversion:
            _w(ws, r, COL_CONV,    row_data.get('conv', 0), NORMAL_FONT)
            _w(ws, r, COL_REVENUE, row_data.get('conv_revenue', 0), NORMAL_FONT)
