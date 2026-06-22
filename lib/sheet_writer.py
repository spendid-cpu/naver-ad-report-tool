"""
파워링크 / 쇼핑검색 시트 writer v5 (최종)

전략:
- 행5~(accum_end): 전월까지 누적 주간 → 유지
- (accum_end+1)~: 당월 CSV 주간 4~5개 → 새로 쓰기
- 마지막 2주 반복행(전전주/전주) → 새로 쓰기
- 증감율 행 → 갱신
- 일별 섹션 → 당월 부분 갱신
"""
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
import re

HEADER_FILL = PatternFill('solid', fgColor='002060')
HEADER_FONT = Font(bold=True, color='FFFFFF', size=11)
RATE_FILL   = PatternFill('solid', fgColor='D9E1F2')
RATE_FONT   = Font(bold=True, size=11)
HL_FILL     = PatternFill('solid', fgColor='FFF2CC')
HL_FONT     = Font(bold=True, size=11)
NORMAL_FONT = Font(size=11)
SUM_FILL    = PatternFill('solid', fgColor='E2EFDA')
SUM_FONT    = Font(bold=True, size=11)

COL_PERIOD = 2
COL_START  = 3

DATA_KEYS = [
    'imp', 'click', 'ctr', 'cpc', 'cost',
    'conv', 'conv_revenue', 'conv_rate', 'conv_cost', 'roas',
    'pur_conv', 'pur_revenue', 'pur_roas',
]

SHEET_HEADERS = [
    '노출','클릭수','클릭률','CPC','광고비',
    '총 전환수','총 전환매출액','총 전환율','총 전환당비용','총 광고수익률',
    '구매완료 전환수','구매완료 전환매출액','구매완료 광고수익률',
]


def _w(ws, r, col, val, font=None, fill=None):
    try:
        c = ws.cell(r, col)
        c.value = val
        if font: c.font = font
        if fill: c.fill = fill
    except AttributeError:
        pass  # 병합셀 슬레이브 건너뜀


def _write_data_row(ws, r, period, data, font=None, fill=None):
    _w(ws, r, COL_PERIOD, period, font, fill)
    for i, key in enumerate(DATA_KEYS):
        _w(ws, r, COL_START + i, data.get(key, 0), font, fill)


def _write_rate_row(ws, r, prev_r, curr_r):
    _w(ws, r, COL_PERIOD, '증감율', RATE_FONT, RATE_FILL)
    for i in range(len(DATA_KEYS)):
        col = COL_START + i
        L = get_column_letter(col)
        _w(ws, r, col, f'=IFERROR({L}{curr_r}/{L}{prev_r}-1,0)', RATE_FONT, RATE_FILL)


def _clear_row(ws, r):
    for col in range(1, 18):
        try:
            ws.cell(r, col).value = None
        except AttributeError:
            pass


def _find_row(ws, marker, start=5, end=500):
    for r in range(start, end):
        v = ws.cell(r, 2).value
        if v and marker in str(v):
            return r
    return None


def write_timeseries_sheet(wb, sheet_name, weekly_rows, daily_rows,
                            report_month, advertiser):
    ws = wb[sheet_name]
    ad_type = '파워링크' if sheet_name == '파워링크' else '쇼핑검색'

    ws['B2'].value = f'{report_month}. {advertiser} {ad_type} 광고보고서'

    if not weekly_rows:
        return

    month_yr, month_mo = report_month.split('.')   # '2026', '05'

    # ── 주간 섹션 ─────────────────────────────────────────────
    ACCUM_START = 5

    # 전월까지 누적의 마지막 행 = 당월 데이터 시작 전 행
    # 당월 첫 번째 주 = report_month 포함된 행 (또는 행 전체 없으면 기존 마지막)
    daily_r = _find_row(ws, '일별', ACCUM_START, 100)

    # 기존 행들 중 당월 데이터가 시작되는 행 찾기
    month_start_existing = None
    for r in range(ACCUM_START, daily_r or 60):
        b = ws.cell(r, 2).value
        if b and str(b).startswith(f'{month_yr}.{month_mo}'):
            month_start_existing = r
            break

    # 당월 이전 누적 마지막 행
    if month_start_existing:
        prev_month_end = month_start_existing - 1
    else:
        # 당월 데이터 없으면 증감율 행 바로 위까지가 누적
        rate_r = _find_row(ws, '증감율', ACCUM_START, 60)
        prev_month_end = rate_r - 3 if rate_r else ACCUM_START - 1

    # 당월부터 증감율까지 전부 클리어
    clear_from = prev_month_end + 1
    clear_to   = (daily_r - 1) if daily_r else clear_from + 20
    for r in range(clear_from, clear_to + 1):
        _clear_row(ws, r)

    # 새 당월 주간 쓰기
    r = clear_from
    n = len(weekly_rows)
    for row_data in weekly_rows:
        _write_data_row(ws, r, row_data['period'], row_data, NORMAL_FONT)
        r += 1

    new_accum_end = r - 1

    # 전전주 / 전주 반복 (마지막 2주)
    prev_prev_r = r
    prev_r      = r + 1
    rate_r_new  = r + 2

    if n >= 2:
        _write_data_row(ws, prev_prev_r, weekly_rows[-2]['period'], weekly_rows[-2], NORMAL_FONT)
        _write_data_row(ws, prev_r, weekly_rows[-1]['period'], weekly_rows[-1], HL_FONT, HL_FILL)
    elif n == 1:
        _write_data_row(ws, prev_prev_r, weekly_rows[-1]['period'], weekly_rows[-1], NORMAL_FONT)
        _write_data_row(ws, prev_r, weekly_rows[-1]['period'], weekly_rows[-1], HL_FONT, HL_FILL)

    _write_rate_row(ws, rate_r_new, prev_prev_r, prev_r)

    # ── 일별 섹션 ─────────────────────────────────────────────
    if not daily_rows or not daily_r:
        return

    # 당월 일별 기존 행 찾아 클리어
    existing_daily_month_r = None
    for r in range(daily_r + 1, daily_r + 600):
        b = ws.cell(r, 2).value
        if b and str(b).startswith(f'{month_yr}.{month_mo}'):
            existing_daily_month_r = r
            break

    if existing_daily_month_r:
        # 해당 월 이후 전부 클리어
        for r in range(existing_daily_month_r, daily_r + 600):
            b = ws.cell(r, 2).value
            if b is None and ws.cell(r+1, 2).value is None:
                break
            _clear_row(ws, r)
        write_start = existing_daily_month_r
    else:
        # 기존 일별 마지막 다음
        write_start = daily_r + 1
        for r in range(daily_r + 1, daily_r + 600):
            if ws.cell(r, 2).value is None:
                write_start = r
                break

    r = write_start
    for row_data in daily_rows:
        _write_data_row(ws, r, row_data['period'], row_data, NORMAL_FONT)
        r += 1

    month_data_end = r - 1
    label = f'{month_mo}월 합계'
    _w(ws, r, COL_PERIOD, label, SUM_FONT, SUM_FILL)
    for i in range(len(DATA_KEYS)):
        col = COL_START + i
        L = get_column_letter(col)
        _w(ws, r, col, f'=SUM({L}{write_start}:{L}{month_data_end})', SUM_FONT, SUM_FILL)
