"""
성별 / 연령별 섹션 writer
일별 CSV → 주간 합산 → 요약 시트 성별/연령별 블록 업데이트
"""
import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta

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

# 합산 가능한 지표 (클릭률/CPC/전환율/전환당비용/수익률은 재계산)
SUM_KEYS = ['imp', 'click', 'cost', 'conv', 'conv_revenue',
            'pur_conv', 'pur_revenue']
CALC_KEYS = {'ctr', 'cpc', 'conv_rate', 'conv_cost', 'roas', 'pur_roas'}


def _safe_write(ws, r, c, val, font=None, fill=None):
    try:
        cell = ws.cell(r, c)
        cell.value = val
        if font: cell.font = font
        if fill: cell.fill = fill
    except AttributeError:
        pass


def _recalc_derived(row: dict) -> dict:
    """합산 후 파생 지표 재계산"""
    imp   = row.get('imp', 0) or 0
    click = row.get('click', 0) or 0
    cost  = row.get('cost', 0) or 0
    conv  = row.get('conv', 0) or 0
    conv_rev  = row.get('conv_revenue', 0) or 0
    pur_rev   = row.get('pur_revenue', 0) or 0

    row['ctr']       = round(click / imp * 100, 2)   if imp   else 0
    row['cpc']       = round(cost  / click, 0)        if click else 0
    row['conv_rate'] = round(conv  / click * 100, 2)  if click else 0
    row['conv_cost'] = round(cost  / conv,  0)         if conv  else 0
    row['roas']      = round(conv_rev  / cost * 100, 2) if cost else 0
    row['pur_roas']  = round(pur_rev   / cost * 100, 2) if cost else 0
    return row


def _date_to_week_period(date_str: str) -> str:
    """
    '2026.05.04.' → '2026.05.04~2026.05.10'
    날짜가 속한 주의 월요일~일요일 기간 반환
    """
    d = date_str.rstrip('.')
    dt = datetime.strptime(d, '%Y.%m.%d')
    # 월요일 기준 주
    monday = dt - timedelta(days=dt.weekday())
    sunday = monday + timedelta(days=6)
    return f"{monday.strftime('%Y.%m.%d')}~{sunday.strftime('%Y.%m.%d')}"


def aggregate_by_week(daily_rows: list[dict], dim_key: str) -> dict:
    """
    일별 데이터 → 주간 합산
    반환: {dim_value: {period: {key: value}}}
    예: {'여성': {'2026.05.04~2026.05.10': {'imp': 12345, ...}}}
    """
    result = {}
    for row in daily_rows:
        dim   = row.get(dim_key, '')
        date  = row.get('date', row.get('period', ''))
        period = _date_to_week_period(str(date))

        if dim not in result:
            result[dim] = {}
        if period not in result[dim]:
            result[dim][period] = {k: 0 for k in DATA_KEYS}

        for k in SUM_KEYS:
            result[dim][period][k] = (result[dim][period].get(k, 0) or 0) + (row.get(k, 0) or 0)

    # 파생 지표 재계산
    for dim in result:
        for period in result[dim]:
            result[dim][period] = _recalc_derived(result[dim][period])

    return result


def _write_block(ws, block_start, rate_r, dim_label,
                 week_data: dict, month_yr: str, month_mo: str):
    """
    단일 블록 업데이트 (성별 또는 연령대 1개)
    block_start: 첫 데이터 행, rate_r: 증감율 행(고정)
    week_data: {period: {key: value}}
    """
    COL_PERIOD = 3
    COL_DATA   = 4

    # 당월 시작 행
    month_start = None
    for r in range(block_start, rate_r):
        v = ws.cell(r, COL_PERIOD).value
        if v and str(v).startswith(f'{month_yr}.{month_mo}'):
            month_start = r
            break
    prev_month_end = (month_start - 1) if month_start else (rate_r - 1)

    # 당월 ~ 증감율 클리어
    for r in range(prev_month_end + 1, rate_r + 1):
        for col in range(1, 18):
            try:
                ws.cell(r, col).value = None
            except AttributeError:
                pass

    # 당월 주간만 (시작일 기준)
    r = prev_month_end + 1
    for period, data in sorted(week_data.items()):
        start_date = period.split('~')[0].strip()
        if not start_date.startswith(f'{month_yr}.{month_mo}'):
            continue

        _safe_write(ws, r, COL_PERIOD, period, NORMAL_FONT)
        for j, key in enumerate(DATA_KEYS):
            _safe_write(ws, r, COL_DATA + j, data.get(key, 0), NORMAL_FONT)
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

    # 증감율
    prev_prev_r = new_last - 1 if new_last > prev_month_end + 1 else new_last
    _safe_write(ws, rate_r, 2, '증감율', RATE_FONT, RATE_FILL)
    for i in range(len(DATA_KEYS)):
        col = COL_DATA + i
        L   = get_column_letter(col)
        _safe_write(ws, rate_r, col,
                    f'=IFERROR({L}{new_last}/{L}{prev_prev_r}-1,0)',
                    RATE_FONT, RATE_FILL)


# ─────────────────────────────────────────────────────────────
# 성별 섹션
# ─────────────────────────────────────────────────────────────
GENDER_BLOCKS = {
    '여성':    (400, 422),
    '남성':    (423, 445),
    '알 수 없음': (446, 468),
    '알수없음':  (446, 468),  # 혹시 띄어쓰기 차이
}

def write_section_gender(ws, gender_daily_rows: list[dict], report_month: str):
    """
    성별 데이터 섹션 업데이트
    gender_daily_rows: csv_parser로 로드한 일별 데이터
                       각 행에 'gender' 키 필요
    """
    month_yr, month_mo = report_month.split('.')

    # 주간 합산
    agg = aggregate_by_week(gender_daily_rows, 'gender')

    for gender_label, (block_start, rate_r) in [
        ('여성',     (400, 422)),
        ('남성',     (423, 445)),
        ('알 수 없음', (446, 468)),
    ]:
        week_data = agg.get(gender_label, {})
        if not week_data:
            # '알수없음' 표기 차이 대응
            week_data = agg.get(gender_label.replace(' ', ''), {})
        _write_block(ws, block_start, rate_r, gender_label,
                     week_data, month_yr, month_mo)


# ─────────────────────────────────────────────────────────────
# 연령별 섹션
# ─────────────────────────────────────────────────────────────
AGE_LABELS = [
    '14세 미만', '14세 ~ 18세', '19세 ~ 24세', '25세 ~ 29세',
    '30세 ~ 34세', '35세 ~ 39세', '40세 ~ 44세', '45세 ~ 49세',
    '50세 ~ 54세', '55세 ~ 59세', '60세 ~ 99세', '알 수 없음',
]

def write_section_age(ws, age_daily_rows: list[dict], report_month: str):
    """
    연령별 데이터 섹션 업데이트
    age_daily_rows: 각 행에 'age' 키 필요
    """
    month_yr, month_mo = report_month.split('.')

    # 주간 합산
    agg = aggregate_by_week(age_daily_rows, 'age')

    # 각 연령대 블록 위치 (행473부터 23행 간격)
    block_start = 473
    for age_label in AGE_LABELS:
        rate_r     = block_start + 22
        week_data  = agg.get(age_label, {})
        _write_block(ws, block_start, rate_r, age_label,
                     week_data, month_yr, month_mo)
        block_start += 23
