"""
요약 시트 writer

섹션별 컬럼 배치:
  기간별/일자별:         B=기간,  C~O=지표(13개)
  캠페인유형별/PC/MO 등: B=유형명, C=기간, D~P=지표(13개)
"""
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
import re

RATE_FILL   = PatternFill('solid', fgColor='D9E1F2')
RATE_FONT   = Font(bold=True, size=11)
HL_FILL     = PatternFill('solid', fgColor='FFF2CC')
HL_FONT     = Font(bold=True, size=11)
NORMAL_FONT = Font(size=11)
SUM_FILL    = PatternFill('solid', fgColor='E2EFDA')
SUM_FONT    = Font(bold=True, size=11)

# 지표 키 순서 (13개) — 모든 섹션 공통
DATA_KEYS = [
    'imp', 'click', 'ctr', 'cpc', 'cost',
    'conv', 'conv_revenue', 'conv_rate', 'conv_cost', 'roas',
    'pur_conv', 'pur_revenue', 'pur_roas',
]


def _w(ws, r, col, val, font=None, fill=None):
    try:
        c = ws.cell(r, col)
        c.value = val
        if font: c.font = font
        if fill: c.fill = fill
    except AttributeError:
        pass  # 병합셀 슬레이브 건너뜀


def _write_data_row_1col(ws, r, period, data, font=None, fill=None):
    """기간별/일자별용: B=기간, C~O=지표"""
    _w(ws, r, 2, period, font, fill)
    for i, key in enumerate(DATA_KEYS):
        _w(ws, r, 3 + i, data.get(key, 0), font, fill)


def _write_data_row_2col(ws, r, label, period, data, font=None, fill=None):
    """캠페인유형별/PC/MO/성별/연령별용: B=레이블, C=기간, D~P=지표"""
    _w(ws, r, 2, label, font, fill)
    _w(ws, r, 3, period, font, fill)
    for i, key in enumerate(DATA_KEYS):
        _w(ws, r, 4 + i, data.get(key, 0), font, fill)


def _write_rate_row_1col(ws, r, prev_r, curr_r):
    """기간별용 증감율"""
    _w(ws, r, 2, '증감율', RATE_FONT, RATE_FILL)
    for i in range(len(DATA_KEYS)):
        col = 3 + i
        L = get_column_letter(col)
        _w(ws, r, col, f'=IFERROR({L}{curr_r}/{L}{prev_r}-1,0)', RATE_FONT, RATE_FILL)


def _write_rate_row_2col(ws, r, prev_r, curr_r):
    """캠페인유형별/PC/MO용 증감율"""
    _w(ws, r, 2, '증감율', RATE_FONT, RATE_FILL)
    for i in range(len(DATA_KEYS)):
        col = 4 + i
        L = get_column_letter(col)
        _w(ws, r, col, f'=IFERROR({L}{curr_r}/{L}{prev_r}-1,0)', RATE_FONT, RATE_FILL)


def _clear_row(ws, r):
    for col in range(1, 18):
        try:
            ws.cell(r, col).value = None
        except AttributeError:
            pass  # 병합셀 슬레이브 셀 건너뜀

def _find_row(ws, marker, start=5, end=750):
    for r in range(start, end):
        v = ws.cell(r, 2).value
        if v and marker in str(v):
            return r
    return None


def _find_month_start(ws, month_prefix, col_period, start, end):
    """당월 데이터 시작 행 찾기"""
    for r in range(start, end):
        v = ws.cell(r, col_period).value
        if v and str(v).startswith(month_prefix):
            return r
    return None


def _get_prev_month_end(ws, month_prefix, col_period, accum_start, stop):
    """전월까지 누적 마지막 행 (당월 데이터 시작 전 행)"""
    month_start = _find_month_start(ws, month_prefix, col_period, accum_start, stop)
    if month_start:
        return month_start - 1
    # 당월 없으면 증감율 행 위
    rate_r = _find_row(ws, '증감율', accum_start, stop)
    return (rate_r - 3) if rate_r else accum_start - 1


# ─────────────────────────────────────────────────────────────
# 섹션 1: 기간별 실적 (합산 주간)
# ─────────────────────────────────────────────────────────────
def write_section_weekly_total(ws, weekly_pl, weekly_sc, report_month):
    """
    ■ 기간별 실적 요약
    파워링크 + 쇼핑검색 합산 주간 시계열
    구조: B=기간, C~O=지표
    데이터 시작: 행7 (행6=헤더)
    """
    ACCUM_START = 7
    month_yr, month_mo = report_month.split('.')

    # 파워링크+쇼핑검색 합산
    pl_map = {r['period']: r for r in weekly_pl}
    sc_map = {r['period']: r for r in weekly_sc}
    all_periods = sorted(set(list(pl_map.keys()) + list(sc_map.keys())))

    combined = []
    for p in all_periods:
        pl = pl_map.get(p, {})
        sc = sc_map.get(p, {})
        row = {'period': p}
        for key in DATA_KEYS:
            row[key] = (pl.get(key, 0) or 0) + (sc.get(key, 0) or 0)
        combined.append(row)

    # 전월까지 누적 끝 파악
    rate_r  = _find_row(ws, '증감율', ACCUM_START, 32)
    daily_section = _find_row(ws, '■ 일자별', 30, 40)

    prev_month_end = _get_prev_month_end(ws, f'{month_yr}.{month_mo}', 2, ACCUM_START, 32)

    # 당월 이후 클리어
    clear_from = prev_month_end + 1
    for r in range(clear_from, (daily_section or 35)):
        _clear_row(ws, r)

    # 신규 데이터만 (당월)
    new_rows = [r for r in combined if r['period'].startswith(f'{month_yr}.{month_mo}')
                or _period_in_month(r['period'], month_yr, month_mo)]

    r = clear_from
    for row_data in new_rows:
        _write_data_row_1col(ws, r, row_data['period'], row_data, NORMAL_FONT)
        r += 1

    new_last = r - 1
    if new_last < clear_from:
        return

    # 전전주/전주 → 증감율
    prev_prev_r = new_last - 1 if new_last > clear_from else new_last
    prev_r      = new_last
    rate_new    = new_last + 1

    if new_last > clear_from:
        for col in range(2, 16):
            ws.cell(prev_r, col).font = HL_FONT
            ws.cell(prev_r, col).fill = HL_FILL

    _write_rate_row_1col(ws, rate_new, prev_prev_r, prev_r)


# ─────────────────────────────────────────────────────────────
# 섹션 2: 일자별 실적 (월별 + 일별)
# ─────────────────────────────────────────────────────────────
def write_section_daily_total(ws, daily_pl, daily_sc, report_month):
    """
    ■ 일자별 실적 요약
    파워링크 + 쇼핑검색 합산 일별
    월별 블록(행48~64) + 일별 블록(행65~)
    """
    month_yr, month_mo = report_month.split('.')
    month_prefix = f'{month_yr}.{month_mo}'

    # 합산
    pl_map = {r['period']: r for r in daily_pl}
    sc_map = {r['period']: r for r in daily_sc}
    all_dates = sorted(set(list(pl_map.keys()) + list(sc_map.keys())))

    combined = []
    for d in all_dates:
        pl = pl_map.get(d, {})
        sc = sc_map.get(d, {})
        row = {'period': d}
        for key in DATA_KEYS:
            row[key] = (pl.get(key, 0) or 0) + (sc.get(key, 0) or 0)
        combined.append(row)

    # ── 월별 블록 갱신 (최근 6개월 슬라이딩 윈도우, 매번 새로 그림) ──
    monthly_header_r = _find_row(ws, '월별', 40, 70)
    daily_header_r   = _find_row(ws, ' 일별', 40, 200)

    if monthly_header_r and daily_header_r:
        # 1) 6개월 라벨 계산 (당월 포함 과거 6개월)
        y, m = int(month_yr), int(month_mo)
        month_labels = []
        for i in range(5, -1, -1):
            mm = m - i
            yy = y
            while mm <= 0:
                mm += 12
                yy -= 1
            month_labels.append(f'{yy}.{mm:02d}.')

        # 2) 일별 섹션에 이미 누적된 데이터를 먼저 시트에서 읽음 (과거 달 포함)
        #    아직 일별 데이터가 안 쓰여진 상태이므로, 여기서는 "기존 시트의 일별 섹션"만 읽는다
        #    (당월 일별은 아래에서 별도로 합쳐줌)
        existing_daily = {}
        r = daily_header_r + 1
        while True:
            v = ws.cell(r, 2).value
            if v is None:
                if ws.cell(r + 1, 2).value is None:
                    break
                r += 1
                continue
            v_str = str(v)
            if '합계' not in v_str and '~' not in v_str and '■' not in v_str:
                row_vals = {}
                for j, key in enumerate(DATA_KEYS):
                    row_vals[key] = ws.cell(r, 3 + j).value or 0
                existing_daily[v_str] = row_vals
            r += 1
            if r > daily_header_r + 3000:
                break

        # 3) 당월 CSV(combined)로 당월 일자 갱신/추가 (기존 값 덮어씀)
        for row in combined:
            existing_daily[row['period']] = {k: row.get(k, 0) for k in DATA_KEYS}

        # 4) 월별 라벨 기준으로 합산
        month_totals = {}
        for label in month_labels:
            rows = [v for k, v in existing_daily.items() if k.startswith(label)]
            totals = {key: sum(r.get(key, 0) for r in rows) for key in DATA_KEYS}
            month_totals[label] = totals

        # 5) 기존 월별 블록(헤더 다음 ~ 일별 헤더 전) 전부 클리어
        for r in range(monthly_header_r + 1, daily_header_r):
            _clear_row(ws, r)

        # 6) 6개 행 새로 쓰기
        for i, label in enumerate(month_labels):
            r = monthly_header_r + 1 + i
            totals = month_totals[label]
            _w(ws, r, 2, label, NORMAL_FONT)
            for j, key in enumerate(DATA_KEYS):
                _w(ws, r, 3 + j, totals[key], NORMAL_FONT)

    # ── 일별 블록 갱신 ────────────────────────────────────────
    daily_r = _find_row(ws, ' 일별', 60, 80)
    if not daily_r:
        return

    # 당월 기존 행 찾기
    existing_month_r = None
    for r in range(daily_r + 1, daily_r + 600):
        b = ws.cell(r, 2).value
        if b and str(b).startswith(month_prefix):
            existing_month_r = r
            break

    if existing_month_r:
        for r in range(existing_month_r, daily_r + 600):
            _clear_row(ws, r)
            if ws.cell(r+1, 2).value is None and ws.cell(r+2, 2).value is None:
                break
        write_start = existing_month_r
    else:
        write_start = daily_r + 1
        for r in range(daily_r + 1, daily_r + 600):
            if ws.cell(r, 2).value is None:
                write_start = r
                break

    r = write_start
    month_rows = [row for row in combined if str(row['period']).startswith(month_prefix)]
    for row_data in month_rows:
        _write_data_row_1col(ws, r, row_data['period'], row_data, NORMAL_FONT)
        r += 1

    month_end = r - 1
    # 월 합계
    label = f'{month_mo}월 합계'
    _w(ws, r, 2, label, SUM_FONT, SUM_FILL)
    for i in range(len(DATA_KEYS)):
        col = 3 + i
        L = get_column_letter(col)
        _w(ws, r, col, f'=SUM({L}{write_start}:{L}{month_end})', SUM_FONT, SUM_FILL)

    # ── 차트 범위 자동 갱신 (일별 데이터 끝까지 맞춤, 합계행 제외) ──
    _update_chart_range(ws, daily_r, daily_r + 1, month_end)


def _update_chart_range(ws, daily_header_r, data_start_row, data_end_row):
    """
    일별 섹션 차트의 데이터 범위를 실제 데이터 끝(월합계 행 직전)까지 갱신.
    '합계' 행들은 제외하고 순수 일자 데이터만 범위에 포함되도록
    참조 문자열의 시작/끝 행 번호만 교체한다.
    """
    if not hasattr(ws, '_charts') or not ws._charts:
        return

    for chart in ws._charts:
        for s in chart.series:
            if s.val and s.val.numRef and s.val.numRef.f:
                old_f = s.val.numRef.f
                try:
                    sheet_part, range_part = old_f.split('!')
                    col_letter = range_part.split('$')[1]
                    s.val.numRef.f = f'{sheet_part}!${col_letter}${data_start_row}:${col_letter}${data_end_row}'
                except Exception:
                    pass
            if s.cat:
                cat_ref = s.cat.strRef or s.cat.numRef
                if cat_ref and cat_ref.f:
                    old_f = cat_ref.f
                    try:
                        sheet_part, range_part = old_f.split('!')
                        col_letter = range_part.split('$')[1]
                        cat_ref.f = f'{sheet_part}!${col_letter}${data_start_row}:${col_letter}${data_end_row}'
                    except Exception:
                        pass



# ─────────────────────────────────────────────────────────────
# 섹션 3: 캠페인유형별 실적 (파워링크 / 쇼핑검색 블록)
# ─────────────────────────────────────────────────────────────
def write_section_by_campaign_type(ws, weekly_pl, weekly_sc, report_month):
    """
    ■ 캠페인유형별 실적 요약
    B=유형, C=기간, D~P=지표
    파워링크 블록(행253~275) / 쇼핑검색 블록(행276~298)
    """
    month_yr, month_mo = report_month.split('.')

    blocks = [
        ('파워링크', weekly_pl, 253),
        ('쇼핑검색', weekly_sc, 276),
    ]

    for type_name, weekly_rows, block_start in blocks:
        _write_type_block_2col(
            ws, block_start, type_name, 'C', weekly_rows,
            report_month, month_yr, month_mo
        )


# ─────────────────────────────────────────────────────────────
# 섹션 4: 캠페인유형별 PC/MO
# ─────────────────────────────────────────────────────────────
def write_section_pc_mo(ws, pcmo_rows, report_month):
    """
    ■ 캠페인유형별 PC/MO 실적 요약
    각 블록: 데이터시작행 ~ 증감율행(rate_r) 고정
    """
    month_yr, month_mo = report_month.split('.')

    def get_rows(campaign, media):
        return [r for r in pcmo_rows
                if r.get('campaign_type') == campaign and r.get('media') == media]

    # (캠페인, 매체, 데이터시작행, 증감율행)
    blocks = [
        ('파워링크', 'PC',     303, 325),
        ('파워링크', '모바일', 326, 348),
        ('쇼핑검색', 'PC',     350, 372),
        ('쇼핑검색', '모바일', 373, 395),
    ]

    for campaign, media, data_start, rate_r in blocks:
        rows = get_rows(campaign, media)
        _write_pcmo_block(ws, data_start, rate_r, rows, month_yr, month_mo)


def _write_pcmo_block(ws, data_start, rate_r, weekly_rows, month_yr, month_mo):
    """PC/MO 단일 블록 writer — C=기간, D~P=지표"""
    COL_PERIOD = 3
    COL_DATA   = 4

    month_start = None
    for r in range(data_start, rate_r):
        v = ws.cell(r, COL_PERIOD).value
        if v and str(v).startswith(f'{month_yr}.{month_mo}'):
            month_start = r
            break
    prev_month_end = (month_start - 1) if month_start else (rate_r - 1)

    for r in range(prev_month_end + 1, rate_r + 1):
        _clear_row(ws, r)

    new_rows = [r for r in weekly_rows
                if r['period'].startswith(f'{month_yr}.{month_mo}')
                or _period_in_month(r['period'], month_yr, month_mo)]

    r = prev_month_end + 1
    for row_data in new_rows:
        _w(ws, r, COL_PERIOD, row_data['period'], NORMAL_FONT)
        for j, key in enumerate(DATA_KEYS):
            _w(ws, r, COL_DATA + j, row_data.get(key, 0), NORMAL_FONT)
        r += 1

    new_last = r - 1
    if new_last < prev_month_end + 1:
        return

    for col in range(COL_PERIOD, COL_DATA + len(DATA_KEYS)):
        try:
            ws.cell(new_last, col).font = HL_FONT
            ws.cell(new_last, col).fill = HL_FILL
        except AttributeError:
            pass

    prev_prev_r = new_last - 1 if new_last > prev_month_end + 1 else new_last
    _w(ws, rate_r, 2, '증감율', RATE_FONT, RATE_FILL)
    for i in range(len(DATA_KEYS)):
        col = COL_DATA + i
        L   = get_column_letter(col)
        _w(ws, rate_r, col,
           f'=IFERROR({L}{new_last}/{L}{prev_prev_r}-1,0)',
           RATE_FONT, RATE_FILL)


# ─────────────────────────────────────────────────────────────
# 섹션 5/6: 성별/연령별 — 신규 주차 빈값 추가
# ─────────────────────────────────────────────────────────────
def write_section_gender_age_empty(ws, weekly_pl, report_month):
    """
    성별/연령별 섹션: CSV 없으므로 신규 주차를 0으로 추가 + 증감율 갱신
    기존 데이터는 유지
    """
    month_yr, month_mo = report_month.split('.')

    # 신규 주차 파악 (당월 주간 중 원본에 없는 것)
    new_periods = [r['period'] for r in weekly_pl
                   if r['period'].startswith(f'{month_yr}.{month_mo}')]

    # 성별 블록 3개
    gender_blocks = [
        ('여성',    400, 422),
        ('남성',    423, 445),
        ('알수없음', 446, 468),
    ]
    for label, block_start, rate_row in gender_blocks:
        _append_empty_rows_2col(ws, block_start, rate_row, new_periods, month_yr, month_mo)

    # 연령별 블록 12개 (22행 간격)
    age_labels = [
        '14세 미만', '14세 ~ 18세', '19세 ~ 24세', '25세 ~ 29세',
        '30세 ~ 34세', '35세 ~ 39세', '40세 ~ 44세', '45세 ~ 49세',
        '50세 ~ 54세', '55세 ~ 59세', '60세 ~ 99세', '알 수 없음',
    ]
    block_start = 473
    for label in age_labels:
        rate_row = block_start + 22
        _append_empty_rows_2col(ws, block_start, rate_row, new_periods, month_yr, month_mo)
        block_start += 23  # 데이터22행 + 증감율1행


# ─────────────────────────────────────────────────────────────
# 공통 헬퍼
# ─────────────────────────────────────────────────────────────
def _write_type_block_2col(ws, block_start, label, period_col_letter,
                            weekly_rows, report_month, month_yr, month_mo):
    """
    캠페인유형별/PC/MO 공통 블록 writer
    구조: B=레이블(첫행만), C=기간, D~P=지표, 마지막=증감율
    전전주/전주 반복 없음 — 단순 누적 + 증감율
    """
    COL_PERIOD = 3  # C
    COL_DATA   = 4  # D

    # 증감율 행 위치
    rate_r = _find_row(ws, '증감율', block_start, block_start + 30)
    if not rate_r:
        return

    # 전월까지 누적 끝 = 당월 데이터 시작 전 행
    month_start = _find_month_start(ws, f'{month_yr}.{month_mo}', COL_PERIOD,
                                     block_start, rate_r)
    prev_month_end = (month_start - 1) if month_start else (rate_r - 1)

    # 당월 행 클리어 (prev_month_end+1 ~ rate_r)
    for r in range(prev_month_end + 1, rate_r + 1):
        _clear_row(ws, r)

    # 신규 데이터 (당월 주간 전체)
    new_rows = [r for r in weekly_rows
                if r['period'].startswith(f'{month_yr}.{month_mo}')
                or _period_in_month(r['period'], month_yr, month_mo)]

    r = prev_month_end + 1
    for row_data in new_rows:
        _w(ws, r, COL_PERIOD, row_data['period'], NORMAL_FONT)
        for j, key in enumerate(DATA_KEYS):
            _w(ws, r, COL_DATA + j, row_data.get(key, 0), NORMAL_FONT)
        r += 1

    new_last   = r - 1
    new_rate_r = new_last + 1

    if new_last < prev_month_end + 1:
        return

    # 직전주 하이라이트
    for col in range(3, 17):
        try:
            ws.cell(new_last, col).font = HL_FONT
            ws.cell(new_last, col).fill = HL_FILL
        except AttributeError:
            pass

    # 증감율 (전전주 = new_last-1)
    prev_prev_r = new_last - 1 if new_last > prev_month_end + 1 else new_last
    _w(ws, new_rate_r, 2, '증감율', RATE_FONT, RATE_FILL)
    for i in range(len(DATA_KEYS)):
        col = COL_DATA + i
        L   = get_column_letter(col)
        _w(ws, new_rate_r, col,
           f'=IFERROR({L}{new_last}/{L}{prev_prev_r}-1,0)',
           RATE_FONT, RATE_FILL)


def _append_empty_rows_2col(ws, block_start, rate_row_old, new_periods, month_yr, month_mo):
    """성별/연령별: 신규 주차 빈값 행 추가 + 증감율 갱신"""
    COL_PERIOD = 3
    COL_DATA   = 4

    # 기존 마지막 데이터 행 찾기
    last_data_r = block_start
    for r in range(block_start, rate_row_old):
        b = ws.cell(r, COL_PERIOD).value
        if b and '증감율' not in str(b):
            last_data_r = r

    # 신규 주차 중 이미 있는 것 제외
    existing = set()
    for r in range(block_start, rate_row_old):
        v = ws.cell(r, COL_PERIOD).value
        if v:
            existing.add(str(v).strip())

    to_add = [p for p in new_periods if p not in existing]
    if not to_add:
        return

    # 기존 증감율 행 클리어
    _clear_row(ws, rate_row_old)

    r = last_data_r + 1
    for period in to_add:
        _w(ws, r, COL_PERIOD, period, NORMAL_FONT)
        for i in range(len(DATA_KEYS)):
            _w(ws, r, COL_DATA + i, 0, NORMAL_FONT)
        r += 1

    new_last    = r - 1
    prev_prev_r = new_last - 1 if new_last > block_start else new_last
    new_rate_r  = new_last + 1

    _w(ws, new_rate_r, 2, '증감율', RATE_FONT, RATE_FILL)
    for i in range(len(DATA_KEYS)):
        col = COL_DATA + i
        L = get_column_letter(col)
        _w(ws, new_rate_r, col,
           f'=IFERROR({L}{new_last}/{L}{prev_prev_r}-1,0)',
           RATE_FONT, RATE_FILL)


def _period_in_month(period, month_yr, month_mo):
    """기간의 시작일 월이 해당 월인지 판단 (4/27~5/3은 4월 주차로 처리)"""
    p = str(period)
    if '~' in p:
        start = p.split('~')[0].strip()  # '2026.04.27'
        return start.startswith(f'{month_yr}.{month_mo}')
    return p.startswith(f'{month_yr}.{month_mo}')
