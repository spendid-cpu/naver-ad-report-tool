"""
키워드(P) / 키워드(M) 시트 writer
구조: 주간별로 16열씩 가로 확장
  열B: 키워드명
  열C~O: 지표(13개)
  열P: 평균노출순위
  열Q: 빈칸 (구분)
  열R(다음블록): 키워드명 ...
"""
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill('solid', fgColor='002060')
HEADER_FONT = Font(bold=True, color='FFFFFF', size=11)
TOTAL_FILL  = PatternFill('solid', fgColor='D9E1F2')
TOTAL_FONT  = Font(bold=True, size=11)
NORMAL_FONT = Font(size=11)

# 지표 키 순서 (13개) — C~O 열
DATA_KEYS = [
    'imp', 'click', 'ctr', 'cpc', 'cost',
    'conv', 'conv_revenue', 'conv_rate', 'conv_cost', 'roas',
    'pur_conv', 'pur_revenue', 'pur_roas',
]

SHEET_HEADERS = [
    '키워드', '노출수', '클릭수', '클릭률(%)', '평균 CPC', '총비용',
    '총 전환수', '총 전환매출액(원)', '총 전환율(%)', '총 전환당비용(원)',
    '총 광고수익률(%)', '구매완료 전환수', '구매완료 전환매출액(원)',
    '구매완료 광고수익률(%)', '평균노출순위',
]

BLOCK_WIDTH = 16   # 키워드명 + 13지표 + 평균노출순위 + 빈칸 = 16열
DATA_ROW_START = 10
HEADER_ROW     = 8
TOTAL_ROW      = 9
WEEK_LABEL_ROW = 7


def _safe_write(ws, r, c, val, font=None, fill=None):
    try:
        cell = ws.cell(r, c)
        cell.value = val
        if font: cell.font = font
        if fill: cell.fill = fill
    except AttributeError:
        pass


def _get_week_col(week_index: int) -> int:
    """주차 인덱스(0~4) → 시작 열 번호"""
    return 2 + week_index * BLOCK_WIDTH


def _find_existing_weeks(ws) -> dict:
    """행7에서 기존 ■ 블록 위치 파악: {기간문자열: 열번호}"""
    weeks = {}
    for c in range(2, ws.max_column + 1, 1):
        v = ws.cell(WEEK_LABEL_ROW, c).value
        if v and '■' in str(v):
            period = str(v).replace('■ ', '').strip()
            weeks[period] = c
    return weeks


def write_keyword_sheet(wb, sheet_name: str, keyword_data: list[dict],
                        report_month: str, name_key: str = 'keyword',
                        label: str = '키워드'):
    """
    키워드(P)/(M) 또는 검색어(P)/(M) 시트 갱신

    keyword_data: [
        {'period': '2026.05.04~2026.05.10', name_key: '네일재료',
         'imp': 196, 'click': 28, ..., 'avg_rank': 2.2},
        ...
    ]
    name_key: 'keyword' 또는 'searchterm'
    label:    헤더에 쓸 표시명 ('키워드' 또는 '검색어')
    """
    ws = wb[sheet_name]
    month_yr, month_mo = report_month.split('.')
    headers = [label] + SHEET_HEADERS[1:]

    # 기존 블록 위치 파악
    existing_weeks = _find_existing_weeks(ws)

    # 당월 주간 목록 (CSV에서)
    new_periods = sorted(set(r['period'] for r in keyword_data
                             if _is_current_month(r['period'], month_yr, month_mo)))

    for period in new_periods:
        col_start = existing_weeks.get(period)

        if col_start is None:
            # 새 블록 추가 (기존 마지막 블록 다음)
            if existing_weeks:
                last_col = max(existing_weeks.values())
                col_start = last_col + BLOCK_WIDTH
            else:
                col_start = 2

        # 주간 헤더 쓰기
        _safe_write(ws, WEEK_LABEL_ROW, col_start,
                    f'■ {period}', HEADER_FONT, HEADER_FILL)

        # 컬럼 헤더
        for i, h in enumerate(headers):
            _safe_write(ws, HEADER_ROW, col_start + i, h, HEADER_FONT, HEADER_FILL)

        # 해당 주간 데이터 필터: '-' 제외 + 비용>0
        week_rows = [r for r in keyword_data
                     if r['period'] == period
                     and str(r.get(name_key, '')).strip() != '-'
                     and (r.get('cost', 0) or 0) > 0]
        # '-' 합계행은 필터된 데이터의 합산으로 재계산
        dash_row_csv = next((r for r in keyword_data
                             if r['period'] == period
                             and str(r.get(name_key, '')).strip() == '-'), None)
        if week_rows:
            dash_row = {name_key: '-'}
            for key in DATA_KEYS:
                dash_row[key] = sum(r.get(key, 0) or 0 for r in week_rows)
            dash_row['avg_rank'] = 0
        else:
            dash_row = dash_row_csv
        # 비용 내림차순 정렬
        week_rows.sort(key=lambda x: -(x.get('cost', 0)))

        # 데이터 쓰기 ('-' 합계행 맨 앞, 나머지 비용 내림차순)
        all_rows = ([dash_row] if dash_row else []) + week_rows
        n_actual = len(all_rows)
        end_data_row = DATA_ROW_START + n_actual - 1 if n_actual > 0 else DATA_ROW_START + 39

        # 합계 수식 (실제 데이터 수 기준)
        kw_col_l = get_column_letter(col_start)
        _safe_write(ws, TOTAL_ROW, col_start,
                    f'=COUNTA({kw_col_l}{DATA_ROW_START}:{kw_col_l}{end_data_row})',
                    TOTAL_FONT, TOTAL_FILL)

        for i in range(1, 14):  # C~O (지표 13개)
            col_l = get_column_letter(col_start + i)
            if i == 3:    # 클릭률 = 클릭/노출
                c1 = get_column_letter(col_start + 2); c2 = get_column_letter(col_start + 1)
                formula = f'={c1}{TOTAL_ROW}/{c2}{TOTAL_ROW}'
            elif i == 4:  # CPC = 비용/클릭
                c1 = get_column_letter(col_start + 5); c2 = get_column_letter(col_start + 2)
                formula = f'={c1}{TOTAL_ROW}/{c2}{TOTAL_ROW}'
            elif i == 9:  # 전환율 = 전환수/클릭
                c1 = get_column_letter(col_start + 6); c2 = get_column_letter(col_start + 2)
                formula = f'={c1}{TOTAL_ROW}/{c2}{TOTAL_ROW}'
            elif i == 10: # 전환당비용 = 비용/전환수
                c1 = get_column_letter(col_start + 5); c2 = get_column_letter(col_start + 6)
                formula = f'={c1}{TOTAL_ROW}/{c2}{TOTAL_ROW}'
            elif i == 11: # 광고수익률 = 전환매출/비용
                c1 = get_column_letter(col_start + 7); c2 = get_column_letter(col_start + 5)
                formula = f'={c1}{TOTAL_ROW}/{c2}{TOTAL_ROW}'
            else:
                formula = f'=SUM({col_l}{DATA_ROW_START}:{col_l}{end_data_row})'
            _safe_write(ws, TOTAL_ROW, col_start + i, formula, TOTAL_FONT, TOTAL_FILL)

        # 평균노출순위
        rank_col = get_column_letter(col_start + 14)
        _safe_write(ws, TOTAL_ROW, col_start + 14,
                    f'=AVERAGE({rank_col}{DATA_ROW_START}:{rank_col}{end_data_row})',
                    TOTAL_FONT, TOTAL_FILL)

        # 기존 데이터 영역 클리어 (넉넉하게)
        for r in range(DATA_ROW_START, DATA_ROW_START + max(n_actual, 60) + 50):
            for c in range(col_start, col_start + BLOCK_WIDTH - 1):
                try:
                    ws.cell(r, c).value = None
                except AttributeError:
                    pass

        # 실제 데이터 쓰기
        for i, row_data in enumerate(all_rows):
            r = DATA_ROW_START + i
            _safe_write(ws, r, col_start, row_data.get(name_key, ''), NORMAL_FONT)
            for j, key in enumerate(DATA_KEYS):
                _safe_write(ws, r, col_start + 1 + j, row_data.get(key, 0), NORMAL_FONT)
            _safe_write(ws, r, col_start + 14, row_data.get('avg_rank', 0), NORMAL_FONT)



def _is_current_month(period: str, month_yr: str, month_mo: str) -> bool:
    """기간 시작일 기준 당월 판단"""
    p = str(period)
    start = p.split('~')[0].strip() if '~' in p else p
    return start.startswith(f'{month_yr}.{month_mo}')
