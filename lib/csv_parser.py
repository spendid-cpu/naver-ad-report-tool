"""
네이버 다차원보고서 CSV 파서
"""
import pandas as pd
import re
from datetime import datetime, timedelta


# CSV 컬럼명 → 보고서 내부 키 매핑
COL_MAP = {
    '캠페인유형':           'campaign_type',
    '주별':                'week',
    '일별':                'date',
    '노출수':              'imp',
    '클릭수':              'click',
    '클릭률(%)':           'ctr',
    '평균 CPC':            'cpc',
    '총비용':              'cost',
    '총 전환수':           'conv',
    '총 전환매출액(원)':    'conv_revenue',
    '총 전환율(%)':        'conv_rate',
    '총 전환당비용(원)':    'conv_cost',
    '총 광고수익률(%)':     'roas',
    '구매완료 전환수':      'pur_conv',
    '구매완료 전환매출액(원)': 'pur_revenue',
    '구매완료 광고수익률(%)': 'pur_roas',
    'PC/모바일 매체':       'media',
    '키워드':              'keyword',
    '검색어':              'searchterm',
    '캠페인':              'campaign',
    '광고그룹':            'adgroup',
    '성별':                'gender',
    '연령대':              'age',
    '평균노출순위':         'avg_rank',
}

# 보고서 시트 컬럼 헤더 (B~O열 순서)
SHEET_COLS = ['기간', '노출', '클릭수', '클릭률', 'CPC', '광고비',
              '총 전환수', '총 전환매출액', '총 전환율', '총 전환당비용',
              '총 광고수익률', '구매완료 전환수', '구매완료 전환매출액', '구매완료 광고수익률']

# 내부 키 → 시트 열 순서 (기간 제외 13개 지표)
DATA_KEYS = ['imp', 'click', 'ctr', 'cpc', 'cost',
             'conv', 'conv_revenue', 'conv_rate', 'conv_cost', 'roas',
             'pur_conv', 'pur_revenue', 'pur_roas']


def parse_week_label(raw: str) -> str:
    """
    '2026.05.04.(월)주' → '2026.05.04~2026.05.10'
    '2026.05.04~2026.05.10' 이미 변환된 형식은 그대로
    """
    if '~' in str(raw):
        return str(raw).strip()
    m = re.match(r'(\d{4}\.\d{2}\.\d{2})\.', str(raw))
    if m:
        start = datetime.strptime(m.group(1), '%Y.%m.%d')
        end = start + timedelta(days=6)
        return f"{start.strftime('%Y.%m.%d')}~{end.strftime('%Y.%m.%d')}"
    return str(raw).strip()


def parse_date_label(raw: str) -> str:
    """
    '2026.05.04.' → '2026.05.04.'  (그대로)
    """
    return str(raw).strip()


def load_csv(path: str) -> pd.DataFrame:
    """CSV 파일 로드 — 인코딩·헤더 자동 처리"""
    for enc in ['utf-8-sig', 'utf-8', 'cp949']:
        try:
            df = pd.read_csv(path, encoding=enc, skiprows=1)
            df.rename(columns=COL_MAP, inplace=True)
            # 숫자 컬럼 정리
            for key in DATA_KEYS:
                if key in df.columns:
                    df[key] = pd.to_numeric(df[key], errors='coerce').fillna(0)
            return df
        except Exception:
            continue
    raise ValueError(f"CSV 로드 실패: {path}")


def get_weekly_data(df: pd.DataFrame, campaign_type: str = None) -> list[dict]:
    """
    주간 데이터 추출
    campaign_type: '파워링크' | '쇼핑검색' | None(전체)
    반환: [{'period': '2026.05.04~2026.05.10', 'imp': ..., ...}, ...]
    """
    if 'week' not in df.columns:
        return []
    sub = df.copy()
    if campaign_type and 'campaign_type' in sub.columns:
        sub = sub[sub['campaign_type'] == campaign_type]
    
    rows = []
    for _, row in sub.iterrows():
        r = {'period': parse_week_label(row['week'])}
        for key in DATA_KEYS:
            r[key] = row.get(key, 0)
        rows.append(r)
    return rows


def get_daily_data(df: pd.DataFrame, campaign_type: str = None) -> list[dict]:
    """일별 데이터 추출"""
    if 'date' not in df.columns:
        return []
    sub = df.copy()
    if campaign_type and 'campaign_type' in sub.columns:
        sub = sub[sub['campaign_type'] == campaign_type]
    
    rows = []
    for _, row in sub.iterrows():
        r = {'period': parse_date_label(row['date'])}
        for key in DATA_KEYS:
            r[key] = row.get(key, 0)
        rows.append(r)
    return rows


def get_keyword_data(df: pd.DataFrame, media: str = None) -> list[dict]:
    """
    키워드별 데이터 추출
    media: 'PC' | '모바일' | None
    """
    dim_key = 'keyword' if 'keyword' in df.columns else 'searchterm'
    sub = df.copy()
    if media and 'media' in sub.columns:
        sub = sub[sub['media'].str.contains(media, na=False)]
    
    rows = []
    for _, row in sub.iterrows():
        r = {
            'period': parse_week_label(row.get('week', '')),
            'name': row.get(dim_key, ''),
        }
        for key in DATA_KEYS:
            r[key] = row.get(key, 0)
        if 'avg_rank' in df.columns:
            r['avg_rank'] = row.get('avg_rank', 0)
        rows.append(r)
    return rows


def get_group_data(df: pd.DataFrame, campaign_name: str = None) -> list[dict]:
    """캠페인+그룹별 데이터"""
    sub = df.copy()
    if campaign_name and 'campaign' in sub.columns:
        sub = sub[sub['campaign'] == campaign_name]
    
    rows = []
    for _, row in sub.iterrows():
        r = {
            'period': parse_week_label(row.get('week', '')),
            'campaign': row.get('campaign', ''),
            'adgroup': row.get('adgroup', ''),
        }
        for key in DATA_KEYS:
            r[key] = row.get(key, 0)
        rows.append(r)
    return rows


def get_keyword_data_by_media(df: pd.DataFrame, media: str,
                               name_key: str = 'keyword') -> list[dict]:
    """
    키워드별/검색어별 데이터 추출 (PC 또는 모바일)
    name_key: 'keyword' 또는 'searchterm'
    반환: [{'period':..., name_key:..., 'imp':..., ..., 'avg_rank':...}]
    """
    sub = df.copy()
    if 'media' in sub.columns:
        sub = sub[sub['media'] == media]
    if 'week' not in sub.columns:
        return []

    rows = []
    for _, row in sub.iterrows():
        r = {
            'period': parse_week_label(row.get('week', '')),
            name_key: row.get(name_key, row.get('keyword', row.get('searchterm', ''))),
        }
        for key in DATA_KEYS:
            r[key] = row.get(key, 0)
        r['avg_rank'] = row.get('avg_rank', 0)
        rows.append(r)
    return rows


def get_searchterm_data_by_media(df: pd.DataFrame, media: str) -> list[dict]:
    """검색어별 데이터 추출 (PC 또는 모바일) — 여러 CSV(주차별) 합치기 지원용 wrapper"""
    return get_keyword_data_by_media(df, media, name_key='searchterm')


def get_gender_data(df: pd.DataFrame) -> list[dict]:

    """성별 일별 데이터 추출"""
    if 'gender' not in df.columns and '성별' in df.columns:
        df = df.rename(columns={'성별': 'gender'})
    rows = []
    for _, row in df.iterrows():
        r = {
            'gender': row.get('gender', ''),
            'date':   row.get('date', row.get('일별', '')),
        }
        for key in DATA_KEYS:
            r[key] = row.get(key, 0)
        rows.append(r)
    return rows


def get_age_data(df: pd.DataFrame) -> list[dict]:
    """연령대 일별 데이터 추출"""
    if 'age' not in df.columns and '연령대' in df.columns:
        df = df.rename(columns={'연령대': 'age'})
    rows = []
    for _, row in df.iterrows():
        r = {
            'age':  row.get('age', ''),
            'date': row.get('date', row.get('일별', '')),
        }
        for key in DATA_KEYS:
            r[key] = row.get(key, 0)
        rows.append(r)
    return rows


def get_group_csv_data(df: pd.DataFrame) -> dict:
    """
    캠페인+광고그룹+주별 CSV → {캠페인명: {그룹명: [weekly_rows]}}
    weekly_rows: [{'period':..., 'imp':..., ...}, ...]
    """
    result = {}
    for _, row in df.iterrows():
        campaign = row.get('campaign', '')
        group    = row.get('adgroup', '')
        period   = parse_week_label(row.get('week', ''))

        if campaign not in result:
            result[campaign] = {}
        if group not in result[campaign]:
            result[campaign][group] = []

        r = {'period': period}
        for key in DATA_KEYS:
            r[key] = row.get(key, 0)
        result[campaign][group].append(r)
    return result


def get_campaign_total_weekly(group_csv_data: dict, campaign: str) -> list:
    """캠페인 전체(모든 그룹 합산) 주간 데이터"""
    groups = group_csv_data.get(campaign, {})
    period_map = {}
    for group, rows in groups.items():
        for r in rows:
            p = r['period']
            if p not in period_map:
                period_map[p] = {k: 0 for k in DATA_KEYS}
                period_map[p]['period'] = p
            for k in DATA_KEYS:
                period_map[p][k] = (period_map[p].get(k, 0) or 0) + (r.get(k, 0) or 0)
    return list(period_map.values())


def get_group_searchterm_monthly(df: pd.DataFrame, month_yr: str, month_mo: str) -> dict:
    """
    광고그룹+검색어 CSV(여러 주차 병합본) → 그룹별 검색어 월간 합산
    반환: {그룹명: [{'searchterm':..., 'imp':..., ..., 'conv':..., 'conv_revenue':...}, ...]}
    """
    # 컬럼명 매핑: '광고그룹' → adgroup, '검색어' → searchterm 은 COL_MAP에 이미 있음
    result = {}
    # 검색어+그룹 단위로 집계 (여러 주차 합산)
    grouped = df.groupby(['adgroup', 'searchterm'], dropna=False).agg({
        'imp': 'sum', 'click': 'sum', 'cost': 'sum',
        'conv': 'sum', 'conv_revenue': 'sum',
    }).reset_index()

    for _, row in grouped.iterrows():
        group = row['adgroup']
        imp, click, cost = row['imp'], row['click'], row['cost']
        ctr = round(click / imp * 100, 2) if imp else 0
        cpc = round(cost / click, 0) if click else 0

        r = {
            'searchterm': row['searchterm'],
            'imp': imp, 'click': click, 'ctr': ctr, 'cpc': cpc, 'cost': cost,
            'conv': row['conv'], 'conv_revenue': row['conv_revenue'],
        }
        result.setdefault(group, []).append(r)
    return result
