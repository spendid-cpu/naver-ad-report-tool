"""
네이버 검색광고 월간 보고서 자동 생성기 — 핵심 로직
CLI(generate_report.py)와 서버(report_server.py) 양쪽에서 호출됨
"""
import os
import sys
import shutil
import pandas as pd

sys.path.insert(0, os.path.join(os.path.dirname(__file__), 'lib'))

from openpyxl import load_workbook
from csv_parser import (load_csv, get_weekly_data, get_daily_data,
                        get_keyword_data_by_media, get_gender_data, get_age_data,
                        get_searchterm_data_by_media,
                        get_group_csv_data, get_campaign_total_weekly,
                        get_group_searchterm_monthly, parse_week_label, DATA_KEYS)
from sheet_writer import write_timeseries_sheet
from summary_writer import (
    write_section_weekly_total, write_section_daily_total,
    write_section_by_campaign_type, write_section_pc_mo,
    write_section_gender_age_empty,
)
from keyword_writer import write_keyword_sheet
from gender_age_writer import write_section_gender, write_section_age
from group_sheet_writer import write_group_sheet
from conv_searchterm_writer import write_conversion_searchterm_sections
from group_to_sheet_map import GROUP_TO_SHEET


SHEET_TO_CAMPAIGN = {
    '00.자사몰':           '00. 자사몰',
    '2. 자상호_쇼검':      '2. 자상호_쇼검',
    '3.썸머피치_쇼검':     '3. 썸머피치_쇼검',
    '4. 젤네일_쇼검':      '4. 젤네일_쇼검',
    '5. 일반k 젤네일_쇼검': '5. 일반k 젤네일_쇼검',
    '6. 네일재료_쇼검':    '6. 네일재료_쇼검',
    '7. 네일도구_쇼검':    '7. 네일도구_쇼검',
    '8. 국시재료':         '8-1. 국시재료_쇼검',
    '9. 기타':             '9. 기타',
}


def get_pcmo_rows(df):
    rows = []
    for _, row in df.iterrows():
        r = {'campaign_type': row.get('campaign_type', ''),
             'media': row.get('media', ''),
             'period': parse_week_label(row.get('week', ''))}
        for k in DATA_KEYS:
            r[k] = row.get(k, 0)
        rows.append(r)
    return rows


def run_generation(template, csv01, output, month, advertiser='',
                   csv02=None, csv_pcmo=None, csv_kw=None,
                   csv_gender=None, csv_age=None, csv_st=None,
                   csv_group=None, csv_grp_st=None, log_fn=print):
    """
    보고서 생성 메인 함수.
    log_fn: 진행 메시지를 받을 콜백 (기본 print). 서버에서는 리스트에 append하는 함수를 넘길 수 있음.
    반환: 로그 메시지 리스트
    """
    logs = []
    def log(msg):
        logs.append(msg)
        log_fn(msg)

    log("[1/9] 템플릿 복사")
    shutil.copy2(template, output)

    log("[2/9] CSV 로드")
    df_weekly = load_csv(csv01)
    log(f"      주간: {len(df_weekly)}행")
    df_daily  = load_csv(csv02)    if csv02    else None
    df_pcmo   = load_csv(csv_pcmo) if csv_pcmo else None
    df_kw     = load_csv(csv_kw)   if csv_kw   else None
    df_gender = load_csv(csv_gender) if csv_gender else None
    df_age    = load_csv(csv_age)    if csv_age    else None
    if df_daily is not None:  log(f"      일별: {len(df_daily)}행")
    if df_pcmo is not None:   log(f"      PC/MO: {len(df_pcmo)}행")
    if df_kw is not None:     log(f"      키워드: {len(df_kw)}행")
    if df_gender is not None: log(f"      성별: {len(df_gender)}행")
    if df_age is not None:    log(f"      연령대: {len(df_age)}행")

    weekly_pl = get_weekly_data(df_weekly, '파워링크')
    weekly_sc = get_weekly_data(df_weekly, '쇼핑검색')
    daily_pl  = get_daily_data(df_daily, '파워링크') if df_daily is not None else []
    daily_sc  = get_daily_data(df_daily, '쇼핑검색') if df_daily is not None else []
    pcmo_rows = get_pcmo_rows(df_pcmo) if df_pcmo is not None else []

    log("[3/9] 워크북 열기")
    wb = load_workbook(output)

    log("[4/9] 파워링크 + 쇼핑검색")
    for sname, weekly, daily in [('파워링크', weekly_pl, daily_pl), ('쇼핑검색', weekly_sc, daily_sc)]:
        log(f"      {sname}: 주간 {len(weekly)}행, 일별 {len(daily)}행")
        write_timeseries_sheet(wb, sname, weekly, daily, month, advertiser)

    log("[5/9] 요약 시트")
    ws_sum = wb["요약"]
    write_section_weekly_total(ws_sum, weekly_pl, weekly_sc, month)
    if df_daily is not None:
        write_section_daily_total(ws_sum, daily_pl, daily_sc, month)
    write_section_by_campaign_type(ws_sum, weekly_pl, weekly_sc, month)
    if pcmo_rows:
        write_section_pc_mo(ws_sum, pcmo_rows, month)
    if df_gender is not None:
        log("      성별 섹션 (일별→주간 합산)...")
        write_section_gender(ws_sum, get_gender_data(df_gender), month)
    else:
        write_section_gender_age_empty(ws_sum, weekly_pl, month)
    if df_age is not None:
        log("      연령별 섹션 (일별→주간 합산)...")
        write_section_age(ws_sum, get_age_data(df_age), month)

    log("[6/9] 키워드 시트")
    if df_kw is not None:
        for sname, media in [('키워드(P)', 'PC'), ('키워드(M)', '모바일')]:
            kw_data = get_keyword_data_by_media(df_kw, media, name_key='keyword')
            log(f"      {sname}: {len(kw_data)}행")
            write_keyword_sheet(wb, sname, kw_data, month, name_key='keyword', label='키워드')
    else:
        log("      키워드 CSV 없음 — 스킵")

    log("[7/9] 검색어 시트")
    if csv_st:
        df_st_all = pd.concat([load_csv(p) for p in csv_st], ignore_index=True)
        log(f"      검색어 CSV {len(csv_st)}개 병합: 총 {len(df_st_all)}행")
        for sname, media in [('검색어(P)', 'PC'), ('검색어(M)', '모바일')]:
            st_data = get_searchterm_data_by_media(df_st_all, media)
            log(f"      {sname}: {len(st_data)}행")
            write_keyword_sheet(wb, sname, st_data, month, name_key='searchterm', label='검색어')
    else:
        log("      검색어 CSV 없음 — 스킵")

    log("[8/9] 쇼핑그룹 9개 시트")
    if csv_group:
        df_group = load_csv(csv_group)
        group_csv_data = get_group_csv_data(df_group)
        for sheet_name, campaign_name in SHEET_TO_CAMPAIGN.items():
            if campaign_name not in group_csv_data:
                log(f"      {sheet_name}: CSV에 캠페인 없음 — 스킵")
                continue
            campaign_total = get_campaign_total_weekly(group_csv_data, campaign_name)
            group_data = group_csv_data[campaign_name]
            log(f"      {sheet_name}: 캠페인주간 {len(campaign_total)}행, 그룹 {len(group_data)}개")
            write_group_sheet(wb, sheet_name, campaign_total, group_data, month)
    else:
        log("      그룹 CSV 없음 — 스킵")

    log("[9/9] 그룹별 전환검색어 섹션")
    if csv_grp_st:
        df_grp_st_all = pd.concat([load_csv(p) for p in csv_grp_st], ignore_index=True)
        log(f"      그룹+검색어 CSV {len(csv_grp_st)}개 병합: 총 {len(df_grp_st_all)}행")
        month_yr, month_mo = month.split('.')
        grp_st_monthly = get_group_searchterm_monthly(df_grp_st_all, month_yr, month_mo)
        log(f"      그룹 수: {len(grp_st_monthly)}")
        for sheet_name in SHEET_TO_CAMPAIGN:
            this_sheet_data = {g: rows for g, rows in grp_st_monthly.items()
                               if GROUP_TO_SHEET.get(g) == sheet_name}
            if not this_sheet_data:
                log(f"      {sheet_name}: 매칭 그룹 없음 — 스킵")
                continue
            log(f"      {sheet_name}: {len(this_sheet_data)}개 그룹 매칭")
            write_conversion_searchterm_sections(wb, sheet_name, this_sheet_data, month)
    else:
        log("      그룹+검색어 CSV 없음 — 스킵")

    wb.save(output)
    log(f"\n✓ 완료 → {output}")
    return logs
