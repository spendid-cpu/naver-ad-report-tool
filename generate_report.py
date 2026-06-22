"""
네이버 검색광고 월간 보고서 자동 생성기 — CLI

사용법:
    python generate_report.py \
        --template 이전달_또는_원본_보고서.xlsx \
        --csv01 전체성과_주간.csv \
        --month 2026.06 \
        --advertiser 단지네일 \
        --output 결과보고서.xlsx \
        [--csv02 일별.csv] [--csv_pcmo ...] [--csv_kw ...] \
        [--csv_gender ...] [--csv_age ...] \
        [--csv_st w1.csv w2.csv ...] \
        [--csv_group ...] [--csv_grp_st w1.csv w2.csv ...]
"""
import argparse
from generate_report_core import run_generation


def main():
    p = argparse.ArgumentParser()
    p.add_argument('--template',   required=True)
    p.add_argument('--csv01',      required=True,  help='전체성과_주간')
    p.add_argument('--csv02',      required=False, help='전체성과_일별')
    p.add_argument('--csv_pcmo',   required=False, help='캠페인유형+PC/MO+주별')
    p.add_argument('--csv_kw',     required=False, help='키워드+PC/MO+주별')
    p.add_argument('--csv_gender', required=False, help='성별+일별')
    p.add_argument('--csv_age',    required=False, help='연령대+일별')
    p.add_argument('--csv_st',     required=False, nargs='*', help='검색어+PC/MO+주별 (여러 주차 파일 가능)')
    p.add_argument('--csv_group',  required=False, help='캠페인+광고그룹+주별')
    p.add_argument('--csv_grp_st', required=False, nargs='*', help='광고그룹+검색어 (여러 주차 파일 가능)')
    p.add_argument('--month',      required=True)
    p.add_argument('--advertiser', default='')
    p.add_argument('--output',     required=True)
    args = p.parse_args()

    run_generation(
        template=args.template, csv01=args.csv01, output=args.output,
        month=args.month, advertiser=args.advertiser,
        csv02=args.csv02, csv_pcmo=args.csv_pcmo, csv_kw=args.csv_kw,
        csv_gender=args.csv_gender, csv_age=args.csv_age, csv_st=args.csv_st,
        csv_group=args.csv_group, csv_grp_st=args.csv_grp_st,
    )


if __name__ == '__main__':
    main()
