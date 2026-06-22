"""
네이버 검색광고 월간 보고서 자동 생성기 — 로컬 서버

실행:
    python report_server.py

실행 후 브라우저에서 자동으로 report_tool.html이 열립니다.
"""
import os
import sys
import shutil
import tempfile
import traceback
import webbrowser
from threading import Timer

from flask import Flask, request, send_file, jsonify, send_from_directory

sys.path.insert(0, os.path.join(os.path.dirname(__file__), 'lib'))

app = Flask(__name__, static_folder=None)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, '_uploads')
OUTPUT_DIR = os.path.join(BASE_DIR, '_outputs')
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)


@app.route('/')
def index():
    return send_from_directory(BASE_DIR, 'report_tool.html')


@app.route('/generate', methods=['POST'])
def generate():
    """
    multipart/form-data 로 다음을 받음:
      - template: 이전 달 보고서 xlsx (필수, 첫 달은 양식 원본)
      - month: '2026.06' (필수)
      - advertiser: 광고주명 (선택)
      - csv01 ~ csv_grp_st: 각 CSV 파일들 (선택, 없으면 해당 시트 스킵)
        csv_st, csv_grp_st 는 여러 파일(주차별) 업로드 가능 → csv_st[] 형식
    """
    try:
        work_dir = tempfile.mkdtemp(dir=UPLOAD_DIR)

        def save_file(file_storage, name):
            if not file_storage or file_storage.filename == '':
                return None
            path = os.path.join(work_dir, name)
            file_storage.save(path)
            return path

        def save_multi(field_name):
            files = request.files.getlist(field_name)
            paths = []
            for i, f in enumerate(files):
                if f and f.filename:
                    p = os.path.join(work_dir, f'{field_name}_{i}.csv')
                    f.save(p)
                    paths.append(p)
            return paths

        template_path = save_file(request.files.get('template'), 'template.xlsx')
        if not template_path:
            return jsonify({'error': '템플릿 파일(이전 달 보고서)이 필요합니다.'}), 400

        month = request.form.get('month', '').strip()
        if not month:
            return jsonify({'error': '보고서 월을 입력해주세요. (예: 2026.06)'}), 400
        advertiser = request.form.get('advertiser', '').strip()

        csv01      = save_file(request.files.get('csv01'), 'csv01.csv')
        csv02      = save_file(request.files.get('csv02'), 'csv02.csv')
        csv_pcmo   = save_file(request.files.get('csv_pcmo'), 'csv_pcmo.csv')
        csv_kw     = save_file(request.files.get('csv_kw'), 'csv_kw.csv')
        csv_gender = save_file(request.files.get('csv_gender'), 'csv_gender.csv')
        csv_age    = save_file(request.files.get('csv_age'), 'csv_age.csv')
        csv_group  = save_file(request.files.get('csv_group'), 'csv_group.csv')
        csv_st     = save_multi('csv_st')
        csv_grp_st = save_multi('csv_grp_st')

        if not csv01:
            return jsonify({'error': '전체성과(주간) CSV는 필수입니다.'}), 400

        output_filename = f"{month.replace('.', '')}_{advertiser or '광고주'}_보고서.xlsx"
        output_path = os.path.join(OUTPUT_DIR, output_filename)

        # generate_report.py의 로직을 함수로 직접 호출
        from generate_report_core import run_generation
        log_lines = run_generation(
            template=template_path,
            csv01=csv01, csv02=csv02, csv_pcmo=csv_pcmo,
            csv_kw=csv_kw, csv_gender=csv_gender, csv_age=csv_age,
            csv_st=csv_st or None,
            csv_group=csv_group,
            csv_grp_st=csv_grp_st or None,
            month=month, advertiser=advertiser,
            output=output_path,
        )

        shutil.rmtree(work_dir, ignore_errors=True)

        return jsonify({
            'success': True,
            'download_url': f'/download/{output_filename}',
            'filename': output_filename,
            'log': log_lines,
        })

    except Exception as e:
        traceback.print_exc()
        return jsonify({'error': str(e), 'trace': traceback.format_exc()}), 500


@app.route('/download/<path:filename>')
def download(filename):
    path = os.path.join(OUTPUT_DIR, filename)
    if not os.path.exists(path):
        return jsonify({'error': '파일을 찾을 수 없습니다.'}), 404
    return send_file(path, as_attachment=True, download_name=filename)


def open_browser():
    webbrowser.open('http://127.0.0.1:5050')


if __name__ == '__main__':
    print("=" * 60)
    print("네이버 광고 보고서 자동 생성기 — 로컬 서버 시작")
    print("=" * 60)
    print("브라우저가 자동으로 열립니다.")
    print("안 열리면 직접 접속: http://127.0.0.1:5050")
    print("종료하려면 이 창에서 Ctrl+C")
    print("=" * 60)
    Timer(1.2, open_browser).start()
    app.run(host='127.0.0.1', port=5050, debug=False)
