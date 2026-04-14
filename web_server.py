"""
管路壓力測試機 / 清洗系統 - Web 檔案下載服務
提供測試結果檔案的瀏覽與下載功能
"""

import os
from datetime import datetime
from pathlib import Path
from flask import Flask, render_template, send_file, request, abort

app = Flask(__name__)

# 設定
RESULTS_PATHS = {
    'pressure': Path("/var/lib/pressure-test/results"),
    'wash': Path("/var/lib/wash-test/results")
}
PER_PAGE = 20  # 每頁顯示筆數


def get_file_list(category=None, date_filter=None):
    """
    取得檔案列表

    Args:
        category: 類別篩選 ('pressure', 'wash', None=全部)
        date_filter: 日期篩選 (YYYY-MM-DD 格式)

    Returns:
        檔案資訊列表，按修改時間倒序排列
    """
    files = []

    # 決定要搜尋的路徑
    if category and category in RESULTS_PATHS:
        paths_to_search = {category: RESULTS_PATHS[category]}
    else:
        paths_to_search = RESULTS_PATHS

    for cat, results_path in paths_to_search.items():
        if not results_path.exists():
            continue

        for f in results_path.glob("*.xlsx"):
            stat = f.stat()
            mtime = datetime.fromtimestamp(stat.st_mtime)

            # 日期篩選
            if date_filter:
                if mtime.strftime("%Y-%m-%d") != date_filter:
                    continue

            # 判斷類型
            if f.name.startswith("pressure_test_"):
                file_type = "壓力測試"
                file_category = "pressure"
            elif f.name.startswith("wash_test_"):
                file_type = "清洗系統"
                file_category = "wash"
            else:
                file_type = "其他"
                file_category = "other"

            files.append({
                'name': f.name,
                'size': stat.st_size,
                'size_str': format_size(stat.st_size),
                'mtime': mtime,
                'mtime_str': mtime.strftime("%Y-%m-%d %H:%M:%S"),
                'type': file_type,
                'category': file_category
            })

    # 按修改時間倒序排列（最新的在前）
    files.sort(key=lambda x: x['mtime'], reverse=True)
    return files


def format_size(size_bytes):
    """格式化檔案大小"""
    if size_bytes < 1024:
        return f"{size_bytes} B"
    elif size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    else:
        return f"{size_bytes / (1024 * 1024):.1f} MB"


def get_available_dates(category=None):
    """取得所有可用的日期列表"""
    dates = set()

    # 決定要搜尋的路徑
    if category and category in RESULTS_PATHS:
        paths_to_search = [RESULTS_PATHS[category]]
    else:
        paths_to_search = RESULTS_PATHS.values()

    for results_path in paths_to_search:
        if not results_path.exists():
            continue

        for f in results_path.glob("*.xlsx"):
            stat = f.stat()
            mtime = datetime.fromtimestamp(stat.st_mtime)
            dates.add(mtime.strftime("%Y-%m-%d"))

    return sorted(dates, reverse=True)


@app.route('/')
def index():
    """首頁 - 檔案列表"""
    # 取得參數
    page = request.args.get('page', 1, type=int)
    date_filter = request.args.get('date', None)
    category_filter = request.args.get('category', None)

    # 取得檔案列表
    all_files = get_file_list(category_filter, date_filter)
    total_files = len(all_files)

    # 分頁計算
    total_pages = (total_files + PER_PAGE - 1) // PER_PAGE
    if page < 1:
        page = 1
    if page > total_pages and total_pages > 0:
        page = total_pages

    start_idx = (page - 1) * PER_PAGE
    end_idx = start_idx + PER_PAGE
    files = all_files[start_idx:end_idx]

    # 取得可用日期
    available_dates = get_available_dates(category_filter)

    return render_template('index.html',
                           files=files,
                           page=page,
                           total_pages=total_pages,
                           total_files=total_files,
                           date_filter=date_filter,
                           category_filter=category_filter,
                           available_dates=available_dates)


@app.route('/download/<category>/<filename>')
def download(category, filename):
    """下載檔案"""
    # 安全性檢查：防止路徑遍歷攻擊
    if '..' in filename or '/' in filename:
        abort(403)

    if category not in RESULTS_PATHS:
        abort(404)

    file_path = RESULTS_PATHS[category] / filename

    if not file_path.exists():
        abort(404)

    return send_file(file_path, as_attachment=True)


@app.route('/api/stats')
def stats():
    """API: 取得統計資訊"""
    all_files = get_file_list()
    total_size = sum(f['size'] for f in all_files)

    pressure_count = len([f for f in all_files if f['category'] == 'pressure'])
    wash_count = len([f for f in all_files if f['category'] == 'wash'])

    return {
        'total_files': len(all_files),
        'pressure_count': pressure_count,
        'wash_count': wash_count,
        'total_size': format_size(total_size),
        'latest_file': all_files[0]['name'] if all_files else None,
        'latest_time': all_files[0]['mtime_str'] if all_files else None
    }


def main():
    """主程式"""
    # 確保模板目錄存在
    template_dir = Path(__file__).parent / "templates"
    template_dir.mkdir(exist_ok=True)

    print("=" * 60)
    print("管路壓力測試機 / 清洗系統 - Web 檔案下載服務")
    print("=" * 60)
    print(f"壓力測試目錄: {RESULTS_PATHS['pressure']}")
    print(f"清洗系統目錄: {RESULTS_PATHS['wash']}")
    print(f"服務網址: http://0.0.0.0:8502")
    print("=" * 60)

    app.run(host='0.0.0.0', port=8502, debug=False)


if __name__ == '__main__':
    main()
