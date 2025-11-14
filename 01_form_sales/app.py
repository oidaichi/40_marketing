from flask import Flask, render_template, jsonify, request, send_file
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service as ChromeService
from webdriver_manager.chrome import ChromeDriverManager
import pandas as pd
import os
import io

app = Flask(__name__)

# --- グローバル変数 & 設定 ---
# セッションごとにブラウザインスタンスを管理
browser_sessions = {}
# Excelファイルはapp.pyと同じディレクトリに配置する
EXCEL_FILE_PATH = "sales_list.xlsx"

# --- ヘルパー関数 ---
def get_browser(session_id):
    """セッションIDに対応するブラウザインスタンスを取得または新規作成"""
    if session_id not in browser_sessions:
        print(f"Creating new browser for session: {session_id}")
        chrome_options = Options()
        chrome_options.add_argument("--headless") # ヘッドレスモードで実行
        chrome_options.add_argument("--no-sandbox")
        chrome_options.add_argument("--disable-dev-shm-usage")
        chrome_options.add_argument("--window-size=1280,800") # ウィンドウサイズ指定
        # webdriver_managerを使って自動でドライバをインストール・セットアップ
        service = ChromeService(ChromeDriverManager().install())
        browser_sessions[session_id] = webdriver.Chrome(service=service, options=chrome_options)
    return browser_sessions[session_id]

# --- ルート定義 ---
@app.route('/')
def index():
    """メインページを表示"""
    session_id = os.urandom(24).hex() # 簡単なセッションIDを生成
    return render_template('browser.html', session_id=session_id)

@app.route('/api/get_urls')
def api_get_urls():
    """ExcelからURLリストを取得するAPI"""
    sheet_name = request.args.get('sheet_name', default="完　　柴田様", type=str)
    url_column = request.args.get('url_column', default="HP", type=str)
    try:
        if not os.path.exists(EXCEL_FILE_PATH):
            return jsonify({"error": f"Excelファイルが見つかりません: {EXCEL_FILE_PATH}"}), 404
        df = pd.read_excel(EXCEL_FILE_PATH, sheet_name=sheet_name)
        if url_column not in df.columns:
            return jsonify({"error": f"列 '{url_column}' が見つかりません。"}), 400
        urls = [str(url).strip() for url in df[url_column].dropna() if str(url).strip().lower().startswith('http')]
        return jsonify(urls)
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route('/api/browse', methods=['POST'])
def api_browse():
    """指定されたURLを仮想ブラウザで開き、スクリーンショットを返す"""
    data = request.json
    url = data.get('url')
    session_id = data.get('session_id')
    if not url or not session_id:
        return jsonify({"error": "URLとsession_idが必要です"}), 400

    try:
        browser = get_browser(session_id)
        print(f"Navigating to {url} for session {session_id}")
        browser.get(url)
        # ページが描画されるのを少し待つ
        browser.implicitly_wait(2)
        
        # スクリーンショットを撮ってメモリ上のバイナリデータとして返す
        screenshot = browser.get_screenshot_as_png()
        return send_file(io.BytesIO(screenshot), mimetype='image/png')
    except Exception as e:
        print(f"Error browsing {url}: {e}")
        # エラーが発生したらブラウザを再起動
        if session_id in browser_sessions:
            browser_sessions.pop(session_id).quit()
        return jsonify({"error": str(e)}), 500

@app.route('/api/close_browser', methods=['POST'])
def api_close_browser():
    """ブラウザセッションを終了する"""
    session_id = request.json.get('session_id')
    if session_id in browser_sessions:
        print(f"Closing browser for session: {session_id}")
        browser_sessions.pop(session_id).quit()
    return jsonify({"status": "closed"})

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=8080)