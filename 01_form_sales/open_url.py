import pandas as pd
import webbrowser
import time
import os
from typing import List

# =============================================================================
# 設定項目（ここを編集してください）
# =============================================================================

# Excelファイルのパス
# Windowsの例: r"C:\Users\YourUser\Documents\営業リスト.xlsx"
# macOSの例: r"/Users/YourUser/Documents/営業リスト.xlsx"
# EXCEL_FILE_PATH = r"D:\Downloads\営業リスト　4_1現在.xlsx"
EXCEL_FILE_PATH =r"D:\Documents\05_各仕事\02_みねふじこ\10_俺のクローン\バジンガ営業リスト.xlsx"

# シート名
SHEET_NAME = "完　　柴田様"


SHEET_NAME_COLUMN_NAME_DICT = {"完　　柴田様":"HP"}

# URL列名（例：'A', 'URL', 'サイトURL'など）
URL_COLUMN = SHEET_NAME_COLUMN_NAME_DICT[SHEET_NAME]

# タブを開く間隔（秒）
OPEN_INTERVAL = 3

# 開始・終了
start_row_number = 90
end_row_number = 107

# =============================================================================
# メイン処理関数
# =============================================================================

def read_excel_urls(file_path: str, sheet_name: str, url_column: str) -> List[str]:
    """
    ExcelファイルからURLを読み取る関数
    
    Args:
        file_path (str): Excelファイルのパス
        sheet_name (str): シート名
        url_column (str): URL列名
    
    Returns:
        List[str]: URLのリスト
    """
    try:
        # Excelファイルを読み込み
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        
        # 指定列が存在するかチェック
        if url_column not in df.columns:
            print(f"エラー: 列 '{url_column}' が見つかりません。")
            print(f"利用可能な列: {list(df.columns)}")
            return []
        
        # URL列を取得し、空白セルを除去
        urls = df[url_column].dropna().tolist()
        
        # 空文字列も除去
        urls = [str(url).strip() for url in urls if str(url).strip() != "" and str(url).strip() != "nan"]
        
        return urls
        
    except FileNotFoundError:
        print(f"エラー: ファイル '{file_path}' が見つかりません。")
        return []
    except Exception as e:
        print(f"エラーが発生しました: {e}")
        return []

def validate_url(url: str) -> bool:
    """
    URLの形式をチェックする関数
    
    Args:
        url (str): チェックするURL
    
    Returns:
        bool: 有効なURLの場合True
    """
    url_lower = url.lower()
    return url_lower.startswith('http://') or url_lower.startswith('https://')

def open_url(url: str) -> bool:
    """
    指定したURLをデフォルトのブラウザで開く関数
    
    Args:
        url (str): 開くURL
    
    Returns:
        bool: 成功した場合True
    """
    try:
        webbrowser.open(url, new=2) # new=2で新しいタブで開くことを試みる
        return True
    except Exception as e:
        print(f"URL '{url}' を開く際にエラーが発生しました: {e}")
        return False


def open_urls_with_interval(urls: List[str], interval: int) -> None:
    """
    URLリストを指定間隔でデフォルトのブラウザで開く関数
    
    Args:
        urls (List[str]): URLのリスト
        interval (int): 開く間隔（秒）
    """
    valid_urls = []
    invalid_urls = []
    
    # URLの妥当性をチェック
    for url in urls:
        if validate_url(url):
            valid_urls.append(url)
        else:
            invalid_urls.append(url)
    
    # 無効なURLがある場合は警告
    if invalid_urls:
        print("以下のURLは無効な形式のためスキップします:")
        for url in invalid_urls:
            print(f"  - {url}")
        print()
    
    # 有効なURLがない場合は終了
    if not valid_urls:
        print("開くことができる有効なURLがありません。")
        return
    
    # 確認メッセージ
    print(f"{len(valid_urls)}個のURLを{interval}秒間隔で開きます。")
    user_input = input("続行しますか？ (y/n): ")
    
    if user_input.lower() != 'y':
        print("処理をキャンセルしました。")
        return
    
    # URLを順次開く
    print("\nURLを開いています...")
    for i, url in enumerate(valid_urls, 1):
        print(f"({i}/{len(valid_urls)}) {url}")
        
        if open_url(url):
            print("  → 開きました")
        else:
            print("  → 失敗しました")
        
        # 最後のURL以外は待機
        if i < len(valid_urls):
            print(f"  {interval}秒待機中...")
            time.sleep(interval)
    
    print("\n処理が完了しました。")



def main() -> None:
    """
    メイン処理関数
    """
    print("Excel URL自動開封ツール")
    print("=" * 30)
    print(f"ファイルパス: {EXCEL_FILE_PATH}")
    print(f"シート名: {SHEET_NAME}")
    print(f"URL列: {URL_COLUMN}")
    print(f"開封間隔: {OPEN_INTERVAL}秒")
    print()
    
    # ファイルの存在確認
    if not os.path.exists(EXCEL_FILE_PATH):
        print(f"エラー: ファイル '{EXCEL_FILE_PATH}' が存在しません。")
        print("EXCEL_FILE_PATHを正しいパスに設定してください。")
        return
    
    # ExcelからURLを読み取り
    print("ExcelファイルからURLを読み取り中...")
    urls = read_excel_urls(EXCEL_FILE_PATH, SHEET_NAME, URL_COLUMN)
    
    # 開くURLを絞り込む
    urls = urls[start_row_number:end_row_number]
    
    if not urls:
        print("読み取れるURLがありませんでした。")
        return
    
    print(f"{len(urls)}個のURLを読み取りました。")
    print()
    
    # URLを順次開く
    open_urls_with_interval(urls, OPEN_INTERVAL)

# =============================================================================
# 実行部分
# =============================================================================

if __name__ == "__main__":
    main()
