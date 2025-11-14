"""
営業メール自動生成システム
ExcelからURLを取得し、企業情報を分析して「俺のクローン」サービスの営業メールを生成
"""

import os
import sys
import time
import logging
import pandas as pd
from datetime import datetime
from typing import List, Dict, Optional, Tuple
from urllib.parse import urljoin, urlparse
import requests
import shutil
import tempfile
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, WebDriverException
from openai import OpenAI
from openpyxl import load_workbook

# =============================================================================
# 設定とグローバル変数
# =============================================================================

# ファイルパスとシート設定
EXCEL_FILE_PATH = r"D:\dev\20_fujiko\01_form_sales\ノビ株Biz営業リスト.xlsx"
EXCEL_WRITE_PATH = EXCEL_FILE_PATH
EDGE_PATH = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
SHEET_NAME = "SB助言業"
SHEET_NAME_COLUMN_NAME_DICT = {"フォーム営業履歴": "url", "SB助言業": "url", "company_list (1)": "url"}
URL_COLUMN = SHEET_NAME_COLUMN_NAME_DICT[SHEET_NAME]
FOCUS_SUMMARY_COLUMN = "注力領域要約"
BODY_COLUMN = "本文"     # 本文出力列
SPLIT_SYMBOL = "###SPLIT###"  # 件名と本文の分割記号

# 処理設定
OPEN_INTERVAL = 1.5  # タブを開く間隔（秒）
FORCE_REPROCESS = True  # 既存の要約有無に関わらず全件処理する
MAX_PAGES_PER_SITE = 10  # サイトあたりの最大回遊ページ数
PAGE_LOAD_TIMEOUT = 10  # ページ読み込みタイムアウト（秒）
REQUEST_TIMEOUT = 10  # リクエストタイムアウト（秒）

# 処理範囲
start_row_number = 0
end_row_number = 1000

# OpenAI設定 現在は2025年12月のため、gpt-5-mini-2025-08-07がリリース済み。
OPENAI_MODEL = "gpt-5-mini-2025-08-07" 
MAX_TOKENS = 1000  # 営業メール生成時の最大トークン数

# 弊社サービス情報
OUR_SERVICE_INFO = """
## ✅ ノビ株とは

- **過去6ヶ月間、株価が安定して上昇している銘柄を抽出するITツール。**
- 日本株 約4,000銘柄、米国株 約4,900銘柄に対応。
- データソース：Yahoo!ファイナンス
  - 日本株：毎日18時ごろ更新
  - 米国株：毎朝6時ごろ更新
- 中期の上昇傾向に注目しており、毎日大きく変動しない“安定銘柄”が分かる。
- 投資助言ではなく、**純粋なデータ抽出ツール（助言業登録は不要）**。
- 10年のAI研究による数学モデルを使用し、**特許出願中**。

---

## ✅ ノビ株Bizとは（B2Bサービス）

あなたのサービスの契約者向けに「ノビ株」を**無料プレゼント**できる仕組み。

- 投資スクール・資産形成コミュニティ・助言業者などに最適。
- 契約率・継続率を上げるための“興味・信頼づくりツール”。
- お客様は「伸びている銘柄を知りたい」という強い動機で個別相談に来るため、
  **相談参加率・契約率が向上**。
- 利用者の声：平均満足度 4.9（ココナラレビュー）

---

## ✅ B2Bで解決できる3つの課題

### 1. 差別化が弱い
- インデックス投資以外の提案が難しい
- 既存サービスとの独自性が低い
- マーケ予算や制作リソースを割けない

👉 **ノビ株Bizなら**：特許出願中の独自ツールで差別化可能。固定費0円。

### 2. 契約率が低い
- 興味はあるが申込につながらない
- 初心者層ばかりで伸び悩む
- “ながら参加”が多く関心が低い

👉 **ノビ株Bizなら**：ノビ株を知りたくて相談に来る。契約率2倍も。

### 3. 契約期間が短い
- 継続する理由が弱い
- 仕組み化できていない
- コミュニティが続かない

👉 **ノビ株Bizなら**：毎日銘柄更新＝継続利用が自然に増える。

---

## ✅ ノビ株Bizの価値

### ● 独自ツールとして差別化
- 特許出願中の独自アルゴリズム
- "魅力的な個別株"が毎日届く

### ● ノビ株が“次回相談を動かす”
- 無料プレゼント ⇒ 相談 ⇒ 契約への動線が自然に作れる
- 初心者〜プロまで幅広く刺さる

### ● 継続率アップ
- 最新20銘柄を毎日提供
- コミュニティ内の共通話題としても使える

---

## ✅ 活用シーン

### ● マーケティング・営業
- 説明会・個別相談の参加率アップ
- 契約者へは毎日トップ20銘柄を提供

### ● レポート制作
- 有料会員向けの月次/週次レポートの定型化
- ノビ株データを使った独自資料も作成可能

---

## ✅ 料金

### ● まずは無料でお試し
- **無料登録：最新1銘柄が見られる**
- 無料版はずっと無料

### ● 成果報酬型
- 顧客が貴社サービスに新規契約したときのみ：
  **1件あたり 160円（税込）〜**

👉 固定費0円、導入リスクなし。

---

## ✅ 成果事例

### 株式会社LIBERTY S社長コメント
- 個別相談参加率：**1.9倍**
- 契約率：**1.5倍**

理由：
> 「ノビ株を見たいから相談に参加する」流れが自然にでき、売上につながった。

---

## ✅ FAQ（主要項目）

### ● 本当に儲かる？
→ 利益を保証するツールではありません。投資判断は利用者自身で行います。

### ● どのくらいの銘柄に対応？
→ 日本株4,000銘柄、米国株4,900銘柄。

### ● 無料でどこまで使える？
→ 各市場の上位20銘柄のうち「10位の1銘柄」が閲覧可能。

### ● 有料化の仕組みは？
→ 一般的なサブスクではなく、**貴社サービスで契約が成立したときのみ成果報酬が発生**。

### ● 投資助言業登録は必要？
→ ノビ株は助言を行わないため不要。（貴社が助言する場合は別途必要）

### ● 導入期間は？
→ 申請後すぐ利用できます。

---

## ✅ 最後に
ノビ株Bizは、
- **問い合わせ増加**
- **契約率アップ**
- **継続率アップ**
- **顧客満足度アップ**

を“自然に”生み出す投資ツールです。

**無料で始められ、導入リスクゼロ。**
まずはアプリを使ってみてください。
"""

# =============================================================================
# ログ設定
# =============================================================================

def setup_logging() -> logging.Logger:
    """
    ログ設定を初期化する
    
    Returns:
        logging.Logger: 設定されたロガー
    """
    # ログディレクトリを作成
    log_dir = "logs"
    os.makedirs(log_dir, exist_ok=True)
    
    # ログファイル名（日時付き）
    log_filename = f"sales_email_generator_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
    log_filepath = os.path.join(log_dir, log_filename)
    
    # ログ設定
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler(log_filepath, encoding='utf-8'),
            logging.StreamHandler(sys.stdout)
        ]
    )
    
    logger = logging.getLogger(__name__)
    logger.info(f"ログファイルを作成しました: {log_filepath}")
    return logger


def setup_openai_client() -> OpenAI:
    """
    OpenAIクライアントを設定する
    
    Returns:
        OpenAI: 設定されたOpenAIクライアント
    """
    api_key = os.environ.get('OPENAI_API_KEY')
    if not api_key:
        raise ValueError("OPENAI_API_KEY環境変数が設定されていません")
    
    try:
        client = OpenAI(api_key=api_key, timeout=900.0)
        # 接続テスト（簡単なAPIコールを実行）
        test_response = client.chat.completions.create(
            model=OPENAI_MODEL,
            messages=[{"role": "user", "content": "Hello"}]
        )
        print(f"OpenAI API接続テスト成功（モデル: {OPENAI_MODEL}）")
        return client
    except Exception as e:
        raise ValueError(f"OpenAI API接続エラー: {str(e)}")

# =============================================================================
# ユーティリティ関数
# =============================================================================

def check_environment_variables() -> bool:
    """
    必要な環境変数が設定されているかチェックする
    
    Returns:
        bool: すべての環境変数が設定されている場合True
    """
    required_vars = ['OPENAI_API_KEY']
    missing_vars = []
    
    for var in required_vars:
        if not os.environ.get(var):
            missing_vars.append(var)
    
    if missing_vars:
        print(f"エラー: 以下の環境変数が設定されていません: {missing_vars}")
        return False
    
    print("必要な環境変数がすべて設定されています ✓")
    return True

def is_valid_url(url: str) -> bool:
    """
    URLが有効かどうかをチェックする
    
    Args:
        url (str): チェックするURL
        
    Returns:
        bool: 有効なURLの場合True
    """
    try:
        parsed = urlparse(url)
        return bool(parsed.netloc) and bool(parsed.scheme)
    except Exception:
        return False

def normalize_url(url: str) -> str:
    """
    URLを正規化する（httpスキームを追加など）
    
    Args:
        url (str): 正規化するURL
        
    Returns:
        str: 正規化されたURL
    """
    if not url:
        return ""
    
    url = url.strip()
    if not url.startswith(('http://', 'https://')):
        url = 'https://' + url
    
    return url

# =============================================================================
# Excel操作関数
# =============================================================================

def load_excel_data() -> Tuple[pd.DataFrame, bool]:
    """
    Excelファイルからデータを読み込む
    
    Returns:
        Tuple[pd.DataFrame, bool]: DataFrameと成功フラグ
    """
    try:
        global EXCEL_WRITE_PATH
        if not os.path.exists(EXCEL_FILE_PATH):
            print(f"エラー: Excelファイルが見つかりません: {EXCEL_FILE_PATH}")
            return pd.DataFrame(), False
        
        try:
            # 共有違反やCRC対策のため一時ファイルへコピーして読む
            tmp_dir = tempfile.gettempdir()
            tmp_path = os.path.join(tmp_dir, f"excel_tmp_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
            shutil.copyfile(EXCEL_FILE_PATH, tmp_path)
            df = pd.read_excel(tmp_path, sheet_name=SHEET_NAME)
        except Exception:
            wb = load_workbook(EXCEL_FILE_PATH, read_only=True, data_only=True)
            sheet_names = wb.sheetnames
            target_sheet = SHEET_NAME if SHEET_NAME in sheet_names else sheet_names[0]
            ws = wb[target_sheet]
            rows = [[cell for cell in row] for row in ws.iter_rows(values_only=True)]
            if not rows:
                raise ValueError("Excelシートが空です")
            header = [str(h) if h is not None else f"col_{i}" for i, h in enumerate(rows[0])]
            data = rows[1:]
            df = pd.DataFrame(data, columns=header)
        EXCEL_WRITE_PATH = EXCEL_FILE_PATH
        
        # 本文列が存在しない場合は作成
        if BODY_COLUMN not in df.columns:
            df[BODY_COLUMN] = ""
            print(f"'{BODY_COLUMN}'列を作成しました")
        if FOCUS_SUMMARY_COLUMN not in df.columns:
            df[FOCUS_SUMMARY_COLUMN] = ""
            print(f"'{FOCUS_SUMMARY_COLUMN}'列を作成しました")
        df[BODY_COLUMN] = df[BODY_COLUMN].fillna("")
        df[FOCUS_SUMMARY_COLUMN] = df[FOCUS_SUMMARY_COLUMN].fillna("")
        
        
        print(f"Excelファイルを読み込みました: {len(df)}行")
        return df, True
        
    except Exception as e:
        print(f"Excel読み込みエラー: {str(e)}")
        try:
            backup_path = EXCEL_FILE_PATH.replace('.xlsx', '_autosave.xlsx')
            if os.path.exists(backup_path):
                try:
                    tmp_dir = tempfile.gettempdir()
                    tmp_bak = os.path.join(tmp_dir, f"excel_bak_tmp_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
                    shutil.copyfile(backup_path, tmp_bak)
                    df = pd.read_excel(tmp_bak, sheet_name=SHEET_NAME)
                except Exception:
                    wb = load_workbook(backup_path, read_only=True, data_only=True)
                    sheet_names = wb.sheetnames
                    target_sheet = SHEET_NAME if SHEET_NAME in sheet_names else sheet_names[0]
                    ws = wb[target_sheet]
                    rows = [[cell for cell in row] for row in ws.iter_rows(values_only=True)]
                    if not rows:
                        raise ValueError("バックアップExcelシートが空です")
                    header = [str(h) if h is not None else f"col_{i}" for i, h in enumerate(rows[0])]
                    data = rows[1:]
                    df = pd.DataFrame(data, columns=header)
                if BODY_COLUMN not in df.columns:
                    df[BODY_COLUMN] = ""
                if FOCUS_SUMMARY_COLUMN not in df.columns:
                    df[FOCUS_SUMMARY_COLUMN] = ""
                df[BODY_COLUMN] = df[BODY_COLUMN].fillna("")
                df[FOCUS_SUMMARY_COLUMN] = df[FOCUS_SUMMARY_COLUMN].fillna("")
                EXCEL_WRITE_PATH = backup_path
                print(f"バックアップから読み込みました: {len(df)}行")
                return df, True
        except Exception as e2:
            print(f"バックアップ読み込みエラー: {str(e2)}")
        return pd.DataFrame(), False

def save_email_to_excel(df: pd.DataFrame, row_index: int, subject: str, body: str) -> bool:
    """
    生成した営業メールをExcelファイルに保存する
    
    Args:
        df (pd.DataFrame): DataFrame
        row_index (int): 行インデックス
        subject (str): 件名
        body (str): 本文
        
    Returns:
        bool: 保存成功フラグ
    """
    try:
        # 件名列と本文列に値を設定
        # 旧仕様互換：件名は使用しないため本文のみ更新
        df.loc[row_index, BODY_COLUMN] = body
        
        # Excelファイルに保存
        if not atomic_save_excel(df):
            return False
        
        return True
        
    except Exception as e:
        print(f"Excel保存エラー (行{row_index}): {str(e)}")
        return False

def save_focus_summary_to_excel(df: pd.DataFrame, row_index: int, summary: str) -> bool:
    try:
        df.loc[row_index, FOCUS_SUMMARY_COLUMN] = summary
        if not atomic_save_excel(df):
            return False
        return True
    except Exception as e:
        print(f"Excel保存エラー (要約 行{row_index}): {str(e)}")
        return False

def save_letter_to_excel(df: pd.DataFrame, row_index: int, letter: str) -> bool:
    try:
        df.loc[row_index, BODY_COLUMN] = letter
        if not atomic_save_excel(df):
            return False
        return True
    except Exception as e:
        print(f"Excel保存エラー (手紙 行{row_index}): {str(e)}")
        return False

def commit_excel(df: pd.DataFrame) -> bool:
    return atomic_save_excel(df)

def atomic_save_excel(df: pd.DataFrame) -> bool:
    try:
        global EXCEL_WRITE_PATH
        target_dir = os.path.dirname(EXCEL_WRITE_PATH) or os.getcwd()
        tmp_path = os.path.join(target_dir, f"~excel_write_tmp_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.xlsx")
        with pd.ExcelWriter(tmp_path, mode='w') as writer:
            df.to_excel(writer, sheet_name=SHEET_NAME, index=False)
        try:
            os.replace(tmp_path, EXCEL_WRITE_PATH)
            return True
        except Exception as e:
            try:
                backup_path = EXCEL_WRITE_PATH.replace('.xlsx', '_autosave.xlsx')
                os.replace(tmp_path, backup_path)
                try:
                    logging.getLogger(__name__).info(f"保存先をバックアップへ切替: {backup_path}")
                except Exception:
                    pass
                EXCEL_WRITE_PATH = backup_path
                return True
            except Exception as e2:
                try:
                    logging.getLogger(__name__).error(f"保存失敗: {str(e)} / バックアップ保存失敗: {str(e2)}")
                except Exception:
                    pass
                return False
    except Exception as e:
        try:
            logging.getLogger(__name__).error(f"一時保存失敗: {str(e)}")
        except Exception:
            pass
        return False

def compute_target_indices(df: pd.DataFrame, start_idx: int, end_idx: int) -> List[int]:
    try:
        idx_range = list(range(start_idx, end_idx))
        col = df.loc[idx_range, FOCUS_SUMMARY_COLUMN]
        mask = col.isna() | col.astype(str).str.strip().eq("")
        return [idx for idx, m in zip(idx_range, mask.tolist()) if m]
    except Exception:
        return list(range(start_idx, end_idx))

# 旧メール分割機能は不要のため削除

# =============================================================================
# Webスクレイピング関数
# =============================================================================

def create_chrome_driver(js_enabled: bool = False) -> webdriver.Chrome:
    """
    Chromeヘッドレスドライバーを作成する
    
    Returns:
        webdriver.Chrome: 設定されたChromeドライバー
    """
    options = Options()
    options.add_argument('--headless')
    options.add_argument('--no-sandbox')
    options.add_argument('--disable-dev-shm-usage')
    options.add_argument('--disable-gpu')
    options.add_argument('--window-size=1920,1080')
    options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36')
    
    if not js_enabled:
        prefs = {"profile.managed_default_content_settings.javascript": 2}
        options.add_experimental_option("prefs", prefs)
    
    driver = webdriver.Chrome(options=options)
    driver.set_page_load_timeout(PAGE_LOAD_TIMEOUT)
    
    return driver

# def discover_target_pages(driver: webdriver.Chrome, base_url: str) -> List[Tuple[str, int]]:
#     try:
#         driver.get(base_url)
#         WebDriverWait(driver, PAGE_LOAD_TIMEOUT).until(EC.presence_of_element_located((By.TAG_NAME, "body")))
#         anchors = driver.find_elements(By.TAG_NAME, "a")
#         base_domain = urlparse(base_url).netloc
#         targets: List[Tuple[str, int]] = []
#         for a in anchors:
#             href = a.get_attribute("href")
#             text = (a.text or "").lower()
#             if not href:
#                 continue
#             full = urljoin(base_url, href)
#             parsed = urlparse(full)
#             if parsed.netloc != base_domain:
#                 continue
#             score = 0
#             path = (parsed.path or "").lower()
#             if any(k in path for k in ["ir", "investor", "integrated", "csr", "news", "press", "service", "services", "products", "business", "strategy", "plan"]):
#                 score += 3
#             if any(k in text for k in ["投資家向け", "統合報告", "中期経営計画", "決算", "IR", "ニュース", "プレス", "事業", "サービス", "製品", "重点", "戦略"]):
#                 score += 4
#             if score > 0:
#                 targets.append((full, score))
#         dedup: Dict[str, int] = {}
#         for url_s, s in targets:
#             if url_s not in dedup or s > dedup[url_s]:
#                 dedup[url_s] = s
#         sorted_urls = sorted(dedup.items(), key=lambda x: x[1], reverse=True)
#         return sorted_urls[:MAX_PAGES_PER_SITE]
#     except Exception:
#         return []

def fetch_page_text(url: str) -> str:
    try:
        headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
        r = requests.get(url, timeout=REQUEST_TIMEOUT, headers=headers)
        if r.status_code != 200:
            return ""
        soup = BeautifulSoup(r.text, "html.parser")
        for tag in soup(["script", "style", "noscript", "header", "footer", "nav", "aside"]):
            tag.decompose()
        text = soup.get_text(separator=" ")
        text = " ".join(text.split())
        if len(text) < 200:
            try:
                d = create_chrome_driver(js_enabled=True)
                t = extract_text_from_page(d, url)
                d.quit()
                return t if isinstance(t, str) else ""
            except Exception:
                return text
        return text
    except Exception:
        return ""

def collect_focus_text(url: str, logger: logging.Logger) -> str:
    if not is_valid_url(url):
        return f"無効なURL: {url}"
    url = normalize_url(url)
    driver = None
    try:
        driver = create_chrome_driver()
        main_text = fetch_page_text(url)
        agg = ""
        if main_text:
            agg += f"メイン: {main_text}\n\n"
        targets = discover_target_pages(driver, url)
        count = 0
        for u, _s in targets:
            if count >= MAX_PAGES_PER_SITE - 1:
                break
            t = fetch_page_text(u)
            if t:
                agg += f"{u}: {t}\n\n"
                count += 1
        if not agg:
            return "抽出失敗"
        return agg
    except Exception as e:
        logger.error(str(e))
        return f"スクレイピングエラー: {str(e)}"
    finally:
        if driver:
            driver.quit()

def clamp_text_length(s: str, limit: int) -> str:
    try:
        return s[:limit]
    except Exception:
        return s

def is_empty_cell(val) -> bool:
    try:
        if val is None:
            return True
        if pd.isna(val):
            return True
        txt = str(val).strip()
        return txt == "" or txt.lower() == "nan"
    except Exception:
        return False

def generate_focus_summary(pages_text: str, openai_client: OpenAI, logger: logging.Logger) -> str:
    try:
        max_len = 8000
        if len(pages_text) > max_len:
            pages_text = pages_text[:max_len] + "..."
        system_prompt = "あなたは上場企業の経営資料を読み解くプロのアナリストです。"
        user_prompt = (
            "会社の公式ホームページから階層的に読み込み、\n\n"
            "『この企業が現在経営上注力している領域』を、企業自身が使っている言葉・表現を用い、専門用語を崩さず約700文字でまとめてください。注意点として、商品の強みなどではなく、経営上強化している・課題になっているポイントをまとめてください。\n\n"
            "【参照すべきページ】\n- 事業紹介ページ・サービス紹介\n- 中期経営計画・統合報告書（統合レポート）\n- 決算説明資料などIR資料\n- ニュースリリース・プレスリリース\n\n"
            "【要件】\n- 企業が“重点戦略”として掲げている領域を優先し、抽象語より具体的な表現を使う\n- サイト上で重要なキーワード（固有名詞・施策名・戦略用語）を積極的に採用する\n- 推測しすぎず、実際に読み取れる事実ベースでまとめる\n- ノビ株BizというB2Bの集客&営業強化事業の提案に後続利用できるよう、『何に注力している企業なのか』が一読で理解できる構造にする\n\n"
            "【注記（抽出失敗時の対応）】\n- 抽出本文に十分な情報がない場合は、企業サイトから読み取れる事業内容をB2B目線で約700文字に要約してください。\n\n"
            "【抽出本文】\n" + pages_text
        )
        resp = openai_client.chat.completions.create(
            model=OPENAI_MODEL,
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt}
            ]
        )
        out = resp.choices[0].message.content.strip()
        return out
    except Exception as e:
        logger.error(str(e))
        return f"要約生成エラー: {str(e)}"

def generate_ceo_letter(company_name: str, focus_text: str, openai_client: OpenAI, logger: logging.Logger) -> str:
    try:
        max_len = 6000
        if len(focus_text) > max_len:
            focus_text = focus_text[:max_len] + "..."
        system_prompt = "あなたは、投資・金融分野に特化したB2Bマーケティングコンサルタントです。"
        user_prompt = (
            f"以下に、{company_name} の“現在注力している領域”をまとめた文章があります。\n"
            "この内容を参照しつつ、ノビ株Bizがどのように注力領域に寄与できるかを、\n"
            "社長向けの手紙形式で端的・論理的に提案してください。ステップバイステップで作成してください。\n\n"
            "【参照テキスト：注力領域】\n<<<BEGIN>>>\n" + focus_text + "\n<<<END>>>\n\n"
            "【ゴール】\n- 注力領域に対し、ノビ株Bizがいかに貢献できるかを伝える\n- 企業が使っているキーワード／戦略表現をできるだけ自然に手紙へ織り込む\n- CEOが30秒で読んで理解できるように、冗長さゼロでまとめる\n- ただし読みやすいように改行を適切に入れてください。\n\n"
            "【手紙の要件】\n- 社長宛の丁寧な手紙文（です／ます調）\n- 400〜700字で、読みやすい段落構成\n- 「注力領域 → 提供価値 → 期待効果」の因果関係を明確に意識して手紙の本文にしてください。なお、手紙なので提供価値は～とか書くのは違和感なので書かないでください。\n"
            "- 考える際、企業の複数の注力領域のうちどれが、ノビ株Bizのどの特徴で貢献できるかを精一杯考えてください。つまり注力領域と貢献領域の論理的・因果関係的に最もマッチする部分を考え、その注力領域とその貢献内容で提案してください\n"
            "- 営業色やノビ株Bizの説明感を出しすぎず、経営上のメリットを中心に、論理的に因果関係が成立しているかを意識して考え、自然な論理展開で、時には枕詞を使いながら記述してください。\n"
            "- 一番初めには'「〇〇」のご提案'と、企業が使っているキーワードを使ったタイトルを記載してください。\n - タイトルの次は'拝啓'と記載し、会社名や代表者名は記載しないでください。最後は次を記載して終えてください。'敬具 ノビ株ラボ 代表 及川大智 令和7年11月〇日'\n\n"
            "【注記（要約が不十分な場合の対応）】\n- 上記の参照テキストが注力領域ではなく一般的な事業内容の要約であっても、提案に必要な文脈として扱ってください。\n- 抽出失敗や不明点を本文に書かないでください。\n- 最後の締めくくりは、弊社からお電話を差し上げることを記載してください。\n\n"
            "【例文】「受講生が自ら情報を取りに行き、講座後の離脱を防ぐ」ノビ株Bizのご提案\n"
            "拝啓　時下ますますご発展のこととお慶び申し上げます。\n"
            "ノビ株Bizを運営しております及川大智と申します。\n"
            "ご提案の機会をいただきたくご連絡いたしました。\\\\\n"
            "突然のお手紙を差し上げるご無礼をお許しください。\\\\\n"
            "\\\\\n"
            "貴社が「受講生が自ら情報を取りに行ける投資家になる仕組みづくり」や「講座後の離脱を防ぐ長期的な学習導線の構築」に注力されている点を拝見し、大変共感いたしました。特に、講座依存ではなく“日々触れる情報”を通じて投資判断力を育てる教育設計に取り組まれている姿勢に深く感銘を受けました。\\\\\n"
            "\\\\\n"
            "この“日常的な情報接触の仕組み”を強化するために、ノビ株Bizが必ずお役に立てると考えております。\\\\\n"
            "ノビ株Bizは、直近6ヶ月安定して伸びている銘柄だけを毎日抽出する仕組みで、受講生が「今日の市場で何が伸びているか」を自然に目にする習慣を生みます。これは貴社の重視される実践的な相場感の醸成 → 行動定着にそのまま直結いたします。\\\\\n"
            "\\\\\n"
            "さらに、ノビ株Bizを“無料プレゼント”として提供することで、受講前に強い興味を喚起し、個別相談への参加率・申込率の向上にもつながります。実際に導入企業では、相談参加率1.9倍、契約率1.5倍という成果が出ており、貴社の集客導線と教育成果の両面を強化できると確信しております。\\\\\n"
            "\\\\\n"
            "一度ご提案の機会を頂戴できますでしょうか。後日あらためてご連絡させていただきます。\\\\\n"
            "向寒の折、くれぐれもご自愛ください。\\\\\n"
            "敬具\"\n"
            "【参照：ノビ株Bizの要点】\n" + OUR_SERVICE_INFO
        )
        out = ""
        try:
            if hasattr(openai_client, "responses"):
                resp = openai_client.with_options(timeout=900.0).responses.create(
                    model="gpt-5-2025-08-07",
                    instructions=system_prompt,
                    input=user_prompt,
                    service_tier="flex",
                )
                out = getattr(resp, "output_text", "").strip()
                if not out:
                    try:
                        out = resp.output[0].content[0].text.value.strip()
                    except Exception:
                        pass
            else:
                resp = openai_client.with_options(timeout=900.0).chat.completions.create(
                    model="gpt-5-2025-08-07",
                    messages=[
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": user_prompt}
                    ]
                )
                out = resp.choices[0].message.content.strip()
        except Exception:
            try:
                resp2 = openai_client.chat.completions.create(
                    model="gpt-5-2025-08-07",
                    messages=[
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": user_prompt}
                    ]
                )
                out = resp2.choices[0].message.content.strip()
            except Exception as e2:
                raise e2
        if not out:
            return "提案手紙生成エラー: テキスト出力が空です"
        return out
        
    except Exception as e:
        logger.error(str(e))
        return f"提案手紙生成エラー: {str(e)}"

def fetch_page_links(url: str) -> List[Tuple[str, str]]:
    try:
        headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
        r = requests.get(url, timeout=REQUEST_TIMEOUT, headers=headers)
        if r.status_code != 200:
            return []
        soup = BeautifulSoup(r.text, "html.parser")
        links: List[Tuple[str, str]] = []
        for a in soup.find_all("a"):
            href = a.get("href")
            text = (a.get_text() or "").strip()
            if href:
                full = urljoin(url, href)
                links.append((full, text))
        return links
    except Exception:
        return []

def discover_target_pages(driver: webdriver.Chrome, base_url: str) -> List[Tuple[str, int]]:
    try:
        base_domain = urlparse(base_url).netloc
        visited: set = set()
        queue: List[str] = [base_url]
        scored: Dict[str, int] = {}
        def score(url_s: str, text: str, depth_level: int) -> int:
            s = 0
            p = (urlparse(url_s).path or "").lower()
            t = (text or "").lower()
            if any(k in p or k in t for k in ["medium-term", "中期", "中期経営計画", "経営計画", "management-plan", "mid-term"]):
                s += 14
            if any(k in p or k in t for k in ["integrated-report", "integrated", "統合報告", "統合レポート"]):
                s += 10
            if any(k in p or k in t for k in ["/ir", "investor", "決算説明", "presentation", "説明会資料"]):
                s += 10
            if any(k in p or k in t for k in ["strategy", "戦略", "重点戦略", "成長戦略", "経営方針", "方針", "vision", "ビジョン", "mission", "ミッション", "value", "バリュー"]):
                s += 9
            if any(k in p or k in t for k in ["investment-philosophy", "投資哲学", "運用方針", "投資方針", "運用戦略", "投資戦略", "portfolio", "アロケーション"]):
                s += 8
            if any(k in p or k in t for k in ["education", "school", "academy", "curriculum", "training", "seminar", "金融教育", "スクール", "講座", "カリキュラム", "アカデミー", "研修", "セミナー", "説明会"]):
                s += 7
            if any(k in p or k in t for k in ["performance", "運用実績", "実績", "パフォーマンス", "成績", "成功事例", "導入事例"]):
                s += 6
            if any(k in p or k in t for k in ["research", "report", "analysis", "insight", "market", "リサーチ", "レポート", "市場", "市場分析", "分析"]):
                s += 5
            if any(k in p or k in t for k in ["/services", "/service", "/products", "/product", "/business", "事業", "サービス", "製品", "ソリューション"]):
                s += 5
            if any(k in p or k in t for k in ["/company", "/about", "/corporate", "/profile", "企業情報", "会社概要", "group", "グループ"]):
                s += 4
            if ".pdf" in p or "pdf" in t:
                s += 4
            s += max(0, 4 - depth_level)
            return s
        depth = 0
        while queue and len(scored) < MAX_PAGES_PER_SITE * 3 and depth < 3:
            current = queue.pop(0)
            if current in visited:
                continue
            visited.add(current)
            links = fetch_page_links(current)
            for full, text in links:
                parsed = urlparse(full)
                if parsed.netloc != base_domain:
                    continue
                s = score(full, text, depth)
                if s > 0:
                    if full not in scored or s > scored[full]:
                        scored[full] = s
                if len(queue) < MAX_PAGES_PER_SITE * 2:
                    queue.append(full)
            depth += 1
        sorted_urls = sorted(scored.items(), key=lambda x: x[1], reverse=True)
        if sorted_urls:
            try:
                sample = [f"{u} (score={s})" for u, s in sorted_urls[:MAX_PAGES_PER_SITE]]
                logging.getLogger(__name__).info(f"選定URL: {len(sorted_urls)}件 → 上位採用: {len(sample)} | {sample}")
            except Exception:
                pass
        return sorted_urls[:MAX_PAGES_PER_SITE]
    except Exception:
        return []

def extract_text_from_page(driver: webdriver.Chrome, url: str) -> str:
    """
    指定URLからテキストを抽出する
    
    Args:
        driver (webdriver.Chrome): Webドライバー
        url (str): 抽出するURL
        
    Returns:
        str: 抽出されたテキスト
    """
    try:
        driver.get(url)
        
        # ページ読み込み待機
        WebDriverWait(driver, PAGE_LOAD_TIMEOUT).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
        
        # ページのテキストを取得
        body = driver.find_element(By.TAG_NAME, "body")
        text = body.text
        
        # 改行とスペースを整理
        text = ' '.join(text.split())
        
        return text
        
    except TimeoutException:
        return f"タイムアウト: {url}"
    except WebDriverException as e:
        return f"ドライバーエラー: {str(e)}"
    except Exception as e:
        return f"ページ抽出エラー: {str(e)}"

def get_internal_links(driver: webdriver.Chrome, base_url: str) -> List[str]:
    """
    ページから内部リンクを取得する
    
    Args:
        driver (webdriver.Chrome): Webドライバー
        base_url (str): ベースURL
        
    Returns:
        List[str]: 内部リンクのリスト
    """
    try:
        links = []
        base_domain = urlparse(base_url).netloc
        
        # aタグのhref属性を取得
        link_elements = driver.find_elements(By.TAG_NAME, "a")
        
        for element in link_elements:
            href = element.get_attribute("href")
            if href:
                # 絶対URLに変換
                full_url = urljoin(base_url, href)
                
                # 同一ドメインかチェック
                if urlparse(full_url).netloc == base_domain:
                    links.append(full_url)
        
        # 重複を除去
        return list(set(links))
        
    except Exception as e:
        print(f"リンク取得エラー: {str(e)}")
        return []

def scrape_company_info(url: str, logger: logging.Logger) -> str:
    """
    企業サイトから情報を収集する
    
    Args:
        url (str): 企業サイトのURL
        logger (logging.Logger): ロガー
        
    Returns:
        str: 収集した企業情報
    """
    if not is_valid_url(url):
        error_msg = f"無効なURL: {url}"
        logger.error(error_msg)
        return error_msg
    
    url = normalize_url(url)
    logger.info(f"企業情報収集開始: {url}")
    
    driver = None
    try:
        driver = create_chrome_driver()
        
        # メインページのテキストを取得
        main_text = extract_text_from_page(driver, url)
        
        if "エラー" in main_text:
            logger.warning(f"メインページ取得失敗: {main_text}")
            return f"サイト接続エラー: {main_text}"
        
        all_text = f"メインページ: {main_text}\n\n"
        
        # 内部リンクを取得
        internal_links = get_internal_links(driver, url)
        logger.info(f"内部リンク取得: {len(internal_links)}件")
        
        # 最大ページ数まで回遊
        visited_count = 1  # メインページをカウント
        
        for link in internal_links[:MAX_PAGES_PER_SITE - 1]:  # メインページ分を引く
            if visited_count >= MAX_PAGES_PER_SITE:
                break
            
            logger.info(f"ページ回遊 {visited_count + 1}/{MAX_PAGES_PER_SITE}: {link}")
            
            page_text = extract_text_from_page(driver, link)
            
            if not page_text.startswith(("タイムアウト", "エラー")):
                all_text += f"ページ{visited_count + 1}: {page_text}\n\n"
                visited_count += 1
                
                # 間隔を空ける
                time.sleep(1)
            else:
                logger.warning(f"ページ取得スキップ: {page_text}")
        
        logger.info(f"企業情報収集完了: {visited_count}ページ取得")
        return all_text
        
    except Exception as e:
        error_msg = f"スクレイピングエラー: {str(e)}"
        logger.error(error_msg)
        return error_msg
        
    finally:
        if driver:
            driver.quit()


# =============================================================================
# メイン処理関数
# =============================================================================

def process_single_company(df: pd.DataFrame, row_index: int, openai_client: OpenAI, logger: logging.Logger) -> bool:
    """
    単一企業の処理を実行する
    
    Args:
        df (pd.DataFrame): DataFrame
        row_index (int): 処理する行のインデックス
        openai_client (OpenAI): OpenAIクライアント
        logger (logging.Logger): ロガー
        
    Returns:
        bool: 処理成功フラグ
    """
    try:
        # URLを取得
        url = df.loc[row_index, URL_COLUMN]
        
        if pd.isna(url) or not url:
            error_msg = "URLが空です"
            logger.warning(f"行{row_index + 2}: {error_msg}")
            save_letter_to_excel(df, row_index, f"エラー: {error_msg}")
            return False
        
        company_name = df.loc[row_index, 'company'] if 'company' in df.columns else (df.loc[row_index, df.columns[0]] if len(df.columns) > 0 else "企業名不明")
        logger.info(f"行{row_index + 2}: {company_name} - {url}")
        
        current_summary_val = df.loc[row_index, FOCUS_SUMMARY_COLUMN] if FOCUS_SUMMARY_COLUMN in df.columns else ""
        current_summary = "" if pd.isna(current_summary_val) or str(current_summary_val).strip() in ("", "nan") else str(current_summary_val).strip()
        focus_text_for_letter = ""
        if current_summary:
            focus_text_for_letter = current_summary
        else:
            print(f"  注力ページ抽出・本文集約中...")
            focus_text = collect_focus_text(url, logger)
            if focus_text.startswith(("エラー", "無効", "抽出失敗", "スクレイピングエラー", "サイト接続エラー")):
                logger.error(f"行{row_index + 2}: 注力ページ抽出失敗 - {focus_text}")
                # フォールバックとして企業情報収集テキストを保存（空欄時のみ）
                fallback_info = scrape_company_info(url, logger)
                if not fallback_info.startswith(("エラー", "無効", "サイト接続エラー")):
                    if is_empty_cell(df.loc[row_index, FOCUS_SUMMARY_COLUMN]):
                        saved = save_focus_summary_to_excel(df, row_index, fallback_info)
                        if saved:
                            print(f"  ✓ フォールバック事業情報を要約列へ保存 ({len(fallback_info)}文字)")
                        else:
                            logging.getLogger(__name__).error(f"要約列保存失敗(フォールバック): {company_name}")
                    focus_text_for_letter = fallback_info
                else:
                    if is_empty_cell(df.loc[row_index, FOCUS_SUMMARY_COLUMN]):
                        save_focus_summary_to_excel(df, row_index, f"エラー: {focus_text}")
            else:
                # 取得本文から注力領域の要約を生成し、空欄時のみ保存。
                print(f"  注力領域要約生成中...")
                summary = generate_focus_summary(focus_text, openai_client, logger)
                if summary.startswith("要約生成エラー"):
                    logger.error(f"行{row_index + 2}: 注力領域要約生成失敗 - {summary}")
                    # 失敗時は生本文を保存（空欄時のみ）
                    if is_empty_cell(df.loc[row_index, FOCUS_SUMMARY_COLUMN]):
                        saved_raw = save_focus_summary_to_excel(df, row_index, focus_text)
                        if saved_raw:
                            print(f"  ✓ 事業情報（生本文）を要約列へ保存 ({len(focus_text)}文字)")
                        else:
                            logging.getLogger(__name__).error(f"要約列保存失敗: {company_name}")
                    focus_text_for_letter = focus_text
                else:
                    if is_empty_cell(df.loc[row_index, FOCUS_SUMMARY_COLUMN]):
                        saved_sum = save_focus_summary_to_excel(df, row_index, summary)
                        if saved_sum:
                            print(f"  ✓ 注力領域要約を要約列へ保存 ({len(summary)}文字)")
                            logging.getLogger(__name__).info(f"要約列保存: {company_name} ({len(summary)}文字)")
                        else:
                            logging.getLogger(__name__).error(f"要約列保存失敗: {company_name}")
                    focus_text_for_letter = summary

        if focus_text_for_letter:
            print(f"  提案手紙生成中...")
            letter = generate_ceo_letter(company_name, focus_text_for_letter, openai_client, logger)
            if letter.startswith("提案手紙生成エラー"):
                logger.error(f"行{row_index + 2}: 提案手紙生成失敗 - {letter}")
                save_letter_to_excel(df, row_index, f"エラー: {letter}")
            else:
                ok_letter = save_letter_to_excel(df, row_index, letter)
                if ok_letter:
                    print(f"  ✓ 手紙本文保存完了 ({len(letter)}文字)")
                else:
                    logger.error(f"行{row_index + 2}: 手紙Excel保存失敗")

        logger.info(f"行{row_index + 2}: 処理完了")
        return True
            
    except Exception as e:
        error_msg = f"処理エラー: {str(e)}"
        logger.error(f"行{row_index + 2}: {error_msg}")
        save_letter_to_excel(df, row_index, f"エラー: {error_msg}")
        return False

def main():
    """
    メイン処理関数
    """
    print("=== 手紙提案本文自動生成システム ===")
    print("開始時刻:", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    
    # ログ設定
    logger = setup_logging()
    
    try:
        # 環境変数チェック
        if not check_environment_variables():
            return
        
        # OpenAIクライアント設定
        openai_client = setup_openai_client()
        logger.info("OpenAIクライアント設定完了")
        
        # Excelデータ読み込み
        df, success = load_excel_data()
        if not success:
            return
        
        # 処理範囲の確認と一括対象判定
        total_rows = min(end_row_number, len(df))
        actual_start = max(0, start_row_number)
        if FORCE_REPROCESS:
            target_indices = list(range(actual_start, total_rows))
            skipped = 0
        else:
            target_indices = compute_target_indices(df, actual_start, total_rows)
            skipped = (total_rows - actual_start) - len(target_indices)
        
        print(f"\n処理範囲: 行{actual_start + 2}～{total_rows + 1} (対象:{len(target_indices)}件 / 対象外:{skipped}件)")
        print(f"使用モデル: {OPENAI_MODEL}")
        print(f"最大回遊ページ数: {MAX_PAGES_PER_SITE}")
        print(f"出力先: {FOCUS_SUMMARY_COLUMN}列（要約）、{BODY_COLUMN}列（手紙本文）")
        
        # 処理統計
        stats = {
            'total': len(target_indices),
            'success': 0,
            'failed': 0,
            'start_time': datetime.now()
        }
        
        # 各企業を処理
        for pos, i in enumerate(target_indices):
            current = pos + 1
            
            print(f"\n--- {current}/{stats['total']} 件目の処理 ---")
            
            success = process_single_company(df, i, openai_client, logger)
            
            if success:
                stats['success'] += 1
            else:
                stats['failed'] += 1
            
            # 各行処理後に必ずExcelへ保存し、保存成功後のみ次行へ進む
            commit_ok = False
            for attempt in range(3):
                if commit_excel(df):
                    commit_ok = True
                    break
                time.sleep(0.5)
            if not commit_ok:
                print("  × Excel保存に失敗。処理を停止します。")
                logger.error("Excel保存に連続失敗したため、処理を停止します")
                break
            
            # 進捗表示
            progress = (current / stats['total']) * 100
            print(f"進捗: {progress:.1f}% (成功: {stats['success']}, 失敗: {stats['failed']})")
            
            # API制限を考慮して間隔を空ける
            if current < stats['total']:  # 最後の処理でない場合
                print(f"  {OPEN_INTERVAL}秒待機中...")
                time.sleep(OPEN_INTERVAL)
        
        # 処理結果サマリー
        stats['end_time'] = datetime.now()
        stats['duration'] = stats['end_time'] - stats['start_time']
        
        print("\n=== 処理完了 ===")
        print(f"総件数: {stats['total']}")
        print(f"成功: {stats['success']}")
        print(f"失敗: {stats['failed']}")
        print(f"処理時間: {stats['duration']}")
        print(f"終了時刻: {stats['end_time'].strftime('%Y-%m-%d %H:%M:%S')}")
        
        logger.info(f"全処理完了 - 成功: {stats['success']}, 失敗: {stats['failed']}")
        
    except KeyboardInterrupt:
        print("\n処理が中断されました")
        logger.warning("ユーザーによって処理が中断されました")
        if atomic_save_excel(df):
            logger.info("中断時に自動保存しました")
        else:
            logger.error("中断時の自動保存に失敗しました")
        
    except Exception as e:
        print(f"\nシステムエラー: {str(e)}")
        logger.error(f"システムエラー: {str(e)}")

if __name__ == "__main__":
    main()
