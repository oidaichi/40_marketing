import imaplib
import email
from email.header import decode_header
import pandas as pd

# Yahooメールの設定
email_user = "oidaichi@yahoo.co.jp"
email_pass = r'Em1nemg0d"'

# IMAPでYahooメールに接続
mail = imaplib.IMAP4_SSL("imap.mail.yahoo.com")
mail.login(email_user, email_pass)

# 受信箱を選択
mail.select("inbox")

# 「エッジテクノロジー」でフィルタリング
status, messages = mail.search(None, '(BODY "エッジテクノロジー")')
if status != "OK":
    print("Error searching inbox.")
    exit()

# メールIDリスト
email_ids = messages[0].split()

# データ保存用のDataFrame
df = pd.DataFrame(columns=["Subject", "From", "Date", "Content"])

# メールを解析
for e_id in email_ids:
    status, msg_data = mail.fetch(e_id, "(RFC822)")
    if status != "OK":
        print(f"Error fetching email {e_id}.")
        continue

    raw_email = msg_data[0][1]
    raw_email_string = raw_email.decode("utf-8")
    email_message = email.message_from_string(raw_email_string)

    subject, encoding = decode_header(email_message["Subject"])[0]
    if isinstance(subject, bytes):
        subject = subject.decode(encoding if encoding else "utf-8")

    from_ = email_message["From"]
    date_ = email_message["Date"]
    content = ""
    if email_message.is_multipart():
        for part in email_message.walk():
            if part.get_content_type() == "text/plain":
                content = part.get_payload(decode=True).decode()
    else:
        content = email_message.get_payload(decode=True).decode()

    # DataFrameに保存
    df = df.append({"Subject": subject, "From": from_, "Date": date_, "Content": content}, ignore_index=True)

# CSVに保存
df.to_csv("filtered_emails.csv", index=False)
