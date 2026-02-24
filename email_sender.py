"""
📧 Gmail 이메일 자동화 프로그램
- 엑셀 파일에서 수신자 정보 읽기
- 수신자별 이름/내용 개인화
- 첨부파일 지원
"""

import smtplib
import time
import os
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import urllib.request

import pandas as pd
import openpyxl
from dotenv import load_dotenv

load_dotenv()  # .env 파일 자동으로 읽어옴

# ============================================================
# ⚙️ 설정 — 비밀 정보는 .env 파일에 입력하세요
# ============================================================
GMAIL_ADDRESS  = os.getenv("GMAIL_ADDRESS")
APP_PASSWORD   = os.getenv("APP_PASSWORD")
EXCEL_FILE     = "이메일_수신자목록.xlsx"
SHEET_NAME     = "수신자목록"
SEND_DELAY_SEC = 2
# ============================================================


def send_email(to_addr, subject, body, attachment_path=""):
    """단일 이메일 발송"""
    msg = MIMEMultipart()
    msg["From"]    = GMAIL_ADDRESS
    msg["To"]      = to_addr
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain", "utf-8"))

    # 첨부파일 처리
    if attachment_path:
        if attachment_path.startswith("file:///"):
            attachment_path = urllib.request.url2pathname(attachment_path[7:])
        if os.path.exists(attachment_path):
            filename = os.path.basename(attachment_path)
            with open(attachment_path, "rb") as f:
                part = MIMEBase("application", "octet-stream")
                part.set_payload(f.read())
            encoders.encode_base64(part)
            part.add_header("Content-Disposition", f'attachment; filename="{filename}"')
            msg.attach(part)
            print(f"   📎 첨부파일: {filename}")
        else:
            print(f"   ⚠️  첨부파일 없음 (경로 확인): {attachment_path}")

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(GMAIL_ADDRESS, APP_PASSWORD)
            server.sendmail(GMAIL_ADDRESS, to_addr, msg.as_string())
        return True
    except Exception as e:
        print(f"   ❌ 발송 실패: {e}")
        return False


def update_status(excel_path, sheet_name, row, status):
    """엑셀 발송여부 업데이트"""
    wb = openpyxl.load_workbook(excel_path)
    ws = wb[sheet_name]
    header = [cell.value for cell in ws[1]]
    col_idx = header.index("발송여부") + 1
    ws.cell(row=row, column=col_idx, value=status)
    wb.save(excel_path)


def main():
    print("=" * 55)
    print("📧  Gmail 이메일 자동화 프로그램 시작")
    print("=" * 55)

    df = pd.read_excel(EXCEL_FILE, sheet_name=SHEET_NAME, dtype=str)
    df = df.fillna("")

    total   = len(df)
    success = 0
    skipped = 0

    for i, row in df.iterrows():
        excel_row = i + 2
        name       = str(row.get("이름", "")).strip()
        email      = str(row.get("이메일", "")).strip()
        subject    = str(row.get("제목", "")).strip()
        body       = str(row.get("본문내용", "")).strip()
        attachment = str(row.get("첨부파일경로", "")).strip()
        status     = str(row.get("발송여부", "")).strip()

        print(f"\n[{i+1}/{total}] {name} <{email}>")

        if status == "완료":
            print("   ⏭️  이미 발송됨 — 건너뜀")
            skipped += 1
            continue

        if not email or not subject:
            print("   ⚠️  이메일/제목 누락 — 건너뜀")
            skipped += 1
            continue

        print("   📨 발송 중...")
        result = send_email(email, subject, body, attachment)

        if result:
            print("   ✅ 발송 완료!")
            update_status(EXCEL_FILE, SHEET_NAME, excel_row, "완료")
            success += 1
        else:
            update_status(EXCEL_FILE, SHEET_NAME, excel_row, "실패")

        time.sleep(SEND_DELAY_SEC)

    print("\n" + "=" * 55)
    print(f"📊  완료: {success}건 성공 | {skipped}건 건너뜀 | {total - success - skipped}건 실패")
    print("=" * 55)


if __name__ == "__main__":
    main()