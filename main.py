"""
csv-report-auto/main.py
CSV/Excel を読み込み → 集計 → PDF/Excelレポート自動生成 → Notion or メール送信
"""
import os
import smtplib
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
from pathlib import Path

import pandas as pd
from fpdf import FPDF
import openpyxl
from notion_client import Client
from dotenv import load_dotenv

load_dotenv(override=True)

notion   = Client(auth=os.environ.get("NOTION_TOKEN", ""))
DB_ID    = os.environ.get("NOTION_DATABASE_ID", "")
INPUT_DIR  = Path("data/input")
OUTPUT_DIR = Path("data/output")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


# ─── データ読み込み ────────────────────────────────────────────
def load_csv(path: str) -> pd.DataFrame:
    df = pd.read_csv(path, encoding="utf-8-sig")
    return df


# ─── 集計 ─────────────────────────────────────────────────────
def summarize(df: pd.DataFrame) -> dict:
    summary = {
        "rows":    len(df),
        "columns": list(df.columns),
        "numeric": df.describe().to_dict(),
    }
    return summary


# ─── PDF レポート生成 ──────────────────────────────────────────
def generate_pdf(df: pd.DataFrame, summary: dict, out_path: str) -> str:
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(0, 10, f"Auto Report - {datetime.now().strftime('%Y-%m-%d')}", ln=True)

    pdf.set_font("Helvetica", "", 12)
    pdf.cell(0, 8, f"Total rows: {summary['rows']}", ln=True)
    pdf.cell(0, 8, f"Columns: {', '.join(summary['columns'])}", ln=True)

    pdf.ln(4)
    pdf.set_font("Helvetica", "B", 12)
    pdf.cell(0, 8, "Summary Statistics", ln=True)
    pdf.set_font("Helvetica", "", 10)
    for col, stats in summary["numeric"].items():
        line = f"{col}: mean={stats.get('mean', 'N/A'):.2f}  std={stats.get('std', 'N/A'):.2f}  max={stats.get('max', 'N/A'):.2f}"
        pdf.cell(0, 6, line, ln=True)

    pdf.output(out_path)
    return out_path


# ─── Excel レポート生成 ────────────────────────────────────────
def generate_excel(df: pd.DataFrame, out_path: str) -> str:
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Data", index=False)
        df.describe().to_excel(writer, sheet_name="Summary")
    return out_path


# ─── Notion 保存 ───────────────────────────────────────────────
def save_to_notion(filename: str, rows: int, summary_text: str) -> None:
    if not DB_ID:
        print("[SKIP] NOTION_DATABASE_ID not set")
        return
    notion.pages.create(
        parent     = {"database_id": DB_ID},
        properties = {
            "Name":   {"title":     [{"text": {"content": filename}}]},
            "行数":   {"number":     rows},
            "サマリ": {"rich_text": [{"text": {"content": summary_text}}]},
            "生成日": {"date":      {"start": datetime.now().isoformat()}},
        },
    )


# ─── メール送信（任意） ────────────────────────────────────────
def send_email(to: str, subject: str, body: str, attachment_path: str) -> None:
    gmail_user = os.environ.get("GMAIL_USER", "")
    gmail_pass = os.environ.get("GMAIL_APP_PASSWORD", "")
    if not gmail_user:
        print("[SKIP] GMAIL_USER not set")
        return

    msg = MIMEMultipart()
    msg["From"]    = gmail_user
    msg["To"]      = to
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain"))

    with open(attachment_path, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f"attachment; filename={Path(attachment_path).name}")
    msg.attach(part)

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as s:
        s.login(gmail_user, gmail_pass)
        s.sendmail(gmail_user, to, msg.as_string())
    print(f"[SENT] {to}")


# ─── メイン処理 ────────────────────────────────────────────────
def run(csv_path: str) -> None:
    stem = Path(csv_path).stem
    ts   = datetime.now().strftime("%Y%m%d_%H%M%S")

    df      = load_csv(csv_path)
    summary = summarize(df)

    pdf_path   = str(OUTPUT_DIR / f"{stem}_{ts}.pdf")
    excel_path = str(OUTPUT_DIR / f"{stem}_{ts}.xlsx")

    generate_pdf(df, summary, pdf_path)
    generate_excel(df, excel_path)

    save_to_notion(
        filename     = Path(csv_path).name,
        rows         = summary["rows"],
        summary_text = f"columns: {', '.join(summary['columns'])}",
    )

    recipient = os.environ.get("REPORT_EMAIL", "")
    if recipient:
        send_email(
            to              = recipient,
            subject         = f"[Auto Report] {stem} {ts}",
            body            = f"添付ファイルをご確認ください。\n行数: {summary['rows']}",
            attachment_path = pdf_path,
        )

    print(f"[OK] PDF: {pdf_path}")
    print(f"[OK] Excel: {excel_path}")


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        print("Usage: python main.py <csv_file>")
        sys.exit(1)
    run(sys.argv[1])
