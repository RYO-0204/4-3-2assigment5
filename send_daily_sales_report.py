#!/usr/bin/env python3
"""当日の売上を集計し、オーナーへ日報メールを送信するスクリプト。"""

from __future__ import annotations

import argparse
import base64
import os
import sys
from dataclasses import dataclass
from datetime import date, datetime
from email.message import EmailMessage
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# スクリプトと同じフォルダを基準にする（launchd でも作業ディレクトリに依存しない）
SCRIPT_DIR = Path(__file__).resolve().parent
ENV_PATH = SCRIPT_DIR / ".env"
CREDENTIALS_PATH = SCRIPT_DIR / "credentials.json"
TOKEN_PATH = SCRIPT_DIR / "token.json"

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/gmail.send",
]
JST = ZoneInfo("Asia/Tokyo")

HEADER_DATETIME = "会計日時"
HEADER_AMOUNT = "会計金額"
EXPECTED_HEADERS = (HEADER_DATETIME, HEADER_AMOUNT)


@dataclass(frozen=True)
class SalesSummary:
    """当日の売上集計結果。"""

    target_date: date
    total_amount: int
    transaction_count: int


@dataclass(frozen=True)
class AppConfig:
    """環境変数から読み込んだ設定。"""

    spreadsheet_id: str
    sheet_name: str
    recipient_email: str


class SalesReportError(Exception):
    """日報作成時の利用者向けエラー。"""


def load_config() -> AppConfig:
    """`.env` から設定を読み込む。"""
    load_dotenv(ENV_PATH)

    spreadsheet_id = os.getenv("SPREADSHEET_ID", "").strip()
    sheet_name = os.getenv("SHEET_NAME", "").strip()
    recipient_email = os.getenv("RECIPIENT_EMAIL", "").strip()

    missing = []
    if not spreadsheet_id:
        missing.append("SPREADSHEET_ID")
    if not sheet_name:
        missing.append("SHEET_NAME")
    if not recipient_email:
        missing.append("RECIPIENT_EMAIL")
    if missing:
        raise SalesReportError(
            f".env に必要な設定がありません: {', '.join(missing)}"
        )

    return AppConfig(
        spreadsheet_id=spreadsheet_id,
        sheet_name=sheet_name,
        recipient_email=recipient_email,
    )


def get_credentials() -> Credentials:
    """OAuth 認証情報を取得する。未認証ならブラウザでログインする。"""
    if not CREDENTIALS_PATH.exists():
        raise SalesReportError(
            f"認証ファイルが見つかりません: {CREDENTIALS_PATH}\n"
            "Google Cloud Console からダウンロードした credentials.json を"
            "スクリプトと同じフォルダに配置してください。"
        )

    creds: Credentials | None = None
    if TOKEN_PATH.exists():
        creds = Credentials.from_authorized_user_file(str(TOKEN_PATH), SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(
                str(CREDENTIALS_PATH), SCOPES
            )
            creds = flow.run_local_server(port=0)
        TOKEN_PATH.write_text(creds.to_json(), encoding="utf-8")

    return creds


def fetch_sheet_values(
    creds: Credentials, spreadsheet_id: str, sheet_name: str
) -> list[list[str]]:
    """Google Sheets から売上明細を取得する。"""
    try:
        service = build("sheets", "v4", credentials=creds, cache_discovery=False)
        result = (
            service.spreadsheets()
            .values()
            .get(spreadsheetId=spreadsheet_id, range=sheet_name)
            .execute()
        )
    except HttpError as exc:
        raise SalesReportError(
            f"スプレッドシートの読み取りに失敗しました: {exc}"
        ) from exc

    values = result.get("values", [])
    if not values:
        raise SalesReportError(
            f"シート「{sheet_name}」にデータがありません。"
            "1行目に見出し（会計日時・会計金額）を入れてください。"
        )
    return values


def parse_datetime_jst(raw: str, row_number: int) -> datetime:
    """会計日時を日本時間の datetime として解釈する。"""
    text = raw.strip()
    formats = (
        "%Y-%m-%d %H:%M:%S",
        "%Y/%m/%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y/%m/%d %H:%M",
    )
    for fmt in formats:
        try:
            naive = datetime.strptime(text, fmt)
            return naive.replace(tzinfo=JST)
        except ValueError:
            continue

    raise SalesReportError(
        f"{row_number}行目の会計日時「{raw}」の形式が不正です。"
        "例: 2026-12-08 18:30:00"
    )


def parse_amount(raw: str, row_number: int) -> int:
    """会計金額を円単位の整数として解釈する。"""
    text = raw.strip().replace(",", "").replace("円", "")
    if not text:
        raise SalesReportError(
            f"{row_number}行目の会計金額が空です。数値を入力してください。"
        )
    try:
        amount = int(float(text))
    except ValueError as exc:
        raise SalesReportError(
            f"{row_number}行目の会計金額「{raw}」は数値として解釈できません。"
        ) from exc
    if amount < 0:
        raise SalesReportError(
            f"{row_number}行目の会計金額「{raw}」が負の値です。"
        )
    return amount


def validate_headers(header_row: list[str]) -> tuple[int, int]:
    """見出し行を検証し、会計日時・会計金額の列インデックスを返す。"""
    headers = [cell.strip() for cell in header_row]
    missing = [name for name in EXPECTED_HEADERS if name not in headers]
    if missing:
        raise SalesReportError(
            "見出し行に必要な列がありません: "
            + "、".join(missing)
            + f"。1行目は「{'」「'.join(EXPECTED_HEADERS)}」としてください。"
        )
    return headers.index(HEADER_DATETIME), headers.index(HEADER_AMOUNT)


def is_empty_row(row: list[str], datetime_idx: int, amount_idx: int) -> bool:
    """集計対象列がすべて空なら空行とみなす。"""
    max_idx = max(datetime_idx, amount_idx)
    padded = row + [""] * (max_idx + 1 - len(row))
    datetime_cell = padded[datetime_idx].strip()
    amount_cell = padded[amount_idx].strip()
    return not datetime_cell and not amount_cell


def aggregate_sales(
    rows: list[list[str]], target_date: date | None = None
) -> SalesSummary:
    """シート行から当日分の売上合計と会計件数を集計する。"""
    if not rows:
        raise SalesReportError(
            "シートにデータがありません。"
            "1行目に見出し（会計日時・会計金額）を入れてください。"
        )

    datetime_idx, amount_idx = validate_headers(rows[0])
    if target_date is None:
        target_date = datetime.now(JST).date()

    total_amount = 0
    transaction_count = 0
    max_idx = max(datetime_idx, amount_idx)

    for offset, row in enumerate(rows[1:], start=2):
        padded = row + [""] * (max_idx + 1 - len(row))
        if is_empty_row(padded, datetime_idx, amount_idx):
            continue

        datetime_raw = padded[datetime_idx].strip()
        amount_raw = padded[amount_idx].strip()

        if not datetime_raw:
            raise SalesReportError(
                f"{offset}行目の会計日時が空です。"
                "空行でない場合は会計日時を入力してください。"
            )
        if not amount_raw:
            raise SalesReportError(
                f"{offset}行目の会計金額が空です。"
                "空行でない場合は会計金額を入力してください。"
            )

        sold_at = parse_datetime_jst(datetime_raw, offset)
        amount = parse_amount(amount_raw, offset)

        if sold_at.date() == target_date:
            total_amount += amount
            transaction_count += 1

    return SalesSummary(
        target_date=target_date,
        total_amount=total_amount,
        transaction_count=transaction_count,
    )


def format_date_ja(target: date) -> str:
    """日付を『2026年12月8日』形式にする。"""
    return f"{target.year}年{target.month}月{target.day}日"


def build_email_content(summary: SalesSummary) -> tuple[str, str]:
    """件名と本文を作成する。"""
    date_ja = format_date_ja(summary.target_date)
    subject = f"【売上日報】{date_ja}"
    body = (
        f"{date_ja}の売上をお知らせします。\n"
        f"売上合計：{summary.total_amount:,}円\n"
        f"会計件数：{summary.transaction_count}件\n"
    )
    return subject, body


def create_raw_message(to: str, subject: str, body: str) -> dict:
    """Gmail API 送信用の raw メッセージを作成する。"""
    message = EmailMessage()
    message.set_content(body)
    message["To"] = to
    message["Subject"] = subject
    encoded = base64.urlsafe_b64encode(message.as_bytes()).decode("utf-8")
    return {"raw": encoded}


def send_email(
    creds: Credentials, to: str, subject: str, body: str
) -> str:
    """Gmail API の users.messages.send でメールを送信する。"""
    try:
        service = build("gmail", "v1", credentials=creds, cache_discovery=False)
        raw_message = create_raw_message(to, subject, body)
        sent = (
            service.users()
            .messages()
            .send(userId="me", body=raw_message)
            .execute()
        )
    except HttpError as exc:
        raise SalesReportError(f"メール送信に失敗しました: {exc}") from exc

    return sent.get("id", "")


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """コマンドライン引数を解析する。"""
    parser = argparse.ArgumentParser(
        description="当日の売上日報をオーナーへ送信します。"
    )
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument(
        "--dry-run",
        action="store_true",
        help="件名と本文を表示し、メールは送信しません。",
    )
    mode.add_argument(
        "--send",
        action="store_true",
        help="日報メールを実際に送信します。",
    )
    parser.add_argument(
        "--date",
        type=str,
        default=None,
        help="集計日を YYYY-MM-DD で指定（省略時は日本時間の当日）。",
    )
    return parser.parse_args(argv)


def resolve_target_date(date_text: str | None) -> date:
    """集計対象日を決定する。"""
    if date_text is None:
        return datetime.now(JST).date()
    try:
        return datetime.strptime(date_text, "%Y-%m-%d").date()
    except ValueError as exc:
        raise SalesReportError(
            f"--date の値「{date_text}」は YYYY-MM-DD 形式で指定してください。"
        ) from exc


def main(argv: list[str] | None = None) -> int:
    """エントリーポイント。"""
    try:
        args = parse_args(argv)
        config = load_config()
        target_date = resolve_target_date(args.date)
        creds = get_credentials()
        rows = fetch_sheet_values(
            creds, config.spreadsheet_id, config.sheet_name
        )
        summary = aggregate_sales(rows, target_date=target_date)
        subject, body = build_email_content(summary)

        if args.dry_run:
            print("=== dry-run: メールは送信しません ===")
            print(f"宛先: {config.recipient_email}")
            print(f"件名: {subject}")
            print("本文:")
            print(body, end="")
            return 0

        message_id = send_email(
            creds, config.recipient_email, subject, body
        )
        print(f"売上日報を送信しました。message_id={message_id}")
        print(f"宛先: {config.recipient_email}")
        print(f"件名: {subject}")
        return 0
    except SalesReportError as exc:
        print(f"エラー: {exc}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("中断しました。", file=sys.stderr)
        return 130


if __name__ == "__main__":
    sys.exit(main())
