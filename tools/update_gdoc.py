"""Ghi đè nội dung một Google Doc bằng file Markdown, giữ nguyên link Doc.

Cách dùng:
    python tools/update_gdoc.py kich-ban-mc-v2.md

Trước khi ghi đè, script tải bản hiện tại của Doc về thư mục backups/ (định dạng .docx).
"""

import argparse
import datetime
import io
import pathlib
import sys

import markdown
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

DOC_ID = "1eEAneCKIWdA8qWB6KPRbFVRtXChsvbnXWXAP82cxg_U"
SCOPES = ["https://www.googleapis.com/auth/drive"]
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

ROOT = pathlib.Path(__file__).resolve().parent
CLIENT_SECRET = ROOT / "credentials.json"
TOKEN = ROOT / "token.json"
BACKUP_DIR = ROOT.parent / "backups"


def get_credentials() -> Credentials:
    creds = None
    if TOKEN.exists():
        creds = Credentials.from_authorized_user_file(str(TOKEN), SCOPES)
    if creds and creds.valid:
        return creds
    if creds and creds.expired and creds.refresh_token:
        creds.refresh(Request())
    else:
        if not CLIENT_SECRET.exists():
            sys.exit(f"Không tìm thấy {CLIENT_SECRET}. Tải file OAuth client JSON về và đặt tên credentials.json.")
        flow = InstalledAppFlow.from_client_secrets_file(str(CLIENT_SECRET), SCOPES)
        creds = flow.run_local_server(port=0)
    TOKEN.write_text(creds.to_json(), encoding="utf-8")
    return creds


def backup(drive) -> pathlib.Path:
    BACKUP_DIR.mkdir(exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    out = BACKUP_DIR / f"gdoc-backup-{stamp}.docx"
    request = drive.files().export_media(fileId=DOC_ID, mimeType=DOCX_MIME)
    buf = io.BytesIO()
    downloader = MediaIoBaseDownload(buf, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    out.write_bytes(buf.getvalue())
    return out


def md_to_html(md_text: str) -> str:
    body = markdown.markdown(md_text, extensions=["tables", "sane_lists"])
    return f'<html><head><meta charset="utf-8"></head><body>{body}</body></html>'


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("markdown_file")
    args = parser.parse_args()

    md_path = pathlib.Path(args.markdown_file)
    html = md_to_html(md_path.read_text(encoding="utf-8"))

    drive = build("drive", "v3", credentials=get_credentials())
    meta = drive.files().get(fileId=DOC_ID, fields="name").execute()
    print(f"Doc đích: {meta['name']}")

    saved = backup(drive)
    print(f"Đã backup bản hiện tại: {saved}")

    media = MediaIoBaseUpload(io.BytesIO(html.encode("utf-8")), mimetype="text/html", resumable=False)
    drive.files().update(fileId=DOC_ID, media_body=media).execute()
    print(f"Đã ghi đè: https://docs.google.com/document/d/{DOC_ID}/edit")


if __name__ == "__main__":
    main()
