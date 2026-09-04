#!/usr/bin/env python3
"""
lambda_function.py

AWS Lambda handler supporting:
  1. Telegram Bot Webhook: Receives .doc/.docx files from Telegram chats,
     converts them using doctoppt.py, and replies with the generated .pptx presentation.
  2. S3 Events & Direct Invocation: Backward compatibility for S3 event triggers or manual CLI testing.
"""

import json
import os
import urllib.request
import urllib.parse
from pathlib import Path
from typing import Dict, Any, Optional

import boto3
from doctoppt import convert_docx_to_pptx

TELEGRAM_API_BASE = "https://api.telegram.org/bot"
BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "")

s3_client = boto3.client("s3")


# --------------------------------------------------------------------------
# Telegram Bot API Helpers (Using standard library urllib - zero extra deps)
# --------------------------------------------------------------------------

def send_telegram_message(chat_id: int, text: str) -> None:
    """Send a plain text message to a Telegram chat."""
    if not BOT_TOKEN:
        print("Warning: TELEGRAM_BOT_TOKEN environment variable is not set.")
        return

    url = f"{TELEGRAM_API_BASE}{BOT_TOKEN}/sendMessage"
    payload = json.dumps({"chat_id": chat_id, "text": text}).encode("utf-8")
    req = urllib.request.Request(
        url, data=payload, headers={"Content-Type": "application/json"}
    )
    try:
        with urllib.request.urlopen(req, timeout=10) as response:
            pass
    except Exception as exc:
        print(f"Failed to send Telegram message: {exc}")


def send_telegram_action(chat_id: int, action: str = "upload_document") -> None:
    """Send a chat action indicator (e.g. 'upload_document' or 'typing')."""
    if not BOT_TOKEN:
        return
    url = f"{TELEGRAM_API_BASE}{BOT_TOKEN}/sendChatAction"
    payload = json.dumps({"chat_id": chat_id, "action": action}).encode("utf-8")
    req = urllib.request.Request(
        url, data=payload, headers={"Content-Type": "application/json"}
    )
    try:
        with urllib.request.urlopen(req, timeout=5) as response:
            pass
    except Exception:
        pass


def download_telegram_file(file_id: str, dest_path: str) -> bool:
    """Get file path from Telegram and download the file to dest_path."""
    if not BOT_TOKEN:
        return False

    # 1. Call getFile API to get file_path
    get_file_url = f"{TELEGRAM_API_BASE}{BOT_TOKEN}/getFile?file_id={file_id}"
    req = urllib.request.Request(get_file_url)
    with urllib.request.urlopen(req, timeout=15) as response:
        result = json.loads(response.read().decode("utf-8"))

    if not result.get("ok"):
        return False

    file_path = result["result"]["file_path"]
    download_url = f"https://api.telegram.org/file/bot{BOT_TOKEN}/{file_path}"

    # 2. Download file to local destination
    with urllib.request.urlopen(download_url, timeout=60) as response:
        with open(dest_path, "wb") as out_f:
            out_f.write(response.read())

    return True


def send_telegram_document(chat_id: int, file_path: str, caption: str = "") -> None:
    """Upload and send a .pptx document back to the Telegram chat using multipart/form-data."""
    if not BOT_TOKEN:
        return

    url = f"{TELEGRAM_API_BASE}{BOT_TOKEN}/sendDocument"
    boundary = "----WebKitFormBoundary7MA4YWxkTrZu0gW"
    filename = os.path.basename(file_path)

    with open(file_path, "rb") as f:
        file_bytes = f.read()

    # Build multipart/form-data body
    body = io_body = bytearray()
    
    # chat_id field
    body.extend(f"--{boundary}\r\n".encode("utf-8"))
    body.extend(f'Content-Disposition: form-data; name="chat_id"\r\n\r\n{chat_id}\r\n'.encode("utf-8"))
    
    # caption field
    if caption:
        body.extend(f"--{boundary}\r\n".encode("utf-8"))
        body.extend(f'Content-Disposition: form-data; name="caption"\r\n\r\n{caption}\r\n'.encode("utf-8"))
        
    # document file field
    body.extend(f"--{boundary}\r\n".encode("utf-8"))
    body.extend(
        f'Content-Disposition: form-data; name="document"; filename="{filename}"\r\n'
        f'Content-Type: application/vnd.openxmlformats-officedocument.presentationml.presentation\r\n\r\n'.encode("utf-8")
    )
    body.extend(file_bytes)
    body.extend(f"\r\n--{boundary}--\r\n".encode("utf-8"))

    req = urllib.request.Request(
        url,
        data=bytes(body),
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
    )
    with urllib.request.urlopen(req, timeout=120) as response:
        pass


# --------------------------------------------------------------------------
# Telegram Webhook Event Processor
# --------------------------------------------------------------------------

def handle_telegram_webhook(body_data: Dict[str, Any], context: Any) -> Dict[str, Any]:
    """Process an incoming Telegram Webhook message."""
    message = body_data.get("message") or body_data.get("edited_message")
    if not message:
        return {"statusCode": 200, "body": "OK"}

    chat_id = message["chat"]["id"]
    text = message.get("text", "").strip()
    document = message.get("document")

    # Handle Command messages
    if text == "/start" or text == "/help":
        welcome_msg = (
            "Halo! Silakan kirimkan dokumen Teks Misa Katolik dalam format .doc atau .docx.\n\n"
            "Bot ini akan secara otomatis mengubah dokumen Anda menjadi slide PowerPoint (.pptx) "
            "lengkap dengan cover imam, doa umat, dan template perayaan."
        )
        send_telegram_message(chat_id, welcome_msg)
        return {"statusCode": 200, "body": "OK"}

    # Handle File Document
    if not document:
        send_telegram_message(
            chat_id,
            "Mohon kirimkan file dokumen Word (.doc atau .docx) untuk diproses menjadi PowerPoint."
        )
        return {"statusCode": 200, "body": "OK"}

    file_name = document.get("file_name", "liturgi.docx")
    ext = Path(file_name).suffix.lower()

    if ext not in [".doc", ".docx"]:
        send_telegram_message(chat_id, "Format file tidak didukung. Mohon kirimkan file .doc atau .docx.")
        return {"statusCode": 200, "body": "OK"}

    send_telegram_action(chat_id, "upload_document")
    send_telegram_message(chat_id, f"Menerima dokumen '{file_name}'. Sedang mengonversi ke PowerPoint...")

    local_input = f"/tmp/input_{context.aws_request_id}{ext}"
    out_stem = Path(file_name).stem
    local_output = f"/tmp/{out_stem}.pptx"

    try:
        # Download document from Telegram
        download_success = download_telegram_file(document["file_id"], local_input)
        if not download_success:
            send_telegram_message(chat_id, "Gagal mengunduh file dari Telegram. Silakan coba lagi.")
            return {"statusCode": 200, "body": "OK"}

        # Run conversion
        base_dir = os.path.dirname(os.path.abspath(__file__))
        total_slides = convert_docx_to_pptx(local_input, local_output, base_dir=base_dir)

        # Send presentation back to user
        send_telegram_action(chat_id, "upload_document")
        send_telegram_document(
            chat_id,
            local_output,
            caption=f"✅ Selesai! {total_slides} slide berhasil dibuat dari '{file_name}'."
        )

    except Exception as exc:
        print(f"Error during Telegram conversion: {exc}")
        send_telegram_message(chat_id, f"Terjadi kesalahan saat memproses dokumen: {exc}")
    finally:
        for tmp_f in (local_input, local_output):
            if os.path.exists(tmp_f):
                try:
                    os.remove(tmp_f)
                except Exception:
                    pass

    return {"statusCode": 200, "body": "OK"}


# --------------------------------------------------------------------------
# Main AWS Lambda Handler
# --------------------------------------------------------------------------

def lambda_handler(event: Dict[str, Any], context: Any) -> Dict[str, Any]:
    """
    Main Lambda entry point.
    Routes between Telegram Webhooks and Direct/S3 invocations.
    """
    try:
        # 1. Check if Telegram Webhook (Function URL or API Gateway)
        if "body" in event:
            body_raw = event["body"]
            if isinstance(body_raw, str):
                try:
                    body_data = json.loads(body_raw)
                except Exception:
                    body_data = {}
            else:
                body_data = body_raw

            if "update_id" in body_data or "message" in body_data:
                return handle_telegram_webhook(body_data, context)

        # 2. Check if S3 Event Trigger
        if "Records" in event:
            record = event["Records"][0]
            src_bucket = record["s3"]["bucket"]["name"]
            src_key = record["s3"]["object"]["key"]
            dest_bucket = src_bucket
            dest_key = f"output/{Path(src_key).stem}.pptx"
        else:
            # 3. Direct JSON invocation payload
            src_bucket = event.get("bucket")
            src_key = event.get("input_key")
            dest_bucket = event.get("dest_bucket", src_bucket)
            dest_key = event.get("output_key", f"output/{Path(src_key).stem}.pptx" if src_key else "output.pptx")

        if not src_bucket or not src_key:
            return {
                "statusCode": 200,
                "body": json.dumps({"message": "PPT Generator Lambda is active."})
            }

        input_ext = Path(src_key).suffix or ".docx"
        local_input = f"/tmp/input_{context.aws_request_id}{input_ext}"
        local_output = f"/tmp/output_{context.aws_request_id}.pptx"

        print(f"Downloading s3://{src_bucket}/{src_key} to {local_input}...")
        s3_client.download_file(src_bucket, src_key, local_input)

        base_dir = os.path.dirname(os.path.abspath(__file__))
        total_slides = convert_docx_to_pptx(local_input, local_output, base_dir=base_dir)

        print(f"Uploading presentation ({total_slides} slides) to s3://{dest_bucket}/{dest_key}...")
        s3_client.upload_file(
            local_output,
            dest_bucket,
            dest_key,
            ExtraArgs={
                "ContentType": "application/vnd.openxmlformats-officedocument.presentationml.presentation"
            }
        )

        for tmp_file in (local_input, local_output):
            if os.path.exists(tmp_file):
                os.remove(tmp_file)

        return {
            "statusCode": 200,
            "body": json.dumps({
                "message": "Presentation generated successfully",
                "slides_count": total_slides,
                "output_s3_uri": f"s3://{dest_bucket}/{dest_key}"
            })
        }

    except Exception as exc:
        print(f"Execution error: {exc}")
        return {
            "statusCode": 500,
            "body": json.dumps({"error": str(exc)})
        }
