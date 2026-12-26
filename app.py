"""Receives punches pushed by the Hikvision device and saves them to PostgreSQL.

Environment variables: DATABASE_URL, DEVICE_SECRET (long random text).
"""
import hmac
import json
import os
from datetime import datetime
from email import message_from_bytes
from email.policy import HTTP
from pathlib import Path

from fastapi import FastAPI, HTTPException, Request
from fastapi.staticfiles import StaticFiles
from starlette.middleware.sessions import SessionMiddleware

from db import query
from portal import router

PUNCH_TYPES = {"checkIn", "checkOut", "breakIn", "breakOut"}
app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)
# SameSite=strict also stops other websites from submitting forms as a logged-in user.
app.add_middleware(SessionMiddleware, secret_key=os.environ["SESSION_SECRET"],
                   same_site="strict", https_only=True, max_age=8 * 3600)
app.mount("/static", StaticFiles(directory=str(Path(__file__).resolve().parent / "static")), name="static")
app.include_router(router)


def json_parts(content_type, body):
    """The device sends either plain JSON or multipart with JSON and pictures."""
    if "multipart" in content_type:
        head = f"Content-Type: {content_type}\r\n\r\n".encode()
        chunks = [p.get_payload(decode=True)
                  for p in message_from_bytes(head + body, policy=HTTP).iter_parts()]
    else:
        chunks = [body]
    for chunk in chunks:
        try:
            data = json.loads(chunk)
        except (ValueError, TypeError):
            continue  # a picture or other non-JSON part
        if isinstance(data, dict):
            yield data


def to_punch(data):
    event = data.get("AccessControllerEvent") or {}
    if event.get("attendanceStatus") not in PUNCH_TYPES or not event.get("employeeNoString"):
        return None
    return (event["employeeNoString"], event.get("name"),
            datetime.fromisoformat(data["dateTime"]), event["attendanceStatus"],
            event["serialNo"])


def save(rows):
    for row in rows:
        query("""INSERT INTO attendance_punches
                 (device_emp_no, device_name, punch_time, punch_type, serial_no)
                 VALUES (%s, %s, %s, %s, %s)
                 ON CONFLICT (serial_no, punch_time) DO NOTHING""", row)


@app.post("/hik/{secret}")
async def receive(secret: str, request: Request):
    if not hmac.compare_digest(secret.encode(), os.environ["DEVICE_SECRET"].encode()):
        raise HTTPException(404)
    parts = json_parts(request.headers.get("content-type", ""), await request.body())
    rows = [row for row in map(to_punch, parts) if row]
    if rows:
        save(rows)
    print(f"received, saved {len(rows)} punch(es)", flush=True)
    return {"ok": True}
