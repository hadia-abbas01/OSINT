"""Local People, Phone and Email Intelligence dashboard."""

import argparse
import json
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from uuid import uuid4

import phonenumbers
from dotenv import load_dotenv
from flask import Flask, Response, jsonify, request, send_file, stream_with_context
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from backend.providers import PROVIDERS, configured, run_provider

ROOT = Path(__file__).resolve().parent
load_dotenv(ROOT / ".env")

app = Flask(__name__, static_folder="frontend", static_url_path="")
app.config.update(
    MAX_CONTENT_LENGTH=2 * 1024 * 1024,
    TRUSTED_HOSTS=["127.0.0.1", "localhost", "[::1]"],
)
KINDS = {"phone", "people", "email"}
EMAIL = re.compile(r"[^@\s]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+\Z")
PHONE_INPUT = re.compile(r"\+?[0-9 .()-]{5,32}\Z")
CHECK_IDS = {provider.id: f"check-{number:02d}" for number, provider in enumerate(PROVIDERS, 1)}
CHECK_LABELS = {check: f"Check {check[-2:]}" for check in CHECK_IDS.values()}


@app.after_request
def response_headers(response):
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Content-Security-Policy"] = (
        "default-src 'self'; base-uri 'none'; frame-ancestors 'none'; "
        "object-src 'none'; img-src 'self' data:; style-src 'self' 'unsafe-inline'"
    )
    if request.path.startswith("/api/"):
        response.headers["Cache-Control"] = "no-store"
    return response


@app.get("/")
def dashboard():
    return app.send_static_file("index.html")


@app.get("/api/health")
def health():
    return {
        "status": "ok",
        "checks": [
            {
                "id": CHECK_IDS[provider.id],
                "kinds": provider.kinds,
                "configured": configured(provider),
            }
            for provider in PROVIDERS
        ],
    }


def build_query(body):
    if not isinstance(body, dict):
        raise ValueError("Send the investigation as a JSON object.")
    kind, value, context = body.get("kind"), body.get("value"), body.get("context", "")
    if not isinstance(kind, str) or kind not in KINDS or not isinstance(value, str):
        raise ValueError("Choose Phone, People or Email and enter a search value.")
    value = " ".join(value.split())
    if not value or len(value) > 254:
        raise ValueError("Enter a search value between 1 and 254 characters.")
    if kind == "phone":
        if not PHONE_INPUT.fullmatch(value):
            raise ValueError("Enter a phone number with a country code, or a Pakistani local number.")
        try:
            number = phonenumbers.parse(value, "PK")
        except phonenumbers.NumberParseException:
            raise ValueError("The phone number could not be parsed. Include the country code.") from None
        value = phonenumbers.format_number(number, phonenumbers.PhoneNumberFormat.E164)
    elif kind == "email":
        if not EMAIL.fullmatch(value):
            raise ValueError("Enter one email address in the form name@example.com.")
        local, domain = value.rsplit("@", 1)
        value = f"{local}@{domain.lower()}"
    else:
        if len(value) > 100 or EMAIL.fullmatch(value) or PHONE_INPUT.fullmatch(value):
            raise ValueError("Enter a public name or username up to 100 characters.")
    if context is None:
        context = ""
    if not isinstance(context, str) or len(context) > 100:
        raise ValueError("Use up to 100 characters of context.")
    return {"kind": kind, "value": value, "context": " ".join(context.split()) if kind == "people" else ""}


def selected_providers(kind, ids):
    candidates = [provider for provider in PROVIDERS if kind in provider.kinds]
    if ids is None:
        return [provider for provider in candidates if configured(provider)]
    if not isinstance(ids, list) or any(not isinstance(item, str) for item in ids):
        raise ValueError("Select checks from the current search mode.")
    candidate_ids = {item for provider in candidates for item in (provider.id, CHECK_IDS[provider.id])}
    if set(ids) - candidate_ids:
        raise ValueError("One or more checks do not support this search mode.")
    return [provider for provider in candidates if provider.id in ids or CHECK_IDS[provider.id] in ids]


def event(name, payload):
    return f"event: {name}\ndata: {json.dumps(payload, ensure_ascii=False)}\n\n"


@app.post("/api/investigate")
def investigate():
    body = request.get_json(silent=True)
    try:
        query = build_query(body)
        providers = selected_providers(query["kind"], body.get("providers"))
        if not providers:
            raise ValueError("No checks are available for this search mode.")
    except ValueError as exc:
        return jsonify(error=str(exc)), 400

    @stream_with_context
    def stream():
        yield event("start", {**query, "providers": [CHECK_IDS[provider.id] for provider in providers]})
        results = {}
        with ThreadPoolExecutor(max_workers=min(8, len(providers))) as pool:
            futures = {pool.submit(run_provider, provider, query): provider for provider in providers}
            for future in as_completed(futures):
                provider = futures[future]
                try:
                    result = future.result()
                except Exception:
                    result = {
                        "status": "error", "summary": "The response could not be processed.", "data": {},
                        "retrieved_at": datetime.now(timezone.utc).isoformat(),
                    }
                check_id = CHECK_IDS[provider.id]
                result = {
                    **result,
                    "id": check_id,
                    "name": CHECK_LABELS[check_id],
                    "summary": re.sub(re.escape(provider.name), "This check", result["summary"], flags=re.I),
                }
                results[provider.id] = result
                yield event("provider", result)
        yield event("done", {
            **query, "id": uuid4().hex, "investigated_at": datetime.now(timezone.utc).isoformat(),
            "results": [results[provider.id] for provider in providers],
        })

    return Response(stream(), mimetype="text/event-stream", headers={"X-Accel-Buffering": "no"})


def export_text(value):
    if isinstance(value, (dict, list)):
        value = json.dumps(value, ensure_ascii=False)
    if value is None:
        return ""
    return ILLEGAL_CHARACTERS_RE.sub("", str(value))[:32767]


def write_row(sheet, values):
    sheet.append([export_text(value) for value in values])
    for cell in sheet[sheet.max_row]:
        cell.data_type = "s"


def format_sheet(sheet, widths):
    header_fill = PatternFill("solid", fgColor="153B3B")
    row_fill = PatternFill("solid", fgColor="EFF6F4")
    body_alignment = Alignment(vertical="top", wrap_text=True)
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(vertical="center")
    for row_number, row in enumerate(sheet.iter_rows(min_row=2), start=2):
        for cell in row:
            cell.alignment = body_alignment
            if row_number % 2 == 0:
                cell.fill = row_fill
    for index, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.row_dimensions[1].height = 23
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions


@app.post("/api/export")
def export():
    body = request.get_json(silent=True)
    results = body.get("results") if isinstance(body, dict) else None
    if not isinstance(results, list) or not results or len(results) > len(PROVIDERS):
        return jsonify(error="Select a completed report to export."), 400
    if any(not isinstance(row, dict) for row in results):
        return jsonify(error="The report contains an invalid result."), 400

    workbook = Workbook()
    workbook.properties.title = "Hadia Abbas | People & Phone Intelligence"
    summary = workbook.active
    summary.title = "Executive Summary"
    details = workbook.create_sheet("Check Details")
    write_row(summary, ["Mode", "Search Value", "Context", "Check", "Status", "Summary", "Retrieved UTC"])
    write_row(details, ["Check", "Field", "Value"])
    for row in results:
        identifier = row.get("id")
        check_id = CHECK_IDS.get(identifier, identifier) if isinstance(identifier, str) else None
        name = CHECK_LABELS.get(check_id, "Check")
        summary_text = row.get("summary")
        legacy_provider = next((provider for provider in PROVIDERS if provider.id == identifier), None)
        if legacy_provider and isinstance(summary_text, str):
            summary_text = re.sub(re.escape(legacy_provider.name), "This check", summary_text, flags=re.I)
        data = row.get("data")
        write_row(summary, [
            body.get("kind"), body.get("value"), body.get("context"), name,
            row.get("status"), summary_text, row.get("retrieved_at"),
        ])
        if isinstance(data, dict):
            for field, value in data.items():
                if field == "matches" and isinstance(value, list):
                    for index, match in enumerate(value, 1):
                        write_row(details, [name, f"Match {index}", match])
                else:
                    write_row(details, [name, field, value])
    format_sheet(summary, [14, 36, 28, 28, 20, 68, 28])
    format_sheet(details, [27, 26, 82])

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    date = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S")
    return send_file(
        output, as_attachment=True, download_name=f"Hadia-Abbas-Intelligence-{date}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Run Hadia Abbas's local intelligence dashboard.")
    parser.add_argument("--port", type=int, default=5054)
    args = parser.parse_args()
    app.run(host="127.0.0.1", port=args.port, debug=False, use_reloader=False, threaded=True)
