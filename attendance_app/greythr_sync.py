"""
GreytHR ASCA swipe push.
-------------------------
Implements GreytHR's documented Attendance Swipe Capture API (ASCA):
https://admin-help.greythr.com/admin/answers/142773372

Auth: each request is signed with your RSA private key (SHA1withRSA over the
raw swipes string, base64-encoded) -- there is no bearer token or token
exchange. The API key GreytHR issues is sent as the `id` form field.
"""

from datetime import date

import base64
import json
import requests
from Crypto.Hash import SHA
from Crypto.PublicKey import RSA
from Crypto.Signature import PKCS1_v1_5

ASCA_PATH = "/v2/attendance/asca/swipes"
BATCH_SIZE = 200


def _minutes(hhmm: str) -> int | None:
    try:
        h, m = hhmm.split(":")
        return int(h) * 60 + int(m)
    except (ValueError, AttributeError):
        return None


def _swipe_string(day_date: date, hhmm: str, employee_code: str, door_name: str, inout: int, rollover: bool) -> str:
    h, m = (int(x) for x in hhmm.split(":"))
    if rollover:
        h += 24
    return f"{day_date.isoformat()}T{h:02d}:{m:02d}:00.000+05:30,{employee_code},{door_name},{inout}"


def build_swipes(
    df,
    day_labels: list[str],
    day_dates: dict,
    door_name: str = "Door 1",
    employee_code_col: str = "Employee Code",
) -> tuple[list[str], list[dict]]:
    """Returns (swipe_strings, preview_rows). preview_rows is for showing the
    user what will be pushed before they confirm."""
    swipes: list[str] = []
    preview_rows: list[dict] = []

    for _, row in df.iterrows():
        emp_code = str(row.get(employee_code_col, "")).strip()
        if not emp_code:
            continue
        for label in day_labels:
            day_date = day_dates.get(label)
            if day_date is None:
                continue
            in_time = str(row.get(f"__IN__{label}", "")).strip()
            out_time = str(row.get(f"__OUT__{label}", "")).strip()
            if not in_time or not out_time or in_time.lower() == "nan" or out_time.lower() == "nan":
                continue

            in_minutes, out_minutes = _minutes(in_time), _minutes(out_time)
            if in_minutes is None or out_minutes is None:
                continue
            rollover = out_minutes < in_minutes  # e.g. an overnight shift out-punch past midnight

            swipes.append(_swipe_string(day_date, in_time, emp_code, door_name, 1, rollover=False))
            swipes.append(_swipe_string(day_date, out_time, emp_code, door_name, 0, rollover=rollover))
            preview_rows.append(
                {
                    "Employee Code": emp_code,
                    "Employee Name": row.get("Employee Name", ""),
                    "Date": day_date.isoformat(),
                    "In": in_time,
                    "Out": out_time,
                }
            )

    return swipes, preview_rows


def _sign(swipes_str: str, private_key_pem: str) -> str:
    key = RSA.importKey(private_key_pem)
    h = SHA.new(swipes_str.encode("ascii"))
    signer = PKCS1_v1_5.new(key)
    signature = signer.sign(h)
    return base64.b64encode(signature).decode()


def push_swipes(api_id: str, domain: str, private_key_pem: str, swipes: list[str]) -> list[dict]:
    """POSTs swipes in batches (line-separated, form-urlencoded, RSA-signed per
    GreytHR's ASCA spec). Two response shapes are both treated as success:
      - HTTP 200 with an empty body (per GreytHR's documented sample code), or
      - HTTP 200 with a JSON body where messageType == "SUCCESS" (the shape
        this account's API actually returns).
    invalidRecords in a SUCCESS response is surfaced as a per-batch warning
    rather than a hard failure, since GreytHR still saved the valid records.
    Raises on the first batch that isn't one of the above."""
    url = f"https://{domain}{ASCA_PATH}"
    headers = {
        "X-Requested-With": "XMLHttpRequest",
        "Content-Type": "application/x-www-form-urlencoded",
    }
    results = []
    for i in range(0, len(swipes), BATCH_SIZE):
        batch = swipes[i : i + BATCH_SIZE]
        swipes_str = "\r\n".join(batch)
        sign = _sign(swipes_str, private_key_pem)

        resp = requests.post(url, headers=headers, data={"id": api_id, "swipes": swipes_str, "sign": sign}, timeout=60)
        batch_num = i // BATCH_SIZE + 1
        body = resp.text.strip()

        parsed = None
        if body:
            try:
                parsed = json.loads(body)
            except ValueError:
                parsed = None

        if resp.status_code == 200 and not body:
            results.append({"batch": batch_num, "count": len(batch), "message": "Saved (empty response).", "invalid_records": None})
            continue

        if resp.status_code == 200 and isinstance(parsed, dict) and str(parsed.get("messageType", "")).upper() == "SUCCESS":
            results.append(
                {
                    "batch": batch_num,
                    "count": len(batch),
                    "message": parsed.get("message", ""),
                    "invalid_records": parsed.get("invalidRecords"),
                }
            )
            continue

        message = parsed.get("message") if isinstance(parsed, dict) else body
        raise RuntimeError(f"GreytHR rejected batch {batch_num} (status {resp.status_code}): {message or '(empty body, non-200 status)'}")
    return results
