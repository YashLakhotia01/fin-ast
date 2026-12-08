"""
AstroMarket Pulse — FastAPI Backend for Render
Auto-recalculates Mumbai (IST) financial astrology events across the past 5 years,
current year, and next 5 years (Jan -> Dec datewise) and serves the mobile UI + JSON API.
"""

from __future__ import annotations

import datetime as dt
import threading
from pathlib import Path
from typing import Any

import pytz
from fastapi import FastAPI, Query
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from astro_engine import AstroRulebook, generate_mumbai_events

IST = pytz.timezone("Asia/Kolkata")
BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
XLSX_PATH = BASE_DIR / "Fin ast.xlsx"

app = FastAPI(title="AstroMarket Pulse — Mumbai 10-Year (+/-5Y) Astrology Tracker")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

rulebook = AstroRulebook(XLSX_PATH)

_cache_lock = threading.Lock()
_cache_data: dict[str, Any] = {
    "generated_for_date": None,
    "generated_at_ist": None,
    "location": "Mumbai, India (18.9388° N, 72.8354° E, IST)",
    "years": [],
    "events": [],
}


def get_cached_events(force_refresh: bool = False) -> dict[str, Any]:
    now_ist = dt.datetime.now(IST)
    today_str = now_ist.strftime("%Y-%m-%d")

    with _cache_lock:
        if (
            not force_refresh
            and _cache_data["generated_for_date"] == today_str
            and len(_cache_data["events"]) > 0
        ):
            return _cache_data

        events, years_list = generate_mumbai_events(
            rulebook=rulebook,
            ref_dt_ist=now_ist,
            years_back=5,
            years_ahead=5,
        )
        _cache_data["generated_for_date"] = today_str
        _cache_data["generated_at_ist"] = now_ist.strftime("%Y-%m-%d %I:%M:%S %p IST")
        _cache_data["years"] = years_list
        _cache_data["events"] = events
        return _cache_data


@app.on_event("startup")
def on_startup() -> None:
    get_cached_events(force_refresh=True)


@app.get("/")
def serve_index() -> FileResponse:
    return FileResponse(str(STATIC_DIR / "index.html"))


@app.get("/health")
def health() -> dict[str, Any]:
    data = get_cached_events(force_refresh=False)
    return {
        "status": "ok",
        "location": data["location"],
        "generated_for_date": data["generated_for_date"],
        "generated_at_ist": data["generated_at_ist"],
        "years": data["years"],
        "event_count": len(data["events"]),
    }


@app.get("/api/events")
def api_events(refresh: bool = Query(default=False)) -> JSONResponse:
    data = get_cached_events(force_refresh=refresh)
    return JSONResponse(content={
        "location": data["location"],
        "generated_for_date": data["generated_for_date"],
        "generated_at_ist": data["generated_at_ist"],
        "years": data["years"],
        "count": len(data["events"]),
        "events": data["events"],
    })
