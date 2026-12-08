"""
AstroMarket Pulse — Mumbai Ephemeris & Fin ast.xlsx Rule Engine
Calculates sidereal (Lahiri Ayanamsa) financial astrology events for Mumbai, India
(18.9388° N, 72.8354° E, Asia/Kolkata IST) across past 5 years + current + next 5 years
(calendar-year sorted Jan -> Dec) using Swiss Ephemeris and maps them to NIFTY,
Bank Nifty, and Sector impacts from Fin ast.xlsx.
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any
import pandas as pd
import pytz
import swisseph as swe

IST = pytz.timezone("Asia/Kolkata")
MUMBAI_LAT = 18.9388
MUMBAI_LON = 72.8354
MUMBAI_ALT = 14.0

RASHIS = [
    ("Mesha", "Aries"),
    ("Vrishabha", "Taurus"),
    ("Mithuna", "Gemini"),
    ("Karka", "Cancer"),
    ("Simha", "Leo"),
    ("Kanya", "Virgo"),
    ("Tula", "Libra"),
    ("Vrishchika", "Scorpio"),
    ("Dhanu", "Sagittarius"),
    ("Makara", "Capricorn"),
    ("Kumbha", "Aquarius"),
    ("Meena", "Pisces"),
]

NAKSHATRAS = [
    "Ashwini", "Bharani", "Krittika", "Rohini", "Mrigashira", "Ardra",
    "Punarvasu", "Pushya", "Ashlesha", "Magha", "Purva Phalguni", "Uttara Phalguni",
    "Hasta", "Chitra", "Swati", "Vishakha", "Anuradha", "Jyeshtha",
    "Mula", "Purva Ashadha", "Uttara Ashadha", "Shravana", "Dhanishta",
    "Shatabhisha", "Purva Bhadrapada", "Uttara Bhadrapada", "Revati",
]

PLANETS: list[tuple[str, str, int]] = [
    ("Sun", "Surya", swe.SUN),
    ("Moon", "Chandra", swe.MOON),
    ("Mars", "Mangal", swe.MARS),
    ("Mercury", "Budha", swe.MERCURY),
    ("Jupiter", "Guru", swe.JUPITER),
    ("Venus", "Shukra", swe.VENUS),
    ("Saturn", "Shani", swe.SATURN),
    ("Rahu", "Rahu", swe.MEAN_NODE),
]

ASPECT_ANGLES = [0.0, 30.0, 45.0, 60.0, 90.0, 120.0, 150.0, 180.0]

SECTOR_RATIONALE_TEMPLATES: dict[str, str] = {
    "IT": "Global tech budgets, deal commentary, and risk appetite around IT services & digital platforms.",
    "Banking": "Credit growth, NIM sensitivity, institutional flows, and rate/liquidity expectations in banks.",
    "Metals": "Cyclical commodity pricing, industrial restocking, and global risk/input-cost sensitivity.",
    "Defence": "Government capex, order execution, geopolitical/strategic sentiment, and defence momentum.",
    "Pharma": "Defensive rotation, regulatory/compliance scrutiny, and healthcare/diagnostics demand.",
    "FMCG": "Domestic consumption, rural/urban volume trends, and input-cost or margin shifts.",
    "Auto": "Discretionary demand, financing/rate sentiment, and EV/auto-ancillary momentum.",
    "Energy": "Crude/power/utility cycles, capex execution, and sovereign/policy sensitivity.",
    "Realty": "Interest-rate/liquidity sensitivity, housing demand, and project-execution momentum.",
    "Infra": "Government/private capex, EPC execution pace, and order-book visibility.",
    "Telecom": "Data/tariff/digital connectivity themes and institutional rotation.",
}


def _norm_str(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return str(val).strip()


def _dt_to_jd_ut(dt_ist: dt.datetime) -> float:
    dt_utc = dt_ist.astimezone(pytz.UTC)
    hour_ut = (
        dt_utc.hour
        + dt_utc.minute / 60.0
        + (dt_utc.second + dt_utc.microsecond / 1_000_000.0) / 3600.0
    )
    return swe.julday(dt_utc.year, dt_utc.month, dt_utc.day, hour_ut)


def _jd_ut_to_ist(jd_ut: float) -> dt.datetime:
    y, m, d, ut_float = swe.revjul(jd_ut)
    total_seconds = int(round(ut_float * 3600.0))
    days_add, rem = divmod(total_seconds, 86400)
    hh, rem2 = divmod(rem, 3600)
    mm, ss = divmod(rem2, 60)
    base_utc = dt.datetime(y, m, d, tzinfo=pytz.UTC) + dt.timedelta(
        days=days_add, hours=hh, minutes=mm, seconds=ss
    )
    return base_utc.astimezone(IST)


def _sidereal_lon_speed(jd_ut: float, planet_id: int) -> tuple[float, float]:
    flags = swe.FLG_MOSEPH | swe.FLG_SIDEREAL | swe.FLG_SPEED
    xx, _ = swe.calc_ut(jd_ut, planet_id, flags)
    return float(xx[0]) % 360.0, float(xx[3])


def _bisect_crossing(fn, lo_jd: float, hi_jd: float, iters: int = 44) -> float:
    a, b = lo_jd, hi_jd
    fa = fn(a)
    for _ in range(iters):
        mid = 0.5 * (a + b)
        fm = fn(mid)
        if (fa * fm) <= 0.0:
            b = mid
        else:
            a = mid
            fa = fm
    return 0.5 * (a + b)


def _angle_diff_signed(lon1: float, lon2: float, target_deg: float) -> float:
    diff = abs((lon1 - lon2) % 360.0)
    if diff > 180.0:
        diff = 360.0 - diff
    return diff - target_deg


def _spd_check(prev_lon: float, cur_lon: float) -> bool:
    return ((cur_lon - prev_lon + 360.0) % 360.0) < 180.0


class AstroRulebook:
    """Loads Fin ast.xlsx lookup sheets once at startup."""

    def __init__(self, xlsx_path: str | Path = "Fin ast.xlsx") -> None:
        self.path = Path(xlsx_path)
        self.matrix_map: dict[str, dict[str, Any]] = {}
        self.nf_map: dict[str, dict[str, str]] = {}
        self.bnf_map: dict[str, dict[str, str]] = {}
        self.degree_map: dict[tuple[str, str], dict[str, Any]] = {}
        self.direct_retro_map: dict[tuple[str, str, str], dict[str, Any]] = {}
        if self.path.exists():
            self._load()

    def _load(self) -> None:
        xl = pd.ExcelFile(self.path)
        sheets = set(xl.sheet_names)

        if "Matrix" in sheets:
            df_m = pd.read_excel(self.path, sheet_name="Matrix", header=1)
            for _, row in df_m.iterrows():
                key = _norm_str(row.get("Nakshatra"))
                if not key:
                    continue
                sectors = [
                    s.strip()
                    for s in _norm_str(row.get("Core sectors governed")).split(",")
                    if s.strip()
                ]
                ratings = {
                    p: _norm_str(row.get(p))
                    for p in ["Sun", "Moon", "Mars", "Mercury", "Jupiter", "Venus", "Saturn", "Rahu", "Ketu"]
                }
                self.matrix_map[key.lower()] = {"sectors": sectors, "ratings": ratings}

        if "NF" in sheets:
            df_nf = pd.read_excel(self.path, sheet_name="NF", header=1)
            for _, row in df_nf.iterrows():
                key = _norm_str(row.get("Nakshatra"))
                if key:
                    self.nf_map[key.lower()] = {
                        p: _norm_str(row.get(p))
                        for p in ["Sun", "Moon", "Mars", "Mercury", "Jupiter", "Venus", "Saturn", "Rahu", "Ketu"]
                    }

        if "BNF" in sheets:
            df_bnf = pd.read_excel(self.path, sheet_name="BNF", header=1)
            for _, row in df_bnf.iterrows():
                key = _norm_str(row.get("Nakshatra"))
                if key:
                    self.bnf_map[key.lower()] = {
                        p: _norm_str(row.get(p))
                        for p in ["Sun", "Moon", "Mars", "Mercury", "Jupiter", "Venus", "Saturn", "Rahu", "Ketu"]
                    }

        if "Degree imp" in sheets:
            df_d = pd.read_excel(self.path, sheet_name="Degree imp", header=1)
            for _, row in df_d.iterrows():
                pair = _norm_str(row.get("Planet Pair"))
                if not pair or pair.lower().startswith(("0, 30", "60, 120", "90, 180", "45 trend")):
                    continue
                parts = pair.replace("-", "–").split("–")
                if len(parts) == 2:
                    a, b = parts[0].strip(), parts[1].strip()
                    angles_nifty = {}
                    for ang_col in ["0°", "30°", "45°", "60°", "90°", "120°", "150°", "360°"]:
                        if ang_col in df_d.columns:
                            angles_nifty[ang_col] = _norm_str(row.get(ang_col))
                    entry = {"angles_nifty": angles_nifty}
                    self.degree_map[(a.lower(), b.lower())] = entry
                    self.degree_map[(b.lower(), a.lower())] = entry

        if "DirectRetro" in sheets:
            df_dr = pd.read_excel(self.path, sheet_name="DirectRetro", header=2)
            for _, row in df_dr.iterrows():
                p_ret = _norm_str(row.get("Planet")).lower()
                r_ret = _norm_str(row.get("Rashi")).lower()
                if p_ret and r_ret:
                    self.direct_retro_map[(p_ret, r_ret, "retro")] = {
                        "theme": _norm_str(row.get("Core Economic / Market Theme")),
                        "nifty": _norm_str(row.get("Nifty Impact")),
                        "pos": _norm_str(row.get("Positive Sectors")),
                        "neg": _norm_str(row.get("Negative Sectors")),
                    }
                p_dir = _norm_str(row.get("Planet.1")).lower()
                r_dir = _norm_str(row.get("Rashi.1")).lower()
                if p_dir and r_dir:
                    self.direct_retro_map[(p_dir, r_dir, "direct")] = {
                        "theme": _norm_str(row.get("Core Theme After Direct")),
                        "nifty": _norm_str(row.get("Nifty Impact.1")),
                        "pos": _norm_str(row.get("Positive / Leading Sectors")),
                        "neg": _norm_str(row.get("Lagging Sectors")),
                    }

    def lookup_placement(self, planet: str, rashi_en: str, rashi_sa: str, nakshatra: str | None = None) -> dict[str, Any]:
        candidates = []
        if nakshatra:
            candidates.append(nakshatra.lower())
        candidates.extend([f"{rashi_en.lower()} ({rashi_sa.lower()})", rashi_sa.lower(), rashi_en.lower()])

        nf_val = ""
        bnf_val = ""
        mat_rating = ""
        sectors: list[str] = []

        for c in candidates:
            if not nf_val and c in self.nf_map:
                nf_val = self.nf_map[c].get(planet, "")
            if not bnf_val and c in self.bnf_map:
                bnf_val = self.bnf_map[c].get(planet, "")
            if c in self.matrix_map:
                if not mat_rating:
                    mat_rating = self.matrix_map[c]["ratings"].get(planet, "")
                if not sectors:
                    sectors = self.matrix_map[c]["sectors"]

        return {
            "nf": nf_val or "Sideways",
            "bnf": bnf_val or "Sideways",
            "matrix_rating": mat_rating or "Mixed",
            "governed_sectors": sectors,
        }


def _classify_bias_from_text(text: str) -> str:
    t = text.lower()
    if any(k in t for k in ["crash", "sharp negative", "bearish", "downtrend", "sell-off", "fall", "drop", "breakdown"]):
        return "Bearish"
    if any(k in t for k in ["strong bullish", "strong uptrend", "melt-up", "bullish", "uptrend", "rally", "surge"]):
        return "Bullish"
    if any(k in t for k in ["volatile", "whipsaw", "reversal", "fake breakout", "choppy", "uncertain"]):
        return "Volatile"
    return "Neutral"


def _build_sector_impacts(pos_list: list[str], neg_list: list[str], reason: str) -> list[dict[str, str]]:
    items: list[dict[str, str]] = []
    seen = set()
    for s in pos_list:
        s_clean = s.strip()
        if not s_clean or s_clean.lower() in seen:
            continue
        seen.add(s_clean.lower())
        base = SECTOR_RATIONALE_TEMPLATES.get(s_clean, f"Tailwind aligned with {reason.lower()}.")
        items.append({"sector": s_clean, "direction": "Positive", "rationale": base})
    for s in neg_list:
        s_clean = s.strip()
        if not s_clean or s_clean.lower() in seen:
            continue
        seen.add(s_clean.lower())
        base = SECTOR_RATIONALE_TEMPLATES.get(s_clean, f"Headwind / caution from {reason.lower()}.")
        items.append({"sector": s_clean, "direction": "Negative", "rationale": base})
    return items


def generate_mumbai_events(
    rulebook: AstroRulebook,
    ref_dt_ist: dt.datetime | None = None,
    years_back: int = 5,
    years_ahead: int = 5,
) -> tuple[list[dict[str, Any]], list[int]]:
    """
    Computes sidereal (Lahiri Ayanamsa) financial astrology events for Mumbai, India
    (IST) across [current_year - years_back, current_year + years_ahead] from Jan 1
    to Dec 31 of each calendar year, sorted strictly in date order (Jan -> Dec).
    Returns (events_list, available_years_list).
    """
    swe.set_sid_mode(swe.SIDM_LAHIRI, 0.0, 0.0)
    swe.set_topo(MUMBAI_LON, MUMBAI_LAT, MUMBAI_ALT)

    now_ist = ref_dt_ist or dt.datetime.now(IST)
    if now_ist.tzinfo is None:
        now_ist = IST.localize(now_ist)
    else:
        now_ist = now_ist.astimezone(IST)

    start_year = now_ist.year - years_back
    end_year = now_ist.year + years_ahead
    years_list = list(range(start_year, end_year + 1))

    win_start = IST.localize(dt.datetime(start_year, 1, 1, 0, 0, 0))
    win_end = IST.localize(dt.datetime(end_year, 12, 31, 23, 59, 59))

    jd_start = _dt_to_jd_ut(win_start)
    jd_end = _dt_to_jd_ut(win_end)

    raw_events: list[tuple[float, dict[str, Any]]] = []

    # 1. Rashi Ingresses, Nakshatra Ingresses, and Vakri / Direct Stations (non-Moon for crisp 11-year scan)
    for p_en, p_sa, p_id in PLANETS:
        if p_en == "Moon":
            continue
        step_days = 0.5 if p_en in ("Sun", "Mercury", "Venus", "Mars") else 2.5
        t = jd_start
        prev_lon, prev_spd = _sidereal_lon_speed(t, p_id)
        prev_rashi_idx = int(prev_lon // 30.0) % 12
        prev_nak_idx = int(prev_lon // (360.0 / 27.0)) % 27

        while t < jd_end:
            t_next = min(t + step_days, jd_end)
            cur_lon, cur_spd = _sidereal_lon_speed(t_next, p_id)
            cur_rashi_idx = int(cur_lon // 30.0) % 12
            cur_nak_idx = int(cur_lon // (360.0 / 27.0)) % 27

            # Vakri / Direct station
            if p_en != "Rahu" and (prev_spd * cur_spd) < 0.0:
                jd_st = _bisect_crossing(lambda x, pid=p_id: _sidereal_lon_speed(x, pid)[1], t, t_next)
                lon_st, _ = _sidereal_lon_speed(jd_st, p_id)
                r_idx = int(lon_st // 30.0) % 12
                r_sa, r_en = RASHIS[r_idx]
                is_retro = cur_spd < 0.0
                dt_st = _jd_ut_to_ist(jd_st)
                dr_rule = rulebook.direct_retro_map.get((p_en.lower(), r_en.lower(), "retro" if is_retro else "direct"))

                if dr_rule:
                    nifty_text = dr_rule["nifty"] or ("Volatile / corrective" if is_retro else "Trend clarity / recovery")
                    reason_text = dr_rule["theme"] or (f"{p_sa} retrograde station in {r_sa}" if is_retro else f"{p_sa} direct station in {r_sa}")
                    pos_s = [x.strip() for x in dr_rule["pos"].split(",") if x.strip()]
                    neg_s = [x.strip() for x in dr_rule["neg"].split(",") if x.strip()]
                else:
                    place = rulebook.lookup_placement(p_en, r_en, r_sa)
                    nifty_text = place["nf"]
                    reason_text = f"{p_sa} {'turns Vakri (Retrograde)' if is_retro else 'turns Direct'} in {r_sa} ({r_en})"
                    pos_s = place["governed_sectors"][:2]
                    neg_s = ["IT", "Banking"] if p_en == "Mercury" and is_retro else []

                bias = _classify_bias_from_text(nifty_text)
                title = f"{p_sa} becomes Vakri in {r_sa}" if is_retro else f"{p_sa} becomes Direct in {r_sa}"
                raw_events.append((jd_st, {
                    "id": f"st-{p_en.lower()}-{r_idx}-{int(jd_st*10000)}",
                    "year": dt_st.year,
                    "month": dt_st.month,
                    "date": dt_st.strftime("%Y-%m-%d"),
                    "time_ist": dt_st.strftime("%I:%M %p IST"),
                    "datetime_ist": dt_st.isoformat(),
                    "title": title,
                    "category": "Retrograde / Direct",
                    "bias": bias,
                    "nifty_impact": nifty_text,
                    "bnf_impact": "Volatile / Watch" if is_retro else "Stabilising / Constructive",
                    "duration": "~3–4 weeks" if p_en in ("Mercury", "Venus") else "~3–5 months",
                    "reason": reason_text,
                    "pos_sectors": pos_s or ["Pharma", "FMCG"],
                    "neg_sectors": neg_s or ["IT", "Realty"],
                    "sector_impacts": _build_sector_impacts(pos_s or ["Pharma"], neg_s or ["IT"], reason_text),
                    "location": "Mumbai (IST)",
                }))

            # Rashi ingress
            if cur_rashi_idx != prev_rashi_idx:
                boundary_deg = (cur_rashi_idx * 30.0) if _spd_check(prev_lon, cur_lon) else (prev_rashi_idx * 30.0)

                def _rashi_fn(x: float, pid: int = p_id, b_deg: float = boundary_deg) -> float:
                    l, _ = _sidereal_lon_speed(x, pid)
                    return (l - b_deg + 180.0) % 360.0 - 180.0

                jd_ing = _bisect_crossing(_rashi_fn, t, t_next)
                lon_ing, spd_ing = _sidereal_lon_speed(jd_ing, p_id)
                r_idx = int((lon_ing + (0.01 if spd_ing >= 0 else -0.01)) // 30.0) % 12
                nak_idx = int(lon_ing // (360.0 / 27.0)) % 27
                r_sa, r_en = RASHIS[r_idx]
                nak_name = NAKSHATRAS[nak_idx]
                dt_ing = _jd_ut_to_ist(jd_ing)

                place = rulebook.lookup_placement(p_en, r_en, r_sa, nak_name)
                pos_s = place["governed_sectors"][:3] if place["governed_sectors"] else ["Banking", "IT"]
                neg_s = ["Realty", "Metals"] if "Banking" in pos_s else ["FMCG"]
                reason_text = f"{p_sa} ({p_en}) transits {r_sa} ({r_en}) in {nak_name} — {place['matrix_rating'].lower()} placement."
                bias = _classify_bias_from_text(place["nf"])

                duration_str = (
                    "~1 month" if p_en in ("Sun", "Mercury", "Venus")
                    else "~6 weeks" if p_en == "Mars"
                    else "~1 year" if p_en == "Jupiter"
                    else "~2.5 years" if p_en == "Saturn"
                    else "~18 months"
                )
                raw_events.append((jd_ing, {
                    "id": f"ing-{p_en.lower()}-{r_idx}-{int(jd_ing*10000)}",
                    "year": dt_ing.year,
                    "month": dt_ing.month,
                    "date": dt_ing.strftime("%Y-%m-%d"),
                    "time_ist": dt_ing.strftime("%I:%M %p IST"),
                    "datetime_ist": dt_ing.isoformat(),
                    "title": f"{p_sa} enters {r_sa} ({r_en})",
                    "category": "Rashi Transit",
                    "bias": bias,
                    "nifty_impact": place["nf"],
                    "bnf_impact": place["bnf"],
                    "duration": duration_str,
                    "reason": reason_text,
                    "pos_sectors": pos_s,
                    "neg_sectors": neg_s,
                    "sector_impacts": _build_sector_impacts(pos_s, neg_s, reason_text),
                    "location": "Mumbai (IST)",
                }))

            # Nakshatra ingress
            if cur_nak_idx != prev_nak_idx:
                boundary_nak = (cur_nak_idx * (360.0 / 27.0)) if _spd_check(prev_lon, cur_lon) else (prev_nak_idx * (360.0 / 27.0))

                def _nak_fn(x: float, pid: int = p_id, b_deg: float = boundary_nak) -> float:
                    l, _ = _sidereal_lon_speed(x, pid)
                    return (l - b_deg + 180.0) % 360.0 - 180.0

                jd_nk = _bisect_crossing(_nak_fn, t, t_next)
                lon_nk, spd_nk = _sidereal_lon_speed(jd_nk, p_id)
                nk_idx = int((lon_nk + (0.005 if spd_nk >= 0 else -0.005)) // (360.0 / 27.0)) % 27
                r_idx = int(lon_nk // 30.0) % 12
                r_sa, r_en = RASHIS[r_idx]
                nk_name = NAKSHATRAS[nk_idx]
                dt_nk = _jd_ut_to_ist(jd_nk)
                place = rulebook.lookup_placement(p_en, r_en, r_sa, nk_name)
                pos_s = place["governed_sectors"][:2] or ["IT", "Banking"]
                neg_s = ["FMCG"] if "IT" in pos_s else ["IT"]
                reason_text = f"{p_sa} enters {nk_name} Nakshatra ({r_sa}) — governs {', '.join(pos_s)}."
                bias = _classify_bias_from_text(place["nf"])

                raw_events.append((jd_nk, {
                    "id": f"nak-{p_en.lower()}-{nk_idx}-{int(jd_nk*10000)}",
                    "year": dt_nk.year,
                    "month": dt_nk.month,
                    "date": dt_nk.strftime("%Y-%m-%d"),
                    "time_ist": dt_nk.strftime("%I:%M %p IST"),
                    "datetime_ist": dt_nk.isoformat(),
                    "title": f"{p_sa} enters {nk_name}",
                    "category": "Nakshatra Transit",
                    "bias": bias,
                    "nifty_impact": place["nf"],
                    "bnf_impact": place["bnf"],
                    "duration": "~12–14 days" if p_en in ("Sun", "Mercury", "Venus") else "~3–6 weeks",
                    "reason": reason_text,
                    "pos_sectors": pos_s,
                    "neg_sectors": neg_s,
                    "sector_impacts": _build_sector_impacts(pos_s, neg_s, reason_text),
                    "location": "Mumbai (IST)",
                }))

            prev_lon, prev_spd = cur_lon, cur_spd
            prev_rashi_idx, prev_nak_idx = cur_rashi_idx, cur_nak_idx
            t = t_next

    # 2. Planetary Aspects across Sun/Mars/Mercury/Jupiter/Venus/Saturn/Rahu
    for i in range(len(PLANETS)):
        if PLANETS[i][0] == "Moon":
            continue
        for j in range(i + 1, len(PLANETS)):
            if PLANETS[j][0] == "Moon":
                continue
            p1_en, p1_sa, p1_id = PLANETS[i]
            p2_en, p2_sa, p2_id = PLANETS[j]
            step = 1.0
            t = jd_start
            while t < jd_end:
                t_next = min(t + step, jd_end)
                l1_a, _ = _sidereal_lon_speed(t, p1_id)
                l2_a, _ = _sidereal_lon_speed(t, p2_id)
                l1_b, _ = _sidereal_lon_speed(t_next, p1_id)
                l2_b, _ = _sidereal_lon_speed(t_next, p2_id)

                for ang in ASPECT_ANGLES:
                    d_a = _angle_diff_signed(l1_a, l2_a, ang)
                    d_b = _angle_diff_signed(l1_b, l2_b, ang)
                    if d_a * d_b <= 0.0 and abs(d_a - d_b) < 25.0:
                        jd_asp = _bisect_crossing(
                            lambda x, a1=p1_id, a2=p2_id, tg=ang: _angle_diff_signed(
                                _sidereal_lon_speed(x, a1)[0], _sidereal_lon_speed(x, a2)[0], tg
                            ),
                            t,
                            t_next,
                        )
                        dt_asp = _jd_ut_to_ist(jd_asp)
                        ang_int = int(ang)
                        deg_entry = rulebook.degree_map.get((p1_en.lower(), p2_en.lower()), {})
                        nifty_txt = deg_entry.get("angles_nifty", {}).get(f"{ang_int}°")
                        if not nifty_txt:
                            if ang_int in (60, 120):
                                nifty_txt = "Bullish / Constructive"
                            elif ang_int in (90, 150, 180):
                                nifty_txt = "Volatile / Bearish pressure"
                            elif ang_int == 45:
                                nifty_txt = "Trend change / Whipsaw"
                            else:
                                nifty_txt = "Neutral / Sentiment shift"

                        pos_s = ["Banking", "IT"] if ang_int in (60, 120) else ["Pharma", "Defence"]
                        neg_s = ["Realty", "Auto"] if ang_int in (90, 150, 180) else ["Metals"]
                        reason_text = f"{p1_sa} & {p2_sa} form {ang_int}° sidereal aspect ({nifty_txt})."
                        bias = _classify_bias_from_text(nifty_txt)

                        raw_events.append((jd_asp, {
                            "id": f"asp-{p1_en.lower()}-{p2_en.lower()}-{ang_int}-{int(jd_asp*10000)}",
                            "year": dt_asp.year,
                            "month": dt_asp.month,
                            "date": dt_asp.strftime("%Y-%m-%d"),
                            "time_ist": dt_asp.strftime("%I:%M %p IST"),
                            "datetime_ist": dt_asp.isoformat(),
                            "title": f"{p1_sa} & {p2_sa} at {ang_int}°",
                            "category": "Degree Aspect",
                            "bias": bias,
                            "nifty_impact": nifty_txt,
                            "bnf_impact": "Positive / Trend" if bias == "Bullish" else ("Bearish / Volatile" if bias == "Bearish" else "Mixed / Watch"),
                            "duration": "2–5 days" if ang_int in (60, 90, 120) else "1–3 days",
                            "reason": reason_text,
                            "pos_sectors": pos_s,
                            "neg_sectors": neg_s,
                            "sector_impacts": _build_sector_impacts(pos_s, neg_s, reason_text),
                            "location": "Mumbai (IST)",
                        }))
                t = t_next

    # 3. Solar Eclipses (Local visibility in Mumbai)
    t_ec = jd_start
    while t_ec < jd_end:
        res = swe.sol_eclipse_when_glob(t_ec, swe.GREG_CAL, 0, 0)
        jd_max = res[1][0]
        if jd_max <= t_ec or jd_max > jd_end:
            break
        loc_res = swe.sol_eclipse_when_loc(jd_max, MUMBAI_LON, MUMBAI_LAT, MUMBAI_ALT, 0)
        cov = float(loc_res[1][9]) if len(loc_res[1]) > 9 else 0.0
        dt_ec = _jd_ut_to_ist(jd_max)
        vis_txt = f"Visible in Mumbai ({cov:.1f}% obscuration)" if cov > 0.0 else "Not visible in Mumbai (global eclipse)"
        pos_s = ["Pharma", "FMCG"]
        neg_s = ["Banking", "Realty", "Metals"]
        reason_text = f"Solar eclipse — {vis_txt}; heightened institutional & sentiment reset risk."
        raw_events.append((jd_max, {
            "id": f"eclipse-sol-{int(jd_max*10000)}",
            "year": dt_ec.year,
            "month": dt_ec.month,
            "date": dt_ec.strftime("%Y-%m-%d"),
            "time_ist": dt_ec.strftime("%I:%M %p IST"),
            "datetime_ist": dt_ec.isoformat(),
            "title": f"Surya Grahan (Solar Eclipse) — {vis_txt}",
            "category": "Eclipse",
            "bias": "Volatile",
            "nifty_impact": "High Volatility / Reversal Window",
            "bnf_impact": "Elevated Volatility / Caution",
            "duration": "3–7 days around eclipse",
            "reason": reason_text,
            "pos_sectors": pos_s,
            "neg_sectors": neg_s,
            "sector_impacts": _build_sector_impacts(pos_s, neg_s, reason_text),
            "location": "Mumbai (IST)",
        }))
        t_ec = jd_max + 20.0

    # Strict chronological ordering from Jan -> Dec within every year
    raw_events.sort(key=lambda item: item[0])
    return [ev for _, ev in raw_events], years_list
