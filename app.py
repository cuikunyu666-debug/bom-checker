import hashlib
import io
import json
import os
import re
import time
from datetime import datetime
from typing import Any, Callable, Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd
import requests
import streamlit as st
from openai import AuthenticationError, OpenAI

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
DEEPSEEK_BASE_URL = "https://api.deepseek.com"
DEEPSEEK_MODEL = "deepseek-chat"
MOUSER_SEARCH_URL = "https://api.mouser.com/api/v1/search/partnumber"

DIRECT_ROW_LIMIT = 30
BATCH_SIZE = 25
MOUSER_RATE_LIMIT_SEC = 0.25
HIGH_MOQ_ABSOLUTE_THRESHOLD = 1000

INVALID_MPN_TOKENS = {
    "",
    "null",
    "none",
    "n/a",
    "na",
    "nan",
    "-",
    "--",
    "tbd",
    "unknown",
    "generic",
    "dnf",
    "dnp",
}

BOM_CLEANING_SYSTEM_PROMPT = """You are a senior hardware engineer specializing in PCB assembly and electronics supply chain management.
Clean and standardize the user's raw BOM table (CSV format, which may originate from Altium Designer, KiCad, EasyEDA/LCEDA, or OrCAD and may contain English or Chinese headers/values).

Extract core component information for every valid component row and output STRICT JSON with a single root key "components" containing an array of objects. Each object MUST contain these exact keys:
- "designator": Reference designators as a string (e.g. "U1, U2" or "R1").
- "mpn": Exact manufacturer part number as a string (e.g. "STM32F103C8T6", "CC0603KRX7R9BB103"). Set to null if no explicit real manufacturer part number is present.
- "category": Standardized component category in English (e.g. "MCU", "Resistor", "Capacitor", "LDO", "Diode", "Connector", "IC").
- "package": Package/footprint string (e.g. "0402", "0603", "LQFP-48", "SOT-23"). Use "" if unknown.
- "value_specs": Concise electrical value and key ratings (e.g. "10k 1%", "100nF 50V X7R", "3.3V 500mA"). Use "" if unknown.
- "qty": Quantity per single board as a positive integer.

Rules:
1. NEVER fabricate or guess an MPN.
2. For generic passives (resistors, capacitors, inductors, LEDs, jumpers) or internal library placeholders without a real manufacturer part number, "mpn" MUST be null.
3. Ignore blank rows, title banners, or summary/total footer rows.
4. Keep "qty" as an integer matching the per-board count.
"""

ALT_COMPARISON_SYSTEM_PROMPT = """You are a senior hardware design and components engineer performing an alternative part qualification and pin-to-pin compatibility review.

You will receive structured JSON containing:
- "original_part": BOM metadata (Designator, MPN, Category, Package, Value/Specs, Total Qty) and live Mouser data (Matched MPN, Manufacturer, Description, Lifecycle, Stock, MOQ, Unit Price, ProductAttributes, Datasheet URL).
- "candidate_part": Requested Candidate Replacement MPN and live Mouser data (Matched MPN, Manufacturer, Description, Lifecycle, Stock, MOQ, Unit Price, ProductAttributes, Datasheet URL).

Analyze the real provided data strictly and output STRICT JSON with these exact keys:
- "verdict": MUST be exactly one of:
  - "Drop-in Replacement"
  - "Conditional — Check Notes"
  - "Not Compatible"
- "verdict_summary": One concise English sentence justifying the verdict from a hardware engineering perspective.
- "comparison_table_markdown": A clean GitHub-flavored Markdown comparison table with columns `| Parameter | Original | Candidate | Assessment |` covering:
  1. Manufacturer & MPN
  2. Package / Footprint
  3. Core Electrical Specs (voltage, current, resistance/capacitance, tolerance, logic/interface, key ratings)
  4. Operating Temperature Range
  5. Lifecycle Status
  6. Mouser Stock & MOQ
  7. Unit Price (USD at Build Qty)
  Use "Not specified in Mouser data" whenever a parameter is missing—NEVER invent electrical specs.
- "risk_checklist": A JSON array of 3 to 6 concise, actionable English bullet strings highlighting concrete engineering risks that could cause board damage ("magic smoke"), PCB footprint/layout respin, thermal issues, firmware changes, or peripheral circuit tweaks (e.g., feedback resistors, decoupling, gate drive, ESD, voltage rating derating).
- "pinout_verified_in_attributes": Boolean. Set to true ONLY if explicit pin-by-pin assignments / pinout diagrams are present in BOTH parts' ProductAttributes; otherwise MUST be false.

Critical Engineering Rules:
1. NEVER assume pin-to-pin compatibility for multi-pin ICs/transistors/diodes/connectors unless explicit pinout data is present. If Mouser attributes omit pinout definitions, you MUST include a checklist item telling the engineer to verify Pinout / Pin Configuration in both Datasheets.
2. If either part has missing Mouser data or a fuzzy MPN match, downgrade the verdict to at most "Conditional — Check Notes" (or "Not Compatible" if clearly mismatched) and flag it explicitly.
3. Be conservative and precise; hardware engineers rely on this to avoid board respins.
"""


# ---------------------------------------------------------------------------
# Configuration & File Helpers
# ---------------------------------------------------------------------------
def get_config_value(*keys: str) -> str:
    """Resolve a configuration secret from environment variables first, then st.secrets."""
    for key in keys:
        val = os.getenv(key)
        if val and val.strip():
            return val.strip()

    try:
        for key in keys:
            if key in st.secrets:
                val = str(st.secrets[key]).strip()
                if val:
                    return val
    except Exception:
        # st.secrets raises when no secrets.toml is configured locally
        pass

    return ""


def load_bom_file(file_bytes: bytes, filename: str) -> pd.DataFrame:
    """Load an uploaded .xlsx or .csv BOM into a DataFrame."""
    lower_name = filename.lower()
    if lower_name.endswith(".xlsx"):
        df = pd.read_excel(io.BytesIO(file_bytes), engine="openpyxl")
    elif lower_name.endswith(".csv"):
        last_error: Optional[Exception] = None
        df = None
        for encoding in ("utf-8-sig", "utf-8", "gb18030", "cp1252", "latin-1"):
            try:
                df = pd.read_csv(io.BytesIO(file_bytes), encoding=encoding)
                break
            except UnicodeDecodeError as exc:
                last_error = exc
        if df is None:
            raise ValueError(f"Could not decode CSV file: {last_error}")
    else:
        raise ValueError("Unsupported file format. Please upload an .xlsx or .csv file.")

    df = df.dropna(how="all").reset_index(drop=True)
    return df


# ---------------------------------------------------------------------------
# Normalization & Deduplication
# ---------------------------------------------------------------------------
def normalize_mpn(raw_mpn: Any) -> Optional[str]:
    """Normalize an MPN value; return None for blank or placeholder values."""
    if raw_mpn is None:
        return None
    text = str(raw_mpn).strip()
    if text.lower() in INVALID_MPN_TOKENS:
        return None
    return text


def normalize_mpn_for_compare(mpn: Any) -> str:
    """Canonicalize an MPN for exact-match comparison (ignore case, spaces, and hyphens)."""
    if mpn is None:
        return ""
    return re.sub(r"[\s\-]+", "", str(mpn)).upper()


def is_exact_mpn_match(original_mpn: Any, matched_mpn: Any) -> bool:
    """Return True if original and Mouser-matched MPNs match ignoring case, spaces, and hyphens."""
    orig_norm = normalize_mpn_for_compare(original_mpn)
    matched_norm = normalize_mpn_for_compare(matched_mpn)
    return bool(orig_norm) and orig_norm == matched_norm


def parse_positive_int(raw_val: Any, designator: str = "") -> int:
    """Safely parse a positive integer quantity, falling back to designator count."""
    if raw_val is not None and not (isinstance(raw_val, float) and pd.isna(raw_val)):
        try:
            cleaned = str(raw_val).replace(",", "").strip()
            match = re.search(r"\d+(?:\.\d+)?", cleaned)
            if match:
                parsed = int(round(float(match.group(0))))
                if parsed > 0:
                    return parsed
        except (ValueError, TypeError):
            pass

    tokens = [t.strip() for t in re.split(r"[,;\s]+", str(designator or "")) if t.strip()]
    return max(len(tokens), 1)


def merge_designators(existing: str, incoming: str) -> str:
    """Merge designator strings cleanly without duplicating identical tokens."""
    seen: set[str] = set()
    ordered: list[str] = []
    for raw in (existing, incoming):
        if not raw:
            continue
        for token in re.split(r"[,;]+", str(raw)):
            cleaned = token.strip()
            if cleaned and cleaned not in seen:
                seen.add(cleaned)
                ordered.append(cleaned)
    return ", ".join(ordered)


def deduplicate_components(
    components: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """
    Merge components sharing the same MPN (concatenating designators and summing qty).
    Skip items without an MPN to conserve Mouser API quota and return them separately.
    """
    grouped: dict[str, dict[str, Any]] = {}
    skipped_generic: list[dict[str, Any]] = []

    for comp in components:
        designator = str(comp.get("designator") or "").strip()
        mpn = normalize_mpn(comp.get("mpn"))
        category = str(comp.get("category") or "").strip()
        package = str(comp.get("package") or "").strip()
        value_specs = str(comp.get("value_specs") or "").strip()
        qty = parse_positive_int(comp.get("qty"), designator)

        if not mpn:
            skipped_generic.append(
                {
                    "designator": designator or "—",
                    "category": category or "Generic",
                    "package": package or "—",
                    "value_specs": value_specs or "—",
                    "qty": qty,
                }
            )
            continue

        key = mpn.upper()
        if key not in grouped:
            grouped[key] = {
                "designator": merge_designators("", designator),
                "mpn": mpn,
                "category": category,
                "package": package,
                "value_specs": value_specs,
                "qty": qty,
            }
        else:
            entry = grouped[key]
            entry["designator"] = merge_designators(entry["designator"], designator)
            entry["qty"] += qty
            if not entry["category"] and category:
                entry["category"] = category
            if not entry["package"] and package:
                entry["package"] = package
            if not entry["value_specs"] and value_specs:
                entry["value_specs"] = value_specs

    return list(grouped.values()), skipped_generic


# ---------------------------------------------------------------------------
# AI BOM Cleaning (DeepSeek)
# ---------------------------------------------------------------------------
def clean_bom_with_deepseek(
    df: pd.DataFrame,
    api_key: str,
    progress_callback: Optional[Callable[[int, int], None]] = None,
) -> tuple[list[dict[str, Any]], list[str]]:
    """
    Clean raw BOM rows into standardized JSON records via DeepSeek.
    If the table exceeds 30 rows, split into batches of 25 rows and merge results.
    """
    client = OpenAI(
        api_key=api_key,
        base_url=DEEPSEEK_BASE_URL,
        timeout=90.0,
    )

    if len(df) <= DIRECT_ROW_LIMIT:
        batches = [df]
    else:
        batches = [df.iloc[i : i + BATCH_SIZE] for i in range(0, len(df), BATCH_SIZE)]

    total_batches = len(batches)
    all_components: list[dict[str, Any]] = []
    warnings_list: list[str] = []

    for idx, batch_df in enumerate(batches, start=1):
        if progress_callback:
            progress_callback(idx, total_batches)

        raw_csv = batch_df.to_csv(index=False)
        try:
            response = client.chat.completions.create(
                model=DEEPSEEK_MODEL,
                messages=[
                    {"role": "system", "content": BOM_CLEANING_SYSTEM_PROMPT},
                    {"role": "user", "content": f"Raw BOM CSV data:\n{raw_csv}"},
                ],
                response_format={"type": "json_object"},
                temperature=0.1,
            )
            content = response.choices[0].message.content or "{}"
            parsed = json.loads(content)
            items = parsed.get("components", [])
            if not isinstance(items, list):
                warnings_list.append(f"AI batch {idx}/{total_batches} returned an unexpected format.")
                continue

            for item in items:
                if isinstance(item, dict):
                    all_components.append(item)

        except AuthenticationError as exc:
            raise ValueError("Invalid DeepSeek API Key. Please check your credentials in the sidebar.") from exc
        except json.JSONDecodeError as exc:
            warnings_list.append(f"AI batch {idx}/{total_batches} returned invalid JSON ({exc}).")
        except Exception as exc:
            warnings_list.append(f"AI batch {idx}/{total_batches} failed: {exc}")

    return all_components, warnings_list


# ---------------------------------------------------------------------------
# Mouser API Parsing & Querying
# ---------------------------------------------------------------------------
def parse_stock_qty(
    availability: Any,
    availability_in_stock: Any = None,
) -> Optional[int]:
    """Extract numeric in-stock quantity from Mouser availability fields."""
    if availability_in_stock is not None:
        cleaned = str(availability_in_stock).replace(",", "").strip()
        if cleaned.isdigit():
            return int(cleaned)

    if availability is None:
        return 0

    text = str(availability).strip()
    if not text or text.lower() in {"none", "out of stock", "0"}:
        return 0

    in_stock_match = re.search(r"([\d,]+)\s*in\s*stock", text, flags=re.IGNORECASE)
    if in_stock_match:
        return int(in_stock_match.group(1).replace(",", ""))

    # Pure numeric string fallback
    digits_only = text.replace(",", "")
    if digits_only.isdigit():
        return int(digits_only)

    # Strings like "On Order" or "Factory Stock" do not represent immediate stock
    return 0


def parse_price_value(price_str: Any) -> Optional[float]:
    """Parse a Mouser price string such as '$1.25' or '$1,240.50' into a float."""
    if price_str is None:
        return None
    if isinstance(price_str, (int, float)):
        return float(price_str)
    cleaned = re.sub(r"[^0-9.]", "", str(price_str).replace(",", ""))
    if not cleaned:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def parse_moq(min_field: Any, price_breaks: list[dict[str, Any]]) -> Optional[int]:
    """Extract minimum order quantity (MOQ) from Mouser 'Min' field or lowest price break."""
    if min_field is not None:
        cleaned = str(min_field).replace(",", "").strip()
        match = re.search(r"\d+", cleaned)
        if match:
            val = int(match.group(0))
            if val > 0:
                return val

    quantities: list[int] = []
    for pb in price_breaks or []:
        try:
            q = int(str(pb.get("Quantity", "")).replace(",", "").strip())
            if q > 0:
                quantities.append(q)
        except (ValueError, TypeError):
            continue
    return min(quantities) if quantities else None


def select_best_mouser_part(parts: list[dict[str, Any]], target_mpn: str) -> dict[str, Any]:
    """
    Select the best candidate from Mouser search results.
    Prefers exact MPN matches (ignoring case, spaces, and hyphens; preferring in-stock
    and lower MOQ cut-tape variants), falling back to the first result returned by Mouser.
    """
    exact_matches = [
        p
        for p in parts
        if is_exact_mpn_match(target_mpn, p.get("ManufacturerPartNumber"))
    ]
    if not exact_matches:
        return parts[0]

    def rank_key(part: dict[str, Any]) -> tuple[int, int, int]:
        stock = parse_stock_qty(part.get("Availability"), part.get("AvailabilityInStock")) or 0
        has_stock = 0 if stock > 0 else 1
        has_prices = 0 if part.get("PriceBreaks") else 1
        moq = parse_moq(part.get("Min"), part.get("PriceBreaks") or []) or 10**9
        return (has_stock, has_prices, moq)

    exact_matches.sort(key=rank_key)
    return exact_matches[0]


def query_mouser_part(
    mpn: str,
    mouser_api_key: str,
    session: Optional[requests.Session] = None,
) -> dict[str, Any]:
    """Query Mouser Search API v1 for a single MPN with fault-tolerant error handling."""
    url = f"{MOUSER_SEARCH_URL}?apiKey={mouser_api_key}"
    payload = {
        "SearchByPartRequest": {
            "mouserPartNumber": mpn,
            "partSearchOptions": "None",
        }
    }
    http = session or requests

    for attempt in range(2):
        try:
            resp = http.post(url, json=payload, timeout=15)

            if resp.status_code == 429 and attempt == 0:
                time.sleep(1.5)
                continue

            if resp.status_code >= 400:
                return {
                    "query_status": "API_ERROR",
                    "error": f"HTTP {resp.status_code}",
                }

            data = resp.json()
            errors = data.get("Errors") or []
            if errors:
                first_err = errors[0]
                err_msg = (
                    first_err.get("Message")
                    if isinstance(first_err, dict)
                    else str(first_err)
                )
                return {
                    "query_status": "API_ERROR",
                    "error": err_msg or "Mouser API returned an error",
                }

            parts = (data.get("SearchResults") or {}).get("Parts") or []
            if not parts:
                return {"query_status": "NOT_FOUND"}

            part = select_best_mouser_part(parts, mpn)
            price_breaks = part.get("PriceBreaks") or []
            availability_raw = part.get("Availability") or ""
            stock_qty = parse_stock_qty(availability_raw, part.get("AvailabilityInStock"))
            moq = parse_moq(part.get("Min"), price_breaks)

            return {
                "query_status": "FOUND",
                "matched_mpn": (part.get("ManufacturerPartNumber") or "").strip() or mpn,
                "mouser_pn": (part.get("MouserPartNumber") or "").strip(),
                "manufacturer": (part.get("Manufacturer") or "").strip(),
                "description": (part.get("Description") or "").strip(),
                "datasheet_url": (part.get("DataSheetUrl") or "").strip(),
                "attributes": part.get("ProductAttributes") or [],
                "availability_raw": availability_raw,
                "stock_qty": stock_qty,
                "moq": moq,
                "lifecycle": (part.get("LifecycleStatus") or "").strip(),
                "price_breaks": price_breaks,
                "suggested_replacement": (part.get("SuggestedReplacement") or "").strip(),
                "buy_url": (part.get("ProductDetailUrl") or "").strip(),
            }

        except requests.exceptions.Timeout:
            return {"query_status": "API_ERROR", "error": "Request timed out"}
        except requests.exceptions.RequestException as exc:
            return {"query_status": "API_ERROR", "error": f"Network error: {exc}"}
        except ValueError:
            return {"query_status": "API_ERROR", "error": "Invalid JSON response from Mouser"}
        except Exception as exc:
            return {"query_status": "API_ERROR", "error": str(exc)}

    return {"query_status": "API_ERROR", "error": "Rate limit exceeded (HTTP 429)"}


def fetch_mouser_results(
    unique_parts: list[dict[str, Any]],
    mouser_api_key: str,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> list[dict[str, Any]]:
    """Query Mouser sequentially for each unique MPN with 0.25s rate-limit spacing."""
    results: list[dict[str, Any]] = []
    total = len(unique_parts)

    with requests.Session() as session:
        for idx, part in enumerate(unique_parts, start=1):
            mpn = part["mpn"]
            if progress_callback:
                progress_callback(idx, total, mpn)

            info = query_mouser_part(mpn, mouser_api_key, session=session)
            results.append(info)

            if idx < total:
                time.sleep(MOUSER_RATE_LIMIT_SEC)

    return results


# ---------------------------------------------------------------------------
# Pricing & Risk Engine
# ---------------------------------------------------------------------------
def match_price_break(
    price_breaks: list[dict[str, Any]],
    total_qty: int,
) -> Optional[float]:
    """Match unit price (USD) from Mouser PriceBreaks for the given total demand."""
    parsed_tiers: list[tuple[int, float]] = []
    for pb in price_breaks or []:
        try:
            tier_qty = int(str(pb.get("Quantity", "")).replace(",", "").strip())
        except (ValueError, TypeError):
            continue
        unit_price = parse_price_value(pb.get("Price"))
        if tier_qty > 0 and unit_price is not None:
            parsed_tiers.append((tier_qty, unit_price))

    if not parsed_tiers:
        return None

    parsed_tiers.sort(key=lambda pair: pair[0])
    eligible = [pair for pair in parsed_tiers if pair[0] <= total_qty]
    if eligible:
        return eligible[-1][1]
    # Demand is below the smallest price break; use the lowest available tier price
    return parsed_tiers[0][1]


def classify_part_risk(
    mouser_info: dict[str, Any],
    total_qty: int,
    is_fuzzy: bool = False,
) -> tuple[str, str]:
    """
    Determine risk status (CRITICAL, WARNING, OK) and a concise human-readable reason.
    Fuzzy matches are flagged at least WARNING (preserving CRITICAL if already critical).
    """
    status = mouser_info.get("query_status")

    if status == "NOT_FOUND":
        return "WARNING", "MPN not found on Mouser"

    if status == "API_ERROR":
        err = mouser_info.get("error") or "Unknown API error"
        return "WARNING", f"Mouser API error ({err})"

    lifecycle = str(mouser_info.get("lifecycle") or "").strip()
    lifecycle_lower = lifecycle.lower()
    stock_qty = mouser_info.get("stock_qty")
    moq = mouser_info.get("moq")

    critical_reasons: list[str] = []
    if any(flag in lifecycle_lower for flag in ("obsolete", "not recommended", "end of life")):
        critical_reasons.append(f"Lifecycle: {lifecycle}")

    if stock_qty is None or stock_qty <= 0:
        avail_raw = mouser_info.get("availability_raw")
        if avail_raw and str(avail_raw).strip().lower() not in {"none", "0", "0 in stock"}:
            critical_reasons.append(f"Out of stock ({avail_raw})")
        else:
            critical_reasons.append("Out of stock")

    if critical_reasons:
        if is_fuzzy:
            critical_reasons.append("Fuzzy match: verify MPN")
        return "CRITICAL", "; ".join(critical_reasons)

    warning_reasons: list[str] = []
    if is_fuzzy:
        warning_reasons.append("Fuzzy match: verify MPN (excluded from total)")

    if moq is not None and moq > total_qty and (
        moq >= HIGH_MOQ_ABSOLUTE_THRESHOLD or (moq >= 250 and moq >= total_qty * 10)
    ):
        warning_reasons.append(f"High MOQ ({moq:,} vs qty {total_qty:,})")

    if stock_qty < total_qty:
        warning_reasons.append(f"Insufficient stock ({stock_qty:,} avail. < {total_qty:,} req.)")

    if not mouser_info.get("price_breaks"):
        warning_reasons.append("No online pricing listed")

    if warning_reasons:
        return "WARNING", "; ".join(warning_reasons)

    return "OK", "In stock & active"


def build_analysis_dataframe(
    unique_parts: list[dict[str, Any]],
    mouser_results: list[dict[str, Any]],
    build_qty: int,
) -> pd.DataFrame:
    """Combine cleaned BOM items, Mouser responses, and Build Quantity into an enriched table."""
    rows: list[dict[str, Any]] = []

    for part, m_info in zip(unique_parts, mouser_results):
        unit_qty = int(part["qty"])
        total_qty = unit_qty * build_qty
        found = m_info.get("query_status") == "FOUND"
        matched_mpn = (m_info.get("matched_mpn") or "").strip() if found else ""
        is_fuzzy = found and not is_exact_mpn_match(part["mpn"], matched_mpn)

        unit_price = match_price_break(m_info.get("price_breaks") or [], total_qty) if found else None
        # Exclude fuzzy-matched items from subtotal and total cost by default
        subtotal = (
            round(unit_price * total_qty, 4)
            if (unit_price is not None and not is_fuzzy)
            else None
        )
        risk_status, risk_reason = classify_part_risk(m_info, total_qty, is_fuzzy=is_fuzzy)

        lifecycle_display = (
            (m_info.get("lifecycle") or "Active / Unlisted") if found else "Not Found"
        )
        stock_val = m_info.get("stock_qty") if found else None
        moq_val = m_info.get("moq") if found else None
        buy_url = m_info.get("buy_url") if found and m_info.get("buy_url") else None
        replacement = m_info.get("suggested_replacement") or "—"

        rows.append(
            {
                "Risk Status": risk_status,
                "Designator": part["designator"] or "—",
                "MPN": part["mpn"],
                "Matched MPN": matched_mpn or "—",
                "Total Qty": total_qty,
                "MOQ": moq_val,
                "Stock": stock_val,
                "Lifecycle": lifecycle_display,
                "Unit Price ($)": unit_price,
                "Subtotal ($)": subtotal,
                "Suggested Replacement": replacement,
                "Buy Link": buy_url,
                "Risk Reason": risk_reason,
                # Extra columns included in Excel export & KPI calculations
                "_Unit Qty (1x)": unit_qty,
                "_Category": part.get("category") or "",
                "_Package": part.get("package") or "",
                "_Value / Specs": part.get("value_specs") or "",
                "_Manufacturer": m_info.get("manufacturer") or "",
                "_Matched": found,
                "_FuzzyMatch": is_fuzzy,
            }
        )

    df = pd.DataFrame(rows)
    if not df.empty:
        severity_order = {"CRITICAL": 0, "WARNING": 1, "OK": 2}
        df["_sort_rank"] = df["Risk Status"].map(severity_order).fillna(3)
        df = df.sort_values(by="_sort_rank", kind="stable").drop(columns=["_sort_rank"]).reset_index(drop=True)
    return df


def compute_kpis(analysis_df: pd.DataFrame) -> dict[str, Any]:
    """Compute top-level KPI metrics from the enriched analysis DataFrame."""
    total_parts = len(analysis_df)
    if total_parts == 0:
        return {
            "total_parts": 0,
            "matched_parts": 0,
            "critical_count": 0,
            "warning_count": 0,
            "risk_alerts": 0,
            "fuzzy_count": 0,
            "total_cost": 0.0,
            "priced_parts": 0,
        }

    matched_parts = int(analysis_df["_Matched"].sum())
    critical_count = int((analysis_df["Risk Status"] == "CRITICAL").sum())
    warning_count = int((analysis_df["Risk Status"] == "WARNING").sum())
    fuzzy_count = int(analysis_df["_FuzzyMatch"].sum())
    priced_series = analysis_df["Subtotal ($)"].dropna()

    return {
        "total_parts": total_parts,
        "matched_parts": matched_parts,
        "critical_count": critical_count,
        "warning_count": warning_count,
        "risk_alerts": critical_count + warning_count,
        "fuzzy_count": fuzzy_count,
        "total_cost": float(priced_series.sum()) if not priced_series.empty else 0.0,
        "priced_parts": int(len(priced_series)),
    }


# ---------------------------------------------------------------------------
# AI Alternative Part & Pin-to-Pin Comparison
# ---------------------------------------------------------------------------
def format_mouser_attributes(attributes: list[dict[str, Any]]) -> dict[str, str]:
    """Convert Mouser ProductAttributes list into a clean key-value dictionary."""
    formatted: dict[str, str] = {}
    for attr in attributes or []:
        if not isinstance(attr, dict):
            continue
        name = str(attr.get("AttributeName") or "").strip()
        value = str(attr.get("AttributeValue") or "").strip()
        if name and value:
            formatted[name] = value
    return formatted


def has_pinout_attributes(attributes: list[dict[str, Any]]) -> bool:
    """Check whether Mouser ProductAttributes explicitly contain pinout/pin-assignment details."""
    for attr in attributes or []:
        if not isinstance(attr, dict):
            continue
        name = str(attr.get("AttributeName") or "").lower()
        if any(token in name for token in ("pinout", "pin configuration", "pin assignment", "pin function")):
            return True
    return False


def compare_parts_with_ai(
    original_part: dict[str, Any],
    original_mouser: dict[str, Any],
    candidate_mpn: str,
    candidate_mouser: dict[str, Any],
    build_qty: int,
    deepseek_api_key: str,
) -> dict[str, Any]:
    """Compare original and candidate replacement parts using live Mouser data and DeepSeek AI."""
    unit_qty = int(original_part.get("qty", 1))
    total_qty = unit_qty * build_qty

    orig_found = original_mouser.get("query_status") == "FOUND"
    cand_found = candidate_mouser.get("query_status") == "FOUND"

    orig_matched_mpn = (original_mouser.get("matched_mpn") or "").strip() if orig_found else ""
    cand_matched_mpn = (candidate_mouser.get("matched_mpn") or "").strip() if cand_found else ""

    orig_fuzzy = orig_found and not is_exact_mpn_match(original_part["mpn"], orig_matched_mpn)
    cand_fuzzy = cand_found and not is_exact_mpn_match(candidate_mpn, cand_matched_mpn)

    orig_unit_price = (
        match_price_break(original_mouser.get("price_breaks") or [], total_qty) if orig_found else None
    )
    cand_unit_price = (
        match_price_break(candidate_mouser.get("price_breaks") or [], total_qty) if cand_found else None
    )

    orig_attrs = original_mouser.get("attributes") or []
    cand_attrs = candidate_mouser.get("attributes") or []

    comparison_payload = {
        "build_quantity_sets": build_qty,
        "total_required_qty": total_qty,
        "original_part": {
            "bom_mpn": original_part.get("mpn"),
            "designator": original_part.get("designator"),
            "bom_category": original_part.get("category"),
            "bom_package": original_part.get("package"),
            "bom_value_specs": original_part.get("value_specs"),
            "mouser_status": original_mouser.get("query_status"),
            "mouser_matched_mpn": orig_matched_mpn or None,
            "is_fuzzy_match": orig_fuzzy,
            "manufacturer": original_mouser.get("manufacturer") or None,
            "description": original_mouser.get("description") or None,
            "lifecycle": original_mouser.get("lifecycle") or ("Active / Unlisted" if orig_found else None),
            "stock_qty": original_mouser.get("stock_qty") if orig_found else None,
            "moq": original_mouser.get("moq") if orig_found else None,
            "unit_price_usd_at_total_qty": orig_unit_price,
            "attributes": format_mouser_attributes(orig_attrs),
            "datasheet_url": original_mouser.get("datasheet_url") or None,
        },
        "candidate_part": {
            "requested_mpn": candidate_mpn,
            "mouser_status": candidate_mouser.get("query_status"),
            "mouser_matched_mpn": cand_matched_mpn or None,
            "is_fuzzy_match": cand_fuzzy,
            "manufacturer": candidate_mouser.get("manufacturer") or None,
            "description": candidate_mouser.get("description") or None,
            "lifecycle": candidate_mouser.get("lifecycle") or ("Active / Unlisted" if cand_found else None),
            "stock_qty": candidate_mouser.get("stock_qty") if cand_found else None,
            "moq": candidate_mouser.get("moq") if cand_found else None,
            "unit_price_usd_at_total_qty": cand_unit_price,
            "attributes": format_mouser_attributes(cand_attrs),
            "datasheet_url": candidate_mouser.get("datasheet_url") or None,
        },
    }

    client = OpenAI(
        api_key=deepseek_api_key,
        base_url=DEEPSEEK_BASE_URL,
        timeout=90.0,
    )

    try:
        response = client.chat.completions.create(
            model=DEEPSEEK_MODEL,
            messages=[
                {"role": "system", "content": ALT_COMPARISON_SYSTEM_PROMPT},
                {
                    "role": "user",
                    "content": (
                        "Evaluate whether candidate_part can replace original_part based strictly on the "
                        f"following BOM and Mouser data:\n{json.dumps(comparison_payload, indent=2, ensure_ascii=False)}"
                    ),
                },
            ],
            response_format={"type": "json_object"},
            temperature=0.1,
        )
        parsed = json.loads(response.choices[0].message.content or "{}")
    except AuthenticationError as exc:
        raise ValueError("Invalid DeepSeek API Key. Please check your credentials in the sidebar.") from exc
    except Exception as exc:
        raise RuntimeError(f"AI comparison request failed: {exc}") from exc

    allowed_verdicts = {
        "Drop-in Replacement",
        "Conditional — Check Notes",
        "Not Compatible",
    }
    raw_verdict = str(parsed.get("verdict") or "").strip()
    if raw_verdict in allowed_verdicts:
        verdict = raw_verdict
    elif "drop-in" in raw_verdict.lower() or "drop in" in raw_verdict.lower():
        verdict = "Drop-in Replacement"
    elif "not compatible" in raw_verdict.lower() or "incompatible" in raw_verdict.lower():
        verdict = "Not Compatible"
    else:
        verdict = "Conditional — Check Notes"

    # Never allow Drop-in verdict if candidate wasn't found or was fuzzy-matched
    if (not cand_found or cand_fuzzy or orig_fuzzy) and verdict == "Drop-in Replacement":
        verdict = "Conditional — Check Notes"

    checklist = parsed.get("risk_checklist") or []
    if not isinstance(checklist, list):
        checklist = [str(checklist)]
    checklist = [str(item).strip() for item in checklist if str(item).strip()]

    if not cand_found:
        checklist.insert(
            0,
            f"Candidate MPN `{candidate_mpn}` was not found on Mouser; verify availability, pricing, and datasheet manually.",
        )
    elif cand_fuzzy:
        checklist.insert(
            0,
            f"Candidate MPN `{candidate_mpn}` fuzzy-matched to `{cand_matched_mpn}` on Mouser; verify exact part suffix and specs.",
        )

    pinout_present = has_pinout_attributes(orig_attrs) and has_pinout_attributes(cand_attrs)
    pinout_mentioned = any("pinout" in item.lower() or "pin " in item.lower() for item in checklist)
    if not pinout_present and not pinout_mentioned:
        checklist.append(
            "Pinout not included in Mouser attributes: cross-check the Pinout / Pin Configuration diagrams in both Datasheets before approving a drop-in swap."
        )

    return {
        "verdict": verdict,
        "verdict_summary": str(parsed.get("verdict_summary") or "").strip(),
        "comparison_table_markdown": str(parsed.get("comparison_table_markdown") or "").strip(),
        "risk_checklist": checklist,
        "pinout_verified_in_attributes": bool(pinout_present and parsed.get("pinout_verified_in_attributes")),
        "orig_mpn": original_part["mpn"],
        "orig_matched_mpn": orig_matched_mpn,
        "orig_datasheet_url": original_mouser.get("datasheet_url") or "",
        "orig_buy_url": original_mouser.get("buy_url") or "",
        "cand_mpn": candidate_mpn,
        "cand_matched_mpn": cand_matched_mpn,
        "cand_found": cand_found,
        "cand_fuzzy": cand_fuzzy,
        "cand_datasheet_url": candidate_mouser.get("datasheet_url") or "",
        "cand_buy_url": candidate_mouser.get("buy_url") or "",
        "compared_total_qty": total_qty,
        "compared_build_qty": build_qty,
    }


# ---------------------------------------------------------------------------
# Excel Export
# ---------------------------------------------------------------------------
def build_enriched_excel(
    analysis_df: pd.DataFrame,
    skipped_generic: list[dict[str, Any]],
    build_qty: int,
    kpis: dict[str, Any],
) -> bytes:
    """Generate a professionally formatted multi-sheet Excel workbook (.xlsx)."""
    wb = openpyxl.Workbook()

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    critical_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    critical_font = Font(color="991B1B", bold=True, size=10)
    warning_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    warning_font = Font(color="92400E", bold=True, size=10)
    ok_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    ok_font = Font(color="166534", bold=True, size=10)
    link_font = Font(color="1D4ED8", underline="single", size=10)
    excluded_font = Font(color="92400E", italic=True, size=10)

    # Sheet 1: Enriched BOM
    ws = wb.active
    ws.title = "Enriched BOM"

    export_columns = [
        ("Risk Status", "Risk Status"),
        ("Risk Reason", "Risk Reason"),
        ("Designator", "Designator"),
        ("MPN", "MPN"),
        ("Matched MPN", "Matched MPN"),
        ("_Manufacturer", "Manufacturer"),
        ("_Category", "Category"),
        ("_Package", "Package"),
        ("_Value / Specs", "Value / Specs"),
        ("_Unit Qty (1x)", "Unit Qty (1x)"),
        ("Total Qty", f"Total Qty (x{build_qty})"),
        ("MOQ", "MOQ"),
        ("Stock", "Stock"),
        ("Lifecycle", "Lifecycle"),
        ("Unit Price ($)", "Unit Price (USD)"),
        ("Subtotal ($)", "Subtotal (USD)"),
        ("Suggested Replacement", "Suggested Replacement"),
        ("Buy Link", "Buy Link"),
    ]

    headers = [label for _, label in export_columns]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    for row_idx, (_, record) in enumerate(analysis_df.iterrows(), start=2):
        risk = record["Risk Status"]
        is_fuzzy = bool(record.get("_FuzzyMatch", False))
        for col_idx, (src_col, _) in enumerate(export_columns, start=1):
            val = record[src_col]
            if pd.isna(val):
                val = None

            if src_col == "Subtotal ($)" and is_fuzzy and val is None:
                cell = ws.cell(row=row_idx, column=col_idx, value="Excluded (Fuzzy)")
                cell.font = excluded_font
            else:
                cell = ws.cell(row=row_idx, column=col_idx, value=val)

            if src_col == "Buy Link" and val:
                cell.hyperlink = str(val)
                cell.font = link_font
            elif src_col == "Unit Price ($)" and val is not None:
                cell.number_format = "$#,##0.0000"
            elif src_col == "Subtotal ($)" and val is not None and not is_fuzzy:
                cell.number_format = "$#,##0.00"
            elif src_col in {"_Unit Qty (1x)", "Total Qty", "MOQ", "Stock"} and val is not None:
                cell.number_format = "#,##0"

            if risk == "CRITICAL":
                cell.fill = critical_fill
                if src_col == "Risk Status":
                    cell.font = critical_font
            elif risk == "WARNING":
                cell.fill = warning_fill
                if src_col == "Risk Status":
                    cell.font = warning_font
            elif risk == "OK" and src_col == "Risk Status":
                cell.fill = ok_fill
                cell.font = ok_font

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(len(analysis_df) + 1, 1)}"

    for col_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            len(str(ws.cell(row=r, column=col_idx).value or ""))
            for r in range(1, ws.max_row + 1)
        )
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 42)

    # Sheet 2: Executive Summary
    ws_sum = wb.create_sheet(title="Summary")
    summary_rows = [
        ("Metric", "Value"),
        ("Generated At", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Build Quantity (PCBA Sets)", build_qty),
        ("Total Unique MPN Parts", kpis["total_parts"]),
        ("Matched on Mouser", kpis["matched_parts"]),
        ("Fuzzy Matches (Excluded from Cost)", kpis.get("fuzzy_count", 0)),
        ("Critical Alerts", kpis["critical_count"]),
        ("Warning Alerts", kpis["warning_count"]),
        ("Skipped Generic / No-MPN Items", len(skipped_generic)),
        ("Estimated Total Cost (USD)", round(kpis["total_cost"], 2)),
        (
            "Estimated Cost per Board (USD)",
            round(kpis["total_cost"] / build_qty, 2) if build_qty > 0 else 0.0,
        ),
    ]
    for r_idx, (k, v) in enumerate(summary_rows, start=1):
        ws_sum.cell(row=r_idx, column=1, value=k)
        val_cell = ws_sum.cell(row=r_idx, column=2, value=v)
        if r_idx == 1:
            ws_sum.cell(row=r_idx, column=1).fill = header_fill
            ws_sum.cell(row=r_idx, column=1).font = header_font
            val_cell.fill = header_fill
            val_cell.font = header_font
        elif "Cost" in k:
            val_cell.number_format = "$#,##0.00"
    ws_sum.column_dimensions["A"].width = 32
    ws_sum.column_dimensions["B"].width = 24

    # Sheet 3: Skipped Generic / No-MPN Items (if any)
    if skipped_generic:
        ws_skip = wb.create_sheet(title="Skipped Generic Parts")
        skip_headers = ["Designator", "Category", "Package", "Value / Specs", "Unit Qty (1x)", f"Total Qty (x{build_qty})"]
        ws_skip.append(skip_headers)
        for col_idx in range(1, len(skip_headers) + 1):
            c = ws_skip.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
        for item in skipped_generic:
            ws_skip.append(
                [
                    item["designator"],
                    item["category"],
                    item["package"],
                    item["value_specs"],
                    item["qty"],
                    item["qty"] * build_qty,
                ]
            )
        ws_skip.freeze_panes = "A2"
        for col_idx in range(1, len(skip_headers) + 1):
            ws_skip.column_dimensions[get_column_letter(col_idx)].width = 22

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


# ---------------------------------------------------------------------------
# Table Styling
# ---------------------------------------------------------------------------
def style_risk_rows(row: pd.Series) -> list[str]:
    """
    Highlight risk rows using translucent backgrounds that adapt cleanly to both
    Streamlit Light and Dark themes without overriding text color.
    """
    status = row.get("Risk Status")
    if status == "CRITICAL":
        return ["background-color: rgba(239, 68, 68, 0.20);"] * len(row)
    if status == "WARNING":
        return ["background-color: rgba(245, 158, 11, 0.18);"] * len(row)
    styles = [""] * len(row)
    if status == "OK" and "Risk Status" in row.index:
        idx = list(row.index).index("Risk Status")
        styles[idx] = "background-color: rgba(34, 197, 94, 0.20); font-weight: 600;"
    return styles


# ---------------------------------------------------------------------------
# Streamlit App UI
# ---------------------------------------------------------------------------
def main() -> None:
    st.set_page_config(
        page_title="BOM Price & Risk Checker",
        page_icon="⚡",
        layout="wide",
    )

    st.markdown(
        """
        <style>
            .block-container {
                padding-top: 1.8rem;
                padding-bottom: 2.5rem;
            }
            div[data-testid="stMetric"] {
                border: 1px solid rgba(128, 128, 128, 0.22);
                border-radius: 10px;
                padding: 14px 16px;
            }
            .risk-legend {
                font-size: 0.84rem;
                line-height: 1.55;
            }
            .badge {
                display: inline-block;
                padding: 1px 7px;
                border-radius: 4px;
                font-weight: 600;
                font-size: 0.75rem;
                margin-right: 4px;
            }
            .badge-crit {
                background: rgba(239, 68, 68, 0.20);
                border: 1px solid rgba(239, 68, 68, 0.45);
            }
            .badge-warn {
                background: rgba(245, 158, 11, 0.18);
                border: 1px solid rgba(245, 158, 11, 0.45);
            }
            .badge-ok {
                background: rgba(34, 197, 94, 0.20);
                border: 1px solid rgba(34, 197, 94, 0.45);
            }
            .verdict-pill {
                display: inline-block;
                padding: 6px 14px;
                border-radius: 999px;
                font-weight: 700;
                font-size: 0.92rem;
                letter-spacing: 0.01em;
                margin-bottom: 0.35rem;
            }
            .verdict-dropin {
                background: rgba(34, 197, 94, 0.22);
                border: 1px solid rgba(34, 197, 94, 0.55);
            }
            .verdict-conditional {
                background: rgba(245, 158, 11, 0.22);
                border: 1px solid rgba(245, 158, 11, 0.55);
            }
            .verdict-incompatible {
                background: rgba(239, 68, 68, 0.22);
                border: 1px solid rgba(239, 68, 68, 0.55);
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    # --- Sidebar Configuration ---
    default_deepseek_key = get_config_value("DEEPSEEK_API_KEY", "deepseek_api_key")
    default_mouser_key = get_config_value("MOUSER_API_KEY", "mouser_api_key")

    with st.sidebar:
        st.header("Configuration")

        deepseek_api_key = st.text_input(
            "DeepSeek API Key",
            value=default_deepseek_key,
            type="password",
            placeholder="sk-...",
            help="Used to normalize raw BOM spreadsheets via DeepSeek-V3. Auto-loaded from DEEPSEEK_API_KEY env var or st.secrets if available.",
        )
        if default_deepseek_key and deepseek_api_key == default_deepseek_key:
            st.caption("Loaded from environment / secrets.")

        mouser_api_key = st.text_input(
            "Mouser API Key",
            value=default_mouser_key,
            type="password",
            placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",
            help="Mouser Search API v1 key. Auto-loaded from MOUSER_API_KEY env var or st.secrets if available.",
        )
        if default_mouser_key and mouser_api_key == default_mouser_key:
            st.caption("Loaded from environment / secrets.")

        st.divider()

        build_qty = st.slider(
            "Build Quantity (PCBA Sets)",
            min_value=1,
            max_value=1000,
            value=1,
            step=1,
            help="Multiplies per-board component quantities to match Mouser volume price breaks.",
        )

        st.divider()
        st.subheader("Risk Classification")
        st.markdown(
            """
            <div class="risk-legend">
                <div><span class="badge badge-crit">CRITICAL</span> Obsolete / NRND lifecycle or zero stock.</div>
                <div><span class="badge badge-warn">WARNING</span> Not found, fuzzy MPN match (excluded from cost), insufficient stock, or high MOQ (&ge; 1,000 &gt; demand).</div>
                <div><span class="badge badge-ok">OK</span> Exact match, in stock, and active lifecycle.</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # --- Main Header ---
    st.title("BOM Price & Risk Checker")
    st.caption(
        "MVP • Normalize messy EDA BOMs with DeepSeek AI, verify live Mouser inventory & lifecycle risks, and compute volume pricing."
    )

    # --- File Upload & Preview ---
    uploaded_file = st.file_uploader(
        "Upload BOM File (.xlsx or .csv)",
        type=["xlsx", "csv"],
        help="Drag and drop a BOM exported from Altium Designer, KiCad, EasyEDA, or OrCAD.",
    )

    if uploaded_file is None:
        st.info("Upload an `.xlsx` or `.csv` BOM file above to preview and analyze component pricing and supply chain risks.")
        return

    file_bytes = uploaded_file.getvalue()
    file_sig = hashlib.sha256(file_bytes).hexdigest()

    # Clear previous analysis and AI comparison caches if a new file is uploaded
    if st.session_state.get("bom_file_sig") != file_sig:
        st.session_state["bom_file_sig"] = file_sig
        st.session_state.pop("bom_analysis_cache", None)
        st.session_state.pop("ai_alt_comparison_cache", None)
        st.session_state.pop("ai_alt_latest_for_part", None)

    try:
        raw_df = load_bom_file(file_bytes, uploaded_file.name)
    except Exception as exc:
        st.error(f"Failed to read uploaded file: {exc}")
        return

    if raw_df.empty:
        st.warning("The uploaded file contains no readable rows.")
        return

    st.subheader("Raw BOM Preview (First 5 Rows)")
    st.caption(f"File: `{uploaded_file.name}` • {len(raw_df):,} rows × {len(raw_df.columns)} columns")
    st.dataframe(raw_df.head(5), use_container_width=True, hide_index=True)

    # --- Analyze Trigger ---
    analyze_clicked = st.button("Analyze BOM", type="primary")

    if analyze_clicked:
        if not deepseek_api_key.strip():
            st.error("Missing DeepSeek API Key. Enter it in the sidebar or configure `DEEPSEEK_API_KEY`.")
            return
        if not mouser_api_key.strip():
            st.error("Missing Mouser API Key. Enter it in the sidebar or configure `MOUSER_API_KEY`.")
            return

        progress_bar = st.progress(0.0, text="Initializing BOM analysis pipeline...")
        status_slot = st.empty()
        pipeline_warnings: list[str] = []

        # Step 1: AI BOM Cleaning (0% -> 35%)
        try:
            def on_ai_batch(batch_idx: int, total_batches: int) -> None:
                if total_batches == 1:
                    msg = "Cleaning BOM with AI..."
                else:
                    msg = f"Cleaning BOM with AI (batch {batch_idx}/{total_batches})..."
                pct = 0.05 + 0.30 * ((batch_idx - 1) / max(total_batches, 1))
                progress_bar.progress(pct, text=msg)
                status_slot.caption(msg)

            cleaned_components, ai_warnings = clean_bom_with_deepseek(
                raw_df,
                api_key=deepseek_api_key.strip(),
                progress_callback=on_ai_batch,
            )
            pipeline_warnings.extend(ai_warnings)
        except Exception as exc:
            progress_bar.empty()
            status_slot.empty()
            st.error(f"AI cleaning failed: {exc}")
            return

        # Step 2: Deduplicate & Skip Generic Passives (35% -> 40%)
        progress_bar.progress(0.38, text="Deduplicating parts by MPN...")
        status_slot.caption("Deduplicating parts by MPN and filtering generic components without an MPN...")
        unique_parts, skipped_generic = deduplicate_components(cleaned_components)

        # Step 3: Mouser API Lookups (40% -> 95%)
        if unique_parts:
            def on_mouser_step(idx: int, total: int, mpn: str) -> None:
                msg = f"Querying Mouser API ({idx}/{total}): {mpn}..."
                pct = 0.40 + 0.55 * (idx / total)
                progress_bar.progress(min(pct, 0.95), text=msg)
                status_slot.caption(msg)

            mouser_results = fetch_mouser_results(
                unique_parts,
                mouser_api_key=mouser_api_key.strip(),
                progress_callback=on_mouser_step,
            )
        else:
            mouser_results = []

        # Step 4: Finalize & Cache
        progress_bar.progress(1.0, text="Analysis complete.")
        status_slot.empty()

        st.session_state["bom_analysis_cache"] = {
            "unique_parts": unique_parts,
            "mouser_results": mouser_results,
            "skipped_generic": skipped_generic,
            "warnings": pipeline_warnings,
            "source_filename": uploaded_file.name,
        }

    # --- Render Results (Persisted in Session State) ---
    cache = st.session_state.get("bom_analysis_cache")
    if not cache:
        return

    st.divider()

    for warn_msg in cache.get("warnings", []):
        st.warning(warn_msg)

    unique_parts = cache["unique_parts"]
    mouser_results = cache["mouser_results"]
    skipped_generic = cache["skipped_generic"]

    if not unique_parts:
        st.warning(
            "No components with an explicit Manufacturer Part Number (MPN) were detected in this BOM. "
            "Generic passives without MPNs were skipped to conserve Mouser API quota."
        )
        if skipped_generic:
            with st.expander(f"Skipped Generic / No-MPN Items ({len(skipped_generic)})", expanded=True):
                skip_df = pd.DataFrame(skipped_generic)
                skip_df["Total Qty"] = skip_df["qty"] * build_qty
                skip_df = skip_df.rename(
                    columns={
                        "designator": "Designator",
                        "category": "Category",
                        "package": "Package",
                        "value_specs": "Value / Specs",
                        "qty": "Unit Qty (1x)",
                    }
                )
                st.dataframe(skip_df, use_container_width=True, hide_index=True)
        return

    # Dynamically recompute tier pricing & risk from cached Mouser breaks when Build Quantity changes
    analysis_df = build_analysis_dataframe(unique_parts, mouser_results, build_qty)
    kpis = compute_kpis(analysis_df)

    # --- Top 4 KPI Cards ---
    match_pct = (kpis["matched_parts"] / kpis["total_parts"] * 100.0) if kpis["total_parts"] else 0.0
    per_board_cost = (kpis["total_cost"] / build_qty) if build_qty > 0 else 0.0

    col1, col2, col3, col4 = st.columns(4)
    col1.metric(
        label="Total Unique Parts",
        value=f"{kpis['total_parts']:,}",
        delta=f"{len(skipped_generic)} generic skipped" if skipped_generic else "All MPNs deduplicated",
        delta_color="off",
    )
    col2.metric(
        label="Matched on Mouser",
        value=f"{kpis['matched_parts']:,}",
        delta=f"{match_pct:.0f}% match rate",
        delta_color="off",
    )
    col3.metric(
        label="Risk Alerts (Critical/Warning)",
        value=f"{kpis['risk_alerts']:,}",
        delta=f"{kpis['critical_count']} Critical · {kpis['warning_count']} Warning",
        delta_color="inverse" if kpis["risk_alerts"] > 0 else "off",
    )
    if kpis["fuzzy_count"] > 0:
        cost_delta = (
            f"${per_board_cost:,.2f}/board · {kpis['fuzzy_count']} fuzzy excl."
            if build_qty > 1
            else f"{kpis['priced_parts']} exact priced · {kpis['fuzzy_count']} fuzzy excl."
        )
    elif build_qty > 1:
        cost_delta = f"${per_board_cost:,.2f} / board (x{build_qty})"
    else:
        cost_delta = f"{kpis['priced_parts']}/{kpis['total_parts']} parts priced"

    col4.metric(
        label="Estimated Total Cost (USD)",
        value=f"${kpis['total_cost']:,.2f}",
        delta=cost_delta,
        delta_color="off",
    )

    # --- Interactive Results Table ---
    st.subheader("Component Price & Supply Risk Breakdown")

    filter_col, info_col = st.columns([1, 3])
    with filter_col:
        show_risk_only = st.checkbox("Show Risk Items Only", value=False)
    with info_col:
        fuzzy_note = (
            f" • **{kpis['fuzzy_count']} fuzzy match(es)** excluded from Subtotal & Total Cost."
            if kpis["fuzzy_count"] > 0
            else ""
        )
        st.caption(
            f"Showing volume pricing for **{build_qty:,} PCBA set(s)**{fuzzy_note} "
            "Adjust Build Quantity in the sidebar to recalculate tier pricing instantly."
        )

    display_columns = [
        "Risk Status",
        "Designator",
        "MPN",
        "Matched MPN",
        "Total Qty",
        "MOQ",
        "Stock",
        "Lifecycle",
        "Unit Price ($)",
        "Subtotal ($)",
        "Suggested Replacement",
        "Buy Link",
        "Risk Reason",
    ]

    display_df = analysis_df[display_columns].copy()
    if show_risk_only:
        display_df = display_df[display_df["Risk Status"].isin(["CRITICAL", "WARNING"])].reset_index(drop=True)

    if display_df.empty:
        st.success("No risk items found. All matched components are in stock with normal lifecycle status.")
    else:
        styled_df = display_df.style.apply(style_risk_rows, axis=1)
        st.dataframe(
            styled_df,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Risk Status": st.column_config.TextColumn("Risk Status", width="small"),
                "Designator": st.column_config.TextColumn("Designator", width="medium"),
                "MPN": st.column_config.TextColumn("MPN", width="medium"),
                "Matched MPN": st.column_config.TextColumn(
                    "Matched MPN",
                    width="medium",
                    help="Actual Manufacturer Part Number returned by Mouser.",
                ),
                "Total Qty": st.column_config.NumberColumn("Total Qty", format="%d"),
                "MOQ": st.column_config.NumberColumn("MOQ", format="%d"),
                "Stock": st.column_config.NumberColumn("Stock", format="%d"),
                "Lifecycle": st.column_config.TextColumn("Lifecycle", width="medium"),
                "Unit Price ($)": st.column_config.NumberColumn(
                    "Unit Price ($)",
                    format="$%.4f",
                    help="Reference unit price from Mouser price breaks.",
                ),
                "Subtotal ($)": st.column_config.NumberColumn(
                    "Subtotal ($)",
                    format="$%.2f",
                    help="Line subtotal in USD. Fuzzy-matched parts are excluded from Subtotal and Total Cost.",
                ),
                "Suggested Replacement": st.column_config.TextColumn("Suggested Replacement", width="medium"),
                "Buy Link": st.column_config.LinkColumn(
                    "Buy Link",
                    display_text="View on Mouser",
                    width="small",
                ),
                "Risk Reason": st.column_config.TextColumn("Risk Reason", width="large"),
            },
        )

    if skipped_generic:
        with st.expander(f"Skipped Generic / No-MPN Items ({len(skipped_generic)})"):
            skip_df = pd.DataFrame(skipped_generic)
            skip_df["Total Qty"] = skip_df["qty"] * build_qty
            skip_df = skip_df.rename(
                columns={
                    "designator": "Designator",
                    "category": "Category",
                    "package": "Package",
                    "value_specs": "Value / Specs",
                    "qty": "Unit Qty (1x)",
                }
            )
            st.dataframe(skip_df, use_container_width=True, hide_index=True)

    # --- AI Alternative Part & Pin-to-Pin Check ---
    st.divider()
    st.subheader("AI Alternative Part & Pin-to-Pin Check")
    st.caption(
        "Query live Mouser specifications for a candidate replacement and run a senior hardware-engineer compatibility review."
    )

    part_lookup: dict[str, tuple[dict[str, Any], dict[str, Any]]] = {
        part["mpn"]: (part, m_info) for part, m_info in zip(unique_parts, mouser_results)
    }

    # analysis_df is already prioritized with CRITICAL -> WARNING -> OK
    selectable_records = analysis_df.to_dict(orient="records")
    option_labels: list[str] = []
    for rec in selectable_records:
        status_tag = rec["Risk Status"]
        mpn_label = rec["MPN"]
        desig_short = str(rec["Designator"])
        if len(desig_short) > 22:
            desig_short = desig_short[:19] + "..."
        reason_short = str(rec["Risk Reason"])
        if len(reason_short) > 48:
            reason_short = reason_short[:45] + "..."
        option_labels.append(f"[{status_tag}] {mpn_label} ({desig_short}) — {reason_short}")

    sel_col, cand_col, btn_col = st.columns([2.2, 1.8, 1.0], vertical_alignment="bottom")
    with sel_col:
        selected_idx = st.selectbox(
            "Select Part to Review (Risk Items Listed First)",
            options=list(range(len(selectable_records))),
            format_func=lambda idx: option_labels[idx],
            key=f"alt_part_select_{file_sig[:8]}",
        )

    selected_row = selectable_records[selected_idx]
    selected_mpn = selected_row["MPN"]
    orig_part_data, orig_mouser_data = part_lookup[selected_mpn]
    suggested_rep = str(orig_mouser_data.get("suggested_replacement") or "").strip()

    with cand_col:
        candidate_mpn_input = st.text_input(
            "Candidate Replacement MPN",
            value=suggested_rep,
            placeholder="Enter alternative MPN (e.g. STM32F103C8T6TR)",
            key=f"alt_cand_input_{file_sig[:8]}_{selected_mpn}",
            help="Auto-prefilled when Mouser provides a Suggested Replacement; otherwise enter any candidate MPN.",
        ).strip()

    with btn_col:
        compare_clicked = st.button(
            "Compare with AI",
            type="primary",
            use_container_width=True,
            key=f"compare_ai_btn_{file_sig[:8]}",
        )

    comp_cache: dict[tuple[str, str], dict[str, Any]] = st.session_state.setdefault(
        "ai_alt_comparison_cache", {}
    )
    latest_for_part: dict[str, tuple[str, str]] = st.session_state.setdefault(
        "ai_alt_latest_for_part", {}
    )

    if compare_clicked:
        if not candidate_mpn_input:
            st.warning("Enter a Candidate Replacement MPN before running the AI comparison.")
        elif not deepseek_api_key.strip():
            st.error("Missing DeepSeek API Key. Enter it in the sidebar.")
        elif not mouser_api_key.strip():
            st.error("Missing Mouser API Key. Enter it in the sidebar.")
        else:
            cache_key = (selected_mpn.upper(), candidate_mpn_input.upper())
            existing_entry = comp_cache.get(cache_key)
            needs_refresh = (
                existing_entry is None
                or existing_entry.get("compared_build_qty") != build_qty
            )
            if needs_refresh:
                with st.spinner(
                    f"Querying Mouser for `{candidate_mpn_input}` and running AI engineering review..."
                ):
                    cand_mouser_data = query_mouser_part(
                        candidate_mpn_input, mouser_api_key.strip()
                    )
                    try:
                        comparison_result = compare_parts_with_ai(
                            original_part=orig_part_data,
                            original_mouser=orig_mouser_data,
                            candidate_mpn=candidate_mpn_input,
                            candidate_mouser=cand_mouser_data,
                            build_qty=build_qty,
                            deepseek_api_key=deepseek_api_key.strip(),
                        )
                        comp_cache[cache_key] = comparison_result
                        latest_for_part[selected_mpn.upper()] = cache_key
                    except Exception as exc:
                        st.error(f"AI alternative comparison failed: {exc}")
            else:
                latest_for_part[selected_mpn.upper()] = cache_key

    # Display cached comparison for current selection (persisted across UI interactions)
    active_key: Optional[tuple[str, str]] = None
    if candidate_mpn_input:
        exact_key = (selected_mpn.upper(), candidate_mpn_input.upper())
        if exact_key in comp_cache:
            active_key = exact_key
    if active_key is None:
        prev_key = latest_for_part.get(selected_mpn.upper())
        if prev_key in comp_cache:
            active_key = prev_key

    if active_key is not None:
        comp_res = comp_cache[active_key]
        verdict = comp_res["verdict"]
        if verdict == "Drop-in Replacement":
            verdict_cls = "verdict-dropin"
        elif verdict == "Not Compatible":
            verdict_cls = "verdict-incompatible"
        else:
            verdict_cls = "verdict-conditional"

        with st.container(border=True):
            st.markdown(
                f'<div class="verdict-pill {verdict_cls}">Compatibility Verdict: {verdict}</div>',
                unsafe_allow_html=True,
            )
            if comp_res.get("verdict_summary"):
                st.write(comp_res["verdict_summary"])

            if comp_res.get("compared_build_qty") != build_qty:
                st.caption(
                    f"Note: Prices in this cached review were evaluated for Build Quantity = {comp_res['compared_build_qty']:,}. "
                    "Click **Compare with AI** to refresh for the current Build Quantity."
                )

            st.markdown("#### Side-by-Side Parameter Comparison")
            if comp_res.get("comparison_table_markdown"):
                st.markdown(comp_res["comparison_table_markdown"])
            else:
                st.info("No side-by-side comparison table returned.")

            st.markdown("#### Engineering Risk Checklist")
            for item in comp_res.get("risk_checklist", []):
                st.markdown(f"- {item}")

            st.markdown("#### Datasheet Quick Verification (10-Second Pinout Check)")
            ds_col1, ds_col2 = st.columns(2)
            with ds_col1:
                orig_ds = comp_res.get("orig_datasheet_url")
                orig_label = comp_res.get("orig_matched_mpn") or comp_res.get("orig_mpn")
                if orig_ds:
                    st.link_button(
                        f"Original Datasheet PDF ({orig_label})",
                        url=orig_ds,
                        use_container_width=True,
                    )
                elif comp_res.get("orig_buy_url"):
                    st.link_button(
                        f"Original Mouser Page ({orig_label}) — No PDF Listed",
                        url=comp_res["orig_buy_url"],
                        use_container_width=True,
                    )
                else:
                    st.caption(f"Original ({orig_label}): No Mouser Datasheet PDF available.")

            with ds_col2:
                cand_ds = comp_res.get("cand_datasheet_url")
                cand_label = comp_res.get("cand_matched_mpn") or comp_res.get("cand_mpn")
                if cand_ds:
                    st.link_button(
                        f"Candidate Datasheet PDF ({cand_label})",
                        url=cand_ds,
                        use_container_width=True,
                    )
                elif comp_res.get("cand_buy_url"):
                    st.link_button(
                        f"Candidate Mouser Page ({cand_label}) — No PDF Listed",
                        url=comp_res["cand_buy_url"],
                        use_container_width=True,
                    )
                else:
                    st.caption(f"Candidate ({cand_label}): No Mouser Datasheet PDF available.")

    # --- Export Button ---
    st.divider()
    excel_bytes = build_enriched_excel(analysis_df, skipped_generic, build_qty, kpis)
    base_stem = os.path.splitext(cache.get("source_filename", "bom"))[0]
    export_filename = f"{base_stem}_enriched_x{build_qty}.xlsx"

    st.download_button(
        label="Download Enriched BOM (.xlsx)",
        data=excel_bytes,
        file_name=export_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


if __name__ == "__main__":
    main()
