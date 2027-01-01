"""
Shared Protected Calculation Core for RedBus Automation (Task 1 and Task 2).
Calculation Version: 2.0.0

Implements exact approved business-logic definitions:
- ACTUAL RATE: Exact final consumer-facing listing fare displayed on the main RedBus
  listing card (post-discount when active, normal listing fare otherwise; never uses
  crossed-out original fare or seat-layout fares).
- AVERAGE RATE: Statistical MODE of eligible current seat fares across distinct
  eligible physical passenger seats (deduplicates duplicate seat records by physical
  seat + deck identity; preserves legitimate repeated fares across distinct seats;
  deterministic tie-breaking selects lowest tied fare).
- BASIC RATE: MAX of eligible original/base seat fares across the complete applicable
  seat layout (distinguishes original fare from discounted fare; applies consistent
  explicit-tax handling; never substitutes discounted fare or crossed-out listing fare;
  marks BASIC_RATE_UNVERIFIED when unavailable).
- BOOKED SEATS: Exact count of unique passenger seats classified as BOOKED under
  approved source-status rules (excludes non-passenger placeholders, duplicate seat
  records, and explicitly blocked/reserved seats; never treats incomplete layouts or
  unknown availability as zero bookings).
- TOTAL SEATS: Verified total eligible passenger-seat capacity.
- BOOK PERCENT: (BOOKED SEATS / TOTAL SEATS) * 100 with strict bounds validation.
"""

import math
import re
from collections import Counter
from datetime import datetime
from typing import Any, Dict, Iterable, List, Optional, Tuple


from decimal import Decimal, InvalidOperation

CALCULATION_VERSION = "2.2.0"

# Authoritative data-quality status constants (Section 16 & 21)
STATUS_VERIFIED = "VERIFIED"
STATUS_ACTUAL_RATE_UNVERIFIED = "ACTUAL_RATE_UNVERIFIED"
STATUS_AVERAGE_RATE_UNVERIFIED = "AVERAGE_RATE_UNVERIFIED"
STATUS_BASIC_RATE_UNVERIFIED = "BASIC_RATE_UNVERIFIED"
STATUS_BOOKED_SEATS_UNVERIFIED = "BOOKED_SEATS_UNVERIFIED"
STATUS_TOTAL_SEATS_UNVERIFIED = "TOTAL_SEATS_UNVERIFIED"
STATUS_FORMULA_INPUT_UNVERIFIED = "FORMULA_INPUT_UNVERIFIED"
STATUS_INVALID_DATETIME = "INVALID_DATETIME"
STATUS_PARTIAL_SEAT_LAYOUT_MISSING = "PARTIAL_SEAT_LAYOUT_MISSING"
STATUS_INCOMPLETE_PAGINATION = "INCOMPLETE_PAGINATION"
STATUS_SOURCE_SCHEMA_CHANGED = "SOURCE_SCHEMA_CHANGED"
STATUS_SOURCE_ACCESS_BLOCKED = "SOURCE_ACCESS_BLOCKED"
STATUS_CALCULATION_REGRESSION_DETECTED = "CALCULATION_REGRESSION_DETECTED"
STATUS_EXCEL_FORMULA_REGRESSION_DETECTED = "EXCEL_FORMULA_REGRESSION_DETECTED"
STATUS_DATA_INTEGRITY_FAILURE = "DATA_INTEGRITY_FAILURE"

_CURRENCY_CLEAN_RE = re.compile(r"(?:₹|Rs\.?|INR|,|\s+)", re.IGNORECASE)

_TOTAL_TAX_ALIAS_KEYS: Tuple[str, ...] = (
    "BusOperatorGST",
    "GST",
    "gst",
    "tax",
    "taxAmount",
    "serviceTax",
    "totalTax",
)

_COMPONENT_TAX_KEYS: Tuple[str, ...] = (
    "cgst",
    "CGST",
    "sgst",
    "SGST",
    "utgst",
    "UTGST",
    "igst",
    "IGST",
    "cess",
    "CESS",
)

_EXPLICIT_TAX_KEYS: Tuple[str, ...] = _TOTAL_TAX_ALIAS_KEYS + _COMPONENT_TAX_KEYS

_NON_PASSENGER_ID_PREFIXES: Tuple[str, ...] = (
    "RB_",
    "AISLE",
    "DRIVER",
    "STAIRS",
    "EMPTY",
    "GANGWAY",
    "WALKWAY",
    "EXIT",
)

_NON_PASSENGER_SEAT_TYPES: Tuple[str, ...] = (
    "AISLE",
    "DRIVER",
    "NON_SEAT",
    "EMPTY",
    "STAIRS",
    "WALKWAY",
    "GANGWAY",
    "EXIT",
)

_BLOCKED_OR_RESERVED_STATUSES: Tuple[str, ...] = (
    "BLOCKED",
    "RESERVED",
    "QUOTA_BLOCKED",
    "LADIES_BLOCKED",
    "UNAVAILABLE_BLOCKED",
    "HOLD",
    "LOCKED",
    "OPERATOR_BLOCKED",
)

_BOOKED_STATUSES: Tuple[str, ...] = (
    "BOOKED",
    "SOLD",
    "OCCUPIED",
)

_AVAILABLE_STATUSES: Tuple[str, ...] = (
    "AVAILABLE",
    "FREE",
    "OPEN",
)

_KNOWN_LISTING_FARE_KEYS: Tuple[str, ...] = (
    "operatorOfferCampaign",
    "fareDetailsBySeatType",
    "finalDiscountedFare",
    "discountedFare",
    "discountedPrice",
    "cardFare",
    "finalFare",
    "minFare",
    "fareList",
)

CALCULATION_CONTRACT: Dict[str, Any] = {
    "calculation_version": CALCULATION_VERSION,
    "actual_rate": "EXACT_FINAL_LISTING_CARD_FARE",
    "average_rate": "MODE_OF_ELIGIBLE_SEAT_FARES_LOWEST_TIE_BREAK",
    "basic_rate": "MAX_OF_ELIGIBLE_ORIGINAL_BASE_SEAT_FARES",
    "booked_seats": "EXACT_UNIQUE_PASSENGER_SEATS_CLASSIFIED_BOOKED",
    "total_seats": "EXACT_UNIQUE_ELIGIBLE_PASSENGER_SEAT_CAPACITY",
    "book_percent": "BOOKED_SEATS_DIV_TOTAL_SEATS_TIMES_100",
    "gst_treatment": "EXPLICIT_POSITIVE_TAX_SUBTRACTION_ONLY_ON_GROSS_AMOUNT_NO_ARBITRARY_PERCENT",
    "discount_treatment": "ACTUAL_AND_AVERAGE_USE_FINAL_DISCOUNTED_BASIC_USES_ORIGINAL_BASE",
    "mode_tie_break": "LOWEST_TIED_FARE",
    "missing_data_policy": "RETURN_NONE_AND_EXPLICIT_UNVERIFIED_STATUS_NEVER_ZERO",
}


def parse_valid_positive_fare(val: Any) -> Optional[float]:
    """
    Validates a strictly positive finite numeric fare (> 0).
    Excludes None, bool, blank/non-numeric strings, NaN, inf, zero, and negative values.
    Strips common Indian currency formatting (₹, Rs., INR, commas) when given as a string.
    """
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, str):
        cleaned = _CURRENCY_CLEAN_RE.sub("", val).strip()
        if not cleaned:
            return None
        val = cleaned
    try:
        f_val = float(val)
    except (TypeError, ValueError):
        return None
    if math.isnan(f_val) or math.isinf(f_val) or f_val <= 0.0:
        return None
    return round(f_val, 2)


def _to_decimal_positive(val: Any) -> Optional[Decimal]:
    if val is None or isinstance(val, bool):
        return None
    try:
        d = Decimal(str(val).strip())
        if d.is_nan() or d.is_infinite() or d <= Decimal("0"):
            return None
        return d.quantize(Decimal("0.01"))
    except (InvalidOperation, ValueError, TypeError):
        return None


def _extract_explicit_tax_with_status(f_obj: Dict[str, Any]) -> Tuple[float, str]:
    """
    Extracts explicit tax using Decimal precision while distinguishing:
    - Duplicate total-tax aliases (GST, gst, tax, taxAmount, BusOperatorGST) -> NEVER summed twice.
    - Genuine additive component taxes (cgst + sgst + utgst + igst + cess) -> summed by unique component.
    - Conflicting tax aliases (e.g. GST=50 vs taxAmount=80) -> returns (0.0, 'CONFLICTING_TAX_METADATA').
    Never applies arbitrary percentage-based GST estimation.
    """
    if not isinstance(f_obj, dict):
        return 0.0, "NO_TAX_METADATA"

    # 1. Collect unique total-tax alias values
    alias_vals: List[Decimal] = []
    for tk in _TOTAL_TAX_ALIAS_KEYS:
        if tk in f_obj:
            dv = _to_decimal_positive(f_obj.get(tk))
            if dv is not None:
                alias_vals.append(dv)

    # 2. Collect unique component-tax values (case-insensitive component name)
    comp_by_name: Dict[str, Decimal] = {}
    for ck in _COMPONENT_TAX_KEYS:
        if ck in f_obj:
            dv = _to_decimal_positive(f_obj.get(ck))
            if dv is not None:
                cname = ck.lower()
                if cname in comp_by_name and abs(comp_by_name[cname] - dv) > Decimal("0.01"):
                    return 0.0, "CONFLICTING_TAX_METADATA"
                comp_by_name[cname] = dv

    if alias_vals:
        first = alias_vals[0]
        for other in alias_vals[1:]:
            if abs(other - first) > Decimal("0.01"):
                return 0.0, "CONFLICTING_TAX_METADATA"
        if comp_by_name:
            comp_sum = sum(comp_by_name.values(), Decimal("0.00"))
            if abs(comp_sum - first) > Decimal("0.05"):
                return 0.0, "CONFLICTING_TAX_METADATA"
        return float(first), "VERIFIED_TOTAL_TAX"

    if comp_by_name:
        comp_sum = sum(comp_by_name.values(), Decimal("0.00"))
        return float(comp_sum), "VERIFIED_COMPONENT_TAX"

    return 0.0, "NO_TAX_METADATA"


def _extract_explicit_tax_sum(f_obj: Dict[str, Any]) -> float:
    """
    Returns deduplicated explicit tax amount for a seat's fares dictionary.
    Never sums duplicate tax aliases and never applies arbitrary percentage GST estimation.
    """
    val, _ = _extract_explicit_tax_with_status(f_obj)
    return val


def extract_listing_actual_rate_with_provenance(
    bus: Dict[str, Any],
    snapshot_id: str = "",
) -> Dict[str, Any]:
    """
    Authoritative extractor for Actual Rate (final consumer-facing fare displayed on the
    main RedBus listing card) returning full field-level provenance and conflict detection.
    """
    base_prov: Dict[str, Any] = {
        "rate": None,
        "status": STATUS_ACTUAL_RATE_UNVERIFIED,
        "selected_field": None,
        "source_value": None,
        "transformation": "NONE",
        "schema": "UNKNOWN",
        "conflict_details": "",
        "snapshot_id": snapshot_id,
    }
    if not isinstance(bus, dict) or not bus:
        return base_prov

    has_known_schema_key = any(k in bus for k in _KNOWN_LISTING_FARE_KEYS)

    # 1. Active operator offer campaign discounted card fare
    camp = bus.get("operatorOfferCampaign")
    if isinstance(camp, dict) and camp.get("Vld") is True:
        disc_prices: List[float] = []
        for c in camp.get("CmpgList") or []:
            if isinstance(c, dict):
                for p in c.get("DiscountedPrices") or []:
                    val = parse_valid_positive_fare(p)
                    if val is not None:
                        disc_prices.append(val)
        if disc_prices:
            chosen = min(disc_prices)
            return {
                **base_prov,
                "rate": chosen,
                "status": STATUS_VERIFIED,
                "selected_field": "operatorOfferCampaign.CmpgList.DiscountedPrices",
                "source_value": chosen,
                "transformation": "MIN_POSITIVE",
                "schema": "REDBUS_CAMPAIGN_V1",
            }

    # 2. Discounted price in fareDetailsBySeatType
    fd = bus.get("fareDetailsBySeatType")
    if isinstance(fd, dict):
        fd_disc: List[float] = []
        for st_items in fd.values():
            if isinstance(st_items, list):
                for item in st_items:
                    if isinstance(item, dict) and item.get("discountedPrice") is not None:
                        val = parse_valid_positive_fare(item.get("discountedPrice"))
                        if val is not None:
                            fd_disc.append(val)
        if fd_disc:
            chosen = min(fd_disc)
            return {
                **base_prov,
                "rate": chosen,
                "status": STATUS_VERIFIED,
                "selected_field": "fareDetailsBySeatType.discountedPrice",
                "source_value": chosen,
                "transformation": "MIN_POSITIVE",
                "schema": "REDBUS_SEAT_TYPE_DISCOUNT_V1",
            }

    # 3. Direct top-level discounted listing card fare fields (with conflict detection)
    top_disc: Dict[str, float] = {}
    for field in ("finalDiscountedFare", "discountedFare", "discountedPrice"):
        v = parse_valid_positive_fare(bus.get(field))
        if v is not None:
            top_disc[field] = v
    if top_disc:
        distinct_vals = {round(v, 2) for v in top_disc.values()}
        if len(distinct_vals) > 1:
            return {
                **base_prov,
                "status": STATUS_ACTUAL_RATE_UNVERIFIED,
                "conflict_details": f"CONFLICTING_TOP_DISCOUNT_FIELDS:{top_disc}",
                "schema": "REDBUS_TOP_LEVEL_DISCOUNT_V1",
            }
        sel_field, sel_val = next(iter(top_disc.items()))
        return {
            **base_prov,
            "rate": sel_val,
            "status": STATUS_VERIFIED,
            "selected_field": sel_field,
            "source_value": sel_val,
            "schema": "REDBUS_TOP_LEVEL_DISCOUNT_V1",
        }

    # 4. Direct normal customer-facing card fare fields (with conflict detection)
    top_card: Dict[str, float] = {}
    for field in ("cardFare", "finalFare", "minFare"):
        v = parse_valid_positive_fare(bus.get(field))
        if v is not None:
            top_card[field] = v
    if top_card:
        distinct_vals = {round(v, 2) for v in top_card.values()}
        if len(distinct_vals) > 1:
            return {
                **base_prov,
                "status": STATUS_ACTUAL_RATE_UNVERIFIED,
                "conflict_details": f"CONFLICTING_CARD_FARE_FIELDS:{top_card}",
                "schema": "REDBUS_CARD_FARE_V1",
            }
        sel_field, sel_val = next(iter(top_card.items()))
        return {
            **base_prov,
            "rate": sel_val,
            "status": STATUS_VERIFIED,
            "selected_field": sel_field,
            "source_value": sel_val,
            "schema": "REDBUS_CARD_FARE_V1",
        }

    # 5. Standard seat-type fare from fareDetailsBySeatType (no active discount)
    if isinstance(fd, dict):
        fd_base: List[float] = []
        for st_items in fd.values():
            if isinstance(st_items, list):
                for item in st_items:
                    if isinstance(item, dict):
                        bp = item.get("basePrice") if item.get("basePrice") is not None else item.get("fare")
                        v = parse_valid_positive_fare(bp)
                        if v is not None:
                            fd_base.append(v)
        if fd_base:
            chosen = min(fd_base)
            return {
                **base_prov,
                "rate": chosen,
                "status": STATUS_VERIFIED,
                "selected_field": "fareDetailsBySeatType.basePrice",
                "source_value": chosen,
                "transformation": "MIN_POSITIVE",
                "schema": "REDBUS_SEAT_TYPE_BASE_V1",
            }

    # 6. Verified positive fareList entries (plain 'Onwards' card price)
    fare_list = bus.get("fareList")
    if isinstance(fare_list, list) and fare_list:
        fares = [v for f in fare_list if (v := parse_valid_positive_fare(f)) is not None]
        if fares:
            chosen = min(fares)
            return {
                **base_prov,
                "rate": chosen,
                "status": STATUS_VERIFIED,
                "selected_field": "fareList",
                "source_value": chosen,
                "transformation": "MIN_POSITIVE",
                "schema": "REDBUS_FARELIST_V1",
            }

    if not has_known_schema_key:
        return {**base_prov, "status": STATUS_SOURCE_SCHEMA_CHANGED}

    return base_prov


def extract_listing_actual_rate_with_status(bus: Dict[str, Any]) -> Tuple[Optional[float], str]:
    """
    Authoritative extractor for Actual Rate (final customer-facing fare displayed on the
    main RedBus listing card) shared by Task 1 and Task 2, returning (rate, status).
    """
    prov = extract_listing_actual_rate_with_provenance(bus)
    return prov["rate"], prov["status"]


def extract_listing_actual_rate(bus: Dict[str, Any]) -> Optional[float]:
    """
    Single authoritative extractor for Actual Rate shared by Task 1 and Task 2.
    Returns verified positive listing fare or None if unavailable.
    """
    val, _ = extract_listing_actual_rate_with_status(bus)
    return val


def _is_non_passenger_element(seat: Dict[str, Any]) -> bool:
    """Identifies non-passenger layout placeholders (aisles, exits, driver, RB_* pseudo-seats)."""
    if seat.get("isSeat") is False or seat.get("IsSeat") is False:
        return True
    raw_id = str(seat.get("Id") or seat.get("id") or seat.get("seat_id") or seat.get("name") or "").strip().upper()
    if any(raw_id.startswith(pref) for pref in _NON_PASSENGER_ID_PREFIXES):
        return True
    f_obj = seat.get("fares")
    seat_type = str(
        seat.get("seatType")
        or (f_obj.get("seatType") if isinstance(f_obj, dict) else "")
        or ""
    ).strip().upper()
    if seat_type in _NON_PASSENGER_SEAT_TYPES:
        return True
    w = seat.get("Width", seat.get("width"))
    h = seat.get("Height", seat.get("height"))
    if w == 0 and h == 0:
        return True
    return False


def _seat_identity_key(seat: Dict[str, Any]) -> Optional[str]:
    """
    Extracts a physical seat identifier for deduplicating duplicate seat records.
    Preserves distinct upper-deck vs lower-deck seats sharing the same numeric label
    by incorporating explicit deck indicator (Z / zIndex / deck) when present.
    """
    base_id = None
    for key in ("Id", "id", "seat_id", "seatId", "name", "seatName"):
        raw = seat.get(key)
        if raw is not None:
            s = str(raw).strip()
            if s:
                base_id = s.upper()
                break
    if base_id is None:
        return None

    deck = None
    for dk in ("Z", "zIndex", "z", "deck", "Deck"):
        if dk in seat and seat.get(dk) is not None and str(seat.get(dk)).strip() != "":
            deck = str(seat.get(dk)).strip().upper()
            break
    if deck is not None:
        return f"D{deck}::{base_id}"
    return base_id


def deduplicate_real_seats(seatlist: Iterable[Any]) -> List[Dict[str, Any]]:
    """
    Filters out non-passenger layout elements (RB_*, aisles, exits, driver placeholders)
    and removes duplicate seat records sharing the same physical (deck, seat_id) identity
    while preserving distinct seats with identical fares.
    """
    real_seats: List[Dict[str, Any]] = []
    seen_seat_ids: set = set()

    for s in seatlist:
        if not isinstance(s, dict):
            continue
        if _is_non_passenger_element(s):
            continue
        sid = _seat_identity_key(s)
        if sid is not None:
            if sid in seen_seat_ids:
                continue
            seen_seat_ids.add(sid)
        real_seats.append(s)

    return real_seats


def classify_seat_status(seat: Dict[str, Any]) -> str:
    """
    Classifies a verified passenger seat into one of:
    - 'BLOCKED_OR_RESERVED' (explicitly blocked/reserved/quota-held — NOT counted as BOOKED)
    - 'AVAILABLE' (available for booking)
    - 'BOOKED' (confirmed booked/sold passenger seat)
    - 'UNKNOWN' (availability status cannot be independently established)
    """
    if not isinstance(seat, dict):
        return "UNKNOWN"

    # Explicit blocked / reserved flags take precedence over generic IsAvailable=False
    if (
        seat.get("IsBlocked") is True
        or seat.get("isBlocked") is True
        or seat.get("isBlockedSeat") is True
        or seat.get("isReserved") is True
        or seat.get("IsReserved") is True
    ):
        return "BLOCKED_OR_RESERVED"

    raw_status = str(seat.get("seatStatus") or seat.get("status") or "").strip().upper()
    if raw_status:
        if raw_status in _BLOCKED_OR_RESERVED_STATUSES:
            return "BLOCKED_OR_RESERVED"
        if raw_status in _BOOKED_STATUSES:
            return "BOOKED"
        if raw_status in _AVAILABLE_STATUSES:
            return "AVAILABLE"

    if seat.get("IsAvailable") is True or seat.get("isAvailable") is True:
        return "AVAILABLE"
    if seat.get("IsAvailable") is False or seat.get("isAvailable") is False:
        return "BOOKED"

    return "UNKNOWN"


def parse_seat_fare(seat: Dict[str, Any]) -> Optional[float]:
    """
    Extracts the eligible current customer-facing seat fare from a single seat dict
    (used for Average Rate MODE calculation).

    Rules:
    - Prefers discounted seat price (DP) when present and > 0, then standard seat fare
      fields (amount, net, totalFare, fare, Fare, price).
    - Subtracts ONLY explicit positive tax components present on fares when reading
      gross amount/totalFare (never applies arbitrary GST percentages).
    - Never substitutes basicFare, baseFare, basePrice, or OP for current seat fare.
    - Returns None for missing, zero, negative, or invalid values.
    """
    if not isinstance(seat, dict):
        return None

    f_obj = seat.get("fares")

    # 1. Discounted seat fare (DP) on fares dict or seat dict
    if isinstance(f_obj, dict):
        dp_val = parse_valid_positive_fare(f_obj.get("DP"))
        if dp_val is not None:
            return dp_val
    dp_seat = parse_valid_positive_fare(seat.get("DP"))
    if dp_seat is not None:
        return dp_seat

    # 2. Standard customer-facing seat fare fields inside fares dict
    if isinstance(f_obj, dict):
        tax_sum = _extract_explicit_tax_sum(f_obj)
        for key in ("amount", "net", "totalFare", "fare", "Fare", "price"):
            v = parse_valid_positive_fare(f_obj.get(key))
            if v is not None:
                if key in ("amount", "totalFare") and tax_sum > 0.0 and v > tax_sum:
                    return round(v - tax_sum, 2)
                return v
    elif f_obj is not None and not isinstance(f_obj, (list, tuple, set)):
        v = parse_valid_positive_fare(f_obj)
        if v is not None:
            return v

    # 3. Direct seat-level fare fields (excluding original/base-only fields)
    for key in ("fare", "Fare", "amount", "net", "totalFare", "price"):
        if key in seat:
            v = parse_valid_positive_fare(seat.get(key))
            if v is not None:
                return v

    return None


def parse_seat_original_base_fare(seat: Dict[str, Any]) -> Optional[float]:
    """
    Extracts the eligible original/base seat fare from a single seat dict
    (used for Basic Rate MAX calculation).

    Rules:
    - Priority 1: Explicit original/base fare fields inside fares dict or seat dict:
      OP, originalFare, originalPrice, basicFare, baseFare, basePrice, mrp.
    - Priority 2 (when an offer discount DP > 0 is present): if a non-discounted
      gross/amount field (amount, totalFare, fare, Fare, price) is strictly greater
      than DP, that pre-discount fare (with explicit positive tax removed if gross)
      is the original seat fare. Never return discounted DP itself as Basic Rate!
    - Priority 3 (approved non-discounted fallback): when NO discount/offer is active
      on the seat (DP absent/<=0 and IsOffer/isOffr not True), standard undiscounted
      seat fare (with consistent explicit-tax handling) is the seat's base fare.
    - If a discounted seat has NO original/base fare field, returns None (unverified).
    """
    if not isinstance(seat, dict):
        return None

    f_obj = seat.get("fares")
    original_keys = (
        "OP",
        "originalFare",
        "originalPrice",
        "basicFare",
        "baseFare",
        "basePrice",
        "mrp",
    )
    standard_keys = ("amount", "net", "totalFare", "fare", "Fare", "price")
    tax_sum = _extract_explicit_tax_sum(f_obj) if isinstance(f_obj, dict) else 0.0

    # Detect whether an explicit discount/offer is active on this seat
    dp_val = None
    if isinstance(f_obj, dict):
        dp_val = parse_valid_positive_fare(f_obj.get("DP"))
    if dp_val is None:
        dp_val = parse_valid_positive_fare(seat.get("DP"))

    is_discounted = (
        dp_val is not None
        or seat.get("IsOffer") is True
        or seat.get("isOffr") is True
        or (isinstance(f_obj, dict) and (f_obj.get("IsOffer") is True or f_obj.get("isOffr") is True))
    )

    # 1. Explicit original/base fare fields inside fares dict
    if isinstance(f_obj, dict):
        for key in original_keys:
            v = parse_valid_positive_fare(f_obj.get(key))
            if v is not None:
                return v

    # 2. Explicit original/base fare fields directly on seat dict
    for key in original_keys:
        v = parse_valid_positive_fare(seat.get(key))
        if v is not None:
            return v

    # 3. If discounted, only accept a standard fare field if pre-discount fare > DP
    if is_discounted:
        if dp_val is not None:
            if isinstance(f_obj, dict):
                for key in standard_keys:
                    v = parse_valid_positive_fare(f_obj.get(key))
                    if v is not None:
                        if key in ("amount", "totalFare") and tax_sum > 0.0 and v > tax_sum:
                            v = round(v - tax_sum, 2)
                        if v > dp_val:
                            return v
            for key in standard_keys:
                v = parse_valid_positive_fare(seat.get(key))
                if v is not None and v > dp_val:
                    return v
        return None

    # 4. Non-discounted seat approved fallback: standard undiscounted seat fare (consistent tax treatment)
    if isinstance(f_obj, dict):
        for key in standard_keys:
            v = parse_valid_positive_fare(f_obj.get(key))
            if v is not None:
                if key in ("amount", "totalFare") and tax_sum > 0.0 and v > tax_sum:
                    return round(v - tax_sum, 2)
                return v
    elif f_obj is not None and not isinstance(f_obj, (list, tuple, set)):
        v = parse_valid_positive_fare(f_obj)
        if v is not None:
            return v

    for key in standard_keys:
        if key in seat:
            v = parse_valid_positive_fare(seat.get(key))
            if v is not None:
                return v

    return None


def extract_valid_positive_fares(fares: Any) -> List[float]:
    """
    Extracts all valid strictly positive fares from an iterable WITHOUT deduplicating.
    Preserves exact multiplicity so statistical mode counts repeated fares across distinct seats.
    """
    if fares is None or isinstance(fares, (str, bytes, dict, bool)):
        return []
    try:
        iterator = iter(fares)
    except TypeError:
        return []

    valid: List[float] = []
    for raw in iterator:
        v = parse_valid_positive_fare(raw)
        if v is not None:
            valid.append(v)
    return valid


def calculate_mode_with_tie_info(fares: Any) -> Dict[str, Any]:
    """
    Calculates the statistical MODE of all valid eligible seat fares.

    Rules:
    - Counts repeated fares across distinct seats (does NOT deduplicate fare values).
    - Excludes None, bool, blank, invalid, NaN/inf, zero, and negative values.
    - Deterministic tie-breaking: selects the lowest fare among tied modes.
    - Records whether a tie occurred (`is_tie`) and all tied mode values (`tied_modes`).
    """
    valid_fares = extract_valid_positive_fares(fares)
    if not valid_fares:
        return {
            "average_rate": None,
            "is_tie": False,
            "tied_modes": [],
            "mode_frequency": 0,
            "valid_count": 0,
        }

    counts = Counter(valid_fares)
    max_freq = max(counts.values())
    tied_modes = sorted(fare for fare, freq in counts.items() if freq == max_freq)
    is_tie = len(tied_modes) > 1
    selected_mode = tied_modes[0]  # Deterministic: lowest fare on tie

    return {
        "average_rate": selected_mode,
        "is_tie": is_tie,
        "tied_modes": tied_modes if is_tie else [],
        "mode_frequency": max_freq,
        "valid_count": len(valid_fares),
    }


def calculate_average_rate(fares: Any) -> Optional[float]:
    """
    Calculates Average Rate as the statistical MODE of all valid eligible seat fares.
    Returns None if no valid positive fares exist.
    """
    return calculate_mode_with_tie_info(fares)["average_rate"]


def calculate_basic_rate(fares: Any) -> Optional[float]:
    """
    Calculates Basic Rate as max(valid_eligible_original_base_seat_fares).
    Excludes invalid/non-positive values. Returns None if no valid positive fares exist.
    """
    valid_fares = extract_valid_positive_fares(fares)
    if not valid_fares:
        return None
    return max(valid_fares)


def calculate_book_percent(
    booked_seats: Any,
    total_seats: Any,
) -> Optional[float]:
    """
    Authoritative Book Percent calculation:
        BOOKED SEATS / TOTAL SEATS * 100

    Validates:
    - booked_seats is a non-negative integer (not bool).
    - total_seats is a strictly positive integer (not bool).
    - booked_seats <= total_seats.
    - Returns percentage in [0.0, 100.0] rounded to 2 decimal places, or None on invalid/missing input.
    """
    if booked_seats is None or total_seats is None:
        return None
    if isinstance(booked_seats, bool) or isinstance(total_seats, bool):
        return None
    try:
        b = int(booked_seats)
        t = int(total_seats)
    except (TypeError, ValueError):
        return None
    if float(booked_seats) != b or float(total_seats) != t:
        return None
    if t <= 0 or b < 0 or b > t:
        return None
    return round((b / t) * 100.0, 2)


def calculate_basic_per_rate_high(
    basic_rate: Any,
    average_rate: Any,
) -> Optional[float]:
    """
    Authoritative Basic per Rate High calculation:
        (BASIC RATE - AVERAGE RATE) / BASIC RATE * 100
    Returns None if inputs are missing/invalid or basic_rate <= 0.
    """
    k = parse_valid_positive_fare(basic_rate)
    j = parse_valid_positive_fare(average_rate)
    if k is None or j is None:
        return None
    return round(((k - j) / k) * 100.0, 2)


def calculate_discount_percent(
    basic_rate: Any,
    actual_rate: Any,
) -> Optional[float]:
    """
    Authoritative Discount calculation:
        (BASIC RATE - ACTUAL RATE) / BASIC RATE * 100
    Returns None if inputs are missing/invalid or basic_rate <= 0.
    """
    k = parse_valid_positive_fare(basic_rate)
    m = parse_valid_positive_fare(actual_rate)
    if k is None or m is None:
        return None
    return round(((k - m) / k) * 100.0, 2)


def calculate_running_hours_minutes(
    dep_dt: Any,
    arr_dt: Any,
) -> Tuple[Optional[int], str]:
    """
    Independently validates departure and arrival datetime chronology and returns
    (total_minutes, status). Rejects non-datetime, missing, negative, or > 24-day durations.
    """
    if not isinstance(dep_dt, datetime) or not isinstance(arr_dt, datetime):
        return None, STATUS_INVALID_DATETIME
    delta_sec = (arr_dt - dep_dt).total_seconds()
    if delta_sec < 0 or delta_sec >= 24 * 86400:
        return None, STATUS_INVALID_DATETIME
    return int(round(delta_sec / 60.0)), STATUS_VERIFIED


def build_task1_row_formulas(row_idx: int) -> Dict[int, Tuple[str, str]]:
    """
    Single authoritative generator for mandatory Task 1 dynamic Excel formulas and
    number formats across all 40 route sheets (Section 10 & 11):
      - Col 9  (I): =G{r}/H{r}*100           format: 0.00"%"
      - Col 12 (L): =(K{r}-J{r})/K{r}*100    format: 0.00"%"
      - Col 14 (N): =(K{r}-M{r})/K{r}*100    format: 0.00"%"
      - Col 19 (S): =MOD(R{r}-P{r},1*24)     format: [h]:mm
    """
    if not isinstance(row_idx, int) or isinstance(row_idx, bool) or row_idx < 3:
        raise ValueError(f"Invalid Excel bus row index: {row_idx}")
    return {
        9: (f"=G{row_idx}/H{row_idx}*100", '0.00"%"'),
        12: (f"=(K{row_idx}-J{row_idx})/K{row_idx}*100", '0.00"%"'),
        14: (f"=(K{row_idx}-M{row_idx})/K{row_idx}*100", '0.00"%"'),
        19: (f"=MOD(R{row_idx}-P{row_idx},1*24)", "[h]:mm"),
    }


def calculate_booked_and_total_seats_with_status(
    sl_data: Optional[Dict[str, Any]],
    expected_total_seats: Optional[int] = None,
    sl_error: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Single authoritative Booked Seats & Total Seats engine shared by Task 1 and Task 2.

    Rules:
    - Excludes non-passenger placeholders (RB_*, aisles, exits, driver) and duplicate records.
    - Rejects incomplete/flagged layouts or layouts with fewer real seats than expected_total_seats.
    - Distinguishes BOOKED vs AVAILABLE vs BLOCKED_OR_RESERVED vs UNKNOWN.
    - Never counts explicitly blocked/reserved seats as BOOKED.
    - Never treats unknown availability or missing layouts as 0 bookings.
    """
    out: Dict[str, Any] = {
        "booked_seats": None,
        "total_seats": None,
        "available_seats": 0,
        "blocked_reserved_seats": 0,
        "unknown_seats": 0,
        "book_percent": None,
        "booked_seats_status": STATUS_BOOKED_SEATS_UNVERIFIED,
        "total_seats_status": STATUS_TOTAL_SEATS_UNVERIFIED,
        "seat_layout_complete": False,
    }

    if sl_error or not isinstance(sl_data, dict):
        out["booked_seats_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        out["total_seats_status"] = STATUS_TOTAL_SEATS_UNVERIFIED
        return out

    if (
        sl_data.get("incomplete") is True
        or sl_data.get("isComplete") is False
        or sl_data.get("is_complete") is False
    ):
        out["booked_seats_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        out["total_seats_status"] = STATUS_TOTAL_SEATS_UNVERIFIED
        return out

    seatlist = sl_data.get("seatlist")
    if not isinstance(seatlist, list) or not seatlist:
        out["booked_seats_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        out["total_seats_status"] = STATUS_TOTAL_SEATS_UNVERIFIED
        return out

    real_seats = deduplicate_real_seats(seatlist)
    if not real_seats:
        out["booked_seats_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        out["total_seats_status"] = STATUS_TOTAL_SEATS_UNVERIFIED
        return out

    if isinstance(expected_total_seats, int) and not isinstance(expected_total_seats, bool):
        if expected_total_seats > 0 and len(real_seats) < expected_total_seats:
            out["booked_seats_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
            out["total_seats_status"] = STATUS_TOTAL_SEATS_UNVERIFIED
            return out

    booked = 0
    available = 0
    blocked_reserved = 0
    unknown = 0
    for s in real_seats:
        st = classify_seat_status(s)
        if st == "BOOKED":
            booked += 1
        elif st == "AVAILABLE":
            available += 1
        elif st == "BLOCKED_OR_RESERVED":
            blocked_reserved += 1
        else:
            unknown += 1

    total = len(real_seats)
    out["total_seats"] = total
    out["total_seats_status"] = STATUS_VERIFIED
    out["available_seats"] = available
    out["blocked_reserved_seats"] = blocked_reserved
    out["unknown_seats"] = unknown

    if unknown > 0:
        out["booked_seats"] = None
        out["book_percent"] = None
        out["booked_seats_status"] = STATUS_BOOKED_SEATS_UNVERIFIED
        out["seat_layout_complete"] = False
        return out

    out["booked_seats"] = booked
    out["book_percent"] = calculate_book_percent(booked, total)
    out["booked_seats_status"] = STATUS_VERIFIED
    out["seat_layout_complete"] = True
    return out


def calculate_booked_and_total_seats(
    sl_data: Optional[Dict[str, Any]],
    expected_total_seats: Optional[int] = None,
    sl_error: Optional[str] = None,
) -> Tuple[Optional[int], Optional[int]]:
    """
    Computes verified (booked_seats, total_seats) from distinct real passenger seats in sl_data.
    Returns (None, total) or (None, None) when layout is incomplete or seat status is unknown.
    """
    res = calculate_booked_and_total_seats_with_status(
        sl_data=sl_data,
        expected_total_seats=expected_total_seats,
        sl_error=sl_error,
    )
    return res["booked_seats"], res["total_seats"]


def calculate_seat_layout_rates(
    sl_data: Optional[Dict[str, Any]],
    expected_total_seats: Optional[int] = None,
    sl_error: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Evaluates seat-layout completeness and computes:
    - Average Rate: statistical MODE of eligible current seat fares across distinct seats.
    - Basic Rate: MAX of eligible original/base seat fares across distinct seats.

    Removes duplicate seat records (same physical deck + seat ID), while preserving
    legitimate repeated fares across distinct seats.
    If the required seat layout is missing or incomplete, returns None for both and sets
    seat_layout_complete=False.
    """
    base_result: Dict[str, Any] = {
        "average_rate": None,
        "average_rate_status": STATUS_PARTIAL_SEAT_LAYOUT_MISSING,
        "average_rate_tie": False,
        "average_rate_tied_modes": [],
        "average_rate_mode_frequency": 0,
        "basic_rate": None,
        "basic_rate_status": STATUS_PARTIAL_SEAT_LAYOUT_MISSING,
        "seat_layout_complete": False,
        "rate_status": STATUS_PARTIAL_SEAT_LAYOUT_MISSING,
        "total_real_seats": 0,
        "eligible_seats_count": 0,
        "valid_fares_count": 0,
        "valid_base_fares_count": 0,
        "invalid_fare_seats_count": 0,
        "calculation_version": CALCULATION_VERSION,
    }

    if sl_error:
        base_result["rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        base_result["average_rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        base_result["basic_rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        return base_result

    if not isinstance(sl_data, dict):
        return base_result

    if (
        sl_data.get("incomplete") is True
        or sl_data.get("isComplete") is False
        or sl_data.get("is_complete") is False
    ):
        base_result["rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        base_result["average_rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        base_result["basic_rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        return base_result

    seatlist = sl_data.get("seatlist")
    if not isinstance(seatlist, list) or not seatlist:
        base_result["rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        base_result["average_rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        base_result["basic_rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        return base_result

    # Detect conflicting duplicate physical seat records before deduplication
    seen_seat_meta: Dict[Tuple[str, str], Tuple[str, Optional[float]]] = {}
    for s in seatlist:
        if not isinstance(s, dict) or _is_non_passenger_element(s):
            continue
        sk = _seat_identity_key(s)
        if sk is None:
            continue
        cur_sig = (classify_seat_status(s), parse_seat_fare(s))
        if sk in seen_seat_meta and seen_seat_meta[sk] != cur_sig:
            base_result["rate_status"] = STATUS_DATA_INTEGRITY_FAILURE
            base_result["average_rate_status"] = STATUS_AVERAGE_RATE_UNVERIFIED
            base_result["basic_rate_status"] = STATUS_BASIC_RATE_UNVERIFIED
            return base_result
        seen_seat_meta[sk] = cur_sig

    real_seats = deduplicate_real_seats(seatlist)
    base_result["total_real_seats"] = len(real_seats)

    if not real_seats:
        base_result["rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        base_result["average_rate_status"] = STATUS_AVERAGE_RATE_UNVERIFIED
        base_result["basic_rate_status"] = STATUS_BASIC_RATE_UNVERIFIED
        return base_result

    # Validate BOTH lower-than-expected and higher-than-expected seat counts
    if isinstance(expected_total_seats, int) and not isinstance(expected_total_seats, bool):
        if expected_total_seats > 0 and len(real_seats) != expected_total_seats:
            base_result["rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
            base_result["average_rate_status"] = STATUS_AVERAGE_RATE_UNVERIFIED
            base_result["basic_rate_status"] = STATUS_BASIC_RATE_UNVERIFIED
            return base_result

    statuses = [classify_seat_status(s) for s in real_seats]
    unknown_count = sum(1 for st in statuses if st == "UNKNOWN")
    if unknown_count > 0:
        # Never treat UNKNOWN seats as eligible unless approved source semantics establish it
        base_result["rate_status"] = STATUS_PARTIAL_SEAT_LAYOUT_MISSING
        base_result["average_rate_status"] = STATUS_AVERAGE_RATE_UNVERIFIED
        base_result["basic_rate_status"] = STATUS_BASIC_RATE_UNVERIFIED
        return base_result

    # Eligible seats: real passenger seats strictly classified as AVAILABLE
    eligible_seats = [
        s for s, st in zip(real_seats, statuses)
        if st == "AVAILABLE"
    ]
    base_result["eligible_seats_count"] = len(eligible_seats)

    # For sold-out services (all seats booked/blocked), evaluate all real passenger seats
    target_seats = eligible_seats if eligible_seats else real_seats
    is_sold_out = len(eligible_seats) == 0

    valid_current_fares: List[float] = []
    valid_base_fares: List[float] = []
    invalid_count = 0

    for seat in target_seats:
        curr_f = parse_seat_fare(seat)
        if curr_f is not None:
            valid_current_fares.append(curr_f)
        else:
            invalid_count += 1

        orig_f = parse_seat_original_base_fare(seat)
        if orig_f is not None:
            valid_base_fares.append(orig_f)

    base_result["valid_fares_count"] = len(valid_current_fares)
    base_result["valid_base_fares_count"] = len(valid_base_fares)
    base_result["invalid_fare_seats_count"] = invalid_count

    if is_sold_out and not valid_current_fares and not valid_base_fares:
        base_result["seat_layout_complete"] = True
        base_result["rate_status"] = "NO_ELIGIBLE_AVAILABLE_SEATS"
        base_result["average_rate_status"] = STATUS_AVERAGE_RATE_UNVERIFIED
        base_result["basic_rate_status"] = STATUS_BASIC_RATE_UNVERIFIED
        return base_result

    if not valid_current_fares and not valid_base_fares:
        base_result["seat_layout_complete"] = False
        base_result["rate_status"] = STATUS_AVERAGE_RATE_UNVERIFIED
        base_result["average_rate_status"] = STATUS_AVERAGE_RATE_UNVERIFIED
        base_result["basic_rate_status"] = STATUS_BASIC_RATE_UNVERIFIED
        return base_result

    # Completeness gate (Phase 8): require complete eligible fare coverage to mark VERIFIED.
    # Preserve independently verified unaffected metrics.
    if valid_current_fares and len(valid_current_fares) == len(target_seats):
        mode_info = calculate_mode_with_tie_info(valid_current_fares)
        base_result["average_rate"] = mode_info["average_rate"]
        base_result["average_rate_status"] = STATUS_VERIFIED
        base_result["average_rate_tie"] = mode_info["is_tie"]
        base_result["average_rate_tied_modes"] = mode_info["tied_modes"]
        base_result["average_rate_mode_frequency"] = mode_info["mode_frequency"]
    else:
        base_result["average_rate"] = None
        base_result["average_rate_status"] = STATUS_AVERAGE_RATE_UNVERIFIED

    if valid_base_fares and len(valid_base_fares) == len(target_seats):
        base_result["basic_rate"] = calculate_basic_rate(valid_base_fares)
        base_result["basic_rate_status"] = STATUS_VERIFIED
    else:
        base_result["basic_rate"] = None
        base_result["basic_rate_status"] = STATUS_BASIC_RATE_UNVERIFIED

    base_result["seat_layout_complete"] = True
    if base_result["average_rate"] is not None and base_result["basic_rate"] is not None:
        base_result["rate_status"] = STATUS_VERIFIED
    elif base_result["average_rate"] is None:
        base_result["rate_status"] = STATUS_AVERAGE_RATE_UNVERIFIED
    else:
        base_result["rate_status"] = STATUS_BASIC_RATE_UNVERIFIED
    return base_result
