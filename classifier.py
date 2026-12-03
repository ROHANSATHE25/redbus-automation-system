"""
Classifier Module for RedBus Bus Models and Operator Categorization.
Enforces strict mutual exclusivity:
- VOLVO: Volvo models (9600, B11R, 9400, Multi-Axle, etc.)
- TATA/BENZ: Bharat Benz, Mercedes-Benz, Mercedes, Tata
- NORMAL: Standard buses, Scania, Ashok Leyland, Eicher, or other non-Volvo non-Benz/Tata makes
- UNVERIFIED: Bus where model/make cannot be verified from feed; flagged for reporting
"""

import re
from typing import Dict, Any, List, Optional, Tuple


def normalize_str(s: Any) -> str:
    if s is None:
        return ""
    # Remove registered trademark symbols, multiple spaces, etc.
    res = str(s).replace("®", "").replace("™", "").replace("&", "and")
    return " ".join(res.strip().split()).lower()


def classify_bus_model(model_raw: Optional[str], bus_type_raw: Optional[str] = "") -> Dict[str, Any]:
    """
    Classifies a bus record into exactly one verified category.
    Returns dict:
      {
         'category': 'VOLVO' | 'TATA/BENZ' | 'NORMAL',
         'is_volvo': bool,
         'is_tata_benz': bool,
         'is_normal': bool,
         'is_unverified': bool,
         'detected_make': str or None
      }
    """
    text = f"{model_raw or ''} {bus_type_raw or ''}".strip().lower()

    if not text:
        return {
            "category": "NORMAL",
            "is_volvo": False,
            "is_tata_benz": False,
            "is_normal": True,
            "is_unverified": True,
            "detected_make": None,
        }

    # 1. VOLVO check
    is_volvo = bool(re.search(r"\bvolvo\b|9600|b11r|9400", text, re.I))

    # 2. TATA / BENZ check (includes Mercedes, BharatBenz)
    is_tata_benz = bool(
        re.search(r"\btata\b|benz|mercedes|bharatbenz", text, re.I)
    )

    if is_volvo and not is_tata_benz:
        return {
            "category": "VOLVO",
            "is_volvo": True,
            "is_tata_benz": False,
            "is_normal": False,
            "is_unverified": False,
            "detected_make": model_raw or "Volvo",
        }

    if is_tata_benz and not is_volvo:
        return {
            "category": "TATA/BENZ",
            "is_volvo": False,
            "is_tata_benz": True,
            "is_normal": False,
            "is_unverified": False,
            "detected_make": model_raw or "Tata/Benz",
        }

    if is_volvo and is_tata_benz:
        # If contradictory text occurs, Volvo takes priority if explicitly Volvo model
        if re.search(r"volvo\s*9600|b11r|9400", text, re.I):
            return {
                "category": "VOLVO",
                "is_volvo": True,
                "is_tata_benz": False,
                "is_normal": False,
                "is_unverified": False,
                "detected_make": model_raw or "Volvo",
            }
        else:
            return {
                "category": "TATA/BENZ",
                "is_volvo": False,
                "is_tata_benz": True,
                "is_normal": False,
                "is_unverified": False,
                "detected_make": model_raw or "Tata/Benz",
            }

    # 3. Identifiable other makes (Scania, Ashok Leyland, Eicher) -> NORMAL
    has_identifiable_other = bool(
        re.search(r"\bscania\b|ashok\s*leyland|\beicher\b", text, re.I)
    )

    is_unverified = not has_identifiable_other and not (model_raw and model_raw.strip())

    return {
        "category": "NORMAL",
        "is_volvo": False,
        "is_tata_benz": False,
        "is_normal": True,
        "is_unverified": is_unverified,
        "detected_make": model_raw if (model_raw and model_raw.strip()) else ("Standard" if not is_unverified else None),
    }


def get_base_operator_name(label: str) -> str:
    """Strips (NORMAL), (VOLVO), (TATA/ BENZ), (TATA/BENZ) and extra spaces."""
    cleaned = re.sub(r"\(.*?\)", "", label)
    return " ".join(cleaned.strip().split()).lower()


def categorize_summary_row(op_label: str) -> str:
    """
    Determines row category from the label:
    - 'VOLVO' if '(volvo)' in label
    - 'TATA/BENZ' if '(tata' in label or 'benz' in label
    - 'OTHER' if label == 'other' or label starts with 'other'
    - 'NORMAL' otherwise
    """
    s = op_label.lower().strip()
    if s == "other" or s.startswith("other"):
        return "OTHER"
    if "(volvo)" in s:
        return "VOLVO"
    if "(tata" in s or "benz" in s:
        return "TATA/BENZ"
    return "NORMAL"


def partition_buses_for_route_block(
    sheet_buses: List[Dict[str, Any]],
    route_rows: List[Tuple[int, str]],  # List of (row_idx, op_label)
) -> Dict[int, int]:
    """
    Partitions buses on a sheet across the operator rows of a route block.
    Returns: dict mapping row_idx -> count of buses.
    Guarantees:
    1. Each bus is matched to at most one named operator row.
    2. Any bus not matched to a named operator row is assigned to the 'OTHER' row (if present).
    3. Volvo, Tata/Benz, and Normal are strictly mutually exclusive.
    4. Sum of counts equals total valid buses for that route.
    """
    row_counts = {r_idx: 0 for r_idx, _ in route_rows}
    other_row_idx = None

    # Pre-parse route rows
    parsed_rows = []
    for r_idx, label in route_rows:
        cat = categorize_summary_row(label)
        base_op = get_base_operator_name(label)
        if cat == "OTHER":
            other_row_idx = r_idx
        parsed_rows.append({
            "row_idx": r_idx,
            "label": label,
            "category": cat,
            "base_op": base_op,
        })

    for bus in sheet_buses:
        b_op = normalize_str(bus.get("Operator") or bus.get("operator") or "")
        model_str = bus.get("Model Type") or bus.get("model") or ""
        bus_type_str = bus.get("busType") or ""
        classification = classify_bus_model(model_str, bus_type_str)
        b_cat = classification["category"]

        matched = False
        for p in parsed_rows:
            if p["category"] == "OTHER":
                continue

            # Check if operator matches
            if p["base_op"] and p["base_op"] in b_op:
                # Check category match
                if p["category"] == b_cat:
                    row_counts[p["row_idx"]] += 1
                    matched = True
                    break

        if not matched and other_row_idx is not None:
            row_counts[other_row_idx] += 1

    return row_counts
