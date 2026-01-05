#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
fairings_pipeline.py (v6.2)

Fixes + improvements:
- Title: "Motorcycle Fairings Kit" appears only once.
- Title year range: exactly ONE year range, always en-dash (–), never duplicate.
- Dynamic model learning: prevents year-ranges like "2000-2002" being learned as a model.
- Adds google_product_category (broad) + product_type (specific hierarchy string).
- Output encoding: utf-8-sig to avoid mojibake (‚Äì, â€“ etc) when opened in Excel.
- Unmatched log cleaned: IDs enriched will not appear in unmatched.

Outputs:
- fairings_merchant_enriched_master.csv
- fairings_unmatched.csv
- per_model_year/*.csv (optional)
"""

import argparse
import csv
import html
import os
import re
import difflib
from typing import List, Optional, Tuple, Dict

import pandas as pd


# ============================================================================
# CONSTANTS
# ============================================================================

# Broad category (client said "category is broad, type is specific")
GOOGLE_PRODUCT_CATEGORY = (
    "Vehicles & Parts > Vehicle Parts & Accessories > "
    "Motor Vehicle Parts > Motorcycle Fairings"
)

# Prefix for product_type (type is specific)
PRODUCT_TYPE_PREFIX = GOOGLE_PRODUCT_CATEGORY


COLOR_PHRASES = [
    "candy red",
    "candy blue",
    "candy green",
    "candy plasma blue",
    "metallic red",
    "metallic blue",
    "metallic black",
    "metallic green",
    "silver blue",
    "pearl white",
    "pearl black",
    "gloss black",
    "gloss white",
    "matte black",
    "matte white",
    "deep black",
    "solid black",
    "solid red",
    "solid white",
    "bright green",
    "bright blue",
    "bright red",
    "bright white",
    "baby blue",
    "plasma green",
    "plasma blue",
    "red white",
    "red black",
    "white red",
    "black red",
    "black white",
    "white black",
    "red white green",
    "red white yellow",
    "black white red",
]

# Comprehensive CSS color names (all standard colors)
CSS_COLOR_NAMES = [
    "aliceblue", "antiquewhite", "aqua", "aquamarine", "azure", "beige", "bisque", "black",
    "blanchedalmond", "blue", "blueviolet", "brown", "burlywood", "cadetblue", "chartreuse",
    "chocolate", "coral", "cornflowerblue", "cornsilk", "crimson", "cyan", "darkblue",
    "darkcyan", "darkgoldenrod", "darkgray", "darkgreen", "darkgrey", "darkkhaki",
    "darkmagenta", "darkolivegreen", "darkorange", "darkorchid", "darkred", "darksalmon",
    "darkseagreen", "darkslateblue", "darkslategray", "darkslategrey", "darkturquoise",
    "darkviolet", "deeppink", "deepskyblue", "dimgray", "dimgrey", "dodgerblue", "firebrick",
    "floralwhite", "forestgreen", "fuchsia", "gainsboro", "ghostwhite", "gold", "goldenrod",
    "gray", "green", "greenyellow", "grey", "honeydew", "hotpink", "indianred", "indigo",
    "ivory", "khaki", "lavender", "lavenderblush", "lawngreen", "lemonchiffon", "lightblue",
    "lightcoral", "lightcyan", "lightgoldenrodyellow", "lightgray", "lightgreen", "lightgrey",
    "lightpink", "lightsalmon", "lightseagreen", "lightskyblue", "lightslategray",
    "lightslategrey", "lightsteelblue", "lightyellow", "lime", "limegreen", "linen", "magenta",
    "maroon", "mediumaquamarine", "mediumblue", "mediumorchid", "mediumpurple",
    "mediumseagreen", "mediumslateblue", "mediumspringgreen", "mediumturquoise",
    "mediumvioletred", "midnightblue", "mintcream", "mistyrose", "moccasin", "navajowhite",
    "navy", "oldlace", "olive", "olivedrab", "orange", "orangered", "orchid", "palegoldenrod",
    "palegreen", "paleturquoise", "palevioletred", "papayawhip", "peachpuff", "peru", "pink",
    "plum", "powderblue", "purple", "rebeccapurple", "red", "rosybrown", "royalblue",
    "saddlebrown", "salmon", "sandybrown", "seagreen", "seashell", "sienna", "silver",
    "skyblue", "slateblue", "slategray", "slategrey", "snow", "springgreen", "steelblue",
    "tan", "teal", "thistle", "tomato", "turquoise", "violet", "wheat", "white",
    "whitesmoke", "yellow", "yellowgreen",
]

# Common single-word colors (subset of CSS colors for quick lookup)
COLOR_SINGLE_WORDS = [
    "white", "black", "red", "blue", "green", "yellow", "orange", "silver",
    "grey", "gray", "gold", "purple", "pink", "brown", "lime", "teal",
    "cyan", "magenta", "navy", "maroon", "olive", "coral", "tan", "beige",
    "ivory", "cream", "pearl", "platinum",
]

STYLE_WORDS = [
    "oem style",
    "race edition",
    "race",
    "racing",
    "carbon",
    "sticker",
    "decal",
    "anniversary",
    "unpainted",
    "flame",
    "tribal",
    "custom",
    "red bull",
]

ACCESSORY_KEYWORDS = [
    "heel plate",
    "heel plates",
    "bolt kit",
    "fairing bolt",
    "fairing bolts",
    "bolt set",
    "windscreen",
    "wind screen",
    "windshield",
    "wind shield",
    "engine cover",
    "engine covers",
    "tank pad",
    "tank pads",
    "fender only",
    "front fender",
    "rear fender",
    "seat cowl",
    "seat cowl only",
    "solo seat cowl",
    "seat cover",
]

# Year range matcher (any dash variant)
YEAR_RANGE_ANY_RE = re.compile(r"\b(?:19|20)\d{2}\s*[-–—]\s*(?:19|20)\d{2}\b")


# ============================================================================
# BASIC HELPERS
# ============================================================================

def fix_mojibake(s: str) -> str:
    """
    Fix common mojibake sequences that often appear when UTF-8 is misread.
    We normalize them to proper en-dash/em-dash.
    """
    if not isinstance(s, str):
        return s
    repl = {
        "‚Äì": "–",
        "â€“": "–",
        "â€”": "—",
        "â€\"": "—",
        "Ã¢â‚¬â€œ": "–",
        "Ã¢â‚¬â€�": "—",
        "Â–": "–",
        "Â—": "—",
    }
    for bad, good in repl.items():
        s = s.replace(bad, good)
    return s


def normalize_dash(s: str) -> str:
    """Replace dash variants with simple hyphen for parsing stages."""
    if not isinstance(s, str):
        return s
    s = fix_mojibake(s)
    return re.sub(r"[–—−]", "-", s)


def strip_html(s):
    """Strip HTML & normalize whitespace for clean parsing."""
    if not isinstance(s, str):
        return s
    s = re.sub(r"(?is)<style.*?>.*?</style>", " ", s)
    s = re.sub(r"(?is)<script.*?>.*?</script>", " ", s)
    s = re.sub(r"<[^>]+>", " ", s)
    s = html.unescape(s)
    s = fix_mojibake(s)
    s = normalize_dash(s)
    s = re.sub(r"\s+", " ", s)
    s = s.encode("ascii", "ignore").decode("ascii") if isinstance(s, str) else s
    return s.strip()


def compact_key(text: str) -> str:
    """Uppercase and remove all non-alphanumeric chars for robust substring matching."""
    if not isinstance(text, str):
        text = str(text) if text is not None else ""
    text = text.upper()
    return re.sub(r"[^A-Z0-9]", "", text)


def normalize_model_key_for_matching(text: str) -> str:
    """
    Normalize model key for better matching:
    - Remove spaces (VTR 1000F -> VTR1000F)
    - Handle order-independent numeric codes (1199 899 = 899/1199)
    """
    if not isinstance(text, str):
        text = str(text) if text is not None else ""
    text = text.upper()
    # Remove all non-alphanumeric
    text = re.sub(r"[^A-Z0-9]", "", text)
    return text


def extract_numeric_codes(text: str) -> set:
    """Extract all 3-4 digit numeric codes from text for order-independent matching."""
    if not isinstance(text, str):
        return set()
    numbers = re.findall(r"\b\d{3,4}\b", text)
    return set(numbers)


def models_match_order_independent(title_key: str, model_key: str, title_text: str, model_text: str) -> bool:
    """
    Check if title and model match, considering order-independent numeric codes.
    For example: "1199899" should match "8991199" if both contain {1199, 899}
    Also handles cases where model has suffixes like "Biposto" that aren't in title.
    """
    # First try exact substring match
    if model_key in title_key:
        return True
    
    # Extract numeric codes from both
    title_numbers = extract_numeric_codes(title_text)
    model_numbers = extract_numeric_codes(model_text)
    
    # If both have numeric codes and they match (order-independent)
    if title_numbers and model_numbers and title_numbers == model_numbers:
        # Check if non-numeric parts also match
        title_non_num = re.sub(r"\d+", "", title_key)
        model_non_num = re.sub(r"\d+", "", model_key)
        
        # Remove common suffixes from model that might not be in title
        common_suffixes = ["BIPOSTO", "MONOPOSTO", "KATANA", "FIRESTORM", "SP1", "SP2"]
        model_non_num_clean = model_non_num
        for suffix in common_suffixes:
            if model_non_num_clean.endswith(suffix):
                model_non_num_clean = model_non_num_clean[:-len(suffix)]
                break
        
        # If non-numeric parts are similar or one is subset of another
        if model_non_num_clean in title_non_num or title_non_num in model_non_num_clean:
            return True
        # Or if they're similar enough (fuzzy match for non-numeric)
        if title_non_num and model_non_num_clean:
            ratio = difflib.SequenceMatcher(None, title_non_num, model_non_num_clean).ratio()
            if ratio >= 0.6:  # 60% similarity for non-numeric parts (more lenient)
                return True
        # If model has only numeric codes and title has the same codes, it's a match
        if not model_non_num_clean and title_numbers == model_numbers:
            return True
    
    return False


def canonicalize_model(model_raw: str) -> str:
    """Normalize model name for consistent matching."""
    if not isinstance(model_raw, str):
        model_raw = str(model_raw) if model_raw is not None else ""
    m = model_raw.strip()
    m = re.sub(r"\s*\([^)]*\)\s*$", "", m)
    m = re.sub(r"\s+", " ", m)
    return m


def is_non_fairing_accessory(title: str) -> bool:
    """Detect accessory-only items that are NOT full fairing kits."""
    if not isinstance(title, str):
        title = str(title) if title is not None else ""
    t_low = title.lower()
    for phrase in ACCESSORY_KEYWORDS:
        if phrase in t_low:
            return True
    return False


def remove_all_year_ranges(text: str) -> str:
    """Remove ALL year ranges (hyphen or en-dash) from text."""
    if not isinstance(text, str):
        return text
    text = fix_mojibake(text)
    return YEAR_RANGE_ANY_RE.sub("", text).strip()


# ============================================================================
# YEAR PARSING
# ============================================================================

def parse_year_token(token: str) -> Optional[int]:
    """Parse YY or YYYY. YY: >=80 -> 19YY else 20YY."""
    token = token.strip(" `")
    if not token.isdigit():
        return None
    if len(token) == 4:
        return int(token)
    if len(token) == 2:
        yy = int(token)
        return (1900 + yy) if yy >= 80 else (2000 + yy)
    return None


def parse_year_range_from_master(year_raw: str) -> Tuple[Optional[int], Optional[int]]:
    """Parse year range from master file."""
    if not isinstance(year_raw, str):
        year_raw = "" if pd.isna(year_raw) else str(year_raw)
    s = normalize_dash(year_raw).strip().lstrip("`")
    if not s:
        return None, None

    m = re.match(r"^\s*([0-9]{2,4})\s*-\s*([0-9]{2,4})\s*$", s)
    if m:
        y1 = parse_year_token(m.group(1))
        y2 = parse_year_token(m.group(2))
        if y1 and y2 and y1 <= y2:
            return y1, y2
        return None, None

    m = re.match(r"^\s*([0-9]{2,4})\s*$", s)
    if m:
        y = parse_year_token(m.group(1))
        return (y, y) if y else (None, None)

    return None, None


def parse_year_range_from_title(title: str) -> Tuple[Optional[int], Optional[int]]:
    """
    Extract year range from merchant title.
    Priority:
      1) 4-digit range
      2) 2–4 digit range
      3) multiple standalone 4-digit years -> min/max
    """
    if not isinstance(title, str):
        return None, None
    s = normalize_dash(title)

    m = re.search(r"\b(19|20)(\d{2})\s*-\s*(19|20)(\d{2})\b", s)
    if m:
        y1 = int(m.group(1) + m.group(2))
        y2 = int(m.group(3) + m.group(4))
        if y1 <= y2:
            return y1, y2

    m2 = re.search(r"(?:`|')?(\d{2,4})\s*-\s*(?:`|')?(\d{2,4})", s)
    if m2:
        y1 = parse_year_token(m2.group(1))
        y2 = parse_year_token(m2.group(2))
        if y1 and y2 and y1 <= y2:
            return y1, y2

    years = [int(mm.group(0)) for mm in re.finditer(r"\b(19|20)\d{2}\b", s)]
    if years:
        years_sorted = sorted(years)
        return years_sorted[0], years_sorted[-1]

    return None, None


def expand_years(start: int, end: int) -> List[int]:
    return list(range(start, end + 1))


def title_case_words(words: List[str]) -> str:
    return " ".join(w.capitalize() for w in words)


# ============================================================================
# BRAND NORMALIZATION (SPORTS MASTER)
# ============================================================================

def normalize_brand_alias(alias: str) -> str:
    """Normalize brand token (Honda/Suzuki/BMW etc)."""
    if not isinstance(alias, str):
        alias = str(alias) if alias is not None else ""
    token = alias.strip()
    if not token:
        return ""
    token = re.sub(r"[^\w]", " ", token).strip()
    if not token:
        return ""
    token = token.split()[0]
    upper = token.upper()
    if len(upper) <= 4:
        return upper
    return upper[0] + upper[1:].lower()


def brand_aliases_from_header(header_value: str) -> List[str]:
    """Split brand header like 'TRIUMPH / DUKE /Benelli' into aliases."""
    if not isinstance(header_value, str):
        header_value = str(header_value) if header_value is not None else ""
    raw = header_value.strip()
    if not raw:
        return []
    normalized = re.sub(r"(?i)\band\b", "/", raw)
    tokens = re.split(r"[/,&]+", normalized)
    aliases: List[str] = []
    for token in tokens:
        candidate = normalize_brand_alias(token)
        if candidate and candidate not in aliases:
            aliases.append(candidate)
    if not aliases:
        fallback = normalize_brand_alias(raw)
        return [fallback] if fallback else []
    return aliases


# ============================================================================
# STEP 1: BUILD MODELS MASTER (SPORTS FILE)
# ============================================================================

def build_models_master(sports_csv: str) -> pd.DataFrame:
    df_raw = pd.read_csv(sports_csv)
    if df_raw.shape[1] < 1:
        raise ValueError("Sports Fairings CSV must have at least one column.")

    col_model = df_raw.columns[0]
    col_year = df_raw.columns[1] if df_raw.shape[1] > 1 else None

    records = []
    current_aliases = brand_aliases_from_header(col_model)
    if not current_aliases:
        current_aliases = [normalize_brand_alias(col_model)]

    for _, row in df_raw.iterrows():
        val_model = row[col_model]
        val_year = row[col_year] if col_year and col_year in df_raw.columns else None

        if (pd.isna(val_model) or str(val_model).strip() == "") and (
            val_year is None or pd.isna(val_year) or str(val_year).strip() == ""
        ):
            continue

        val_model_str = "" if pd.isna(val_model) else str(val_model).strip()
        val_year_str = "" if (val_year is None or pd.isna(val_year)) else str(val_year).strip()

        # Brand header row in master: "BMW" + "Years"
        if val_model_str and val_year_str and val_year_str.lower() == "years":
            aliases = brand_aliases_from_header(val_model_str)
            if aliases:
                current_aliases = aliases
            continue

        model_raw = val_model_str
        if not model_raw:
            continue

        y1, y2 = parse_year_range_from_master(val_year_str)
        model_canonical = canonicalize_model(model_raw)
        match_key = compact_key(model_canonical)

        for brand_name in current_aliases:
            records.append(
                {
                    "brand": brand_name,
                    "model_raw": model_raw,
                    "model_canonical": model_canonical,
                    "year_start": y1,
                    "year_end": y2,
                    "match_key": match_key,
                }
            )

    models_master = pd.DataFrame.from_records(records)
    if models_master.empty:
        return models_master

    models_master["year_start"] = pd.to_numeric(models_master["year_start"], errors="coerce")
    models_master["year_end"] = pd.to_numeric(models_master["year_end"], errors="coerce")

    aggregated = (
        models_master.sort_values(["brand", "match_key", "year_start", "year_end"])
        .groupby(["brand", "match_key"], as_index=False)
        .agg(
            {
                "model_raw": "first",
                "model_canonical": "first",
                "year_start": "min",
                "year_end": "max",
            }
        )
    )

    for col in ("year_start", "year_end"):
        aggregated[col] = pd.to_numeric(aggregated[col], errors="coerce").astype("Int64")

    return aggregated


# ============================================================================
# STEP 1B: DYNAMIC MODEL LEARNING (FIXED)
# ============================================================================

def token_looks_like_year_range(token: str) -> bool:
    """
    Reject tokens like:
      - 2000-2002
      - 00-02
      - 2013–2017 (after normalization)
    """
    if not isinstance(token, str):
        return False
    t = normalize_dash(token).strip()
    # 4-digit range
    if re.fullmatch(r"(?:19|20)\d{2}-+(?:19|20)\d{2}", t):
        return True
    # 2-digit range
    if re.fullmatch(r"\d{2}-\d{2}", t):
        return True
    return False


def build_dynamic_models_from_merchant(
    merchant_df: pd.DataFrame,
    models_master: pd.DataFrame,
) -> pd.DataFrame:
    """
    Learn additional models dynamically from Merchant titles.

    FIXED (v6.2):
    - Rejects year-range tokens (e.g. "2000-2002")
    - Rejects numeric-only tokens (e.g. "2000", "300") to avoid noise
    - Requires at least one LETTER in the token OR token in whitelist
    """
    if merchant_df.empty or models_master.empty:
        return pd.DataFrame(columns=["brand", "model_raw", "model_canonical", "year_start", "year_end", "match_key"])

    available_brands = sorted(models_master["brand"].dropna().unique().tolist())
    existing_keys = set(
        (str(b), str(k))
        for b, k in zip(models_master["brand"].astype(str), models_master["match_key"].astype(str))
    )

    whitelist_text_models = {"ninja", "fireblade", "bandit"}

    records_map: Dict[tuple, Dict] = {}

    for _, row in merchant_df.iterrows():
        title = row.get("title_clean", "") or row.get("title", "")
        if not isinstance(title, str):
            title = str(title)

        for brand in available_brands:
            if not re.search(r"\b" + re.escape(str(brand)) + r"\b", title, flags=re.IGNORECASE):
                continue

            # Try to capture multi-token models (e.g., "1199 899 Panigale", "VTR 1000F")
            # First try: brand + multiple tokens (numbers and letters)
            pattern1 = re.compile(r"\b" + re.escape(str(brand)) + r"\s+([A-Za-z0-9\s\-]+?)(?:\s+(?:Fairings?|Motorcycle|Kit|Edition|Style))", re.IGNORECASE)
            m1 = pattern1.search(title)
            
            # Second try: brand + single token (fallback)
            pattern2 = re.compile(r"\b" + re.escape(str(brand)) + r"\s+([A-Za-z0-9\-]+)", re.IGNORECASE)
            m2 = pattern2.search(title)
            
            m = m1 if m1 else m2
            if not m:
                continue

            token = m.group(1).strip()
            # Clean but preserve spaces for multi-token models
            token = re.sub(r"[^A-Za-z0-9\s\-]", "", token)
            token = re.sub(r"\s+", " ", token)  # Normalize spaces
            if not token:
                continue

            # Reject year-range-like tokens (critical fix)
            if token_looks_like_year_range(token):
                continue

            # For multi-token models, check if it's just numbers separated by spaces
            token_parts = token.split()
            if len(token_parts) > 1:
                # Multi-token model - allow if has numbers and letters combined
                has_letter = any(re.search(r"[A-Za-z]", part) for part in token_parts)
                has_digit = any(re.search(r"\d", part) for part in token_parts)
                if not (has_letter and has_digit):
                    # If all parts are numeric, check if it's a valid model pattern
                    if all(re.fullmatch(r"\d{3,4}", part) for part in token_parts):
                        # Allow numeric models like "1199 899" or "749 999"
                        pass
                    else:
                        continue
            else:
                # Single token - reject numeric-only tokens (reduce noise)
                if re.fullmatch(r"\d+", token):
                    continue

                # Require token to contain a letter OR be whitelist text model
                if not re.search(r"[A-Za-z]", token) and token.lower() not in whitelist_text_models:
                    continue

                # Must have a digit OR be whitelist model (e.g., Ninja)
                if not (re.search(r"\d", token) or token.lower() in whitelist_text_models):
                    continue

            canonical = canonicalize_model(token)
            match_key = compact_key(canonical)
            key = (str(brand), match_key)

            y_start, y_end = parse_year_range_from_title(title)

            rec = records_map.get(key)
            if rec is None:
                rec = {
                    "brand": str(brand),
                    "model_raw": token,
                    "model_canonical": canonical,
                    "match_key": match_key,
                    "count": 0,
                    "year_start_min": None,
                    "year_end_max": None,
                }
                records_map[key] = rec

            rec["count"] += 1

            if isinstance(y_start, int) and isinstance(y_end, int):
                if rec["year_start_min"] is None or y_start < rec["year_start_min"]:
                    rec["year_start_min"] = y_start
                if rec["year_end_max"] is None or y_end > rec["year_end_max"]:
                    rec["year_end_max"] = y_end

    rows = []
    for key, rec in records_map.items():
        if key in existing_keys:
            continue

        year_start = rec["year_start_min"]
        year_end = rec["year_end_max"]

        if (year_start is None or year_end is None) and rec["count"] < 2:
            continue

        rows.append(
            {
                "brand": rec["brand"],
                "model_raw": rec["model_raw"],
                "model_canonical": rec["model_canonical"],
                "year_start": year_start,
                "year_end": year_end,
                "match_key": rec["match_key"],
            }
        )

    return pd.DataFrame.from_records(rows)


# ============================================================================
# BRAND / MODEL DETECTION
# ============================================================================

def detect_brand_from_title(title: str, available_brands: List[str]) -> Tuple[Optional[str], List[str]]:
    if not isinstance(title, str):
        title = str(title) if title is not None else ""
    t_up = normalize_dash(title).upper()

    # Common brand typos mapping
    brand_typos = {
        "KAWASKIA": "KAWASAKI",
        "KAWASKI": "KAWASAKI",
        "YAMAH": "YAMAHA",
        "YAMAHAA": "YAMAHA",
    }
    
    # Fix common typos in title
    for typo, correct in brand_typos.items():
        if typo in t_up:
            t_up = t_up.replace(typo, correct)

    exact_matches: List[str] = []
    for brand in available_brands:
        b_up = str(brand).upper()
        if re.search(r"\b" + re.escape(b_up) + r"\b", t_up):
            exact_matches.append(str(brand))

    if len(exact_matches) == 1:
        return exact_matches[0], exact_matches
    if len(exact_matches) > 1:
        return None, exact_matches

    # Safe fuzzy fallback with typo handling
    tokens = re.findall(r"[A-Z0-9]+", t_up)
    fuzzy_candidates: List[str] = []

    for token in tokens:
        for brand in available_brands:
            b_up = str(brand).upper()
            ratio = difflib.SequenceMatcher(None, token, b_up).ratio()
            # More lenient for common typos
            if ratio >= 0.85 and abs(len(token) - len(b_up)) <= 3:
                if brand not in fuzzy_candidates:
                    fuzzy_candidates.append(brand)

    if len(fuzzy_candidates) == 1:
        return fuzzy_candidates[0], fuzzy_candidates
    if len(fuzzy_candidates) > 1:
        return None, fuzzy_candidates

    return None, []


def detect_model_for_brand(
    title: str,
    models_brand_df: pd.DataFrame,
    title_year_start: Optional[int] = None,
    title_year_end: Optional[int] = None,
) -> Tuple[Optional[pd.Series], List[pd.Series]]:
    if not isinstance(title, str):
        title = str(title) if title is not None else ""
    title_compact = compact_key(title)
    title_normalized = normalize_model_key_for_matching(title)

    candidates_map: Dict[str, pd.Series] = {}
    for _, row in models_brand_df.iterrows():
        model_key = str(row["match_key"])
        model_canonical = str(row.get("model_canonical", ""))
        
        if not model_key:
            continue
        
        # Try exact substring match first
        if model_key in title_compact or model_key in title_normalized:
            if model_key not in candidates_map:
                candidates_map[model_key] = row
            continue
        
        # Try order-independent matching for numeric codes
        model_normalized = normalize_model_key_for_matching(model_canonical)
        if models_match_order_independent(title_normalized, model_normalized, title, model_canonical):
            if model_key not in candidates_map:
                candidates_map[model_key] = row
            continue
        
        # Try matching with spaces removed (VTR 1000F -> VTR1000F)
        model_no_space = re.sub(r"\s+", "", model_canonical.upper())
        title_no_space = re.sub(r"\s+", "", title.upper())
        if model_no_space and model_no_space in title_no_space:
            # Also check if it's not just a partial match (e.g., "VTR" matching "VTR1000")
            # by ensuring the match is at word boundaries or significant
            if len(model_no_space) >= 4:  # Only for substantial matches
                if model_key not in candidates_map:
                    candidates_map[model_key] = row
                    continue
        
        # Try matching model without optional suffixes (e.g., "GSX650F Katana" -> "GSX650F")
        # Extract base model by removing common suffixes
        model_base = model_canonical.upper()
        # Remove common suffixes that might not be in title
        suffixes_to_remove = [" KATANA", " FIRESTORM", " BIPOSTO", " MONOPOSTO", " SP1", " SP2"]
        for suffix in suffixes_to_remove:
            if model_base.endswith(suffix):
                model_base = model_base[:-len(suffix)].strip()
                break
        
        if model_base and model_base != model_canonical.upper():
            model_base_compact = compact_key(model_base)
            if model_base_compact and len(model_base_compact) >= 4:
                if model_base_compact in title_compact or model_base_compact in title_normalized:
                    if model_key not in candidates_map:
                        candidates_map[model_key] = row

    candidates: List[pd.Series] = list(candidates_map.values())
    if candidates:
        candidates_sorted = sorted(candidates, key=lambda r: len(str(r["match_key"])), reverse=True)
        best = candidates_sorted[0]

        longest_len = len(str(best["match_key"]))
        same_longest = [r for r in candidates_sorted if len(str(r["match_key"])) == longest_len]

        if len(same_longest) == 1:
            return best, candidates

        if title_year_start is not None and title_year_end is not None:

            def ranges_overlap(row: pd.Series) -> bool:
                r_start = row.get("year_start")
                r_end = row.get("year_end")
                if pd.notna(r_start) and pd.notna(r_end):
                    try:
                        r_start = int(r_start)
                        r_end = int(r_end)
                    except (TypeError, ValueError):
                        return False
                    return not (title_year_end < r_start or title_year_start > r_end)
                return False

            overlapping = [r for r in same_longest if ranges_overlap(r)]
            if len(overlapping) == 1:
                return overlapping[0], candidates

        return None, candidates

    # Fuzzy fallback (safe)
    fuzzy_candidates: List[Tuple[pd.Series, float]] = []
    for _, row in models_brand_df.iterrows():
        model_key = str(row["match_key"])
        if not model_key:
            continue
        ratio = difflib.SequenceMatcher(None, model_key, title_compact).ratio()
        if ratio >= 0.9:
            fuzzy_candidates.append((row, ratio))

    if not fuzzy_candidates:
        return None, []

    fuzzy_candidates.sort(key=lambda x: x[1], reverse=True)
    best_row, best_ratio = fuzzy_candidates[0]
    second_ratio = fuzzy_candidates[1][1] if len(fuzzy_candidates) > 1 else 0.0

    if best_ratio >= 0.9 and best_ratio - second_ratio >= 0.05:
        return best_row, [fc[0] for fc in fuzzy_candidates]

    return None, [fc[0] for fc in fuzzy_candidates]


# ============================================================================
# COLORS & STYLE
# ============================================================================

def extract_colors_and_style(title: str) -> Tuple[List[str], List[str]]:
    if not isinstance(title, str):
        title = str(title) if title is not None else ""
    t_low = title.lower()
    t_original = title  # Keep original for better matching

    found_colors: List[str] = []
    found_styles: List[str] = []
    t_sep = re.sub(r"[\/\-\|_]+", " ", t_low)

    # First, check for multi-word color phrases (longest first to avoid partial matches)
    sorted_phrases = sorted(COLOR_PHRASES, key=len, reverse=True)
    for phrase in sorted_phrases:
        if phrase in t_low:
            found_colors.append(title_case_words(phrase.split()))
            # Remove matched phrase to avoid double matching
            t_low = t_low.replace(phrase, " ", 1)

    # Extract color modifiers that combine with base colors
    color_modifiers = ["deep", "solid", "bright", "baby", "plasma", "pearl", "gloss", "matte", "metallic", "candy"]
    base_colors = COLOR_SINGLE_WORDS
    
    # Look for modifier + color combinations (e.g., "deep black", "bright green")
    for modifier in color_modifiers:
        for base_color in base_colors:
            pattern = rf"\b{modifier}\s+{base_color}\b"
            if re.search(pattern, t_low):
                color_name = f"{modifier.capitalize()} {base_color.capitalize()}"
                if color_name not in found_colors:
                    found_colors.append(color_name)

    # Extract standalone color words (but skip if already in a phrase)
    # Extract CSS color names (comprehensive list) - check for compound colors first
    # Check for multi-word CSS colors (e.g., "navy blue", "forest green", "midnight blue")
    compound_css_colors = [
        ("navy blue", "Navy Blue"),
        ("forest green", "Forest Green"),
        ("midnight blue", "Midnight Blue"),
        ("steel blue", "Steel Blue"),
        ("sky blue", "Sky Blue"),
        ("royal blue", "Royal Blue"),
        ("powder blue", "Powder Blue"),
        ("cornflower blue", "Cornflower Blue"),
        ("light blue", "Light Blue"),
        ("dark blue", "Dark Blue"),
        ("medium blue", "Medium Blue"),
        ("pale blue", "Pale Blue"),
        ("sea green", "Sea Green"),
        ("spring green", "Spring Green"),
        ("lime green", "Lime Green"),
        ("dark green", "Dark Green"),
        ("light green", "Light Green"),
        ("medium green", "Medium Green"),
        ("pale green", "Pale Green"),
    ]
    
    for pattern, formatted_name in compound_css_colors:
        if pattern in t_low:
            if formatted_name not in found_colors:
                found_colors.append(formatted_name)
    
    # Extract CSS color names (single word or compound like "darkblue")
    tokens = re.findall(r"[a-z]+", t_sep)
    for tok in tokens:
        # Check against comprehensive CSS color list
        if tok in CSS_COLOR_NAMES:
            # Check if this token is part of an already-matched phrase
            is_part_of_phrase = False
            for color in found_colors:
                if tok in color.lower() and len(color) > len(tok):
                    is_part_of_phrase = True
                    break
            if not is_part_of_phrase:
                # Format the color name properly
                if tok in COLOR_SINGLE_WORDS:
                    found_colors.append(tok.capitalize())
                else:
                    # Handle compound colors like "darkblue" -> "Dark Blue"
                    if tok.startswith("dark") and len(tok) > 4:
                        base = tok[4:]
                        if base in CSS_COLOR_NAMES or base in COLOR_SINGLE_WORDS:
                            found_colors.append(f"Dark {base.capitalize()}")
                        else:
                            found_colors.append(tok.capitalize())
                    elif tok.startswith("light") and len(tok) > 5:
                        base = tok[5:]
                        if base in CSS_COLOR_NAMES or base in COLOR_SINGLE_WORDS:
                            found_colors.append(f"Light {base.capitalize()}")
                        else:
                            found_colors.append(tok.capitalize())
                    elif tok.startswith("medium") and len(tok) > 6:
                        base = tok[6:]
                        if base in CSS_COLOR_NAMES or base in COLOR_SINGLE_WORDS:
                            found_colors.append(f"Medium {base.capitalize()}")
                        else:
                            found_colors.append(tok.capitalize())
                    elif tok.startswith("pale") and len(tok) > 4:
                        base = tok[4:]
                        if base in CSS_COLOR_NAMES or base in COLOR_SINGLE_WORDS:
                            found_colors.append(f"Pale {base.capitalize()}")
                        else:
                            found_colors.append(tok.capitalize())
                    else:
                        # For other CSS colors, capitalize first letter
                        found_colors.append(tok.capitalize())
    
    # Check for "unpainted" as a color/style
    if "unpainted" in t_low:
        found_styles.append("Unpainted")
        # Also add as color if no other colors found
        if not found_colors:
            found_colors.append("Unpainted")

    for sw in STYLE_WORDS:
        if sw in t_low:
            found_styles.append(title_case_words(sw.split()))
    
    # Check for special style phrases that might be missed
    special_styles = {
        "blazin' flame": "Blazin Flame",
        "blazing flame": "Blazing Flame",
        "smokin' joes": "Smokin Joes",
        "smoking joes": "Smoking Joes",
        "red bull": "Red Bull",
    }
    for pattern, style_name in special_styles.items():
        if pattern in t_low:
            found_styles.append(style_name)

    # Extract colors that appear right before "Fairings" (most common pattern)
    # Pattern: "Model Color Fairings" or "Model Color1 Color2 Fairings"
    # Use comprehensive CSS color list
    before_fairings_pattern = r"(?i)([A-Z0-9\s/\-]+?)\s+((?:{})\s*(?:\s+(?:{})?)*?)\s+Fairings?\b".format(
        "|".join(CSS_COLOR_NAMES), "|".join(CSS_COLOR_NAMES)
    )
    before_fairings_match = re.search(before_fairings_pattern, t_original)
    if before_fairings_match:
        color_part = before_fairings_match.group(2).strip()
        # Split by common separators and extract colors
        color_tokens = re.split(r"[\s/\-|_]+", color_part.lower())
        for token in color_tokens:
            token = token.strip()
            if token in CSS_COLOR_NAMES:
                # Format the color name properly
                if token in COLOR_SINGLE_WORDS:
                    color_name = token.capitalize()
                else:
                    # Handle compound colors
                    if token.startswith("dark") and len(token) > 4:
                        base = token[4:]
                        color_name = f"Dark {base.capitalize()}" if base in CSS_COLOR_NAMES else token.capitalize()
                    elif token.startswith("light") and len(token) > 5:
                        base = token[5:]
                        color_name = f"Light {base.capitalize()}" if base in CSS_COLOR_NAMES else token.capitalize()
                    elif token.startswith("medium") and len(token) > 6:
                        base = token[6:]
                        color_name = f"Medium {base.capitalize()}" if base in CSS_COLOR_NAMES else token.capitalize()
                    elif token.startswith("pale") and len(token) > 4:
                        base = token[4:]
                        color_name = f"Pale {base.capitalize()}" if base in CSS_COLOR_NAMES else token.capitalize()
                    else:
                        color_name = token.capitalize()
                
                if color_name not in found_colors:
                    found_colors.append(color_name)
    
    # Extract standalone CSS color words that appear in the title (not part of phrases already matched)
    # Look for colors that appear as standalone words, but prioritize phrases
    for color_word in CSS_COLOR_NAMES:
        # Use word boundaries to avoid partial matches
        pattern = r"\b" + re.escape(color_word) + r"\b"
        if re.search(pattern, t_low):
            # Check if this color is already part of a matched phrase
            is_part_of_phrase = False
            for existing_color in found_colors:
                if color_word in existing_color.lower() and len(existing_color) > len(color_word):
                    is_part_of_phrase = True
                    break
            if not is_part_of_phrase:
                # Format the color name
                if color_word in COLOR_SINGLE_WORDS:
                    color_name = color_word.capitalize()
                else:
                    # Handle compound colors
                    if color_word.startswith("dark") and len(color_word) > 4:
                        base = color_word[4:]
                        color_name = f"Dark {base.capitalize()}" if base in CSS_COLOR_NAMES else color_word.capitalize()
                    elif color_word.startswith("light") and len(color_word) > 5:
                        base = color_word[5:]
                        color_name = f"Light {base.capitalize()}" if base in CSS_COLOR_NAMES else color_word.capitalize()
                    elif color_word.startswith("medium") and len(color_word) > 6:
                        base = color_word[6:]
                        color_name = f"Medium {base.capitalize()}" if base in CSS_COLOR_NAMES else color_word.capitalize()
                    elif color_word.startswith("pale") and len(color_word) > 4:
                        base = color_word[4:]
                        color_name = f"Pale {base.capitalize()}" if base in CSS_COLOR_NAMES else color_word.capitalize()
                    else:
                        color_name = color_word.capitalize()
                
                if color_name not in found_colors:
                    found_colors.append(color_name)

    # Dynamic token extraction before "Fairings" (improved)
    dyn_colors: List[str] = []
    m = re.search(r"(?i)([A-Za-z0-9/ \-\|_]+)\s+Fairings?\b", title)
    if m:
        segment = m.group(1)
        seg_low = segment.lower()
        seg_sep = re.sub(r"[\/\-\|_]+", " ", seg_low)
        seg_tokens = seg_sep.split()

        stopwords = {
            "motorcycle", "kit", "fairing", "fairings", "for", "and", "with",
            "bodywork", "set", "complete", "full", "panels", "edition", "special",
            "style", "oem", "new", "present", "custom", "candy", "metallic",
            "bull", "red", "bull", "race", "racing", "carbon", "sticker", "decal",
        }

        for tok in seg_tokens:
            if tok in stopwords:
                continue
            if re.match(r"^\d{4}$", tok) or re.match(r"^\d+$", tok):
                continue
            if token_looks_like_year_range(tok):
                continue
            if tok in CSS_COLOR_NAMES:
                # This should have been caught earlier, but double-check
                if tok in COLOR_SINGLE_WORDS:
                    color_name = tok.capitalize()
                else:
                    # Handle compound colors
                    if tok.startswith("dark") and len(tok) > 4:
                        base = tok[4:]
                        color_name = f"Dark {base.capitalize()}" if base in CSS_COLOR_NAMES else tok.capitalize()
                    elif tok.startswith("light") and len(tok) > 5:
                        base = tok[5:]
                        color_name = f"Light {base.capitalize()}" if base in CSS_COLOR_NAMES else tok.capitalize()
                    elif tok.startswith("medium") and len(tok) > 6:
                        base = tok[6:]
                        color_name = f"Medium {base.capitalize()}" if base in CSS_COLOR_NAMES else tok.capitalize()
                    elif tok.startswith("pale") and len(tok) > 4:
                        base = tok[4:]
                        color_name = f"Pale {base.capitalize()}" if base in CSS_COLOR_NAMES else tok.capitalize()
                    else:
                        color_name = tok.capitalize()
                
                if color_name not in found_colors:
                    found_colors.append(color_name)
                continue
            if len(tok) == 1:
                continue
            # Only add if it looks like a color word (common color-like patterns)
            if tok in ["deep", "solid", "bright", "baby", "plasma"]:
                # These are modifiers, check if next token is a color
                continue
            dyn_colors.append(tok.capitalize())

    found_colors.extend(dyn_colors)

    def dedupe(seq: List[str]) -> List[str]:
        seen = set()
        out = []
        for x in seq:
            if x not in seen:
                seen.add(x)
                out.append(x)
        return out

    return dedupe(found_colors), dedupe(found_styles)


def clean_color_list(colors: List[str], brand: str, model: str) -> List[str]:
    # Handle NaN/None values from pandas
    if pd.isna(brand) or brand is None:
        brand = ""
    if pd.isna(model) or model is None:
        model = ""
    
    brand_lower = str(brand).lower() if brand else ""
    model_key = compact_key(str(model)) if model else ""
    brand_key = compact_key(str(brand)) if brand else ""

    NON_COLOR_WORDS = {
        "present", "special", "edition", "custom", "style", "fairing", "fairings",
        "kit", "bodywork", "set", "complete", "full", "panels", "bull",
        "motorcycle", "race", "racing", "carbon", "sticker", "decal",
    }
    
    # Common brand/model words that might be extracted as colors
    BRAND_MODEL_WORDS = {
        "honda", "yamaha", "kawasaki", "suzuki", "ducati", "bmw", "triumph",
        "ktm", "aprilia", "ninja", "cbr", "gsx", "zx", "r1", "r6", "f3",
        "panigale", "fireblade", "katana", "firestorm",
    }
    
    # Known color words - these should NEVER be removed (comprehensive CSS colors)
    KNOWN_COLOR_WORDS = set(CSS_COLOR_NAMES)
    KNOWN_COLOR_PHRASES = {p.lower() for p in COLOR_PHRASES}

    cleaned: List[str] = []
    for c in colors:
        c_low = c.lower()
        ck = compact_key(c)
        
        # NEVER remove if it's a known color word or phrase
        if c_low in KNOWN_COLOR_WORDS or c_low in KNOWN_COLOR_PHRASES:
            cleaned.append(c)
            continue
        
        # NEVER remove if it contains a known color word (e.g., "Deep Black", "Pearl White")
        contains_color = False
        for color_word in KNOWN_COLOR_WORDS:
            if color_word in c_low:
                contains_color = True
                break
        if contains_color:
            cleaned.append(c)
            continue
        
        # Skip if it's the brand name (exact match only)
        if c_low == brand_lower or ck == brand_key:
            continue
            
        # Skip if it matches model - but be more careful (only if it's clearly a model match)
        if model_key and len(model_key) >= 4:
            # Only remove if the color key is a substantial substring of model (not vice versa)
            # This prevents removing "Green" when model is "ZX14R" (ZX14R doesn't contain "green")
            if len(ck) >= 4 and ck in model_key:
                # But don't remove if it's a known color
                if c_low not in KNOWN_COLOR_WORDS:
                    continue
        
        # Skip common brand/model words (but not if they're colors)
        if c_low in BRAND_MODEL_WORDS and c_low not in KNOWN_COLOR_WORDS:
            continue
            
        # Skip if it's a known non-color word
        if c_low in NON_COLOR_WORDS:
            continue
        
        # Skip single letters or very short non-color words
        if len(c) <= 2 and c_low not in ["red", "blue"]:
            continue
        
        # Skip if it looks like a model number (all caps with numbers, like "ZX14R", "CBR600F3")
        # But allow if it contains a color word
        if re.match(r"^[A-Z]+\d+[A-Z]*$", c) and len(c) >= 4:
            has_color_in_it = any(cw in c_low for cw in KNOWN_COLOR_WORDS)
            if not has_color_in_it:
                continue
        
        # Skip standalone modifiers that are part of phrases (e.g., "Pearl" when "Pearl White" exists)
        if c_low in ["pearl", "gloss", "matte", "metallic", "candy", "deep", "solid", "bright", "baby", "plasma", "pure", "extreme"]:
            # Check if there's a phrase containing this modifier
            has_phrase = False
            for other_color in colors:
                if other_color != c and c_low in other_color.lower() and len(other_color) > len(c):
                    has_phrase = True
                    break
            if has_phrase:
                continue
        
        cleaned.append(c)
    return cleaned


# ============================================================================
# FITMENT + LABELS + PRODUCT TYPE
# ============================================================================

def build_fitment_fields(
    brand: str,
    model: str,
    year_start: Optional[int],
    year_end: Optional[int],
) -> Tuple[str, str, str]:
    if not (year_start and year_end and year_start <= year_end):
        return "", "", ""
    years = expand_years(year_start, year_end)
    years_list_str = ", ".join(str(y) for y in years)
    lines = ["Fitment (Exact Years):"]
    for y in years:
        lines.append(f"{brand} {model} {y}")
    fitment_exact_years = "\n".join(lines)
    custom_label_0 = f"{year_start}\u2013{year_end}"  # en-dash
    return years_list_str, fitment_exact_years, custom_label_0


def build_product_type(brand: str, model: str, year_range: str) -> str:
    if not brand or not model or not year_range:
        return ""
    return f"{PRODUCT_TYPE_PREFIX} > {brand} > {model} > {year_range}"


def detect_id_column(df: pd.DataFrame) -> Optional[str]:
    for c in ["id", "item_id", "itemid", "g:id", "sku", "mpn"]:
        if c in df.columns:
            return c
    return None


# ============================================================================
# TITLE BUILDER (FINAL + GUARANTEED COMPLIANCE)
# ============================================================================

def build_normalized_title(
    brand: str,
    model: str,
    year_start: Optional[int],
    year_end: Optional[int],
    colors: List[str],
    styles: List[str],
    sku: Optional[str],
) -> str:
    """
    FINAL Google-safe title builder:
    - "Motorcycle Fairings Kit" appears only once
    - Injects exactly ONE canonical year range (YYYY–YYYY) with en-dash
    - Never uses raw title fragments -> prevents duplicate year ranges and spam
    """
    if not brand or not model or not year_start or not year_end:
        return ""

    year_range = f"{year_start}\u2013{year_end}"  # en-dash
    # If model accidentally contains a year range, strip it (extra safety)
    model_clean = remove_all_year_ranges(str(model)).strip()
    model_clean = re.sub(r"\s+", " ", model_clean)

    parts = []
    if colors:
        parts.append("/".join(colors))
    if styles:
        parts.append(" ".join(styles))
    color_style = " ".join(parts).strip()

    base = f"Motorcycle Fairings Kit – {brand} {model_clean} {year_range}"
    segments = [base]

    if color_style:
        segments.append(f"{color_style} Fairings")
    else:
        segments.append("Fairings")

    if sku:
        segments.append(f"#{sku}")

    out = " | ".join(segments)
    out = fix_mojibake(out)
    out = re.sub(r"\s+", " ", out).strip()
    return out


def update_description_with_fitment_plain(description_clean: Optional[str], fitment_exact_years: str) -> str:
    base = description_clean if isinstance(description_clean, str) else ""
    base = base.strip()
    if not fitment_exact_years:
        return base
    if base:
        return f"{base}\n\n{fitment_exact_years}"
    return fitment_exact_years


# ============================================================================
# UNMATCHED LOGGING
# ============================================================================

def log_unmatched_row(
    unmatched_records: List[Dict],
    row: pd.Series,
    parsed_brand: Optional[str],
    parsed_model: Optional[str],
    year_start: Optional[int],
    year_end: Optional[int],
    color_list: str,
    reason: str,
    id_col: Optional[str],
):
    unmatched_records.append(
        {
            "id": row[id_col] if id_col and id_col in row else "",
            "title": row.get("title", ""),
            "parsed_brand": parsed_brand or "",
            "parsed_model": parsed_model or "",
            "year_start": year_start or "",
            "year_end": year_end or "",
            "color_list": color_list,
            "parse_error_reason": reason,
        }
    )


# ============================================================================
# MAIN PIPELINE
# ============================================================================

def process_feeds(
    merchant_csv: str,
    sports_csv: str,
    output_dir: str,
    generate_per_model_year: bool = True,
):
    os.makedirs(output_dir, exist_ok=True)
    per_model_dir = os.path.join(output_dir, "per_model_year")
    if generate_per_model_year:
        os.makedirs(per_model_dir, exist_ok=True)

    print("Building models_master from Sports Fairings file...")
    models_master = build_models_master(sports_csv)
    print(f"Base models_master rows: {len(models_master)}")

    print("Loading Merchant feed...")
    merchant_df = pd.read_csv(merchant_csv)
    if "title" not in merchant_df.columns:
        raise ValueError("Merchant feed must have a 'title' column.")

    merchant_df["title_clean"] = merchant_df["title"].apply(strip_html)
    if "description" in merchant_df.columns:
        merchant_df["description_clean"] = merchant_df["description"].apply(strip_html)
    else:
        merchant_df["description_clean"] = ""

    # Extend master by learning models dynamically
    dyn_models = build_dynamic_models_from_merchant(merchant_df, models_master)
    if not dyn_models.empty:
        print(f"Discovered {len(dyn_models)} dynamic models from Merchant feed.")
        models_master = pd.concat([models_master, dyn_models], ignore_index=True)

    available_brands = sorted(models_master["brand"].dropna().unique().tolist())
    print(f"Using extended master with {len(models_master)} rows across {len(available_brands)} brands.")

    id_col = detect_id_column(merchant_df)
    print(f"Detected ID column: {id_col}")

    # Enriched columns
    merchant_df["normalized_brand"] = ""
    merchant_df["normalized_model"] = ""
    merchant_df["google_product_category"] = GOOGLE_PRODUCT_CATEGORY
    merchant_df["year_start"] = pd.NA
    merchant_df["year_end"] = pd.NA
    merchant_df["fitment_years_list"] = ""
    merchant_df["fitment_exact_years"] = ""
    merchant_df["color_list"] = ""
    merchant_df["normalized_title"] = ""
    merchant_df["product_type"] = ""
    merchant_df["description_updated"] = merchant_df["description_clean"]
    merchant_df["custom_label_0"] = ""
    merchant_df["custom_label_1"] = ""
    merchant_df["custom_label_2"] = ""
    merchant_df["custom_label_3"] = "Motorcycle Fairings Kit"

    unmatched_records: List[Dict] = []

    models_by_brand: Dict[str, pd.DataFrame] = {
        b: models_master[models_master["brand"] == b].reset_index(drop=True)
        for b in available_brands
    }

    print("Parsing Merchant feed row by row...")

    for idx, row in merchant_df.iterrows():
        title_clean = row["title_clean"]

        # Accessory-only items
        if is_non_fairing_accessory(title_clean):
            log_unmatched_row(unmatched_records, row, None, None, None, None, "", "non_fairing_accessory", id_col)
            continue

        # Brand detection
        brand, brand_matches = detect_brand_from_title(title_clean, available_brands)
        if not brand:
            reason = "brand_not_found" if len(brand_matches) == 0 else "multiple_brands_found"
            log_unmatched_row(unmatched_records, row, None, None, None, None, "", reason, id_col)
            continue

        # Prefer year range from title
        y_start_title, y_end_title = parse_year_range_from_title(title_clean)

        # Model detection
        models_brand_df = models_by_brand.get(brand, pd.DataFrame())
        model_row, model_candidates = detect_model_for_brand(title_clean, models_brand_df, y_start_title, y_end_title)
        if model_row is None:
            reason = "model_not_found_in_master" if not model_candidates else "ambiguous_model"
            log_unmatched_row(unmatched_records, row, brand, None, y_start_title, y_end_title, "", reason, id_col)
            continue

        model = model_row["model_canonical"]

        # Colors
        colors, styles = extract_colors_and_style(title_clean)
        colors = clean_color_list(colors, brand, model)
        
        # If no colors but we have styles (like "Unpainted", "Blazin Flame", etc.), use styles as colors
        if len(colors) == 0 and len(styles) > 0:
            # Check if any style is color-like or could serve as color
            color_like_styles = []
            for s in styles:
                s_low = s.lower()
                # Unpainted is definitely a color
                if "unpainted" in s_low:
                    color_like_styles.append(s)
                # Special styles that can serve as colors (flame, joes, castrol, extreme, leila, etc.)
                elif any(word in s_low for word in ["flame", "joes", "castrol", "extreme", "leila", "blazin", "smokin"]):
                    color_like_styles.append(s)
            
            if color_like_styles:
                colors = color_like_styles
                color_list_str = ", ".join(colors)
            else:
                color_list_str = ", ".join(colors)
        else:
            color_list_str = ", ".join(colors)
        
        # Only fail if truly no color/style found
        if len(colors) == 0:
            log_unmatched_row(unmatched_records, row, brand, model, y_start_title, y_end_title, color_list_str, "color_not_found", id_col)
            continue

        # Final year selection: title first, else master fallback
        if isinstance(y_start_title, int) and isinstance(y_end_title, int) and y_start_title <= y_end_title:
            y_start, y_end = y_start_title, y_end_title
        else:
            ms = model_row.get("year_start")
            me = model_row.get("year_end")
            if pd.notna(ms) and pd.notna(me):
                try:
                    y_start, y_end = int(ms), int(me)
                except (TypeError, ValueError):
                    y_start, y_end = None, None
            else:
                y_start, y_end = None, None

        if not (isinstance(y_start, int) and isinstance(y_end, int) and y_start <= y_end):
            log_unmatched_row(unmatched_records, row, brand, model, None, None, color_list_str, "year_range_not_found", id_col)
            continue

        # Fitment + labels
        fitment_years_list, fitment_exact_years, custom_label_0 = build_fitment_fields(brand, model, y_start, y_end)

        # Title
        sku_val = row[id_col] if id_col and id_col in row else None
        normalized_title = build_normalized_title(brand, model, y_start, y_end, colors, styles, sku_val)

        # Description
        desc_clean = row.get("description_clean", "")
        description_updated = update_description_with_fitment_plain(desc_clean, fitment_exact_years)

        # Product type hierarchy
        product_type = build_product_type(brand, model, custom_label_0)

        # Write back
        merchant_df.at[idx, "normalized_brand"] = brand
        merchant_df.at[idx, "normalized_model"] = model
        merchant_df.at[idx, "year_start"] = y_start
        merchant_df.at[idx, "year_end"] = y_end
        merchant_df.at[idx, "fitment_years_list"] = fitment_years_list
        merchant_df.at[idx, "fitment_exact_years"] = fitment_exact_years
        merchant_df.at[idx, "color_list"] = color_list_str
        merchant_df.at[idx, "normalized_title"] = normalized_title
        merchant_df.at[idx, "product_type"] = product_type
        merchant_df.at[idx, "description_updated"] = description_updated
        merchant_df.at[idx, "custom_label_0"] = custom_label_0
        merchant_df.at[idx, "custom_label_1"] = brand
        merchant_df.at[idx, "custom_label_2"] = model

    # Drop helper columns
    merchant_df.drop(columns=[c for c in ["title_clean", "description_clean"] if c in merchant_df.columns], inplace=True)

    # Export normalized_title as the feed title only where present
    if "normalized_title" in merchant_df.columns and "title" in merchant_df.columns:
        mask = merchant_df["normalized_title"].astype(str).str.len() > 0
        merchant_df.loc[mask, "title"] = merchant_df.loc[mask, "normalized_title"].apply(fix_mojibake)

    # Put description_updated last
    if "description_updated" in merchant_df.columns:
        column_order = [c for c in merchant_df.columns if c != "description_updated"]
        column_order.append("description_updated")
        merchant_df = merchant_df[column_order]

    # Save master (UTF-8 BOM to prevent mojibake in Excel)
    master_path = os.path.join(output_dir, "fairings_merchant_enriched_master.csv")
    merchant_df.to_csv(master_path, index=False, quoting=csv.QUOTE_ALL, encoding="utf-8-sig")
    print(f"Saved enriched master CSV: {master_path}")

    # Build unmatched DataFrame
    unmatched_df = pd.DataFrame.from_records(unmatched_records)

    # Remove any IDs that are actually enriched (Rule 8 fix)
    if id_col and id_col in merchant_df.columns and not unmatched_df.empty:
        enriched_ids = set(
            merchant_df.loc[merchant_df["normalized_title"].astype(str).str.len() > 0, id_col]
            .astype(str)
            .tolist()
        )
        unmatched_df["id"] = unmatched_df["id"].astype(str)
        unmatched_df = unmatched_df[~unmatched_df["id"].isin(enriched_ids)]

    unmatched_path = os.path.join(output_dir, "fairings_unmatched.csv")
    unmatched_df.to_csv(unmatched_path, index=False, encoding="utf-8-sig")
    print(f"Saved unmatched/error log: {unmatched_path}")

    # Per-model/year CSVs
    if generate_per_model_year:
        print("Generating per-model/year CSVs...")
        ok_mask = (
            (merchant_df["normalized_brand"].astype(str).str.len() > 0)
            & (merchant_df["normalized_model"].astype(str).str.len() > 0)
            & (merchant_df["year_start"].notna())
            & (merchant_df["year_end"].notna())
        )

        grouped = merchant_df[ok_mask].groupby(["normalized_brand", "normalized_model", "custom_label_0"], dropna=True)

        for (b, m, year_range), group in grouped:
            if not isinstance(year_range, str) or not year_range:
                continue
            safe_brand = re.sub(r"[^A-Za-z0-9]+", "", str(b))
            safe_model = re.sub(r"[^A-Za-z0-9]+", "", str(m))
            safe_year_range = re.sub(r"[^0-9\-]+", "", str(year_range).replace("–", "-"))
            filename = f"{safe_brand}_{safe_model}_{safe_year_range}.csv"
            filepath = os.path.join(per_model_dir, filename)
            group.to_csv(filepath, index=False, encoding="utf-8-sig")

        print(f"Per-model/year CSVs written to: {per_model_dir}")


# ============================================================================
# CLI
# ============================================================================

def main():
    parser = argparse.ArgumentParser(
        description="Enrich Google Merchant fairings feed using Sports master + dynamic model learning."
    )
    parser.add_argument("--merchant", required=True)
    parser.add_argument("--sports", required=True)
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--no-per-model-year", action="store_true")
    args = parser.parse_args()

    process_feeds(
        merchant_csv=args.merchant,
        sports_csv=args.sports,
        output_dir=args.output_dir,
        generate_per_model_year=not args.no_per_model_year,
    )


if __name__ == "__main__":
    main()
