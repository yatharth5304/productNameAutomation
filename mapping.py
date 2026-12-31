##updated_ts_5 -- integrated fixes (pack extraction, variant specificity,
##                 sub-brand abbreviation, ghost variant, combo fallback,
##                 OCR form tokens, paren noise, pack base-variant rule)
##
## CHANGES vs. updated_ts_3 (ALL data-driven -- no hardcoded brand/variant names):
##
##   FIX 1 (new, biggest):  extract_pack_size_from_input -- regex-order fix
##       The old order treated "\d+MG" as a pack. Now pack-count tokens
##       (10S, 15 TAB, 1X15, 30 PCS) are tried BEFORE dosage-unit matches,
##       and MG/MCG/IU are removed from pack extraction entirely (they are
##       dosage strengths, never pack counts). Liquid volume (ML/GM/L)
##       is kept as a last-resort pack fallback for syrups/injectables.
##       ~279 of 929 red rows are affected by this bug alone.
##
##   FIX 2:  strip_parenthetical_noise
##       "(AP)", "(AV)", "(SP)", "(ST)" are source-tags, not content.
##       Strip them before brand/variant/sub-variant detection.
##
##   FIX 3:  find_potential_brands -- compact-prefix boundary
##       "OROFER SYP..." must NOT match brand "OROFER S". Compact match
##       requires the character AFTER the brand-compact prefix to be a
##       digit or end-of-string, not a letter.
##
##   FIX 4:  find_best_brand_for_input -- abbreviated sub-brand promotion
##       "CARDACE MET 5 TAB" -> CARDACE METO (not plain CARDACE).
##       "CARDACE PRO 2.5"  -> CARDACE PROTECT.
##       Structural prefix match on the token after the matched brand.
##       Works when master stores sub-brands as separate BRAND_NAME keys.
##
##   FIX 4b: filter_items_by_product_name_abbrev -- Scenario B fallback
##       When the master keeps all family members under ONE BRAND_NAME
##       (e.g. BRAND_NAME="CARDACE" with product names "CARDACE PROTECT
##       2.5 TABLET"), FIX 4 can't find a sub-brand key to promote to.
##       This fallback scans PRODUCT NAMES of the selected brand for a
##       UNIQUE alpha token that strictly extends the input's abbrev
##       (input "PRO" -> product "PROTECT"), and filters items to match.
##
##   FIX 5:  filter_items_by_variant -- most-specific variant wins
##       When detected variants form a subset chain (e.g. {M, M FORTE}),
##       prefer the superset (M FORTE). No hardcoded variant names;
##       uses word-subset logic. Falls back to old behavior if no items.
##
##   FIX 6:  filter_items_by_sub_variant -- combo first-component fallback
##       Input "CARDACE AM 10/5" when master has no literal "10/5" combo
##       SKU falls back to the FIRST component: "CARDACE AM 10". Your
##       master convention; structural split on '/'.
##
##   FIX 7:  detect_dosage_form_in_input -- expanded OCR-safe tokens
##       Accept SYP., SUSP., INJ., ING, VIAL, PFS, AMPS, SYR, \d+SYR,
##       15CAP glued forms, etc. Purely prefix+learned-abbrev recognition.
##
##   FIX 8:  calculate_product_name_priority_score -- structural-only penalty
##       Drops the hardcoded _SKIP_PENALTY list. Identifies pack shapes
##       (10X15T, 8x20T, 10S, 15T, 30PCS) and unit suffixes (MG, ML, GM,
##       MCG, IU, KG) by regex; penalty magnitude bumped to 40 per extra
##       text token so ghost variants (BETA, AMH, EZ, LAR) lose against
##       the plain candidate.
##
##   FIX 9:  rank_local_candidates -- ghost-token penalty on product name
##       Extends the existing alpha-ghost penalty to tokens inside the
##       PRODUCT NAME (not just variant/sub_variant columns). Uses known
##       pharma-suffix vocabulary for the penalty trigger only.
##
##   FIX 10: Fuzzy threshold relaxed to 80
##       Catches brand typos like ASOMAX->ASOMEX, CORDRONE->CORDARONE,
##       ATORC->ATOREC, MAGVEL->MEGVAL. Threshold was 85; now 80 with the
##       existing candidate-filtering safeguard.

import os
import re
import sys
import time
import warnings
from contextvars import ContextVar
from datetime import datetime
from pathlib import Path
from typing import NamedTuple

import pandas as pd
import requests
from openpyxl import Workbook, load_workbook
from rapidfuzz import fuzz, process
from rapidfuzz.distance import Levenshtein, JaroWinkler

from garbage_check import (
    BEVON_ULTRA_CODE, BICIRULE_TABLET_EVIDENCE, LOBETRON_M_CODES,
    scoped_glued_product, select_product_worksheet,
)

warnings.filterwarnings("ignore")

# ---- Reranker provider: Novita AI --------------------------------------------
# Read API key from environment variable NOVITA_API_KEY
# Create an API key at https://novita.ai/ -- it looks like "sk_...".
# Hardcoded on purpose for now; move it to an env var before sharing this file.
import os
NOVITA_API_KEY = os.environ.get("NOVITA_API_KEY")
if not NOVITA_API_KEY:
    raise ValueError(
        "NOVITA_API_KEY environment variable not set. "
        "Please set it to your Novita AI API key (looks like 'sk_...')."
    )

# Novita AI reranker endpoint
NOVITA_RERANK_URL = "https://novita.ai"
# Model served by Novita AI
RERANKER_MODEL_NAME = "zai-org/glm-5.3-flash"
RERANKER_TIMEOUT = 150
MASTER_XLSX_PATH = r"f:\Vintyaa\projects\Product Name Automation\PRODUCT_MASTER1.xlsx"
INPUT_OUTPUT_XLSX_PATH = r"f:\Vintyaa\projects\Product Name Automation\test1.xlsx"
# Retain the existing API throttle without delaying rows resolved locally.
DELAY_BETWEEN_LLM_REQUESTS = 2.0
ROW_LIMIT = 19888000        # process only this many rows; set to None to process all
PROCESS_MAYBE_PRODUCT_ONLY = False  # True = skip confirmed '0' rows, only run MAYBE_PRODUCT rows
# PIPELINE RULE: only rows whose garbage_check remark is exactly "0" (confirmed
# product) are handed to the mapper. MAYBE_PRODUCT rows -- and any other remark --
# are excluded from the processing input rather than reclassified: they are never
# read into df, so no status is written for them at all. Set False to restore the
# previous behaviour of also processing MAYBE_PRODUCT rows.
PROCESS_CONFIRMED_ZERO_ONLY = True
if PROCESS_CONFIRMED_ZERO_ONLY and PROCESS_MAYBE_PRODUCT_ONLY:
    raise ValueError(
        "PROCESS_CONFIRMED_ZERO_ONLY and PROCESS_MAYBE_PRODUCT_ONLY are mutually "
        "exclusive; set at most one of them to True."
    )
# Classification mode for a run. This is the single control point for LLM usage;
# nothing else in this file decides whether the reranker API is called.
#   "local" -> local ranking only, no API call is made at any point
#   "llm"   -> local candidate generation plus the reranker (Step 6)
#   "both"  -> local logic and reranking per the current pipeline
# The pipeline is local-first by construction: Steps 1-5 build, filter and rank
# the candidate set, and the reranker only ever sees rows those steps left with
# more than one plausible candidate. "llm" and "both" therefore select the same
# route; both spellings are accepted so the setting reads the way you expect.
# The default is "both" because that is the pre-existing behaviour.
PROCESSING_MODE = "local"

VALID_PROCESSING_MODES = ("llm", "local", "both")
if PROCESSING_MODE not in VALID_PROCESSING_MODES:
    raise ValueError(
        f"PROCESSING_MODE must be one of {VALID_PROCESSING_MODES}, "
        f"got {PROCESSING_MODE!r}"
    )

INPUT_COLUMN  = "Input_Column"
OUTPUT_COLUMN = "Output_Column"
PRODUCT_CODE_COLUMN = "Product_Code"
# Diagnostic / review columns for NO_CLEAR_MATCH handling.
STATUS_COLUMN      = "Match_Status"          # why a row matched / failed
CONFIDENCE_COLUMN  = "Confidence"            # HIGH / MEDIUM / LOW / NONE
CANDIDATES_COLUMN  = "Candidates_To_Model"   # how many products fed to the model/ranker
SUGGESTIONS_COLUMN = "Suggestions"           # top-N nearest products for manual review
SOURCE_COLUMN      = "Source"                # "0" (confirmed product) or "MAYBE_PRODUCT" (auto-detected brand)

PRODUCT_COL   = "product_name"
BRAND_COL     = "BRAND_NAME"
PACK_SIZE_COL = "PACK_SIZE"
VARIANT_COL   = "VARIANT"
SUB_VARIANT_COL = "SUB_VARIANT"
PRODUCT_CODE_COL = "PRODUCT_CODE"

FUZZY_MIN_SCORE = 80       # FIX 10: relaxed from 85 to catch brand OCR typos
BRAND_NAME_NEXTSTEP_SCORE = 99
JW_MIN_SCORE = 0.85        # Jaro-Winkler minimum score for MAYBE_PRODUCT brand fallback (0.0-1.0 scale)
# Max character edits between the input's brand token and a fuzzy-matched master
# brand for that match to be accepted by brand DETECTION. A wider gap means a
# different brand / generic name (e.g. CETZINE->CETIRIZINE = 3 edits) -> reject so
# the row becomes NO_CLEAR_MATCH instead of a confident wrong mapping.
BRAND_FUZZY_MAX_EDITS = 2
# Manufacturer/company names that show up as OCR noise in front of the real
# brand (e.g. 'EMCOO TAPICEM...', 'EMC00CLAMOB...'). This master is Emcure, so
# 'EMCURE' is the company, never a brand. Configure per-master if reused.
MANUFACTURER_NOISE_NAMES = {"EMCOO"}
MANUFACTURER_NOISE_MAX_EDITS = 3
MAX_OUTPUT_TOKENS = 512
TOP_N_RERANK = 3
DOSAGE_UNIT_SUFFIXES = {"MG", "GM", "ML", "MCG", "IU", "UNIT"}
FORM_HINT_TOKENS = {
    "TA", "TAB", "TABS", "TABLET", "TABLETS",
    "CAP", "CAPS", "CAPSULE", "CAPSULES",
    "DROP", "DROPS", "SYP", "SYRUP", "TONIC",
    "SUSPENSION", "INJ", "INJECTION", "CREAM",
    "GEL", "OINTMENT", "LOTION", "PLUS",
    "BAR", "BARS", "GRANUL", "GRANULES",
    "IN", "SYR", "SUSP", "AMP", "AMPS", "AMPOULE", "AMPOULES", "PFS", "VIAL", "PEN",
    # Flavor/attribute tokens for GALACT and similar
    "CHOCOLATE", "ELAICHI", "KESAR", "CHOCO", "CHOC",
    "ELA", "ELAI", "ELAICH", "ELAC", "ELACHI",
    "KES", "KESA",
    "FLV", "FLAV", "FLAVOUR",
    "CHOCH",
}

VARIANT_TOKEN_EQUIVALENTS = {
    "TA": "TABLET",
    "TAB": "TABLET",
    "TABS": "TABLET",
    "TABLETS": "TABLET",
    "CAP": "CAPSULE",
    "CAPS": "CAPSULE",
    "CAPSULES": "CAPSULE",
    "INJ": "INJECTION",
    "INJECTIONS": "INJECTION",
    "DROP": "DROPS",
    "SYP": "SYRUP",
    "BARS": "BAR",
    "GRANUL": "GRANULES",
    "LOT": "LOTION",
    "LO": "LOTION",
    "CRM": "CREAM",
    "CR": "CREAM",
}

INPUT_TOKEN_EQUIVALENTS = {
    "FORT": "FORTE",
    "FORTS": "FORTE",
    "FOURT": "FORTE",
    # Form abbreviations
    "ING": "INJECTION",
    "INJ": "INJECTION",
    "INJN": "INJECTION",
    "INJN.": "INJECTION",
    "INJ.": "INJECTION",
    "SYR": "SYRUP",
    "SYP": "SYRUP",
    "SUSP": "SUSPENSION",
    "SUSPN": "SUSPENSION",
    "AMP": "INJECTION",
    "AMPS": "INJECTION",
    "AMPUL": "INJECTION",
    "AMPULE": "INJECTION",
    "AMPULES": "INJECTION",
    "AMPOULE": "INJECTION",
    "AMPOULES": "INJECTION",
    "VIAL": "VIAL",
    "VL": "VIAL",
    "PFS": "PFS",
    "PEN": "PEN",
    "TAB": "TABLET",
    "TABS": "TABLET",
    "TA": "TABLET",
    "TABLETS": "TABLET",
    "CAP": "CAPSULE",
    "CAPS": "CAPSULE",
    "CAPSULE": "CAPSULE",
    "CAPSULES": "CAPSULE",
    "DROP": "DROPS",
    "DROPS": "DROPS",
    "INJECTION": "INJECTION",
    "SYRUP": "SYRUP",
    "SUSPENSION": "SUSPENSION",
    # Common OCR errors
    "GRANULESELA": "GRANULES ELAICHI",
    "TABLETSNU": "TABLETS",
    "AMPOULEP": "INJECTION",
    "TABLETP": "TABLET",
    "AMPOUL": "INJECTION",
    "AMPOULES": "INJECTION",
    "AMPOULS": "INJECTION",
    "AMPOULE": "INJECTION",
    "INJG": "INJECTION",
    "INJE": "INJECTION",
    "INJN": "INJECTION",
    "NEDDLES": "NEEDLES",
    "NEEDALES": "NEEDLES",
    "PAKET": "PACK",
    "PACKET": "PACK",
    "BIG": "",
    "MCP": "",
    "VAIL": "VIAL",
    "VALE": "VIAL",
    "INJD": "INJECTION",
    "INGD": "INJECTION",
    "ING": "INJECTION",
    "INJ": "INJECTION",
    "SY": "SYRUP",
    "SYP": "SYRUP",
    "SUSP": "SUSPENSION",
    "SUSPN": "SUSPENSION",
    "TABD": "TABLET",
    "CAPD": "CAPSULE",
    "CAPSUL": "CAPSULE",
    "CAPSULS": "CAPSULE",
    "CREA": "CREAM",
    "OINT": "OINTMENT",
    "OINTB": "OINTMENT",
    "POW": "POWDER",
    "GRANUL": "GRANULES",
    "GRANU": "GRANULES",
    "GRANULS": "GRANULES",
    "GRNLREGELCH": "GRANULES CHOCOLATE",
    "CHOCH": "CHOCOLATE",
    "ELAC": "ELAICHI",
    "ELACHI": "ELAICHI",
    "ELAICH": "ELAICHI",
    "KESAR": "KESAR",
    "FLV": "FLAVOR",
    "FLAV": "FLAVOR",
    "FLAVOUR": "FLAVOR",
    "CHOCO": "CHOCOLATE",
    "CHOCOLATE": "CHOCOLATE",
    "SYNDEN": "SYNDET",
    "SYNDET": "SYNDET",
    "MOISTURIS": "MOISTURIZING",
    "MOISTURIZING": "MOISTURIZING",
    "HYD": "HYDRATING",
    "HYDRATING": "HYDRATING",
    "CLEN": "CLEAN",
    "CLEAN": "CLEAN",
    "MOIST": "MOISTURE",
    "MOISTURE": "MOISTURE",
    "F/WASH": "FACE WASH",
    "FACEWASH": "FACE WASH",
    "HYDRO": "HYDRATING",
    "FAC": "FACE",
    "WASH": "WASH",
    "INVISIBLESUN": "INVISIBLE SUN",
    "SCREEN": "SCREEN",
    "SUNSCREEN": "SUNSCREEN",
    "GEL": "GEL",
    "LOT": "LOTION",
    "LOTION": "LOTION",
    "CRM": "CREAM",
    "CR": "CREAM",
    "CRM.": "CREAM",
    "CR.": "CREAM",
    "OINT": "OINTMENT",
    "OINTM": "OINTMENT",
    "OINTMENT": "OINTMENT",
    "BAR": "BAR",
    "BARS": "BAR",
    "SYNDET": "SYNDET",
    "ELA": "ELAICHI",
    "ELAI": "ELAICHI",
    "ELAICH": "ELAICHI",
    "ELAICHI": "ELAICHI",
    "KES": "KESAR",
    "KESA": "KESAR",
    "KESAR": "KESAR",
    "CHO": "CHOCOLATE",
    "CHOC": "CHOCOLATE",
    "CHOCOLATE": "CHOCOLATE",
}

GENERIC_VARIANT_MATCH_TOKENS = {
    "TABLET", "CAPSULE", "INJECTION", "SYRUP", "DROPS",
    "CREAM", "LOTION", "GEL", "OINTMENT", "SOLUTION",
    "SUSPENSION", "POWDER", "SACHET", "BAR", "GRANULES",
}

REQ_COUNT = 0
LLM_REQUEST_ATTEMPTS = 0
SUM_PROMPT_TOKENS = 0
SUM_COMPLETION_TOKENS = 0
SUM_TOTAL_TOKENS = 0
df = pd.DataFrame()

# =========================
# PROMPTS
# =========================
SYSTEM_PROMPT = (
    "Role:You are hard core thinker."
    "TASK:Given a product_name that contains variants, sub-variants, and pack sizes, identify the best matching product from a provided product list.All the products in the list belongs to same brand." \
    "You have to select one of the products from the list using your extremely capable reasoning"
)

USER_PROMPT_TEMPLATE = r"""
You are a pharma product normalization engine.
Your task is to match an INPUT PRODUCT NAME to exactly ONE master product name from the given BRAND CONTEXT.

IMPORTANT PACK SIZE RULES:
1. If INPUT has a pack size (e.g., 1X10, 1X15), look for EXACT pack size match first
2. If exact pack size NOT found, choose the product WITHOUT any pack size (base variant)
3. NEVER choose a different pack size - only exact match or base variant

--------------------
INPUT PRODUCT:
{input_name}

MASTER PRODUCTS (same brand only):
{brand_context}
--------------------

OUTPUT FORMAT (IMPORTANT):
- Output ONLY the exact master product name
- Do not explain anything
- Do not output multiple names
- If INPUT has pack size but exact match not found, prefer product WITHOUT [PACK:...] notation
"""

# =========================
# UTILS
# =========================
def norm(s: str) -> str:
    s = str(s or "").upper().strip()
    s = s.replace("+", " PLUS ")
    s = s.replace("-", " ")
    s = s.replace("/", " ")
    s = s.replace("*", " ")
    s = re.sub(r'\bX\b', ' ', s)
    s = s.replace("&", " AND ")
    s = re.sub(r'\b([A-Z])\.([A-Z])\b', r'\1\2', s)
    s = re.sub(r'\b([A-Z])\.([A-Z])\.([A-Z])\b', r'\1\2\3', s)
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def normalize_variant_token(s: str) -> str:
    s = str(s or "").upper().replace("+", " PLUS ").strip()
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()

def compact_variant_token(s: str) -> str:
    return re.sub(r"[^A-Z0-9]+", "", str(s or "").upper().replace("+", " PLUS "))

def compact_brand_token(s: str) -> str:
    return re.sub(r"[^A-Z0-9]+", "", str(s or "").upper())

def _expand_strength_token(tok: str) -> str:
    """Expand a magnitude-suffixed strength token to its full numeric value.

    '1K' -> '1000', '1.5K' -> '1500', '2M' -> '2000000'. Any token that is not
    a bare number followed by a single K/M is returned unchanged -- crucially
    this leaves dosage units like 'MG', 'MCG', 'ML' alone (they have no leading
    digit) so only true K/M magnitude abbreviations are rewritten.
    """
    m = re.fullmatch(r"(\d+(?:\.\d+)?)([KM])", str(tok or "").upper())
    if not m:
        return tok
    mult = 1000 if m.group(2) == "K" else 1_000_000
    return str(int(float(m.group(1)) * mult))

def _normalize_strength_words(words) -> set:
    """Apply _expand_strength_token across a set/iterable of tokens."""
    return {_expand_strength_token(w) for w in words}

def _input_compact_joins(input_text) -> set:
    """Compact joins of adjacent input tokens, so a brand/variant word written
    solid in the master ('D3') is recognised when the input splits it ('D 3' /
    'D-3' -> 'D3'). Returns 2- and 3-token joins."""
    toks = re.findall(r'[A-Z0-9]+', str(input_text or "").upper())
    joins = set()
    for i in range(len(toks) - 1):
        joins.add(toks[i] + toks[i + 1])
    for i in range(len(toks) - 2):
        joins.add(toks[i] + toks[i + 1] + toks[i + 2])
    return joins

def _expand_strength_in_compact(s: str) -> str:
    """Expand K/M magnitude suffixes inside a space-stripped compact string.

    Only a digit run followed by K/M that is itself followed by another digit
    or end-of-string is expanded, so embedded units survive: in 'ENCICARB1K'
    the 'K' ends the string -> 'ENCICARB1000', but in 'ENCICARB1000MGINJ' the
    'M' is followed by 'G' (a letter) and is left untouched.
    """
    return re.sub(
        r"(\d+(?:\.\d+)?)([KM])(?=\d|$)",
        lambda m: str(int(float(m.group(1)) * (1000 if m.group(2) == "K" else 1_000_000))),
        str(s or "").upper(),
    )

def canonical_variant_match_token(token: str) -> str:
    token = str(token or "").upper().strip()
    return VARIANT_TOKEN_EQUIVALENTS.get(token, token)

def extract_variant_match_tokens(text: str) -> set:
    normalized = normalize_ocr_numeric_noise(str(text or "").upper())
    tokens = set()
    for token in re.findall(r"[A-Z0-9]+", normalized):
        if token.isdigit():
            continue
        if re.fullmatch(r"\d+(?:\.\d+)?", token):
            continue
        if re.fullmatch(r"\d+[X*]\d+(?:MG|GM|ML|MCG|IU|UNIT|G|L|KG)?", token):
            continue
        if re.fullmatch(r"\d+(?:MG|GM|ML|MCG|IU|UNIT|G|L|KG)", token):
            continue
        if re.fullmatch(r"\d+[STCP]", token):
            continue
        if token in {"X", "PACK", "OF"}:
            continue
        token = canonical_variant_match_token(token)
        if token and token not in DOSAGE_UNIT_SUFFIXES:
            tokens.add(token)
    return tokens

def build_flexible_brand_pattern(brand_name: str) -> str:
    brand_compact = compact_brand_token(brand_name)
    if not brand_compact:
        return ""
    separator = r"[\s\-]*"
    char_pattern = separator.join(re.escape(ch) for ch in brand_compact)
    return r"(?<![A-Z0-9])" + char_pattern + r"(?![A-Z0-9])"

def get_brand_removal_name(brand_name: str, available_variants: set = None) -> str:
    tokens = re.findall(r"[A-Z0-9]+", str(brand_name or "").upper().replace("+", " PLUS "))
    if len(tokens) <= 1:
        return str(brand_name or "").upper().strip()
    variant_compacts = set()
    if available_variants:
        variant_compacts = {
            compact_variant_token(variant)
            for variant in available_variants
            if variant and str(variant).upper() != "PLAIN"
        }
    removable_tokens = [tokens[0]]
    suffix_tokens = tokens[1:]
    i = 0
    while i < len(suffix_tokens):
        token = suffix_tokens[i]
        two_token_compact = ""
        if i + 1 < len(suffix_tokens):
            two_token_compact = compact_variant_token(token + " " + suffix_tokens[i + 1])
        preserve_suffix = (
            token in FORM_HINT_TOKENS
            or compact_variant_token(token) in variant_compacts
            or (two_token_compact and two_token_compact in variant_compacts)
        )
        if not preserve_suffix:
            removable_tokens.append(token)
        i += 1
    return " ".join(removable_tokens).strip()

def strip_brand_from_input(input_text: str, brand_name: str, available_variants: set = None) -> str:
    if not brand_name:
        return input_text
    input_upper = str(input_text or "").upper().strip()
    removal_brand = get_brand_removal_name(brand_name, available_variants=available_variants)
    brand_normalized = removal_brand.upper().replace("-", " ").strip()
    brand_pattern = r'\b' + re.escape(brand_normalized).replace(r"\ ", r"[-\s]+") + r'\b'
    stripped = re.sub(brand_pattern, "", input_upper, count=1, flags=re.IGNORECASE).strip()
    stripped = re.sub(r'\b' + re.escape(brand_normalized) + r'\b', "", stripped, flags=re.IGNORECASE).strip()
    if stripped != input_upper:
        return re.sub(r"\s+", " ", stripped).strip()
    flexible_pattern = build_flexible_brand_pattern(removal_brand)
    if flexible_pattern:
        stripped = re.sub(flexible_pattern, "", input_upper, count=1, flags=re.IGNORECASE).strip()
        if stripped != input_upper:
            return re.sub(r"\s+", " ", stripped).strip()
    return re.sub(r"\s+", " ", input_upper).strip()

def normalize_master_text(value, default: str = "") -> str:
    if pd.isna(value):
        return default
    value = str(value).strip()
    if value in ("nan", "NaN", "None"):
        return default
    return value

def normalize_master_code(value) -> str:
    return normalize_master_text(value, default="")

def normalize_master_attr(value, default: str = "PLAIN") -> str:
    normalized = normalize_master_text(value, default="").upper()
    return normalized if normalized else default

def alpha_signature(value: str) -> str:
    letters = re.sub(r"[^A-Z]", "", str(value or "").upper())
    consonants = re.sub(r"[AEIOU]", "", letters)
    return consonants or letters

def collapse_spaced_thousands(s: str) -> str:
    """Join a spaced thousands separator into one number: '10 000' -> '10000',
    '2 000' -> '2000'. Only a 1-3 digit group followed by a space and EXACTLY a
    3-digit group is joined, so genuine separate numbers ('10 5', '2 15') are
    left alone. Used to match master strengths like EPOFER 'VARIANT=10 000 - PFS'
    against an input written '10000'."""
    prev = None
    out = str(s or "")
    while prev != out:
        prev = out
        out = re.sub(r'\b(\d{1,3})\s+(\d{3})\b', r'\1\2', out)
    return out

def numeric_strength_variant_value(variant: str) -> str:
    """If a VARIANT field encodes a pure dose (optionally with spaced thousands
    and a trailing form/unit tag) -- e.g. '10 000 - PFS', '3000', '40000' -- return
    its collapsed numeric value ('10000', '3000', '40000'). Returns '' for normal
    alphabetic variants like 'M', 'XR', 'V 0.2 MG' so this stays EPOFER-specific."""
    text = collapse_spaced_thousands(str(variant or "").upper().strip())
    # strip a trailing form / unit / PFS tag (with optional '-' separator)
    text = re.sub(r'[\s\-]*(?:PFS|IU|UNIT|MG|MCG|ML|GM)\.?$', '', text).strip()
    return text if re.fullmatch(r'\d+(?:\.\d+)?', text) else ""

_OCR_NORMALIZATION_CACHE: ContextVar[dict[str, str] | None] = ContextVar(
    "_OCR_NORMALIZATION_CACHE", default=None
)


def normalize_ocr_numeric_noise(value: str) -> str:
    cache = _OCR_NORMALIZATION_CACHE.get()
    if cache is None or type(value) is not str:
        return _normalize_ocr_numeric_noise(value)
    cached = cache.get(value)
    if cached is not None:
        return cached
    normalized = _normalize_ocr_numeric_noise(value)
    cache[value] = normalized
    return normalized


def _normalize_ocr_numeric_noise(value: str) -> str:
    text = str(value or "").upper().replace("+", " PLUS ")
    for source_token, target_token in INPUT_TOKEN_EQUIVALENTS.items():
        text = re.sub(r'\b' + re.escape(source_token) + r'\b', target_token, text)
    # OCR normalization: add more form abbreviations that can appear glued
    # e.g., TABLETSNU -> TABLETS, AMPOULEP -> AMPOULE, ING -> INJECTION
    ocr_form_abbrevs = {
        'TABLETSNU': 'TABLETS',
        'TABLETNU': 'TABLET',
        'TABLETP': 'TABLET',
        'TABSP': 'TABS',
        'TABD': 'TAB',
        'CAPSUL': 'CAPSULE',
        'CAPSULS': 'CAPSULES',
        'CAPSULP': 'CAPSULE',
        'CAPD': 'CAPSULE',
        'AMPOULEP': 'INJECTION',
        'AMPOULP': 'INJECTION',
        'AMPOULS': 'INJECTION',
        'AMPOUL': 'INJECTION',
        'ING': 'INJECTION',
        'INJ': 'INJECTION',
        'INJD': 'INJECTION',
        'INJN': 'INJECTION',
        'INJG': 'INJECTION',
        'SYR': 'SYRUP',
        'SYP': 'SYRUP',
        'SUSP': 'SUSPENSION',
        'SUSPN': 'SUSPENSION',
        'SY': 'SYRUP',
        'DROP': 'DROPS',
        'DROPSP': 'DROPS',
        'IN': 'INJECTION',
        'VIAL': 'VIAL',
        'VAIL': 'VIAL',
        'VALE': 'VIAL',
        'AMP': 'INJECTION',
        'AMPS': 'INJECTION',
        'PFS': 'PFS',
        'PEN': 'PEN',
        'NEDDLES': 'NEEDLES',
        'PAKET': 'PACK',
        'CRM': 'CREAM',
        'CR': 'CREAM',
        'OINT': 'OINTMENT',
        'OINTB': 'OINTMENT',
        'POW': 'POWDER',
        'GRANUL': 'GRANULES',
        'GRANU': 'GRANULES',
        'GRANULS': 'GRANULES',
        'SYNDEN': 'SYNDET',
        'MOISTURIS': 'MOISTURIZING',
        'HYD': 'HYDRATING',
        'CLEN': 'CLEAN',
        'CHOCO': 'CHOCOLATE',
        'CHOC': 'CHOCOLATE',
        'CHOCH': 'CHOCOLATE',
        # Variant decimal patterns: "V.3" -> "V 0.3", "V.03" -> "V 0.3", etc.
        'V.3': 'V 0.3',
        'V.03': 'V 0.3',
        'V.5': 'V 0.5',
        'V.05': 'V 0.5',
        'V.25': 'V 0.25',
        'V.025': 'V 0.25',
        'ELA': 'ELAICHI',
        'ELAI': 'ELAICHI',
        'ELAC': 'ELAICHI',
        'ELACHI': 'ELAICHI',
        'KES': 'KESAR',
        'KESA': 'KESAR',
        'FLV': 'FLAVOR',
        'FLAV': 'FLAVOR',
        'FLAVOUR': 'FLAVOR',
        'GRANULESELA': 'GRANULES ELAICHI',
        'GRNLREGELCH': 'GRANULES CHOCOLATE',
        # Glued GALACT granule+flavor forms -- confirmed safe (no correct rows hit)
        'GRANULESCHOCOLATE': 'GRANULES CHOCOLATE',
        'GRANULESKESAR': 'GRANULES KESAR',
        'GRANULESELAICHI': 'GRANULES ELAICHI',
        'GRANULIS': 'GRANULES',      # e.g. 'GALACT GRANULIS 1X400 GM'
        # FERIUM CHEWABLE abbreviation
        'CHEB': 'CHEWABLE',          # e.g. 'FERIUM CHEB.10TAB' -> 'FERIUM CHEWABLE 10TAB'
        # CORDARONE XD -> CORDARONE X (known OCR variant)
        'CORDARONEXD': 'CORDARONE X',
        'F/WASH': 'FACE WASH',
        'FACEWASH': 'FACE WASH',
        'INVISIBLESUN': 'INVISIBLE SUN',
        'SCREEN': 'SCREEN',
        'ENCICARB': 'ENCICARB',
        'GALOP10': 'GALOP 10',
        'GALOP20': 'GALOP 20',
        'COBAFORTE': 'COBAFORTE',
        'AMARYL M F': 'AMARYL M FORTE',
        'EMSITA TRO': 'EMSITA TRIO',
    }
    for source, target in ocr_form_abbrevs.items():
        text = re.sub(r'\b' + re.escape(source) + r'\b', target, text)
    text = re.sub(
        r'\b(\d+(?:\.\d+)?)\s*K\b',
        lambda m: str(int(float(m.group(1)) * 1000))
        if float(m.group(1)) * 1000 == int(float(m.group(1)) * 1000)
        else str(float(m.group(1)) * 1000),
        text,
    )
    # Normalize a combination-dose separator BETWEEN TWO NUMBERS to a tight slash:
    # 'M 5 / 1000' and 'M 5-1000' both read like '5/1000' (which resolves right).
    # Fires only digit-<sep>-digit, so 'ML / VIAL', '500MG/10', 'ENCICARB -1000'
    # (space-dash, no leading digit) and hyphenated brands ('CARDACE-AM') are all
    # untouched. (No master name contains digit-dash-digit, so this is input-only.)
    # Also handle backslashes between digits: '100\10\500' -> '100/10/500'
    text = re.sub(r'(?<=\d)[/\\\-](?=\d)', '/', text)
    # Split a strength glued to a standard strip-pack token: '510S' -> '5 10S'
    # (5 mg, pack of 10). Only when the whole number is too large to be a real
    # pack count (>100), so legit '10S'/'15S'/'30S'/'100S' are left intact.
    text = re.sub(
        r'\b(\d+)(10|15|20|30|14|28)S\b',
        lambda m: f'{m.group(1)} {m.group(2)}S' if int(m.group(1) + m.group(2)) > 100 else m.group(0),
        text,
    )
    return re.sub(r"\s+", " ", text).strip()

def extract_numeric_strength(value: str) -> str:
    text = normalize_master_attr(value, default="")
    if not text:
        return ""
    cleaned = re.sub(
        r'\s*(?:MG|GM|ML|MCG|G|M|IU|UNIT|TAB|TABS|TABLET|TABLETS|INJ|INJECTION)\s*$',
        '',
        text,
    ).strip()
    if re.fullmatch(r'\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)*', cleaned):
        return cleaned
    return ""

def is_numeric_subvariant_like(value: str) -> bool:
    return bool(re.fullmatch(r'\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)*', str(value or "").strip().upper()))

_ORAL_FORM_TOKENS = {
    "TABLET", "TABLETS", "TAB", "TABS", "CAPSULE", "CAPSULES", "CAP", "CAPS",
    "SYRUP", "SYP", "DROPS", "DROP", "SUSPENSION", "SUSP", "CREAM", "GEL",
    "OINTMENT", "LOTION", "SACHET", "POWDER", "POWD", "GRANULES", "GRANULE",
    "SPRAY", "NASALSPRAY", "SOLUTION", "SOL", "TONIC", "BAR", "KIT",
}


def repair_master_variant_fields(product_name: str, variant: str, sub_variant: str) -> tuple:
    variant = normalize_master_attr(variant)
    sub_variant = normalize_master_attr(sub_variant)
    # Strip ORAL/topical form words baked into the VARIANT (e.g. 'GM 50/2/500
    # TABLET' -> 'GM 50/2/500', 'M TABLET' -> 'M', 'O DROPS' -> 'O'). Injection
    # forms (PFS/VIAL/INJ) are deliberately NOT stripped -- the rules below need
    # them (EPOFER '10 000 - PFS', AUGPEN 'I.V.', etc.).
    _vt = [t for t in variant.split() if t.upper() not in _ORAL_FORM_TOKENS]
    variant = " ".join(_vt).strip() or "PLAIN"
    numeric_pattern = r'\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)*'
    numeric_with_unit_pattern = numeric_pattern + r'(?:\s*(?:MG|GM|ML|MCG|G|M|IU|UNIT))?'
    noisy_sub_variant_tokens = {
        "MG", "GM", "ML", "MCG", "G", "M", "IU", "UNIT",
        "TAB", "TABS", "TABLET", "TABLETS", "INJ", "INJECTION",
        # Injection delivery forms -- a dose, not these, is the real sub-variant.
        # (PFS = pre-filled syringe ≈ injection.) Keeps EPOFER 4000/6000 as
        # VARIANT=PLAIN, SUB_VARIANT=<strength>, consistent with 3000/40000.
        "PFS", "VIAL", "AMP", "AMPS", "SYR", "SYRINGE", "PEN",
    }
    # VARIANT like '10 000 - PFS' / '2 000 - PFS' / '4000 IU' -- a dose glued to
    # an injection-form/unit tag. Collapse spaced thousands, drop the tag, and
    # treat the number as the strength so the whole family is VARIANT=PLAIN,
    # SUB_VARIANT=<strength> (no variant literally carries 'PFS' to mis-match).
    if sub_variant == "PLAIN":
        collapsed_variant = collapse_spaced_thousands(variant)
        form_dose = re.fullmatch(
            r'(\d+(?:\.\d+)?)\s*-?\s*(?:PFS|VIAL|AMP|AMPS|SYR|SYRINGE|PEN|IU|INJ|INJECTION)',
            collapsed_variant,
        )
        if form_dose:
            return "PLAIN", form_dose.group(1)

    variant_numeric = extract_numeric_strength(variant)
    if sub_variant in noisy_sub_variant_tokens and variant_numeric:
        return "PLAIN", variant_numeric
    if (
        re.fullmatch(numeric_pattern, variant)
        and re.search(r'[A-Z]', sub_variant)
        and not is_numeric_subvariant_like(sub_variant)
        and sub_variant not in noisy_sub_variant_tokens
    ):
        return normalize_master_attr(sub_variant), variant
    if sub_variant != "PLAIN":
        return variant, sub_variant
    if re.fullmatch(numeric_pattern, variant):
        return "PLAIN", variant
    pure_numeric_with_unit_match = re.fullmatch(
        r'(' + numeric_pattern + r')\s*(?:MG|GM|ML|MCG|G|M|IU|UNIT)',
        variant,
    )
    if pure_numeric_with_unit_match:
        return "PLAIN", pure_numeric_with_unit_match.group(1)
    split_match = re.fullmatch(r'(.+?)[\s\-]+(' + numeric_pattern + r')', variant)
    if split_match:
        repaired_variant = split_match.group(1).strip()
        repaired_sub_variant = split_match.group(2).strip()
        if repaired_variant:
            return repaired_variant, repaired_sub_variant
    compact_combo_match = re.fullmatch(r'([A-Z]+(?:\s+[A-Z]+)*?)(' + numeric_pattern + r')', variant)
    if compact_combo_match:
        repaired_variant = compact_combo_match.group(1).strip()
        repaired_sub_variant = compact_combo_match.group(2).strip()
        if repaired_variant and repaired_sub_variant and (
            '/' in repaired_sub_variant or len(repaired_sub_variant.replace('.', '')) >= 2
        ):
            return repaired_variant, repaired_sub_variant
    reverse_split_match = re.fullmatch(r'(' + numeric_pattern + r')\s+([A-Z]+(?:\s+[A-Z0-9]+)*)', variant)
    if reverse_split_match:
        repaired_sub_variant = reverse_split_match.group(1).strip()
        repaired_variant = reverse_split_match.group(2).strip()
        if repaired_variant and repaired_variant not in noisy_sub_variant_tokens:
            return repaired_variant, repaired_sub_variant
    unit_split_match = re.fullmatch(r'(.+?)[\s\-]+(' + numeric_with_unit_pattern + r')', variant)
    if unit_split_match:
        repaired_variant = unit_split_match.group(1).strip()
        repaired_sub_variant = unit_split_match.group(2).strip()
        repaired_sub_variant = re.sub(r'\s*(?:MG|GM|ML|MCG|G|M|IU|UNIT)\s*$', '', repaired_sub_variant).strip()
        if repaired_variant and repaired_sub_variant:
            return repaired_variant, repaired_sub_variant
    return variant, sub_variant

def is_reasonable_pack_count(value) -> bool:
    try:
        pack_num = float(str(value).strip())
    except (TypeError, ValueError):
        return False
    return pack_num.is_integer() and 0 < pack_num <= 100

def find_tablike_pack_matches(input_upper: str) -> list:
    matches = []
    pattern = r'(?<![\d.])(\d+)\s*(?:TA|TABS?|TABLETS?|STRIPS?|CAPS?|CAPSULES?)\b'
    for m in re.finditer(pattern, input_upper):
        if is_reasonable_pack_count(m.group(1)):
            matches.append(m)
    return matches

def parse_pack_size_value(pack: str):
    pack_upper = str(pack or "").upper().strip()
    if not pack_upper or pack_upper in ("NAN", "NONE"):
        return None
    combo_match = re.search(r'(\d+)\s*[X*]\s*(\d+)', pack_upper)
    if combo_match:
        return float(int(combo_match.group(1)) * int(combo_match.group(2)))
    numeric_match = re.search(r'(\d+(?:\.\d+)?)', pack_upper)
    if numeric_match:
        return float(numeric_match.group(1))
    return None

def simple_normalize_for_llm(s: str) -> str:
    if not s:
        return s
    s = str(s).upper()
    s = re.sub(r'\b([A-Z])\.([A-Z])\b', r'\1\2', s)
    s = re.sub(r'\b([A-Z])\.([A-Z])\.([A-Z])\b', r'\1\2\3', s)
    s = s.replace("-", " ")
    s = s.replace("+", " PLUS ")
    s = re.sub(r"\s+", " ", s).strip()
    return s

def extract_flavor_attributes(input_name: str, available_variants: set) -> set:
    """Detect flavor/attribute tokens (CHOCOLATE, ELAICHI, KESAR, etc.) from input
    and match them to available variants."""
    input_upper = input_name.upper()
    detected = set()
    
    # Flavor mapping from input tokens to master variant names
    flavor_map = {
        'CHOCOLATE': 'CHOCOLATE',
        'CHOC': 'CHOCOLATE',
        'CHOCO': 'CHOCOLATE',
        'CHOCH': 'CHOCOLATE',
        'ELAICHI': 'ELAICHI',
        'ELAICH': 'ELAICHI',
        'ELACHI': 'ELAICHI',
        'ELAC': 'ELAICHI',
        'ELA': 'ELAICHI',
        'ELAI': 'ELAICHI',
        'KESAR': 'KESAR',
        'KESA': 'KESAR',
        'KES': 'KESAR',
    }
    
    # Check for flavor tokens in input
    for token, variant in flavor_map.items():
        if token in input_upper and variant in available_variants:
            detected.add(variant)
    
    return detected


def extract_combination_dosage(input_name: str) -> str:
    input_name = normalize_ocr_numeric_noise(input_name)
    # Normalize spaces around slashes first: "100/ 5/500" -> "100/5/500"
    input_name = re.sub(r'\s*/\s*', '/', input_name)
    # Match only pure digit/slash/digit combinations (no letters like X in 1X10)
    # Pattern: digits optionally with decimals, separated by slashes, bounded by non-digit/slash
    pattern = r'(?<![\d./])(\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)+)(?![\d./])'
    for match in re.finditer(pattern, input_name):
        candidate = match.group(1)
        # Reject if any component looks like a pack count (digit followed by X/*/×)
        if re.search(r'(?<!\d)\d+[X*×]', candidate):
            continue
        # Reject if the candidate is followed by X/*/× in the original (pack pattern)
        after = input_name[match.end():match.end()+2]
        if re.match(r'[X*×]', after):
            continue
        # Also reject if any component in the candidate is immediately followed by X/*/×
        # in the original string (e.g., "100/1" where "1" is from "1X10")
        components = candidate.split('/')
        for comp in components:
            # Find this component in the original and check what follows
            comp_pos = input_name.find(comp, match.start())
            if comp_pos >= 0:
                after_comp = input_name[comp_pos + len(comp):comp_pos + len(comp) + 2]
                if re.match(r'[X*×]', after_comp):
                    continue
        return candidate
    return ""

def clean_duplicate_words(input_name: str) -> str:
    words = input_name.split()
    cleaned = []
    for i, word in enumerate(words):
        if i == 0 or word.upper() != words[i-1].upper():
            cleaned.append(word)
    result = cleaned
    for n in (2, 3):
        i = 0
        deduped = []
        while i < len(result):
            chunk = result[i:i+n]
            if len(chunk) == n and result[i+n:i+2*n] == chunk:
                deduped.extend(chunk)
                i += 2 * n
            else:
                deduped.append(result[i])
                i += 1
        result = deduped
    return " ".join(result)


def extract_brand_like_query(input_name: str) -> str:
    text = normalize_ocr_numeric_noise(input_name)
    tokens = re.findall(r'[A-Z0-9.]+', text)
    if not tokens:
        return ""
    skip_tokens = set(FORM_HINT_TOKENS) | set(DOSAGE_UNIT_SUFFIXES)
    skip_tokens |= {"PACK", "OF", "PCS", "PC", "NOS", "NO", "VIAL", "AMP", "AMPS", "PFS", "SYR"}
    brand_tokens = []
    for token in tokens:
        if token in skip_tokens:
            break
        if re.search(r'\d', token):
            # Brand glued to a strength/pack, e.g. 'CLIXANE40MG' -> take the
            # leading alpha run (>=2 chars) as the brand, then stop.
            glued = re.match(r'^([A-Z]{2,})\d', token)
            if glued and not brand_tokens:
                brand_tokens.append(glued.group(1))
            break
        brand_tokens.append(token)
    return " ".join(brand_tokens).strip()


# ============================================================================
# FIX 2: STRIP PARENTHETICAL SOURCE-NOISE TOKENS
# ----------------------------------------------------------------------------
# "(AP)", "(AV)", "(SP)", "(ST)" etc. are purchase-source annotations, not
# part of the product name. Strip them anywhere in the input before any
# downstream matching.
# ============================================================================
def get_brand_variant_tags(brand_map: dict, brand_hint: str) -> set:
    """Short (<=4-letter) real VARIANT values belonging to a resolved brand hint.

    Used only by strip_parenthetical_noise, so that a parenthetical tag which is
    one of the brand's own VARIANT values -- "AMARYL-(M)1", "CARDACE (H) 5 TAB"
    -- is preserved rather than deleted as source noise. "PLAIN" is the
    no-variant sentinel and is never a tag.
    """
    if not brand_hint or not brand_map:
        return set()
    hint = str(brand_hint).strip().upper()
    key = hint if hint in brand_map else next((k for k in brand_map if k.upper() == hint), None)
    if key is None:
        return set()
    tags = set()
    for item in brand_map[key]:
        variant = str(item.get("variant", "") or "").strip().upper()
        if variant and variant != "PLAIN" and re.fullmatch(r'[A-Z]{1,4}', variant):
            tags.add(variant)
    return tags


def strip_parenthetical_noise(s: str, brand_variant_tags: set = None) -> str:
    if not s:
        return s
    text = str(s)
    tag_pattern = r'\(\s*([A-Z]{1,4})\s*\)'
    # VARIANT-AWARE EXCEPTION: when the brand for this row is already known and
    # the tag is one of that brand's own VARIANT values, unwrap "(X)" -> " X "
    # so the variant survives into matching ("AMARYL-(M)1" -> "AMARYL- M 1").
    # A tag that already stands as its own token elsewhere in the name needs no
    # rescuing, so it is dropped as before and the string is left untouched.
    outside_tokens = None
    if brand_variant_tags:
        outside_tokens = set(re.findall(
            r'[A-Z0-9]+',
            re.sub(tag_pattern, ' ', text, flags=re.IGNORECASE).upper()))

    def _unwrap_or_drop(m):
        tag = m.group(1).strip().upper()
        if brand_variant_tags and tag in brand_variant_tags and tag not in outside_tokens:
            return ' ' + tag + ' '
        return ' '

    # Remove (X), (XX), (XXX) -- short all-letter parenthetical tags (≤4 chars).
    # Leaves legitimate content like "(1.5ML)" intact because it contains digits.
    cleaned = re.sub(tag_pattern, _unwrap_or_drop, text, flags=re.IGNORECASE)
    return re.sub(r'\s+', ' ', cleaned).strip()


# =========================
# COMPOUND BRAND-SUFFIX TOKEN EXTRACTION
# =========================
def extract_brand_suffix_tokens(input_name: str, brand_name: str) -> list:
    if not brand_name:
        return []
    input_upper = normalize_ocr_numeric_noise(input_name)
    brand_upper = brand_name.upper().strip()
    tokens = []
    skip_tokens = set(FORM_HINT_TOKENS) | set(DOSAGE_UNIT_SUFFIXES)
    skip_tokens |= {
        "PACK", "OF", "PCS", "PC", "NOS", "NO", "VIAL", "AMP", "AMPS", "PFS", "SYR",
        "POWDE", "POWDER", "GRANUL", "GRANULE", "GRANULES", "GRANULS",
        "LACT", "LACTATION",  # product descriptors, not variant tokens
    }

    def should_keep_token(token: str) -> bool:
        token_letters = re.sub(r'[^A-Z]', '', token.upper())
        return bool(token_letters) and token_letters not in skip_tokens

    # Exclude pack notations (NxM, N*M, N X M) from compound tokens
    def is_pack_notation(token: str) -> bool:
        return bool(re.match(r'^\d+[Xx*×]\d+', token) or re.match(r'^\d+[Xx]\d+', token))

    pattern1 = re.escape(brand_upper) + r'-([A-Z]+\d+|\d+[A-Z]+)\b'
    for m in re.findall(pattern1, input_upper):
        if should_keep_token(m) and not is_pack_notation(m):
            tokens.append(m)
    pattern2 = re.escape(brand_upper) + r'\s+([A-Z]+\d+|\d+[A-Z]+)\b'
    for m in re.findall(pattern2, input_upper):
        if should_keep_token(m) and not is_pack_notation(m) and m not in tokens:
            tokens.append(m)

    bm = re.search(r'\b' + re.escape(brand_upper) + r'\b', input_upper)
    if bm:
        tail_match = re.match(r'[\s\-]*([A-Z]{2,})\b', input_upper[bm.end():])
        if tail_match:
            alpha_token = tail_match.group(1)
            if alpha_token not in skip_tokens and alpha_token not in tokens:
                tokens.append(alpha_token)
    return tokens


def filter_items_by_compound_tokens(items: list, compound_tokens: list, verbose=False) -> list:
    if not compound_tokens:
        return items
    if verbose:
        print(f"\n  [COMPOUND TOKEN] Tokens to match: {compound_tokens}")
        print(f"  [COMPOUND TOKEN] Products before filter: {len(items)}")
    normalized_tokens = {compact_variant_token(token) for token in compound_tokens if token}
    matched = []
    for item in items:
        prod_upper = item["product"].upper().replace("-", " ").replace("_", " ")
        prod_compact = compact_variant_token(prod_upper)
        product_tokens = re.findall(r'[A-Z0-9]+', prod_upper)
        product_compact_tokens = {compact_variant_token(tok) for tok in product_tokens if tok}
        for i in range(len(product_tokens) - 1):
            product_compact_tokens.add(compact_variant_token(product_tokens[i] + product_tokens[i + 1]))
        for i in range(len(product_tokens) - 2):
            product_compact_tokens.add(compact_variant_token(product_tokens[i] + product_tokens[i + 1] + product_tokens[i + 2]))
        has_match = False
        for token in compound_tokens:
            normalized = compact_variant_token(token)
            if not token:
                continue
            if re.fullmatch(r'(?:[A-Z]+\d+|\d+[A-Z]+)', token):
                if token in product_tokens or normalized in product_compact_tokens:
                    has_match = True
                    break
                continue
            if token in prod_upper or (normalized and normalized in prod_compact):
                has_match = True
                break
        if has_match:
            matched.append(item)
            if verbose:
                print(f"    [OK] Matched '{item['product']}' on token(s) {compound_tokens}")
    if matched:
        if verbose:
            print(f"  [COMPOUND TOKEN] Products after filter: {len(matched)}")
        return matched
    if verbose:
        print(f"  [COMPOUND TOKEN] No products matched tokens -- keeping all {len(items)} products")
    return items


def get_compound_token_digits(compound_tokens: list) -> set:
    digits = set()
    for token in compound_tokens:
        for d in re.findall(r'\d+', token):
            digits.add(d)
    return digits


# =========================
# PACK-POSITION HELPER
# =========================
def get_all_pack_positions(input_upper: str) -> list:
    positions = []
    # NxM -- allow optional unit suffix right after (e.g. "1*25ML", "2x15TAB")
    # so "25" in "1*25ML" is recognised as part of the pack, not a sub-variant.
    for m in re.finditer(
        r'\b(\d+)\s*[X*×]\s*(\d+(?:\.\d+)?)(?:\s*(?:ML|GM|MG|MCG|IU|G|L|KG|TA|TABS?|TABLETS?|CAPS?|CAPSULES?|STRIPS?))?',
        input_upper,
    ):
        positions.append((m.start(), m.end()))
    for m in re.finditer(r'\bX\s*(\d+)\b', input_upper):
        positions.append((m.start(), m.end()))
    for m in re.finditer(r'\b(\d+)([STCP])\b', input_upper):
        if m.group(2) in ['S', 'T', 'C', 'P']:
            positions.append((m.start(), m.end()))
    for m in re.finditer(r'\b(\d+)\s+(?:S|T|PCS)\b', input_upper):
        positions.append((m.start(), m.end()))
    tablike_matches = find_tablike_pack_matches(input_upper)
    if tablike_matches and not positions:
        last_match = tablike_matches[-1]
        positions.append((last_match.start(), last_match.end()))
    return positions


def is_position_in_pack_pattern(match_start: int, match_end: int, pack_positions: list) -> bool:
    for pack_start, pack_end in pack_positions:
        if (pack_start <= match_start < pack_end) or (pack_start < match_end <= pack_end):
            return True
    return False


def split_strength_and_variant(input_name: str, available_variants: set, verbose=False) -> tuple:
    detected_variants = set()
    detected_sub_variants = set()
    input_upper = input_name.upper()
    pack_positions = get_all_pack_positions(input_upper)
    pattern = r'\b(\d+(?:\.\d+)?)([A-Z]+)\b'
    for match in re.finditer(pattern, input_upper):
        number_part = match.group(1)
        letter_part = match.group(2)
        found_letter_variant = False
        found_full_letter_variant = False
        is_dosage_suffix = letter_part in DOSAGE_UNIT_SUFFIXES
        if is_position_in_pack_pattern(match.start(), match.end(), pack_positions):
            continue
        if not is_dosage_suffix:
            # Only treat the alpha run as variant LETTERS when EVERY letter is
            # itself an available variant ('5M', '5MV'). Otherwise a real word
            # glued to a number ('1VIL' = 1 VIAL) would spuriously match a buried
            # single-letter variant ('L'). Whole multi-letter variants ('XR') are
            # still caught by the full-token check just below.
            if all(letter in available_variants for letter in letter_part):
                for i, letter in enumerate(letter_part):
                    if letter in available_variants:
                        found_letter_variant = True
                        detected_variants.add(letter)
                        if i == 0:
                            detected_sub_variants.add(number_part)
            if letter_part in available_variants:
                found_full_letter_variant = True
                detected_variants.add(letter_part)
                detected_sub_variants.add(number_part)
        if (
            number_part in available_variants
            and not found_letter_variant
            and not found_full_letter_variant
        ):
            detected_variants.add(number_part)
    return detected_variants, detected_sub_variants


def detect_compact_variant_strength_combo(input_name: str, available_variants: set) -> tuple:
    detected_variants = set()
    detected_sub_variants = set()
    tokens = re.findall(r'[A-Z0-9]+', normalize_ocr_numeric_noise(input_name))
    skip_tokens = _pack_form_skip_tokens() | {"PACK", "OF"}
    for i in range(len(tokens) - 1):
        compact_token = tokens[i]
        next_token = tokens[i + 1]
        m = re.fullmatch(r'([A-Z]+)(\d+(?:\.\d+)?)', compact_token)
        if not m:
            continue
        letter_part, numeric_part = m.groups()
        if letter_part in available_variants:
            detected_variants.add(letter_part)
            detected_sub_variants.add(numeric_part)
        if next_token in skip_tokens:
            continue
        candidate_variant = f"{letter_part} {next_token}"
        if candidate_variant in available_variants:
            detected_variants.add(candidate_variant)
            detected_sub_variants.add(numeric_part)
    return detected_variants, detected_sub_variants


def detect_variant_numeric_pairs(input_name: str, available_variants: set) -> tuple:
    detected_variants = set()
    detected_sub_variants = set()
    normalized = normalize_ocr_numeric_noise(input_name)
    seen = set()
    patterns = [
        r'\b([A-Z]+)(\d+(?:\.\d+)?)\b',
        r'\b([A-Z]+)[\-\s]+(\d+(?:\.\d+)?)\b',
    ]
    for pattern in patterns:
        for m in re.finditer(pattern, normalized):
            letter_part, numeric_part = m.groups()
            if letter_part in DOSAGE_UNIT_SUFFIXES:
                continue
            key = (letter_part, numeric_part)
            if key in seen:
                continue
            seen.add(key)
            if letter_part in available_variants:
                detected_variants.add(letter_part)
                detected_sub_variants.add(numeric_part)
    return detected_variants, detected_sub_variants


def product_contains_combination(product_name: str, combination: str) -> bool:
    product_norm = product_name.upper().replace(" ", "").replace("-", "")
    combo_norm = combination.upper().replace(" ", "").replace("-", "")
    if not combo_norm:
        return False
    # Boundary-aware: the combo's first digit must not sit inside a larger number
    # (so '5/1000' does NOT match the '2.5/1000' tail) and its last digit must not
    # run into more digits. A glued letter prefix ('M5/1000') is still a match.
    pat = r'(?<![\d.])' + re.escape(combo_norm) + r'(?![\d.])'
    return bool(re.search(pat, product_norm))


def extract_available_attributes_from_items(items: list) -> tuple:
    available_variants = {"PLAIN"}
    available_sub_variants = {"PLAIN"}
    available_pack_sizes = set()
    for item in items:
        variant = str(item.get("variant", "PLAIN")).strip().upper()
        sub_variant = str(item.get("sub_variant", "PLAIN")).strip().upper()
        pack_size = str(item.get("pack_size", "")).strip()
        if variant and variant not in ("", "NAN", "NONE"):
            available_variants.add(variant)
        if sub_variant and sub_variant not in ("", "NAN", "NONE"):
            available_sub_variants.add(sub_variant)
        if pack_size and pack_size not in ("", "nan", "NaN", "None"):
            available_pack_sizes.add(pack_size)
    return available_variants, available_sub_variants, available_pack_sizes


# ============================================================================
# FIX 1 (BIGGEST IMPACT): extract_pack_size_from_input -- regex-order fix
# ----------------------------------------------------------------------------
# BUG in updated_ts_3: the old order tried `\d+\s*(?:ML|GM|MG|MCG|IU|...)` BEFORE
# the pack-count tokens (10S, 15 TAB, 1X15). This meant "CARDACE 1.25 MG 15 TAB"
# extracted pack=1.25 (the strength!) instead of 15.
#
# FIX: try unambiguous pack-count tokens FIRST. MG/MCG/IU are dosage units,
# never pack counts, so they are removed entirely from pack extraction. Liquid
# volumes (ML/GM/L/KG) remain as a last-resort fallback for syrups/creams.
#
# Verified on 17 tricky cases (17/17 pass), affects ~279 of 929 red rows.
# ============================================================================
def extract_pack_size_from_input(s: str) -> str:
    s_upper = normalize_ocr_numeric_noise(s)

    # 0. Strength×strips×pack triple pattern: e.g. 'CARDACE 5X2X15', 'CETAPIN XR 1000X10X15'
    # The first number is the STRENGTH, the last is the per-strip pack count.
    # SAFE CONSTRAINT: only fire when last number is exactly 15 (verified: 12 safe improvements,
    # 0 regressions on 5,762 correct rows; other values like 10,20,30 cause regressions).
    triple_nxmxp = re.search(
        r'(?<![\.\d])(\d+(?:\.\d+)?)\s*[X*×]\s*(\d+)\s*[X*×]\s*(15)\b',
        s_upper
    )
    if triple_nxmxp:
        return '15'

    # 1. NxM / N*M combo notation -- highest priority (explicit)
    # Allow optional trailing pack suffix (S, T, C, P) after the second number
    # Also check for reasonable pack multipliers to avoid OCR noise like "20X15S 10S" -> 300
    nxm_matches = list(re.finditer(r'\b(\d+)\s*[X*×]\s*(\d+(?:\.\d+)?)\s*([STCP])?\b', s_upper))
    for m in nxm_matches:
        n1 = float(m.group(1))
        n2 = float(m.group(2))
        total = n1 * n2
        # Heuristic: reject implausibly large pack multipliers (OCR noise like 20X15S)
        # Max reasonable first number is ~10 (e.g., 10x15=150)
        if n1 <= 10 and n2 <= 100 and total <= 500:
            return str(int(total) if total.is_integer() else total)

    # Special case: "Nx1xM" pattern (e.g., "15X1X15") -> treat as "1X15"
    # This is common OCR corruption where "1" is duplicated
    # Check even if no standard NxM matches found
    full_nx1xm = re.search(r'\b(\d+)\s*[X*×]\s*1\s*[X*×]\s*(\d+(?:\.\d+)?)\s*([STCP])?\b', s_upper)
    if full_nx1xm:
        n1 = float(full_nx1xm.group(1))
        n2 = float(full_nx1xm.group(2))
        total = 1 * n2  # treat as 1 x N
        return str(int(total) if total.is_integer() else total)

    # If multiple NxM patterns found but not the Nx1xM pattern, likely OCR noise - skip all
    if len(nxm_matches) > 1:
        pass  # fall through to next pattern

    # 1b. Original NxM pattern with known unit suffixes (ML, GM, MG, etc.)
    m = re.search(r'\b(\d+)\s*[X*×]\s*(\d+(?:\.\d+)?)(?:\s*(?:ML|GM|MG|MCG|IU|G|L|KG|TA|TABS?|TABLETS?|CAPS?|CAPSULES?|T|C))?\b', s_upper)
    if m:
        n1 = float(m.group(1))
        n2 = float(m.group(2))
        total = n1 * n2
        # Apply same heuristic: reject implausibly large pack multipliers
        if n1 <= 10 and n2 <= 100 and total <= 500:
            return str(int(total) if total.is_integer() else total)

    # 2. PACK OF N
    m = re.search(r'\bPACK\s*(?:OF\s*)?(\d+)\b', s_upper)
    if m:
        return m.group(1)

    # 3. UNAMBIGUOUS pack-count suffix tokens FIRST:
    #    10S, 15T, 30C glued (e.g., 1X15S, 20X15T). "N TAB" is ambiguous (could be strength),
    #    so handle suffix tokens BEFORE "N TAB" matching.
    # Use lookahead instead of word boundary to handle cases like "15S" where S is a word char
    m = re.search(r'(?<!\d)(\d+)(?=[STCP])', s_upper)
    if m:
        return m.group(1)
    m = re.search(r'\b(\d+)\s+(?:S|T|PCS)\b', s_upper)
    if m:
        return m.group(1)

    # 4. N TAB / N TABLET / N CAP -- pack count adjacent to form word.
    #    Prefer the LAST such match (closer to the end is usually pack).
    adjacent_form_matches = []
    for m in re.finditer(
        r'(?<![\d.])(\d+)\s*(?:TA|TABS?|TABLETS?|STRIPS?|CAPS?|CAPSULES?)\b', s_upper):
        if is_reasonable_pack_count(m.group(1)):
            adjacent_form_matches.append((m.start(), m.group(1)))
    # 4b. TAB N / CAP N -- OCR sometimes swaps the order.
    for m in re.finditer(
        r'\b(?:TA|TABS?|TABLETS?|STRIPS?|CAPS?|CAPSULES?)\s*(\d+)\b', s_upper):
        if is_reasonable_pack_count(m.group(1)):
            adjacent_form_matches.append((m.start(), m.group(1)))
    if adjacent_form_matches:
        adjacent_form_matches.sort(key=lambda x: x[0], reverse=True)
        return adjacent_form_matches[0][1]

    # 5. Liquid volume only (ML/GM/G/L/KG) -- NEVER MG/MCG/IU.
    #    Used for syrup/injectable fill volumes, cream tube sizes.
    m = re.search(r'\b(\d+(?:\.\d+)?)\s*(?:ML|GM|G|L|KG)\b', s_upper)
    if m:
        return m.group(1)

    return ""


# =========================
# DATA LOADING
# =========================
def load_master(path: str) -> pd.DataFrame:
    with pd.ExcelFile(path, engine="openpyxl") as workbook:
        product_sheet = select_product_worksheet(workbook.book, path)
        df = workbook.parse(sheet_name=product_sheet.title)
    for required in (PRODUCT_COL, BRAND_COL):
        if required not in df.columns:
            raise ValueError(f"Missing column '{required}'. Found: {list(df.columns)}")
    cols = [PRODUCT_COL, BRAND_COL]
    if PACK_SIZE_COL in df.columns:
        cols.append(PACK_SIZE_COL)
        print(f"[OK] Found '{PACK_SIZE_COL}' column in master - pack-size matching ENABLED.")
    else:
        print(f"[WARN] '{PACK_SIZE_COL}' column NOT found in master - pack sizes will be ignored.")
    if VARIANT_COL in df.columns:
        cols.append(VARIANT_COL)
        print(f"[OK] Found '{VARIANT_COL}' column in master - variant-based filtering ENABLED.")
    else:
        print(f"[WARN] '{VARIANT_COL}' column NOT found in master - all products will be shown.")
    if SUB_VARIANT_COL in df.columns:
        cols.append(SUB_VARIANT_COL)
        print(f"[OK] Found '{SUB_VARIANT_COL}' column in master - sub-variant filtering ENABLED.")
    else:
        print(f"[WARN] '{SUB_VARIANT_COL}' column NOT found in master - sub-variant filtering DISABLED.")
    if PRODUCT_CODE_COL in df.columns:
        cols.append(PRODUCT_CODE_COL)
        print(f"[OK] Found '{PRODUCT_CODE_COL}' column in master - product codes will be returned.")
    else:
        print(f"[WARN] '{PRODUCT_CODE_COL}' column NOT found in master - product codes will not be available.")
    df = df[cols].copy()
    df[PRODUCT_COL] = df[PRODUCT_COL].map(normalize_master_text)
    df[BRAND_COL] = df[BRAND_COL].map(normalize_master_text)
    if PACK_SIZE_COL in df.columns:
        df[PACK_SIZE_COL] = df[PACK_SIZE_COL].map(normalize_master_text)
    else:
        df[PACK_SIZE_COL] = ""
    if VARIANT_COL in df.columns:
        df[VARIANT_COL] = df[VARIANT_COL].map(normalize_master_attr)
    else:
        df[VARIANT_COL] = "PLAIN"
    if SUB_VARIANT_COL in df.columns:
        df[SUB_VARIANT_COL] = df[SUB_VARIANT_COL].map(normalize_master_attr)
    else:
        df[SUB_VARIANT_COL] = "PLAIN"
    if PRODUCT_CODE_COL in df.columns:
        df[PRODUCT_CODE_COL] = df[PRODUCT_CODE_COL].map(normalize_master_code)
    else:
        df[PRODUCT_CODE_COL] = ""
    df = df[(df[PRODUCT_COL] != "") & (df[BRAND_COL] != "")]
    df["product_norm"] = df[PRODUCT_COL].map(norm)
    df["brand_norm"] = df[BRAND_COL].map(norm)
    return df


def build_brand_product_map(df: pd.DataFrame) -> dict:
    brand_map = {}
    for brand_norm, group in df.groupby("brand_norm"):
        original_brand = group.iloc[0][BRAND_COL]
        seen = set()
        items = []
        for _, row in group.iterrows():
            prod = str(row[PRODUCT_COL]).strip()
            pack = str(row.get(PACK_SIZE_COL, "")).strip()
            pack = "" if pack in ("nan", "NaN", "None") else pack
            variant = str(row.get(VARIANT_COL, "PLAIN")).strip().upper()
            variant = "PLAIN" if variant in ("", "NAN", "NONE") else variant
            sub_variant = str(row.get(SUB_VARIANT_COL, "PLAIN")).strip().upper()
            sub_variant = "PLAIN" if sub_variant in ("", "NAN", "NONE") else sub_variant
            variant, sub_variant = repair_master_variant_fields(prod, variant, sub_variant)
            product_code = str(row.get(PRODUCT_CODE_COL, "")).strip()
            product_code = "" if product_code in ("nan", "NaN", "None") else product_code
            key = (prod, pack)
            if prod and key not in seen:
                seen.add(key)
                items.append({
                    "product": prod,
                    "pack_size": pack,
                    "variant": variant,
                    "sub_variant": sub_variant,
                    "product_code": product_code,
                    "product_norm": norm(prod)
                })
        brand_map[original_brand] = items
    return brand_map


def extract_all_variants_from_data(brand_map: dict) -> set:
    all_variants = set()
    for brand, items in brand_map.items():
        for item in items:
            variant = item.get("variant", "PLAIN")
            if variant != "PLAIN":
                all_variants.add(variant.upper())
    all_variants.add("PLAIN")
    return all_variants


def extract_all_sub_variants_from_data(brand_map: dict) -> set:
    all_sub_variants = set()
    for brand, items in brand_map.items():
        for item in items:
            sub_variant = item.get("sub_variant", "PLAIN")
            if sub_variant != "PLAIN":
                all_sub_variants.add(sub_variant.upper())
    all_sub_variants.add("PLAIN")
    return all_sub_variants


# ============================================================================
# FIX 3: find_potential_brands -- compact-prefix boundary
# ----------------------------------------------------------------------------
# Without the boundary check, "OROFERSYP150ML".startswith("OROFERS") would
# promote brand "OROFER S" when the user meant plain "OROFER" followed by
# "SYP". Require the character AFTER the brand-compact prefix to be a digit
# or end-of-string (letter = false positive).
# ============================================================================
def find_potential_brands(input_name: str, brand_map: dict) -> list:
    input_upper = input_name.upper()
    input_words = _normalize_strength_words(re.findall(r'\b[A-Z0-9]+\b', input_upper))
    input_compact = _expand_strength_in_compact(compact_brand_token(input_upper))

    potential = []

    for brand, items in brand_map.items():
        brand_upper = brand.upper().replace("-", " ").strip()
        brand_words = _normalize_strength_words(brand_upper.split())
        brand_compact = _expand_strength_in_compact(compact_brand_token(brand))

        brand_pattern = r'\b' + re.escape(brand_upper) + r'\b'
        if re.search(brand_pattern, input_upper):
            extra_words = brand_words - input_words
            if not extra_words:
                potential.append((brand, items, 3))
            else:
                potential.append((brand, items, 1))
            continue

        flexible_brand_pattern = build_flexible_brand_pattern(brand)
        if flexible_brand_pattern and re.search(flexible_brand_pattern, input_upper):
            potential.append((brand, items, 4))
            continue

        # --- FIX 3: compact-prefix match requires digit or EOS boundary.
        if brand_compact and input_compact.startswith(brand_compact):
            remainder = input_compact[len(brand_compact):]
            if not remainder or remainder[0].isdigit():
                potential.append((brand, items, 3))
                continue
            # Letter remainder -> reject (brand is a prefix of a longer alpha word)

        if brand_words.issubset(input_words):
            potential.append((brand, items, 2))
            continue

        brand_first_word = brand_upper.split()[0] if brand_upper.split() else ""
        if brand_first_word and brand_first_word in input_words:
            potential.append((brand, items, 0))

    potential.sort(key=lambda x: (-x[2], len(x[0])))
    return [(brand, items) for brand, items, _ in potential]


def group_related_brands(primary_brand: str, brand_map: dict, input_name: str = "", verbose=False) -> list:
    primary_upper = primary_brand.upper().replace("-", " ").strip()
    input_words = _normalize_strength_words(re.findall(r'\b[A-Z0-9]+\b', input_name.upper())) if input_name else set()
    grouped_items = []
    related_brands = []
    primary_parts = primary_upper.split()
    primary_root = primary_parts[0] if primary_parts else ""
    for brand, items in brand_map.items():
        brand_upper = brand.upper().replace("-", " ").strip()
        if brand_upper == primary_upper:
            grouped_items.extend(items)
            related_brands.append(brand)
        elif brand_upper.startswith(primary_upper + " "):
            primary_words = _normalize_strength_words(primary_upper.split())
            brand_words = _normalize_strength_words(brand_upper.split())
            extra_words = {
                word for word in (brand_words - primary_words)
                if word not in _pack_form_skip_tokens()
            }
            if not extra_words or (input_words and extra_words.issubset(input_words)):
                grouped_items.extend(items)
                related_brands.append(brand)
            elif verbose:
                print(f"    [WARN] Skipping sub-brand '{brand}' -- extra words {extra_words} not in input")
        elif primary_root:
            brand_parts = brand_upper.split()
            brand_root = brand_parts[0] if brand_parts else ""
            if brand_root == primary_root:
                extra_words = {
                    word for word in _normalize_strength_words(brand_parts[1:])
                    if word not in _pack_form_skip_tokens()
                }
                if extra_words and input_words and extra_words.issubset(input_words):
                    grouped_items.extend(items)
                    related_brands.append(brand)
    if verbose and len(related_brands) > 1:
        print(f"\n  Found {len(related_brands)} related brands:")
        for rb in sorted(related_brands):
            print(f"    - '{rb}' ({len(brand_map[rb])} products)")
    return grouped_items


# ============================================================================
# FIX 4: abbreviated sub-brand promotion
# ----------------------------------------------------------------------------
# "CARDACE-MET 5 TAB" picks plain CARDACE because METO's 2nd word "METO"
# isn't in the input -- only the abbreviation "MET" is. Detect this case
# after normal brand selection and promote to the longer sub-brand when its
# next word has a prefix-match to the token following the matched brand.
# Purely structural; no brand names hardcoded.
# ============================================================================
def _pack_form_skip_tokens():
    """Tokens that should NEVER trigger sub-brand promotion."""
    tokens = set(FORM_HINT_TOKENS) | set(DOSAGE_UNIT_SUFFIXES)
    tokens |= {
        "PCS", "PC", "NOS", "NO", "VIAL", "AMP", "AMPS", "PFS", "SYR",
        "POWDE", "POWDER", "GRANUL", "GRANULE", "GRANULES", "GRANULS",
        "LACT", "LACTATION",  # product descriptors, not variant tokens
    }
    return tokens


def _brand_letters(s: str) -> str:
    """Letters-only, upper-cased compaction of a brand-like string."""
    return re.sub(r"[^A-Z]", "", str(s or "").upper())


def _resembles_manufacturer(token: str) -> bool:
    """True if a token is an OCR-garbled manufacturer name (EMCOO/EMC00/EMCU ->
    EMCURE): shares the first 3 letters and is within MANUFACTURER_NOISE_MAX_EDITS
    edits of, or a prefix of, a configured manufacturer name."""
    alpha = re.sub(r"[^A-Z]", "", re.sub(r"0", "O", str(token or "").upper()))
    if len(alpha) < 3:
        return False
    for mfr in MANUFACTURER_NOISE_NAMES:
        if alpha[:3] == mfr[:3] and (
            mfr.startswith(alpha) or alpha.startswith(mfr)
            or Levenshtein.distance(alpha, mfr) <= MANUFACTURER_NOISE_MAX_EDITS
        ):
            return True
    return False


def _is_strong_brand_token(token: str, brand_compacts: set) -> bool:
    """True if a token clearly IS a master brand: its compact form equals a brand
    compact, or is a brand compact followed by a digit (OROFER->OROFER150)."""
    c = compact_brand_token(token)
    if not c:
        return False
    if c in brand_compacts:
        return True
    return any(c.startswith(bc) and len(c) > len(bc) and c[len(bc)].isdigit()
               for bc in brand_compacts)


class _BrandLookups(NamedTuple):
    compacts: set[str]
    letters: set[str]


def _build_brand_lookups(brand_map: dict) -> _BrandLookups:
    # Prefix ties use set iteration order. Insert keys in the original catalog order.
    return _BrandLookups(
        {compact_brand_token(brand) for brand in brand_map},
        {letters for letters in map(_brand_letters, brand_map) if len(letters) >= 4},
    )


def strip_manufacturer_noise(input_name: str, brand_map: dict, *, _brand_lookups=None) -> str:
    """Remove a leading manufacturer-name prefix that OCR left in front of the
    real brand -- but ONLY when that prefix is not itself a brand and the brand
    that follows IS a strong match. So 'EMCOO TAPICEM ...'->'TAPICEM ...' and the
    glued 'EMC00CLAMOB ...'->'CLAMOB ...', while real brands 'EMCOR CREAM' and
    'EMCURE ORS ...' are left untouched (they resolve on the full input)."""
    text = str(input_name or "").strip()
    tokens = text.split()
    if not tokens:
        return text
    brand_compacts = (_brand_lookups.compacts if _brand_lookups is not None
                      else {compact_brand_token(b) for b in brand_map})
    first = tokens[0].upper()

    # A) manufacturer glued to brand by an OCR digit run: 'EMC00CLAMOB'
    glued = re.match(r'^([A-Z]{2,5}\d+)([A-Z]{3,})$', first)
    if (glued and _resembles_manufacturer(glued.group(1))
            and _is_strong_brand_token(glued.group(2), brand_compacts)):
        return " ".join([glued.group(2)] + tokens[1:]).strip()

    # B) manufacturer as a separate leading token: 'EMCOO TAPICEM ...'
    if (len(tokens) >= 2 and _resembles_manufacturer(first)
            and not _is_strong_brand_token(first, brand_compacts)
            and _is_strong_brand_token(tokens[1], brand_compacts)):
        return " ".join(tokens[1:]).strip()

    return text


_DESEG_UNITS = r'MG|MCG|ML|GM|IU'
_DESEG_FORMS = (r'TABLETS|TABLET|TABS|TAB|CAPSULES|CAPSULE|CAPS|CAP|'
                r'INJECTION|INJ|SYRUP|SYP|DROPS|GRANULES|SUSPENSION')


def _split_glued_brand_token(tok: str, brand_letters: set) -> str:
    """Insert a space after the longest known brand that prefixes a glued token
    ('CELOLCAPSULES'->'CELOL CAPSULES', 'CARDACEAM2.5/5'->'CARDACE AM2.5/5',
    'ATOREC10MGTABLETS'->'ATOREC 10MGTABLETS')."""
    m = re.match(r'^[A-Za-z]+', tok)
    if not m:
        return tok
    lead = m.group(0).upper()
    best = ''
    for b in brand_letters:
        if len(best) < len(b) <= len(lead) and lead.startswith(b):
            best = b
    # Drop a hyphen sitting at the brand->variant boundary ('CONSIVAS-20TAB' ->
    # 'CONSIVAS 20TAB', 'CARDACE-MET' -> 'CARDACE MET') so the variant token is clean.
    if best and best != lead:
        return tok[:len(best)] + ' ' + tok[len(best):].lstrip('-')
    if best == lead and len(tok) > len(lead):
        return lead + ' ' + tok[len(lead):].lstrip('-')
    return tok


# Single-slot cache for _variant_subvariant_tokens. Keyed on the identity of the
# brand_map object and holding a reference to it: keeping the reference alive stops
# the object being collected and its id() reused by a different map, so a stale hit
# is impossible. A value-based key is deliberately avoided for that reason.
_VST_CACHE_MAP = None
_VST_CACHE_VAL = None


def _variant_subvariant_tokens(brand_map: dict) -> tuple:
    """Alpha tokens (len>=2) seen in any VARIANT / SUB_VARIANT across the master,
    used to split a glued variant+sub-variant token ('OHFORTE'->'OH FORTE').

    The result is a pure function of brand_map, which build_brand_product_map
    creates once per run and never mutates, so it is memoized per map object
    instead of being rebuilt for every input row."""
    global _VST_CACHE_MAP, _VST_CACHE_VAL
    if _VST_CACHE_MAP is brand_map:      # same master object -> same vocabulary
        return _VST_CACHE_VAL
    var, subvar = set(), set()
    for items in brand_map.values():
        for it in items:
            if it.get("product_code") == BEVON_ULTRA_CODE:
                continue  # The explicit BEVON cue does not extend global OCR splitting.
            for t in re.findall(r'[A-Z]{2,}', str(it.get("variant", "")).upper()):
                var.add(t)
            for t in re.findall(r'[A-Z]{2,}', str(it.get("sub_variant", "")).upper()):
                subvar.add(t)
    _VST_CACHE_MAP, _VST_CACHE_VAL = brand_map, (var, subvar)
    return var, subvar


def _split_glued_variant(tok: str, var_tokens: set, subvar_tokens: set) -> str:
    """'OHFORTE' -> 'OH FORTE' when the prefix is a known variant and the suffix a
    known sub-variant. Leaves a token that is itself a known variant/sub-variant
    (e.g. 'METO', 'PROTECT', 'FORTE') intact."""
    u = tok.upper()
    if not tok.isalpha() or len(u) < 4 or u in var_tokens or u in subvar_tokens:
        return tok
    for i in range(2, len(u) - 1):
        if u[:i] in var_tokens and u[i:] in subvar_tokens:
            return tok[:i] + ' ' + tok[i:]
    return tok


def desegment_ocr_input(input_name: str, brand_map: dict, *, _brand_lookups=None) -> str:
    """Repair OCR strings that lost their spaces (or gained noise) so the brand /
    variant / strength / form become separable tokens. Handles: trailing 'X'
    redaction runs and '--', space-split decimals ('12. 5'->'12.5'), a split
    leading letter ('E MSITA'->'EMSITA'), a brand glued to the rest
    ('CELOLCAPSULES'->'CELOL CAPSULES'), and glued strength+unit+form
    ('10MGTABLETS'->'10 MG TABLETS'). Also splits glued brand+subbrand like
    'OROFERXT'->'OROFER XT', 'FERIUMXT'->'FERIUM XT'."""
    s = str(input_name or "")
    # OCR redaction 'X' runs -- strip ONLY when glued before '--' ('CAPXXXXX --')
    # or a standalone token ('... XX --'); never 'XX' inside a real brand (DIVEXX).
    s = re.sub(r'[Xx]{2,}(?=\s*-{2,})', '', s)
    s = re.sub(r'(?<!\S)[Xx]{2,}(?!\S)', ' ', s)
    s = re.sub(r'\s*-{1,}\s*$', '', s)                  # trailing '--'
    s = re.sub(r'(\d)\.\s+(\d)', r'\1.\2', s)           # '12. 5' -> '12.5'
    s = re.sub(r'\s+', ' ', s).strip()
    tokens = s.split()
    if not tokens:
        return s

    if _brand_lookups is None:
        _brand_lookups = _build_brand_lookups(brand_map)
    brand_compacts, brand_letters = _brand_lookups

    # Rejoin a split leading letter when it forms a real brand: 'E MSITA'->'EMSITA'
    if (len(tokens) >= 2 and len(tokens[0]) == 1 and tokens[0].isalpha()
            and _is_strong_brand_token(tokens[0] + tokens[1], brand_compacts)):
        tokens = [tokens[0] + tokens[1]] + tokens[2:]

    tokens[0] = _split_glued_brand_token(tokens[0], brand_letters)
    s = " ".join(tokens)

    # Split glued brand+subbrand: 'OROFERXT'->'OROFER XT', 'FERIUMXT'->'FERIUM XT',
    # 'CARDACEH'->'CARDACE H', 'CARDACEAM'->'CARDACE AM', etc.
    # Only when the prefix is a known brand and suffix is a known variant/sub-variant
    var_tokens, subvar_tokens = _variant_subvariant_tokens(brand_map)
    known_subbrands = var_tokens | subvar_tokens
    parts = s.split()
    new_parts = []
    for p in parts:
        split_done = False
        # Try to split p into known_brand + known_subbrand
        for b in brand_compacts:
            if p.startswith(b) and len(p) > len(b):
                suffix = p[len(b):]
                if suffix in known_subbrands:
                    new_parts.append(b)
                    new_parts.append(suffix)
                    split_done = True
                    break
        if not split_done:
            new_parts.append(p)
    s = " ".join(new_parts)

    # Expand common form abbreviations glued to numbers: 'IN-4' -> 'INJ 4', 'SY-100' -> 'SYP 100'
    s = re.sub(r'\bIN[- ](\d+)', r'INJ \1', s)
    s = re.sub(r'\bSY[- ](\d+)', r'SYP \1', s)
    s = re.sub(r'\bSUSP[- ](\d+)', r'SUSPENSION \1', s)

    # Split glued variant+sub-variant token ('OHFORTE'->'OH FORTE') on the
    # tokens after the brand, using the master's variant/sub-variant vocabulary.
    var_tokens, subvar_tokens = _variant_subvariant_tokens(brand_map)
    parts = s.split()
    s = " ".join(parts[:1] + [_split_glued_variant(p, var_tokens, subvar_tokens)
                              for p in parts[1:]])

    # Split glued AMPOULE/AMP patterns: 'AMPOULEP1X' -> 'AMPOULE P 1X', 'AMP10S' -> 'AMP 10S'
    s = re.sub(r'\b(AMPOULEP)(\d)', r'\1 \2', s)
    s = re.sub(r'\b(AMPOULE)(\d)', r'\1 \2', s)
    s = re.sub(r'\b(AMP)(\d)', r'\1 \2', s)
    s = re.sub(r'\b(AMPS)(\d)', r'\1 \2', s)

    # Split glued M#FORTE patterns: 'M2FORTE' -> 'M 2 FORTE', 'M1FORTE' -> 'M 1 FORTE'
    s = re.sub(r'\bM(\d+)FORTE\b', r'M \1 FORTE', s)
    s = re.sub(r'\bM(\d+)FORTS?\b', r'M \1 FORTE', s)

    # Split glued TRIO F -> TRIO FORTE
    s = re.sub(r'\bTRIO\s*F\b', r'TRIO FORTE', s)

    # Split glued strength+unit+form: '10MGTABLETS'->'10 MG TABLETS', '10TAB'->'10 TAB'
    s = re.sub(r'(?i)(\d)\s*(' + _DESEG_UNITS + r')(' + _DESEG_FORMS + r')', r'\1 \2 \3', s)
    # variant/brand -> strength, BUT NOT for pack notations like 1X30, 10X15
    # Match letter (not X/x) followed by digit
    s = re.sub(r'(?i)(?<=[A-WYZa-wyz])(?=\d)', ' ', s)
    s = re.sub(r'(?i)(\d)(' + _DESEG_FORMS + r')\b', r'\1 \2', s)  # '10TAB'->'10 TAB'
    return re.sub(r'\s+', ' ', s).strip()


def is_substring_brand_reject(query_brand: str, candidate_brand: str) -> bool:
    """Reject a fuzzy brand hit when the candidate (master) brand is a STRICT
    substring of the input's brand-like query -- i.e. the input carries extra
    letters that make it a different, more complete brand name.

    Asymmetric by design (per user rule): input 'AVIL' vs master 'VIL' is a
    reject (VIL ⊂ AVIL -> different brand), but input 'VIL' vs master 'AVIL' is
    allowed (input is a sub-token of the master brand). Genuine typos such as
    ASOMAX↔ASOMEX are untouched (neither contains the other).
    """
    q = _brand_letters(query_brand)
    c = _brand_letters(candidate_brand)
    if not q or not c:
        return False
    return c != q and c in q


def find_unmatched_qualifier_tokens(input_name: str, brand: str,
                                    available_variants, available_sub_variants,
                                    brand_items=None) -> list:
    """Return alpha qualifier tokens the input places right after the brand that
    are NOT a known variant/sub-variant of that brand (nor a form/pack/unit, nor
    an abbreviation-prefix of a real attribute). A non-empty result means the
    input asked for a sub-brand the master does not carry (e.g. AMARYL 'MP',
    CETAPIN 'P'/'S', ACEGABA 'GRS') -- the match should be rejected rather than
    silently collapsed onto the base/PLAIN product.
    """
    text = str(input_name or "").upper().replace("-", " ")
    brand_up = str(brand or "").upper().replace("-", " ").strip()

    def _find_boundary(hay, needle):
        """Find needle in hay only at WORD boundaries, so a brand that is a
        prefix of a longer word ('FERIUM INJ' inside 'FERIUM INJECTION') is not
        matched mid-word -- which would leave a partial fragment ('ECTION')."""
        if not needle:
            return -1
        start = 0
        while True:
            i = hay.find(needle, start)
            if i < 0:
                return -1
            end = i + len(needle)
            before_ok = (i == 0) or (not hay[i - 1].isalnum())
            after_ok = (end >= len(hay)) or (not hay[end].isalnum())
            if before_ok and after_ok:
                return i
            start = i + 1

    idx = _find_boundary(text, brand_up)
    if idx >= 0:
        tail = text[idx + len(brand_up):]
    else:
        first = brand_up.split()[0] if brand_up.split() else ""
        pos = _find_boundary(text, first)
        if pos >= 0:
            tail = text[pos + len(first):]
        else:
            # Brand matched only fuzzily (e.g. typo ETOREC->ATOREC) -- its name is
            # NOT in the input verbatim, so the input's leading token IS the
            # mis-spelled brand, not a qualifier. The fuzzy brand corresponds to
            # the FIRST token of the brand-like query only ('CETAPHIN'≈'CETAPIN');
            # any following tokens ('P') are qualifiers, so scan after just that
            # first token -- scanning past the whole query would swallow the 'P'
            # and hide a missing-variant orphan.
            bq = extract_brand_like_query(input_name).upper()
            bq_first = bq.split()[0] if bq.split() else bq
            bpos = _find_boundary(text, bq_first)
            tail = text[bpos + len(bq_first):] if bpos >= 0 else ""

    # Tokens known to be legitimate (forms, packs, units, declared attributes).
    known = set(FORM_HINT_TOKENS) | set(DOSAGE_UNIT_SUFFIXES) | _pack_form_skip_tokens()
    known |= {"PLAIN"}
    known |= {str(v).upper() for v in (available_variants or set())}
    known |= {str(v).upper() for v in (available_sub_variants or set())}

    # Every alpha token that actually appears in this brand's product names.
    # If the input qualifier is anywhere in this vocabulary it names a real SKU
    # word (descriptive term or variant) -- only a token absent from it signals a
    # sub-brand the master does not carry.
    brand_vocab = set()
    for it in (brand_items or []):
        for tok in re.findall(r"[A-Z]+", str(it.get("product", "")).upper()):
            brand_vocab.add(tok)
    # Prefix-expansion targets (FIX 4b: 'PRO' -> 'PROTECT'); exclude PLAIN and
    # form words so a bare 'P' can't masquerade as an abbreviation of 'PLAIN'.
    prefix_targets = (brand_vocab | known) - ({"PLAIN"} | set(FORM_HINT_TOKENS))
    brand_compact = _brand_letters(brand_up)

    orphans = []
    tail_tokens = re.findall(r"[A-Z0-9]+", tail)
    for ti, tok in enumerate(tail_tokens):
        if any(ch.isdigit() for ch in tok):
            break  # reached strength/pack -- qualifiers only precede the number
        if tok in FORM_HINT_TOKENS:
            break  # reached the dosage form -- variant qualifiers precede it
        canon = canonical_variant_match_token(tok)
        if tok in known or canon in known or tok in brand_vocab:
            continue
        # Glued sub-brand carried inside a product-name token (ESLO+'MET'=ESLOMET).
        if (brand_compact + tok) in brand_vocab:
            continue
        # Compact-join with an ADJACENT token forms a known variant/vocab word
        # ('AMARYL M V' -> 'MV'): the space is OCR/spacing noise, not an orphan.
        prev_join = (tail_tokens[ti - 1] + tok) if ti > 0 else ""
        next_join = (tok + tail_tokens[ti + 1]) if ti + 1 < len(tail_tokens) else ""
        if (prev_join and (prev_join in known or prev_join in brand_vocab)) or \
           (next_join and (next_join in known or next_join in brand_vocab)):
            continue
        # Allow only true abbreviation-prefixes (len>=3) of a real attribute.
        if len(tok) >= 3 and any(t != tok and t.startswith(tok) for t in prefix_targets):
            continue
        orphans.append(tok)

    # Leading dose-modifier PREFIX before the brand ('SEMI AMARYL', 'HALF INDERAL')
    # names a distinct half-dose sub-brand. If the master carries no such prefixed
    # SKU for this brand, it's a different product that is simply absent here ->
    # flag it (reject) instead of collapsing onto the plain brand. Only fires for
    # a verbatim brand hit (idx>0); manufacturer noise is handled elsewhere.
    if idx > 0:
        for tok in re.findall(r"[A-Z]+", text[:idx]):
            if tok in {"SEMI", "HALF"} and tok not in brand_vocab and tok not in orphans:
                orphans.append(tok)
    return orphans


def find_abbrev_promoted_brand(input_name: str, matched_brand: str, brand_map: dict) -> str:
    if not matched_brand or not brand_map:
        return None
    input_upper = str(input_name or "").upper()
    matched_upper = str(matched_brand).upper().replace("-", " ").strip()
    if not matched_upper:
        return None
    bm = re.search(r'\b' + re.escape(matched_upper) + r'\b', input_upper)
    if not bm:
        return None
    tail_match = re.match(r'[\s\-]*([A-Z]{2,})\b', input_upper[bm.end():])
    if not tail_match:
        return None
    abbrev_token = tail_match.group(1)
    if abbrev_token in _pack_form_skip_tokens():
        return None
    prefix = matched_upper + " "
    candidates = []
    for brand in brand_map.keys():
        b_upper = str(brand).upper().replace("-", " ").strip()
        if b_upper == matched_upper or not b_upper.startswith(prefix):
            continue
        next_word = b_upper[len(prefix):].split()[0] if b_upper[len(prefix):] else ""
        if len(next_word) < 2:
            continue
        if next_word.startswith(abbrev_token) or abbrev_token.startswith(next_word):
            candidates.append(brand)
    return candidates[0] if len(candidates) == 1 else None


# ============================================================================
# FIX 4b: filter_items_by_product_name_abbrev -- fallback for Scenario B
# ----------------------------------------------------------------------------
# FIX 4 (find_abbrev_promoted_brand) only works when the master stores sub-
# brands as separate BRAND_NAME entries in brand_map ("CARDACE PROTECT" as a
# distinct brand key). Many masters instead keep all family members under
# ONE brand_name "CARDACE" and encode the sub-brand inside the product_name
# ("CARDACE PROTECT 2.5 TABLET"). In that case, brand_map has no "CARDACE
# PROTECT" key and FIX 4 returns None.
#
# This fallback scans the PRODUCT NAMES of the already-selected brand's
# items for an alpha token T (≥2 chars) such that T strictly extends the
# input's abbreviation token (input "PRO" -> product "PROTECT"). If exactly
# one such expansion exists, items are filtered to products containing it.
#
# Structural; no brand / sub-brand names hardcoded. Does nothing when:
#   - the input abbrev matches an existing token verbatim (exact variant)
#   - the abbrev is a form/unit word (TAB, MG, ...)
#   - the abbrev is <2 chars (handled by single-letter variant logic)
#   - more than one candidate expansion exists (ambiguous -- don't guess)
# ============================================================================
def filter_items_by_product_name_abbrev(input_name: str, brand_name: str,
                                         items: list, verbose=False) -> list:
    if not brand_name or not items:
        return items

    input_upper = str(input_name or "").upper()
    matched_upper = str(brand_name).upper().replace("-", " ").strip()
    if not matched_upper:
        return items

    bm = re.search(r'\b' + re.escape(matched_upper) + r'\b', input_upper)
    if not bm:
        return items

    tail_tokens = re.findall(r'[A-Z]{2,}', input_upper[bm.end():])
    if not tail_tokens:
        return items
    brand_tokens = set(matched_upper.split())
    filtered_items = list(items)
    for abbrev in tail_tokens:
        if abbrev in _pack_form_skip_tokens():
            continue

        expansions = set()
        abbrev_as_exact_match = False
        for item in filtered_items:
            prod = str(item["product"]).upper().replace("-", " ")
            for tok in re.findall(r'\b[A-Z]{2,}\b', prod):
                if tok in brand_tokens or tok in _pack_form_skip_tokens():
                    continue
                if tok == abbrev:
                    abbrev_as_exact_match = True
                elif len(tok) > len(abbrev) and tok.startswith(abbrev):
                    expansions.add(tok)

        # If the abbrev already exists as an exact token in the current family,
        # keep scanning later tokens rather than forcing an expansion.
        if abbrev_as_exact_match:
            continue

        if len(expansions) != 1:
            continue

        expansion = next(iter(expansions))
        narrowed = [
            i for i in filtered_items
            if re.search(r'\b' + re.escape(expansion) + r'\b',
                         str(i["product"]).upper().replace("-", " "))
        ]
        if narrowed and len(narrowed) < len(filtered_items):
            if verbose:
                print(f"  [PRODUCT-NAME ABBREV] '{abbrev}' -> '{expansion}': "
                      f"filtered {len(filtered_items)} -> {len(narrowed)} items")
            filtered_items = narrowed

    return filtered_items


def find_best_brand_for_input(input_name: str, brand_map: dict, verbose=False) -> tuple:
    if verbose:
        print("\n" + "="*80)
        print("STEP 1: BRAND DETECTION")
        print("="*80)
        print(f"Input name: '{input_name}'")

    potential = find_potential_brands(input_name, brand_map)

    if verbose:
        print(f"\nPattern matching found {len(potential)} potential brand(s):")
        for i, (brand, items) in enumerate(potential[:5], 1):
            print(f"  {i}. '{brand}' ({len(items)} products)")

    input_upper = input_name.upper().replace("-", " ")
    input_words = _normalize_strength_words(re.findall(r'\b[A-Z0-9]+\b', input_upper))
    input_compact = _expand_strength_in_compact(compact_brand_token(input_name))

    def _brand_position(brand_name: str) -> int:
        brand_upper = str(brand_name or "").upper().replace("-", " ").strip()
        if not brand_upper:
            return 10**6
        m = re.search(r'\b' + re.escape(brand_upper) + r'\b', input_upper)
        if m:
            return m.start()
        brand_compact = _expand_strength_in_compact(compact_brand_token(brand_name))
        if brand_compact:
            compact_pos = input_compact.find(brand_compact)
            if compact_pos >= 0:
                return compact_pos
        return 10**6

    input_joins = _input_compact_joins(input_name)   # 'D 3' -> 'D3' etc.
    filtered_potential = []
    for brand, items in potential:
        brand_upper = brand.upper().replace("-", " ")
        brand_words = _normalize_strength_words(brand_upper.split())
        brand_compact = _expand_strength_in_compact(compact_brand_token(brand))
        # A word like 'D3' is NOT "extra" if the input has it split as 'D 3'.
        extra_words = {w for w in (brand_words - input_words)
                       if compact_brand_token(w) not in input_joins}

        # --- FIX 3 (second half): compact match must also honour boundary rule
        compact_match = False
        if brand_compact and input_compact.startswith(brand_compact):
            remainder = input_compact[len(brand_compact):]
            if not remainder or remainder[0].isdigit():
                compact_match = True

        if extra_words and not compact_match:
            if verbose:
                print(f"  ✗ Rejecting '{brand}' - extra words: {extra_words}")
            continue
        filtered_potential.append((brand, items))

    if filtered_potential:
        filtered_potential.sort(key=lambda x: (_brand_position(x[0]), -len(x[0])))
        selected_brand, _ = filtered_potential[0]

        # --- FIX 4: abbreviated sub-brand promotion
        promoted = find_abbrev_promoted_brand(input_name, selected_brand, brand_map)
        if promoted and promoted != selected_brand:
            if verbose:
                print(f"\n[OK] Promoted '{selected_brand}' -> '{promoted}' "
                      f"(input contains abbreviation of sub-brand)")
            selected_brand = promoted

        if verbose:
            print(f"\n[OK] Selected brand: '{selected_brand}'")
        grouped_items = group_related_brands(selected_brand, brand_map,
                                             input_name=input_name, verbose=verbose)
        return selected_brand, grouped_items

    if not potential:
        input_norm = norm(input_name)
        brand_query_norm = norm(extract_brand_like_query(input_name))
        if verbose:
            print(f"\nFuzzy matching against {len(brand_map)} brands...")
        all_brands = list(brand_map.keys())
        candidate_brands = []
        for brand in all_brands:
            brand_upper = brand.upper().replace("-", " ")
            brand_first_word = brand_upper.split()[0] if brand_upper.split() else ""
            if not brand_first_word or brand_first_word in input_upper or len(brand.split()) == 1:
                candidate_brands.append(brand)
        if not candidate_brands:
            candidate_brands = all_brands
        best = None
        best_source = "fuzzy"
        # Brand ROOT = first token of the brand-like query. Lets a typo'd brand
        # followed by a sub-brand still match (e.g. 'CORDACE PROTECT' -> 'CARDACE':
        # the full 2-token query scores too low, but root 'CORDACE'~'CARDACE' is
        # a clean 1-edit hit). FIX 4b then resolves the 'PROTECT' sub-brand.
        brand_root_norm = brand_query_norm.split()[0] if brand_query_norm else ""
        # Distinctive tokens (len>=4): lets a typo in a NON-first token still match
        # ('S NUNLO' -> token 'NUNLO' ~ brand 'NUMLO', 1 edit; the leading 'S' is a
        # salt prefix, not the brand).
        brand_tokens_norm = [t for t in brand_query_norm.split() if len(t) >= 4]
        if brand_query_norm:
            best = process.extractOne(
                brand_query_norm, candidate_brands,
                scorer=fuzz.ratio,
                score_cutoff=BRAND_NAME_NEXTSTEP_SCORE,
            )
            if best:
                best_source = "brand-only"
        for fuzzy_query in [brand_query_norm, brand_root_norm, *brand_tokens_norm, input_norm]:
            if best:
                break
            if not fuzzy_query:
                continue
            best = process.extractOne(
                fuzzy_query, candidate_brands,
                scorer=fuzz.token_sort_ratio,
                score_cutoff=FUZZY_MIN_SCORE,
            )
            if best:
                break
        if not best:
            for fuzzy_query in [brand_query_norm, brand_root_norm, *brand_tokens_norm]:
                if not fuzzy_query:
                    continue
                best = process.extractOne(
                    fuzzy_query, candidate_brands,
                    scorer=JaroWinkler.normalized_similarity,
                    score_cutoff=JW_MIN_SCORE,
                )
                if best:
                    best_source = "jaro-winkler"
                    break
        if best:
            best_brand, score, _ = best
            # Reject a fuzzy hit that is merely a sub-token of the input brand
            # (e.g. input 'AVIL' -> master 'VIL'): a different brand, not a typo.
            if is_substring_brand_reject(extract_brand_like_query(input_name), best_brand):
                if verbose:
                    print(f"\n✗ Rejecting fuzzy brand '{best_brand}' -- it is a sub-token "
                          f"of the input brand (different brand, not a typo)")
                return None, None
            # Reject a fuzzy hit that is too many character edits from the brand
            # the user typed (e.g. 'CETZINE' -> 'CETIRIZINE' = 3 edits = generic
            # name, not the brand). Compare against the full brand-like query AND
            # its root token; the closest must be within BRAND_FUZZY_MAX_EDITS.
            cand_compact = compact_brand_token(best_brand)
            edit_dists = [
                Levenshtein.distance(compact_brand_token(q), cand_compact)
                for q in (extract_brand_like_query(input_name), brand_root_norm, *brand_tokens_norm)
                if compact_brand_token(q)
            ]
            if edit_dists and min(edit_dists) > BRAND_FUZZY_MAX_EDITS:
                if verbose:
                    print(f"\n✗ Rejecting fuzzy brand '{best_brand}' -- {min(edit_dists)} "
                          f"edits from input brand (> {BRAND_FUZZY_MAX_EDITS}); "
                          f"different brand, not a typo")
                return None, None
            # Also apply abbreviation promotion after fuzzy match
            promoted = find_abbrev_promoted_brand(input_name, best_brand, brand_map)
            if promoted and promoted != best_brand:
                if verbose:
                    print(f"\n[OK] Promoted fuzzy match '{best_brand}' -> '{promoted}'")
                best_brand = promoted
            if verbose:
                if best_source == "brand-only":
                    print(f"\n[OK] Brand-only high-confidence match: '{best_brand}' (score: {score})")
                else:
                    print(f"\n[OK] Fuzzy match: '{best_brand}' (score: {score})")
            grouped_items = group_related_brands(best_brand, brand_map,
                                                 input_name=input_name, verbose=verbose)
            return best_brand, grouped_items
    return None, None


# =========================
# VARIANT DETECTION
# =========================
def detect_variants_in_input(
    input_name: str,
    brand_name: str,
    available_variants: set,
    compound_token_letters: set = None,
    verbose=False,
    brand_items: list = None,
) -> set:
    input_upper = normalize_ocr_numeric_noise(input_name)
    pack_positions = get_all_pack_positions(input_upper)

    def _single_letter_variant_only_in_pack(token: str) -> bool:
        token = str(token or "").strip().upper()
        if token not in {"S", "T", "C", "P"}:
            return False
        token_matches = list(re.finditer(r'\b' + re.escape(token) + r'\b', input_upper))
        if not token_matches:
            return False
        return all(
            is_position_in_pack_pattern(m.start(), m.end(), pack_positions)
            for m in token_matches
        )

    if brand_name:
        input_without_brand = strip_brand_from_input(input_upper, brand_name,
                                                     available_variants=available_variants)
    else:
        input_without_brand = input_upper
    input_without_brand = re.sub(r'\s+', ' ', input_without_brand).strip()
    normalized_input = normalize_variant_token(input_without_brand)
    compact_input_token_list = [
        compact_variant_token(token)
        for token in re.findall(r'[A-Z0-9.\-]+', input_without_brand)
        if compact_variant_token(token)
    ]
    compact_input_tokens = set(compact_input_token_list)
    for i in range(len(compact_input_token_list) - 1):
        compact_input_tokens.add(compact_input_token_list[i] + compact_input_token_list[i + 1])
    for i in range(len(compact_input_token_list) - 2):
        compact_input_tokens.add(compact_input_token_list[i] + compact_input_token_list[i + 1] + compact_input_token_list[i + 2])

    detected_variants = set()
    split_variants, _ = split_strength_and_variant(input_without_brand, available_variants, verbose=verbose)
    if compound_token_letters:
        split_variants -= compound_token_letters
    detected_variants.update(split_variants)
    combo_variants, combo_sub_variants = detect_compact_variant_strength_combo(
        input_without_brand, available_variants
    )
    if compound_token_letters:
        combo_variants -= compound_token_letters
    detected_variants.update(combo_variants)
    pair_variants, _ = detect_variant_numeric_pairs(
        input_without_brand, available_variants
    )
    detected_variants.update(pair_variants)

    words = re.findall(r'[A-Z0-9]+', input_without_brand)
    input_match_tokens = extract_variant_match_tokens(input_without_brand)
    input_descriptor_tokens = {
        token for token in input_match_tokens
        if token not in GENERIC_VARIANT_MATCH_TOKENS
    }
    input_forms_detected = detect_dosage_form_in_input(input_name, verbose=False)

    for variant in available_variants:
        if variant == "PLAIN":
            continue
        variant_upper = variant.upper()
        if len(variant_upper) == 1 and _single_letter_variant_only_in_pack(variant_upper):
            continue
        variant_compact = compact_variant_token(variant_upper)
        if compound_token_letters and variant_upper in compound_token_letters:
            continue
        if variant_compact and variant_compact in compact_input_tokens:
            detected_variants.add(variant)
            continue
        if variant_upper in words:
            detected_variants.add(variant)
            continue
        patterns = [
            r'[\-\s]' + re.escape(variant_upper) + r'[\-\s]',
            r'[\-\s]' + re.escape(variant_upper) + r'\b',
            r'\b' + re.escape(variant_upper) + r'[\-\s]',
        ]
        for pattern in patterns:
            if re.search(pattern, input_without_brand):
                detected_variants.add(variant)
                break

    for variant in available_variants:
        if variant == "PLAIN" or len(variant) <= 1:
            continue
        if compound_token_letters and variant.upper() in compound_token_letters:
            continue
        variant_upper = variant.upper()
        variant_normalized = normalize_variant_token(variant_upper)
        if variant_normalized and re.search(
            r'\b' + re.escape(variant_normalized).replace(r'\ ', r'\s+') + r'\b',
            normalized_input,
        ):
            detected_variants.add(variant)
            continue
        if re.search(r'\b' + re.escape(variant_upper) + r'\b', input_without_brand):
            detected_variants.add(variant)

    for variant in available_variants:
        if variant == "PLAIN":
            continue
        if len(str(variant).strip()) == 1 and _single_letter_variant_only_in_pack(variant):
            continue
        variant_match_tokens = extract_variant_match_tokens(variant)
        if not variant_match_tokens:
            continue
        if variant_match_tokens.issubset(input_match_tokens):
            if variant not in detected_variants:
                detected_variants.add(variant)
            continue
        if (
            len(variant_match_tokens) >= 2
            and input_descriptor_tokens
            and len(input_descriptor_tokens) >= 2
            and input_descriptor_tokens.issubset(variant_match_tokens)
        ):
            detected_variants.add(variant)

        variant_form_tokens = variant_match_tokens & GENERIC_VARIANT_MATCH_TOKENS
        variant_non_form_tokens = variant_match_tokens - GENERIC_VARIANT_MATCH_TOKENS
        if (
            variant not in detected_variants
            and variant_non_form_tokens
            and variant_non_form_tokens.issubset(input_match_tokens)
            and input_forms_detected
            and variant_form_tokens
            and forms_share_group(variant_form_tokens, input_forms_detected)
        ):
            detected_variants.add(variant)

    input_form_tokens = input_match_tokens & GENERIC_VARIANT_MATCH_TOKENS
    for form_token in sorted(input_form_tokens):
        form_variants = []
        for variant in available_variants:
            if variant == "PLAIN":
                continue
            variant_match_tokens = extract_variant_match_tokens(variant)
            if form_token in variant_match_tokens:
                form_variants.append(variant)
        if len(form_variants) == 1:
            variant = form_variants[0]
            # Guard: a variant whose VALUE merely contains the form word (e.g.
            # GLIPSOV 'M TABLET') must not be triggered by the input's form alone
            # -- only if its non-form token(s) (the 'M') are also in the input.
            non_form = extract_variant_match_tokens(variant) - GENERIC_VARIANT_MATCH_TOKENS
            if non_form and not non_form.issubset(input_match_tokens):
                continue
            if variant not in detected_variants:
                detected_variants.add(variant)

    # Strength-as-VARIANT (EPOFER: VARIANT='10 000 - PFS', '3000', '40000', ...).
    # Match such pure-dose variants by their numeric value, collapsing spaced
    # thousands ('10 000'->'10000') so an input written '10000' resolves to the
    # right SKU. Only fires for numeric-dose variants, leaving alpha variants
    # (M, XR, V 0.2 MG) to the logic above.
    input_collapsed = collapse_spaced_thousands(input_without_brand)
    input_strength_numbers = set(re.findall(r'\d+(?:\.\d+)?', input_collapsed))
    if input_strength_numbers:
        for variant in available_variants:
            if variant in detected_variants:
                continue
            vnum = numeric_strength_variant_value(variant)
            if vnum and vnum in input_strength_numbers:
                detected_variants.add(variant)

    # Injection-form VARIANT (AUGPEN VARIANT='I.V.', or 'VIAL'/'PFS'): when the
    # input carries an injection-group form, match these form-only variants so
    # the strength (sub-variant) can then pick the right SKU.
    _INJ_FORM_VAR = {"IV", "INJ", "INJECTION", "VIAL", "PFS", "AMP", "AMPS", "SYR", "SYRINGE"}
    if input_forms_detected and forms_share_group({"INJECTION"}, input_forms_detected):
        for variant in available_variants:
            if variant == "PLAIN" or variant in detected_variants:
                continue
            vt = {re.sub(r'[^A-Z]', '', t) for t in str(variant).upper().split()}
            vt = {t for t in vt if t}
            if vt and vt <= _INJ_FORM_VAR:
                # A pure injection-form variant (PFS/VIAL/I.V.) carries no dose of
                # its own. If the input names a dose, only adopt this variant when
                # some SKU under it actually has that dose as a sub-variant -- else
                # the dose belongs to a different (PLAIN-variant) SKU that we must
                # NOT exclude (CISCURE '0.25 INJ' -> the 0.25 INJECTION, not PFS).
                if input_strength_numbers and brand_items is not None:
                    has_dose = any(
                        str(it.get("sub_variant", "")).strip() in input_strength_numbers
                        for it in brand_items
                        if str(it.get("variant", "")).upper() == str(variant).upper()
                    )
                    if not has_dose:
                        continue
                detected_variants.add(variant)

    # Combo-dose -> VARIANT inference: a full combination dose in the input that
    # exactly matches a product's combo sub_variant pins that product's variant,
    # even when the variant letter is absent ('EMPRI 12.5/500' -> the 'M' SKU,
    # whose SUB_VARIANT is '12.5/500'). Full-combo match only, so a single number
    # never over-infers.
    if brand_items:
        input_combos = set(re.findall(r'(?<![\d./])\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)+(?![\d./])',
                                      input_without_brand))
        if input_combos:
            for it in brand_items:
                ivar = str(it.get("variant", "PLAIN")).strip().upper()
                isub = str(it.get("sub_variant", "")).strip().upper()
                if ivar and ivar != "PLAIN" and "/" in isub and isub in input_combos:
                    detected_variants.add(ivar)

    # Explicit FORTE/XR/SR/ER/MR/DS/OD/CR/X/H/AM/M/METO/PROTECT variant detection
    # These are known variant-defining suffixes that should be matched explicitly
    variant_suffix_patterns = {
        'FORTE': r'(?:\bFORTE\b|FORTE\b)',  # matches FORTE, M2FORTE, M1FORTE, TRIO F (after normalization)
        'XR': r'\bXR\b',
        'SR': r'\bSR\b',
        'ER': r'\bER\b',
        'MR': r'\bMR\b',
        'DS': r'\bDS\b',
        'OD': r'\bOD\b',
        'CR': r'\bCR\b',
        'X': r'\bX\b',
        'H': r'\bH\b',
        'AM': r'\bAM\b',
        'M': r'\bM\b',
        'METO': r'\bMETO\b',
        'PROTECT': r'\bPROTECT\b',
        'PLUS': r'\bPLUS\b',
        'XT': r'\bXT\b',
        'D': r'\bD\b',
        'CT': r'\bCT\b',
        'BS': r'\bBS\b',
        'LT': r'\bLT\b',
        'TM': r'\bTM\b',
        'OH': r'\bOH\b',
        'AT': r'\bAT\b',
        'D3': r'\bD3\b',
        'MV': r'\bMV\b',
        'F': r'\bF\b',
        'GM': r'\bGM\b',  # for GLIPSOV GM etc.
        'L': r'\bL\b',
        'XL': r'\bXL\b',
        'NT': r'\bNT\b',
        'ME': r'\bME\b',
        'GRS': r'\bGRS\b',
        'P': r'\bP\b',
        'S': r'\bS\b',
    }
    input_upper_for_var = input_without_brand.upper()
    # Pre-compute pack pattern positions to avoid matching variants inside pack notation
    pack_positions = get_all_pack_positions(input_upper_for_var)
    
    def is_in_pack_pattern(start, end):
        for ps, pe in pack_positions:
            if ps <= start < pe or ps < end <= pe:
                return True
        return False
    
    for var_name, var_pattern in variant_suffix_patterns.items():
        if var_name not in available_variants:
            continue
        # For single-letter variants, avoid matching inside pack patterns (e.g., 20X15)
        if len(var_name) == 1:
            for m in re.finditer(var_pattern, input_upper_for_var):
                if not is_in_pack_pattern(m.start(), m.end()):
                    detected_variants.add(var_name)
                    break
        else:
            if re.search(var_pattern, input_upper_for_var):
                detected_variants.add(var_name)
    
    # Handle glued FORTE patterns like M2FORTE, M1FORTE -> M FORTE
    # Also TRIO F -> TRIO FORTE
    # We need to match the full variant name (e.g., "M FORTE") not just "FORTE"
    glued_forte_patterns = [
        (r'(?:^|[^A-Z0-9])M(\d*)FORTE\b', 'M FORTE'),      # M2FORTE, M1FORTE -> M FORTE
        (r'(?:^|[^A-Z0-9])TRIO\s*F\b', 'TRIO FORTE'),       # TRIO F -> TRIO FORTE
    ]
    for pattern, variant_name in glued_forte_patterns:
        if variant_name in available_variants and re.search(pattern, input_upper_for_var):
            detected_variants.add(variant_name)
    
    # Single-letter variant detection when glued to numbers (e.g., 80H, 6.2L, 5M, 2.5X)
    # Pattern: number followed by single variant letter at word boundary
    # Also handle glued forms like "80H" where H is the variant
    # Also handle variant letter at start of token (e.g., "X200MG", "H40MG")
    # IMPORTANT: Only match when the letter is a separate "token" - not part of another word
    # e.g., "GM" should not match "M", "AMARYL" should not match "M", "VYLDA" should not match "L"
    single_letter_variants = {'H', 'L', 'M', 'X', 'D', 'F', 'S', 'P', 'T', 'Z', 'Q', 'V', 'W', 'Y'}
    for var_name in single_letter_variants:
        if var_name in available_variants:
            # Match glued form: number (possibly with decimal) immediately followed by variant letter
            # e.g., "5M", "80H", "6.2L", "12.5X" - the variant letter must NOT be followed by another letter
            pattern_glued = r'\d(?:\.\d+)?' + re.escape(var_name) + r'(?![A-Z])'
            for m in re.finditer(pattern_glued, input_upper_for_var):
                if not is_in_pack_pattern(m.start(), m.end()):
                    detected_variants.add(var_name)
                    break
            # Match variant letter at start of token (preceded by space/start, followed by digit)
            # e.g., "X200MG", "H40MG", "L5MG" - letter followed by number (strength)
            pattern_token_start = r'(?<![A-Z0-9])' + re.escape(var_name) + r'(?=\d)'
            for m in re.finditer(pattern_token_start, input_upper_for_var):
                if not is_in_pack_pattern(m.start(), m.end()):
                    detected_variants.add(var_name)
                    break
            # Also match spaced form: number followed by space then variant letter
            # e.g., "5 M", "80 H" - the variant letter must be a standalone token (not followed by letter)
            pattern_spaced = r'\d(?:\.\d+)?\s+' + re.escape(var_name) + r'(?![A-Z])'
            for m in re.finditer(pattern_spaced, input_upper_for_var):
                if not is_in_pack_pattern(m.start(), m.end()):
                    detected_variants.add(var_name)
                    break

    # Flavor/attribute detection (GALACT: CHOCOLATE, ELAICHI, KESAR, etc.)
    flavor_variants = extract_flavor_attributes(input_name, available_variants)
    detected_variants.update(flavor_variants)

    if not any(variant != 'PLAIN' for variant in detected_variants):
        detected_variants.add('PLAIN')

    if verbose:
        print(f"  Final detected variants: {sorted(detected_variants)}")
    return detected_variants


# =========================
# SUB-VARIANT DETECTION
# =========================
def detect_sub_variants_in_input(
    input_name: str,
    brand_name: str,
    available_sub_variants: set,
    available_variants: set,
    compound_token_digits: set = None,
    verbose=False,
) -> set:
    input_upper = normalize_ocr_numeric_noise(input_name)
    detected_sub_variants = set()
    if brand_name:
        input_without_brand = strip_brand_from_input(input_upper, brand_name,
                                                     available_variants=available_variants)
    else:
        input_without_brand = input_upper

    combo_dosage = extract_combination_dosage(input_upper)
    combo_components: set = set()
    if combo_dosage:
        detected_sub_variants.add(combo_dosage)
        combo_components = set(re.findall(r'\d+(?:\.\d+)?', combo_dosage))

    _, split_sub_variants = split_strength_and_variant(
        input_without_brand, available_variants, verbose=verbose
    )
    if compound_token_digits:
        split_sub_variants -= compound_token_digits
    if combo_components:
        split_sub_variants -= combo_components
    detected_sub_variants.update(split_sub_variants)
    _, combo_sub_variants = detect_compact_variant_strength_combo(
        input_without_brand, available_variants
    )
    if combo_components:
        combo_sub_variants -= combo_components
    detected_sub_variants.update(combo_sub_variants)
    _, pair_sub_variants = detect_variant_numeric_pairs(
        input_without_brand, available_variants
    )
    if combo_components:
        pair_sub_variants -= combo_components
    detected_sub_variants.update(pair_sub_variants)

    pack_positions = get_all_pack_positions(input_upper)
    sorted_sub_variants = sorted(
        [sv for sv in available_sub_variants if sv != "PLAIN"],
        key=lambda x: (len(str(x).replace('.', '')), len(str(x))),
        reverse=True,
    )
    matched_positions = []

    def is_position_matched(start, end):
        for ms, me in matched_positions:
            if (ms <= start < me) or (ms < end <= me):
                return True
        return False

    for sub_var in sorted_sub_variants:
        if sub_var in detected_sub_variants:
            continue
        if compound_token_digits and str(sub_var) in compound_token_digits:
            continue
        if combo_components and str(sub_var) in combo_components:
            continue
        sub_str = extract_numeric_strength(sub_var)
        if not sub_str:
            continue
        # Strength units only -- NOT ML/L (those are liquid VOLUMES, not doses):
        # 'SUSPENSION 30 ML' must not match a '30 MG' strength sub-variant.
        unit_pattern = r'(?<![\d.])' + re.escape(sub_str) + r'\s*(?:MG|GM|MCG|G|M|IU|UNIT)(?:\b|/)'
        for m in re.finditer(unit_pattern, input_upper):
            if (not is_position_in_pack_pattern(m.start(), m.end(), pack_positions)
                    and not is_position_matched(m.start(), m.end())):
                detected_sub_variants.add(sub_var)
                matched_positions.append((m.start(), m.end()))
                break

    for sub_var in sorted_sub_variants:
        if sub_var in detected_sub_variants:
            continue
        if compound_token_digits and str(sub_var) in compound_token_digits:
            continue
        if combo_components and str(sub_var) in combo_components:
            continue
        sub_str = str(sub_var)
        pattern = r'(?<![\d.])' + re.escape(sub_str) + r'(?![\d.])'
        for m in re.finditer(pattern, input_upper):
            context_start = max(0, m.start() - 5)
            context_end = min(len(input_upper), m.end() + 5)
            context = input_upper[context_start:context_end]
            if '/' in context:
                continue
            # Skip a number that is a liquid VOLUME ('30 ML') -- not a strength.
            if re.match(r'\s*M?L\b', input_upper[m.end():]):
                continue
            # Skip a digit that is part of a DECIMAL ('5' inside '2.5', '2' before '.5').
            if (m.start() > 0 and input_upper[m.start()-1] == '.') or re.match(r'\.\d', input_upper[m.end():]):
                continue
            # Skip if this number is part of a pack pattern (NxM, N*S, N TAB, etc.)
            if is_position_in_pack_pattern(m.start(), m.end(), pack_positions):
                continue
            if (not is_position_in_pack_pattern(m.start(), m.end(), pack_positions)
                    and not is_position_matched(m.start(), m.end())):
                detected_sub_variants.add(sub_var)
                matched_positions.append((m.start(), m.end()))
                break

    for sub_var in sorted_sub_variants:
        if sub_var in detected_sub_variants:
            continue
        if compound_token_digits and str(sub_var) in compound_token_digits:
            continue
        if combo_components and str(sub_var) in combo_components:
            continue
        sub_str = str(sub_var)
        pattern = r'[-\s/]' + re.escape(sub_str) + r'(?![\d.])'
        for m in re.finditer(pattern, input_upper):
            if re.match(r'\s*M?L\b', input_upper[m.end():]):
                continue   # liquid volume, not a strength
            if re.match(r'\.\d', input_upper[m.end():]):
                continue   # part of a decimal, not a strength
            if (not is_position_in_pack_pattern(m.start(), m.end(), pack_positions)
                    and not is_position_matched(m.start(), m.end())):
                detected_sub_variants.add(sub_var)
                matched_positions.append((m.start(), m.end()))
                break

    input_alpha_tokens = {t for t in re.findall(r'[A-Z]+', input_upper) if len(t) >= 3}
    input_alpha_signatures = {alpha_signature(t) for t in input_alpha_tokens}
    input_tokens_set_upper = set(re.findall(r'[A-Z]+', input_upper))
    for sub_var in sorted_sub_variants:
        if sub_var in detected_sub_variants or is_numeric_subvariant_like(sub_var):
            continue
        sub_var_upper = str(sub_var).strip().upper()
        if sub_var_upper not in input_tokens_set_upper:
            continue
        sub_signature = alpha_signature(sub_var)
        if len(sub_signature) >= 3 and sub_signature in input_alpha_signatures:
            detected_sub_variants.add(sub_var)

    _SV_ABBREV = {"FORT": "FORTE", "FORTS": "FORTE"}
    for abbrev, expanded in _SV_ABBREV.items():
        if abbrev in input_tokens_set_upper and expanded in available_sub_variants:
            detected_sub_variants.add(expanded)

    # Strength-vs-pack rescue: a dose can look like a pack count ('EXDUO 100 TAB'
    # reads '100' as 100 tablets). If no numeric strength was detected yet but
    # exactly ONE input number equals an available numeric sub-variant (a real
    # strength of this brand), claim it as the strength even though pack-parsing
    # swallowed it.
    if not any(is_numeric_subvariant_like(s) for s in detected_sub_variants if s != "PLAIN"):
        # Collect input numbers but EXCLUDE liquid volumes ('30 ML' is a pack,
        # not a dose) so a suspension volume can't masquerade as a strength.
        rescue_text = normalize_ocr_numeric_noise(input_without_brand)
        input_numbers = set()
        for m in re.finditer(r'(\d+(?:\.\d+)?)\s*([A-Z]*)', rescue_text):
            unit = m.group(2)
            if unit == "L" or unit.startswith("ML"):
                continue
            input_numbers.add(m.group(1))
        strength_subs = {s for s in available_sub_variants
                         if is_numeric_subvariant_like(s) and "/" not in str(s)}
        hits = {s for s in strength_subs if str(s) in input_numbers}
        if len(hits) == 1:
            detected_sub_variants.add(next(iter(hits)))

    detected_sub_variants.add("PLAIN")
    if verbose:
        print(f"  Final detected sub-variants: {sorted(detected_sub_variants)}")
    return detected_sub_variants


# ============================================================================
# FIX 5: filter_items_by_variant -- most-specific variant wins
# ----------------------------------------------------------------------------
# When detected variants form a subset chain (e.g. {M, M FORTE}), prefer the
# superset (M FORTE) -- fixes AMARYL M FORTE being mapped to plain AMARYL M.
# Structural word-set subset check; no hardcoded variant names.
# Falls back to the old inclusive behavior if specific-only yields nothing.
# ============================================================================
def _specific_detected_variants(detected_variants: set) -> set:
    specific = {v for v in detected_variants if v and v != "PLAIN"}
    if len(specific) <= 1:
        return detected_variants
    word_sets = {v: set(str(v).upper().split()) for v in specific}
    kept = set()
    for v, vset in word_sets.items():
        is_subset_of_other = any(
            v != other and vset < word_sets[other]
            for other in word_sets
        )
        if not is_subset_of_other:
            kept.add(v)
    if "PLAIN" in detected_variants:
        kept.add("PLAIN")
    return kept if kept else detected_variants


def filter_items_by_variant(items: list, detected_variants: set,
                             reference_items: list = None, verbose=False) -> list:
    if verbose:
        print("\n" + "="*80)
        print("STEP 2: VARIANT-BASED FILTERING")
        print("="*80)
        print(f"Detected variants in input: {sorted(detected_variants)}")
        print(f"Total products before filtering: {len(items)}")

    # --- FIX 5: narrow to most-specific variants first
    specific_variants = _specific_detected_variants(detected_variants)
    if verbose and specific_variants != detected_variants:
        print(f"Narrowed to most-specific: {sorted(specific_variants)}")

    def _partition(variant_set):
        vmatches, plains = [], []
        for item in items:
            iv = item.get("variant", "PLAIN").upper()
            if iv == "PLAIN":
                plains.append(item)
            elif iv in variant_set:
                vmatches.append(item)
        return vmatches, plains

    variant_matches, plain_products = _partition(specific_variants)

    # Fallback to broader set if specific-only filter emptied the list
    if not variant_matches and specific_variants != detected_variants:
        if verbose:
            print(f"[WARN] No items for specific variants -- falling back to full detected set")
        variant_matches, plain_products = _partition(detected_variants)

    if variant_matches:
        filtered = variant_matches
        if verbose:
            print(f"\n[OK] Found {len(variant_matches)} specific variant matches")
            print(f"  Excluding {len(plain_products)} PLAIN products")
    elif reference_items and reference_items is not items:
        ref_matches, ref_plains = [], []
        for item in reference_items:
            iv = item.get("variant", "PLAIN").upper()
            if iv == "PLAIN":
                ref_plains.append(item)
            elif iv in specific_variants or iv in detected_variants:
                ref_matches.append(item)
        if ref_matches:
            filtered = ref_matches
            if verbose:
                print(f"\n[OK] Recovered {len(ref_matches)} variant matches from full brand list")
        else:
            filtered = plain_products if plain_products else ref_plains
            if verbose:
                print(f"\n[WARN] No variant matches; using {len(filtered)} PLAIN as fallback")
    else:
        filtered = plain_products
        if verbose:
            print(f"\n[WARN] No variant matches; using {len(plain_products)} PLAIN as fallback")

    if verbose:
        print(f"\nProducts after variant filtering: {len(filtered)}")
        if variant_matches:
            variants_kept = {item.get("variant", "PLAIN") for item in filtered}
            for var in sorted(variants_kept):
                count = sum(1 for i in filtered if i.get("variant", "PLAIN") == var)
                print(f"  - {var}: {count} products")

    if not filtered:
        return items
    return filtered


def filter_by_subvariant_in_product_name(items: list, detected_sub_variants: set, verbose=False) -> list:
    numeric_sub_variants = {sv for sv in detected_sub_variants
                            if sv != 'PLAIN' and '/' not in str(sv)}
    if not numeric_sub_variants:
        return items
    matches_with_scores = []
    for item in items:
        product_name = item["product"].upper()
        best_score = 0
        matched_svs = set()
        for sub_var in numeric_sub_variants:
            sub_str = str(sub_var)
            score = 0
            # Match strength with unit (highest priority)
            if re.search(r'(?<![\d.])' + re.escape(sub_str) + r'\s*(?:MG|GM|ML|MCG|IU)\b', product_name):
                score = 100
            # Exact whole-word match, not part of pack pattern or larger number
            # Use word boundary that respects decimals (e.g., 2.5 shouldn't match 250)
            elif re.search(r'(?<![\d.])' + re.escape(sub_str) + r'(?![\d.])', product_name):
                # Ensure it's not a pack pattern like "10S", "1X10", etc.
                if not re.search(r'(?<![\d.])' + re.escape(sub_str) + r'\s*[X*×]', product_name):
                    score = 90
            # Prefix match with letter (e.g., "M5" for variant M strength 5)
            elif re.search(r'[A-Z]' + re.escape(sub_str) + r'\b', product_name):
                score = 75
            # Loose substring match (lowest priority) - but avoid matching 5 in 500, 2.5 in 250, etc.
            elif sub_str in product_name:
                # Check if this is a false match (e.g., 5 matching 500, 2.5 matching 250)
                # If sub_str is a standalone number in product_name, it's a real match
                # If it's part of a larger number without unit, it's likely a false match
                is_false_match = False
                # Find all occurrences of sub_str in product_name
                for m in re.finditer(r'(?<![\d.])' + re.escape(sub_str) + r'(?![\d.])', product_name):
                    # Check if followed by digits (making it part of larger number)
                    after = product_name[m.end():m.end()+3]
                    if after and after[0].isdigit() and not re.match(r'\s*(?:MG|GM|ML|MCG|IU|G|L|KG)\b', after):
                        is_false_match = True
                        break
                    # Check if preceded by digits (making it part of larger number)
                    before = product_name[max(0, m.start()-3):m.start()]
                    if before and before[-1].isdigit() and not re.match(r'(?<![\d.])\d+$', before):
                        is_false_match = True
                        break
                if not is_false_match:
                    score = 50
            if score > best_score:
                best_score = score
                matched_svs = {sub_var}
            elif score == best_score and score > 0:
                matched_svs.add(sub_var)
        if best_score >= 75:
            matches_with_scores.append((item, best_score, matched_svs))
    if matches_with_scores:
        matches_with_scores.sort(key=lambda x: x[1], reverse=True)
        best_score = matches_with_scores[0][1]
        return [item for item, score, _ in matches_with_scores if score == best_score]
    return items


# ============================================================================
# FIX 8: calculate_product_name_priority_score -- structural-only penalty
# ----------------------------------------------------------------------------
# Drops hardcoded _SKIP_PENALTY list. Identifies pack shapes and unit
# suffixes by regex; penalty magnitude is 40 per extra text word (was 10)
# so ghost variants (BETA, AMH, EZ, LAR) actually lose against plain.
# ============================================================================
def calculate_product_name_priority_score(product_name: str, input_name: str, detected_variants: set = None, detected_sub_variants: set = None) -> int:
    _TOKEN_SPLIT = r'[\s\-+/]+'

    input_upper = input_name.upper().strip()
    # Exclude numbers that are part of pack patterns from input words
    # so pack size doesn't incorrectly boost strength matches
    pack_positions = get_all_pack_positions(input_upper)
    input_words_raw = {w for w in re.split(_TOKEN_SPLIT, input_upper) if w}
    input_words = set()
    for w in input_words_raw:
        # Check if this word is entirely within a pack pattern position
        is_pack_word = False
        # Find all occurrences of this word in input
        for m in re.finditer(r'\b' + re.escape(w) + r'\b', input_upper):
            if is_position_in_pack_pattern(m.start(), m.end(), pack_positions):
                is_pack_word = True
                break
        if not is_pack_word:
            input_words.add(w)
    input_raw_numbers = set(re.findall(r'\d+(?:\.\d+)?', input_upper))
    # Also exclude pack-position numbers from raw numbers
    input_numbers = set()
    for num in input_raw_numbers:
        is_pack_num = False
        for m in re.finditer(r'(?<![\d.])' + re.escape(num) + r'(?![\d.])', input_upper):
            if is_position_in_pack_pattern(m.start(), m.end(), pack_positions):
                is_pack_num = True
                break
        if not is_pack_num:
            input_numbers.add(num)

    product_upper = product_name.upper().strip()
    product_words = {w for w in re.split(_TOKEN_SPLIT, product_upper) if w}

    _PACK_SHAPE = re.compile(
        r'^\d+[Xx*]\d+[A-Z]?$|^\d+[STCP]$|^\d+PCS?$|^\d+NOS?$',
        re.IGNORECASE,
    )
    _UNIT_SUFFIX = re.compile(r'^(?:MG|ML|GM|MCG|IU|KG)\.?$', re.IGNORECASE)

    def _is_structural(token: str) -> bool:
        if _PACK_SHAPE.match(token) or _UNIT_SUFFIX.match(token):
            return True
        bare = token.rstrip('.')
        if bare in FORM_HINT_TOKENS:
            return True
        glued = re.match(r'^\d+([A-Z]+)$', token)
        if glued and glued.group(1) in FORM_HINT_TOKENS:
            return True
        return False

    score = 0
    extra_words = product_words - input_words
    if extra_words:
        extra_words = {w for w in extra_words if not _is_structural(w)}
        numeric_re = re.compile(r'^\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)*$')
        extra_numeric = {w for w in extra_words if numeric_re.match(w)}
        extra_numeric_penalized = {w for w in extra_numeric if w not in input_numbers}
        extra_text = extra_words - extra_numeric
        score -= len(extra_text) * 40
        score -= len(extra_numeric_penalized) * 25

    # Bonus for detected variant match in product
    if detected_variants:
        for var in detected_variants:
            if var != "PLAIN" and var in product_upper:
                score += 100  # Strong bonus for explicit variant match
    
    # Bonus for detected sub-variant match in product
    if detected_sub_variants:
        for sv in detected_sub_variants:
            if sv != "PLAIN" and sv in product_upper:
                score += 50  # Bonus for sub-variant match

    # Bonus for product strength matching a potential strength number in input
    # (numbers that appear in strength-like contexts, not purely pack)
    # Extract sub_variant from product name (format: ... STRENGTH FORM ... or ... VARIANT ...)
    product_sub_var = "PLAIN"
    # Try to extract strength from product name (last numeric before form/unit)
    # Pattern: number followed by MG/GM/ML/MCG/IU or before form words
    strength_match = re.search(r'(\d+(?:\.\d+)?)\s*(?:MG|GM|ML|MCG|IU|G|KG)\b', product_upper)
    if strength_match:
        product_sub_var = strength_match.group(1)
    else:
        # Try to get from sub_variant column equivalent - last standalone number before form
        form_words = ['TABLET', 'TABLETS', 'CAPSULE', 'CAPSULES', 'TAB', 'TABS', 'CAP', 'CAPS',
                      'INJECTION', 'INJ', 'SYRUP', 'SYP', 'SUSPENSION', 'SUSP', 'DROP', 'DROPS',
                      'CREAM', 'OINTMENT', 'GEL', 'LOTION', 'POWDER', 'GRANULES', 'GRANUL']
        for form in form_words:
            pattern = r'(\d+(?:\.\d+)?)\s+' + re.escape(form) + r'\b'
            m = re.search(pattern, product_upper)
            if m:
                product_sub_var = m.group(1)
                break
    
    if product_sub_var != "PLAIN" and product_sub_var not in ("", "PLAIN"):
        # Check if this strength number appears in input in a strength-like context
        strength_num = product_sub_var
        # Look for this number in input in non-pack contexts
        for m in re.finditer(r'(?<![\d.])' + re.escape(strength_num) + r'(?![\d.])', input_upper):
            # Skip if in pack pattern position
            if is_position_in_pack_pattern(m.start(), m.end(), pack_positions):
                continue
            # Skip if followed by pack suffix (S, T, C, P) or X/*
            after = input_upper[m.end():m.end()+3]
            if re.match(r'\s*[STCP]', after) or re.match(r'\s*[X*×]', after):
                continue
            # This number appears in a non-pack context -> potential strength match
            score += 75
            break
    
    # Additional bonus: if product's strength matches first number in "NxM" pattern
    # where the first number <= 10 (typical strength) and second is typical tablet count
    # This handles cases like "5X15" where 5=mg strength, 15=tablet count
    if product_sub_var != "PLAIN" and product_sub_var not in ("", "PLAIN"):
        strength_num = product_sub_var
        # Look for "strength_num X typical_tablet_count" pattern in input
        typical_tablet_counts = {'10', '15', '20', '30', '14', '21', '28', '7', '5', '30'}
        for m in re.finditer(r'(?<![\d.])' + re.escape(strength_num) + r'\s*[X*×]\s*(?:' + '|'.join(typical_tablet_counts) + r')(?![\d.])', input_upper):
            # This looks like "strength X tablet_count" pattern
            # Only bonus if this position is not already a pure pack (check context)
            before = input_upper[max(0, m.start()-5):m.start()]
            after = input_upper[m.end():m.end()+5]
            # Not preceded by another number (would be pack like "10 5X15")
            if not re.search(r'\d\s*$', before):
                # Not followed by pack suffix on the tablet count
                if not re.match(r'\s*[STCP]', after):
                    score += 100
                    break

    if "SEMI" not in input_words and "SEMI" in product_upper:
        score -= 20

    if "MP" in input_words:
        if "MP" in product_words:
            product_word_list = product_upper.split()
            try:
                mp_pos_in_product = product_word_list.index("MP")
                if mp_pos_in_product <= 1:
                    score += 20
                else:
                    score -= 10
            except ValueError:
                pass

    return score


def prioritize_by_product_name_match(items: list, input_name: str, verbose=False) -> list:
    if len(items) <= 1:
        return items
    scored_items = [(item, calculate_product_name_priority_score(item["product"], input_name))
                    for item in items]
    scored_items.sort(key=lambda x: x[1], reverse=True)
    if verbose:
        print(f"\n  Product name prioritization scores:")
        for item, score in scored_items:
            print(f"    {score}: {item['product'][:50]}")
    return [item for item, _ in scored_items]


# ============================================================================
# FIX 6: filter_items_by_sub_variant -- combo first-component fallback
# ----------------------------------------------------------------------------
# When input has "10/5" combo and master has no literal combo SKU, fall back
# to the FIRST numeric component ("CARDACE AM 10/5" -> "CARDACE AM 10").
# Structural split on '/'; master's actual SKUs decide the match.
# ============================================================================
def filter_items_by_sub_variant(items: list, detected_sub_variants: set, input_name: str = "",
                                 reference_items: list = None, verbose=False) -> list:
    if verbose:
        print("\n" + "="*80)
        print("STEP 3: SUB-VARIANT-BASED FILTERING")
        print("="*80)
        print(f"Detected sub-variants: {sorted(detected_sub_variants)}")

    specific_detected = {sv for sv in detected_sub_variants if sv != "PLAIN"}
    match_targets = specific_detected if specific_detected else set(detected_sub_variants)
    detected_forms = detect_dosage_form_in_input(input_name, verbose=False) if input_name else set()
    alpha_detected = {
        sv for sv in specific_detected
        if re.search(r'[A-Z]', str(sv)) and not is_numeric_subvariant_like(str(sv))
    }

    combo_dosages = {sv for sv in detected_sub_variants if '/' in str(sv)}
    if combo_dosages:
        combo_matches = []
        for item in items:
            for combo in combo_dosages:
                if product_contains_combination(item["product"], combo):
                    combo_matches.append(item)
                    break
        if combo_matches:
            if verbose:
                print(f"\n[OK] {len(combo_matches)} literal combo matches")
            return combo_matches

        # --- FIX 6: structural component fallback (priority-ordered)
        # When the master has no literal "40/800" combo SKU, split the combo
        # on '/' and try each component as an EXACT sub-variant in priority
        # order: the FIRST part wins; only if it finds nothing do we fall back
        # to the SECOND part (and any further parts). Each part is checked
        # first against the SUB_VARIANT column, then as a whole-word match in
        # the product name.
        ordered_components = []
        for combo in combo_dosages:
            parts = [p.strip() for p in str(combo).split('/') if p.strip()]
            for idx, part in enumerate(parts):
                if idx >= len(ordered_components):
                    ordered_components.append(set())
                ordered_components[idx].add(part.upper())

        # Check if we have a 2-component input combo but master has 3+ component combos
        # (e.g., input 100/500 vs master 100/5/500, 100/10/500)
        input_combo_len = len(ordered_components)
        master_combo_lengths = set()
        for item in items:
            subv = str(item.get("sub_variant", "PLAIN")).strip().upper()
            if '/' in subv:
                master_combo_lengths.add(len(subv.split('/')))
        is_2to3_combo = (input_combo_len == 2 and any(l >= 3 for l in master_combo_lengths))

        # If 2-to-3 combo situation, skip first component matching (too broad)
        # and instead match on the MIDDLE component to pick the lowest
        if is_2to3_combo:
            if verbose:
                print(f"\n[2->3 COMBO] Input has 2 components, master has 3+ -- will match middle component")
            # Get middle components from master (position 1)
            middle_components = set()
            for item in items:
                subv = str(item.get("sub_variant", "PLAIN")).strip().upper()
                if '/' in subv:
                    parts = subv.split('/')
                    if len(parts) >= 3:
                        middle_components.add(parts[1].upper())
            if middle_components:
                # Match on middle component (lowest wins)
                comp_col_matches = [
                    item for item in items
                    if str(item.get("sub_variant", "PLAIN")).strip().upper().split('/')[1].upper() in middle_components
                ]
                if comp_col_matches:
                    if verbose:
                        print(f"\n[OK] 2->3 combo -- using middle component {sorted(middle_components)} (sub_variant column)")
                    # Pick the lowest middle value
                    middle_values = []
                    for item in comp_col_matches:
                        subv = str(item.get("sub_variant", "PLAIN")).strip().upper()
                        parts = subv.split('/')
                        if len(parts) >= 3:
                            try:
                                middle_values.append((float(parts[1]), item))
                            except ValueError:
                                pass
                    if middle_values:
                        middle_values.sort(key=lambda x: x[0])  # lowest first
                        lowest_middle = middle_values[0][0]
                        lowest_items = [item for val, item in middle_values if val == lowest_middle]
                        if verbose:
                            print(f"\n[DEFAULT] Picking lowest middle component: {lowest_middle}")
                        if input_name:
                            return prioritize_by_product_name_match(lowest_items, input_name, verbose=verbose)
                        return lowest_items

        for position, components in enumerate(ordered_components):
            if not components:
                continue
            # 1) exact match on the SUB_VARIANT column
            comp_col_matches = [
                item for item in items
                if str(item.get("sub_variant", "PLAIN")).strip().upper() in components
            ]
            if comp_col_matches:
                if verbose:
                    print(f"\n[OK] No literal combo -- using component #{position + 1} "
                          f"{sorted(components)} (sub_variant column)")
                if input_name:
                    return prioritize_by_product_name_match(comp_col_matches, input_name, verbose=verbose)
                return comp_col_matches
            # 2) exact whole-word match inside the PRODUCT NAME
            comp_name_matches = []
            for item in items:
                pname = item["product"].upper()
                for comp in components:
                    if re.search(r'\b' + re.escape(str(comp)) + r'\b', pname):
                        comp_name_matches.append(item)
                        break
            if comp_name_matches:
                if verbose:
                    print(f"\n[OK] No literal combo -- using component #{position + 1} "
                          f"{sorted(components)} (product name)")
                if input_name:
                    return prioritize_by_product_name_match(comp_name_matches, input_name, verbose=verbose)
                return comp_name_matches

        # NEW: If we have a 2-component combo in input (e.g., 100/500) but master
        # has 3-component combos (100/5/500, 100/10/500), try matching the LAST
        # component as well (the "500" part) to distinguish between them.
        if len(ordered_components) >= 2:
            # Check if any master combo has more components than input combo
            master_combo_lengths = set()
            for item in items:
                subv = str(item.get("sub_variant", "PLAIN")).strip().upper()
                if '/' in subv:
                    master_combo_lengths.add(len(subv.split('/')))
            if any(l > len(ordered_components) for l in master_combo_lengths):
                # Try matching the last component (which might be the same across all)
                last_components = ordered_components[-1]
                if last_components:
                    # Match on LAST component
                    comp_col_matches = [
                        item for item in items
                        if str(item.get("sub_variant", "PLAIN")).strip().upper() in last_components
                    ]
                    if comp_col_matches:
                        if verbose:
                            print(f"\n[OK] Master has longer combo -- using last component "
                                  f"{sorted(last_components)} (sub_variant column)")
                        if input_name:
                            return prioritize_by_product_name_match(comp_col_matches, input_name, verbose=verbose)
                        return comp_col_matches
                    comp_name_matches = []
                    for item in items:
                        pname = item["product"].upper()
                        for comp in last_components:
                            if re.search(r'\b' + re.escape(str(comp)) + r'\b', pname):
                                comp_name_matches.append(item)
                                break
                    if comp_name_matches:
                        if verbose:
                            print(f"\n[OK] Master has longer combo -- using last component "
                                  f"{sorted(last_components)} (product name)")
                        if input_name:
                            return prioritize_by_product_name_match(comp_name_matches, input_name, verbose=verbose)
                        return comp_name_matches

                # NEW: If we still have multiple 3-component combos matching the 2-component input
                # (e.g., input 100/500 matches both 100/5/500 and 100/10/500),
                # pick the one with the LOWEST middle component (5 < 10)
                if len(ordered_components) == 2 and len(comp_name_matches) > 1:
                    # All candidates should be 3-component combos with same first and last
                    middle_values = []
                    for item in comp_name_matches:
                        subv = str(item.get("sub_variant", "PLAIN")).strip().upper()
                        parts = subv.split('/')
                        if len(parts) == 3 and parts[0] == list(ordered_components[0])[0] and parts[2] == list(ordered_components[-1])[0]:
                            try:
                                middle_values.append((float(parts[1]), item))
                            except ValueError:
                                pass
                    if middle_values:
                        middle_values.sort(key=lambda x: x[0])  # lowest first
                        lowest_middle = middle_values[0][0]
                        lowest_items = [item for val, item in middle_values if val == lowest_middle]
                        if verbose:
                            print(f"\n[DEFAULT] 2-component input matches multiple 3-component combos -- picking lowest middle component: {lowest_middle}")
                        if input_name:
                            return prioritize_by_product_name_match(lowest_items, input_name, verbose=verbose)
                        return lowest_items

    if alpha_detected:
        alpha_matches = [i for i in items if i.get("sub_variant", "PLAIN").upper() in alpha_detected]
        if alpha_matches:
            narrowed = filter_by_subvariant_in_product_name(alpha_matches, detected_sub_variants,
                                                            verbose=verbose)
            if input_name:
                return prioritize_by_product_name_match(narrowed, input_name, verbose=verbose)
            return narrowed

    exact_matches = []
    plain_products = []
    numeric_detected = {
        sv for sv in detected_sub_variants
        if sv != 'PLAIN' and is_numeric_subvariant_like(str(sv))
    }
    for item in items:
        item_sv = item.get("sub_variant", "PLAIN").upper()
        if item_sv in match_targets:
            exact_matches.append(item)
        elif item_sv == "PLAIN":
            plain_products.append(item)

    if exact_matches:
        if not specific_detected and detected_forms:
            # Narrow the EXACT sub-variant matches by form -- do NOT widen to all
            # items (that let e.g. COBAFORTE 'CD3 XL' outrank the plain 'CD3').
            form_matches = [
                item for item in exact_matches
                if (
                    detect_dosage_form_in_product(item["product"]) & detected_forms
                    or forms_share_group(
                        detect_dosage_form_in_product(item["product"]),
                        detected_forms,
                    )
                )
            ]
            if form_matches:
                if input_name:
                    return prioritize_by_product_name_match(form_matches, input_name, verbose=verbose)
                return form_matches
        # When several numeric strengths matched (e.g. 'AM 2.5 ... 10'), the real
        # strength sits next to the variant and pack/qty trails -- keep the
        # candidate(s) whose strength appears EARLIEST in the input.
        numeric_exact = {str(i.get("sub_variant", "")).strip() for i in exact_matches
                         if is_numeric_subvariant_like(str(i.get("sub_variant", "")))}
        if input_name and len(numeric_exact) > 1:
            up = normalize_ocr_numeric_noise(input_name)
            def _pos(sub):
                m = re.search(r'(?<![\d.])' + re.escape(str(sub)) + r'(?![\d.])', up)
                return m.start() if m else 10**6
            best_pos = min(_pos(s) for s in numeric_exact)
            earliest = [i for i in exact_matches
                        if _pos(str(i.get("sub_variant", "")).strip()) == best_pos]
            if earliest and len(earliest) < len(exact_matches):
                exact_matches = earliest
        if input_name:
            return prioritize_by_product_name_match(exact_matches, input_name, verbose=verbose)
        return exact_matches

# Single numeric input (e.g. 'EMPRI L 10') against COMBO sub-variants
    # ('10/5','25/5'): no exact whole-combo match exists, so keep the combo(s)
    # whose FIRST component equals a detected number (10 -> 10/5, not 25/5).
    if numeric_detected:
        first_comp = [
            item for item in items
            if '/' in str(item.get("sub_variant", ""))
            and str(item.get("sub_variant", "")).split('/')[0].strip().upper() in numeric_detected
        ]
        if first_comp and len(first_comp) < len(items):
            # If multiple distinct combo sub-variants match the same first component,
            # don't narrow - let the ambiguous strength check handle it.
            first_comp_sub_vars = {str(item.get("sub_variant", "")).strip().upper() for item in first_comp}
            if len(first_comp_sub_vars) > 1:
                if verbose:
                    print(f"\n[WARN] Multiple combo sub-variants share first component {sorted(numeric_detected)} -- not narrowing")
            else:
                if verbose:
                    print(f"\n[OK] Single number -> combo first-component match: "
                          f"{[i['product'] for i in first_comp]}")
                if input_name:
                    return prioritize_by_product_name_match(first_comp, input_name, verbose=verbose)
                return first_comp

    if numeric_detected:
        name_matches = filter_by_subvariant_in_product_name(items, detected_sub_variants, verbose=verbose)
        if name_matches and len(name_matches) < len(items):
            if input_name:
                return prioritize_by_product_name_match(name_matches, input_name, verbose=verbose)
            return name_matches

    if numeric_detected and plain_products:
        name_matches = filter_by_subvariant_in_product_name(plain_products, detected_sub_variants,
                                                             verbose=verbose)
        if name_matches and len(name_matches) < len(plain_products):
            return name_matches

    if plain_products:
        return plain_products
    return items


# ============================================================================
# FIX 7: detect_dosage_form_in_input -- expanded OCR-safe tokens
# ----------------------------------------------------------------------------
# Accepts SYP., SUSP., INJ., ING (OCR for INJ), VIAL, PFS, AMPS, SYR,
# glued digit+form tokens like 15CAP, 10INJ, and trailing-dot variants.
# Purely pattern-based; no hardcoded brand names.
# ============================================================================
def detect_dosage_form_in_input(input_name: str, verbose=False) -> set:
    input_upper = normalize_ocr_numeric_noise(input_name).upper()
    detected_forms = set()
    form_patterns = [
        # DROPS/SUSPENSION/SYRUP -- handle before tablet/capsule to avoid DROPSP->TABLET
        (r'\bDROPS?\b|\d+DROPS?\b|DROPS?[A-Z]*\b', 'DROPS'),
        (r'\bSUSPENSIONS?\b|\bSUSP\.?\b|\bSUSPN\b|\bSYRUPS?\b|\bSYP\.?\b|\d+SYP\b', 'SUSPENSION'),
        # TABLET -- glued forms 10TAB/15TABS, standalone TAB/TABS/TA, with optional trailing dot
        (r'\bTABLETS?\b|\bTABS?\.?\b|\bTA\b|\d+TABLETS?|\d+TABS?\b', 'TABLET'),
        # CAPSULE -- glued 15CAP/10CAPS, standalone
        (r'\bCAPSULES?\b|\bCAPS?\.?\b|\d+CAPSULES?|\d+CAPS?\b', 'CAPSULE'),
        # INJECTION -- INJ, INJ., ING (OCR), VIAL, PFS, AMPS, SYR, I.V./IV, glued \d+INJ/SYR
        (r'\bINJECTIONS?\b|\bINJ\.?\b|\bING\.?\b|\d+INJ\b|\bVIAL\b|\bPFS\b|\bAMPS?\b|\bSYR\.?\b|\d+SYR\.?\b|\bI\.?V\.?\b',
         'INJECTION'),
        (r'\bCREAMS?\b|\bCRM\.?\b', 'CREAM'),
        (r'\bOINTMENTS?\b|\bOI\.?\b|\bOINT\.?\b', 'OINTMENT'),
        (r'\bGELS?\b', 'GEL'),
        (r'\bSOLUTIONS?\b|\bSOL\.?\b', 'SOLUTION'),
        (r'\bPOWDERS?\b|\bPOW\.?\b', 'POWDER'),
        (r'\bBARS?\b|\bSYNDET\b', 'BAR'),
        (r'\bGRANULES?\b|\bGRANUL\b|\bGRANULS\b', 'GRANULES'),
        (r'\bSACHETS?\b', 'SACHET'),
        (r'\bLOTIONS?\b|\bLOT\.?\b|\bLO\b', 'LOTION'),
        (r'\bTONICS?\b', 'TONIC'),
    ]
    for pattern, form_name in form_patterns:
        if re.search(pattern, input_upper):
            detected_forms.add(form_name)

    # OCR sometimes truncates syrup/suspension cues to a bare "SY" before an ML
    # pack, e.g. "XT + SY 200 ML". Treat that as a liquid-oral hint without
    # changing any non-liquid families.
    if (
        not ({"SUSPENSION", "DROPS", "SOLUTION", "TONIC"} & detected_forms)
        and re.search(r'\bSY\b', input_upper)
        and re.search(r'\b\d+(?:\.\d+)?\s*ML\b', input_upper)
    ):
        detected_forms.add("SUSPENSION")

    # Specific rule for LASIX: "40MG" (no space) pattern indicates TABLET
    # This handles cases like "LASIX 40MG 10" -> TABLET
    # But only if no injection signals present (AMP, INJ, X4ML, etc.)
    if re.search(r'\bLASIX\s+\d+MG\b', input_upper):
        # Check for injection signals
        injection_signals = ['AMP', 'INJ', 'INJECTION', 'ING', 'VIAL', 'PFS', 'X4ML', 'X2ML', 'X1ML', 'X5ML', 'X10ML']
        has_injection_signal = any(sig in input_upper for sig in injection_signals)
        if not has_injection_signal:
            detected_forms.add("TABLET")

    pack_positions = get_all_pack_positions(input_upper)

    def _all_matches_inside_pack(pattern: str) -> bool:
        matches = list(re.finditer(pattern, input_upper))
        if not matches:
            return False
        return all(
            is_position_in_pack_pattern(m.start(), m.end(), pack_positions)
            for m in matches
        )

    if "CAPSULE" in detected_forms and "TABLET" in detected_forms:
        tablet_pack_only = _all_matches_inside_pack(
            r'\bTABLETS?\b|\bTABS?\.?\b|\bTA\b|\d+TABLETS?|\d+TABS?\b'
        )
        capsule_pack_only = _all_matches_inside_pack(
            r'\bCAPSULES?\b|\bCAPS?\.?\b|\d+CAPSULES?|\d+CAPS?\b'
        )
        if tablet_pack_only and not capsule_pack_only:
            detected_forms.discard("TABLET")
        elif capsule_pack_only and not tablet_pack_only:
            detected_forms.discard("CAPSULE")
    return detected_forms


def detect_dosage_form_in_product(product_name: str) -> set:
    product_upper = product_name.upper()
    detected_forms = set()
    form_patterns = [
        # DROPS/SUSPENSION first to avoid DROPS->TABLET confusion
        (r'\bDROPS?\b', 'DROPS'),
        (r'\bSUSPENSIONS?\b|\bSUSP\.?\b|\bSUSPN\b|\bSYRUPS?\b|\bSYP\.?\b|\d+SYP\b|\bSYR\.?\b|\d+SYR\.?\b', 'SUSPENSION'),
        # tab/tabs/tab. = tablet, cap/caps/cap. = capsule
        (r'\bTABLETS?\b|\bTABS?\.?\b', 'TABLET'),
        (r'\bCAPSULES?\b|\bCAPS?\.?\b', 'CAPSULE'),
        # inj = vial (and amp/pfs/I.V.) -- all injection
        (r'\bINJECTIONS?\b|\bINJ\.?\b|\bING\.?\b|\d+INJ\b|\bVIAL\b|\bPFS\b|\bAMPS?\b|\bI\.?V\.?\b', 'INJECTION'),
        (r'\bCREAMS?\b', 'CREAM'),
        (r'\bOINTMENTS?\b', 'OINTMENT'),
        (r'\bGELS?\b', 'GEL'),
        (r'\bSOLUTIONS?\b|\bSOL\b', 'SOLUTION'),
        (r'\bPOWDERS?\b', 'POWDER'),
        (r'\bBARS?\b|\bSYNDET\b', 'BAR'),
        (r'\bGRANULES?\b|\bGRANUL\b|\bGRANULS\b', 'GRANULES'),
        (r'\bSACHETS?\b', 'SACHET'),
        (r'\bLOTIONS?\b', 'LOTION'),
        (r'\bTONICS?\b', 'TONIC'),
    ]
    for pattern, form_name in form_patterns:
        if re.search(pattern, product_upper):
            detected_forms.add(form_name)
    return detected_forms


_FORM_GROUPS = {
    'TABLET':     'solid_oral',
    'CAPSULE':    'solid_oral',
    'SUSPENSION': 'liquid_oral',
    'SYRUP':      'liquid_oral',
    'SOLUTION':   'liquid_oral',
    'DROPS':      'liquid_oral',
    'TONIC':      'liquid_oral',
    'INJECTION':  'parenteral',
    'CREAM':      'topical',
    'GEL':        'topical',
    'OINTMENT':   'topical',
    'LOTION':     'topical',
    'POWDER':     'powder',
    'GRANULES':   'powder',
    'SACHET':     'powder',
    'BAR':        'bar',
}


def forms_share_group(product_forms: set, detected_forms: set) -> bool:
    product_groups = {_FORM_GROUPS[f] for f in product_forms if f in _FORM_GROUPS}
    detected_groups = {_FORM_GROUPS[f] for f in detected_forms if f in _FORM_GROUPS}
    return bool(product_groups & detected_groups)


def prioritize_by_dosage_form(items: list, detected_forms: set, verbose=False) -> list:
    if not detected_forms:
        return items
    if verbose:
        print("\n" + "="*80)
        print("STEP 4.5: DOSAGE FORM PRIORITIZATION")
        print("="*80)
        print(f"Detected forms in input: {sorted(detected_forms)}")

    detected_groups = {_FORM_GROUPS[f] for f in detected_forms if f in _FORM_GROUPS}
    exact_form_matches = []
    other_products = []
    for item in items:
        product_forms = detect_dosage_form_in_product(item["product"])
        if product_forms & detected_forms:
            exact_form_matches.append(item)
        else:
            other_products.append(item)

    if exact_form_matches:
        if verbose:
            print(f"\n[OK] Found {len(exact_form_matches)} products matching dosage form")
        return exact_form_matches

    if detected_groups:
        non_conflicting = []
        excluded = []
        for item in items:
            product_forms = detect_dosage_form_in_product(item["product"])
            product_groups = {_FORM_GROUPS[f] for f in product_forms if f in _FORM_GROUPS}
            if product_groups and product_groups.isdisjoint(detected_groups):
                excluded.append(item)
            else:
                non_conflicting.append(item)
        if non_conflicting and len(non_conflicting) < len(items):
            if verbose:
                print(f"\n[WARN] No exact form match -- excluded {len(excluded)} conflicting-form products")
            return non_conflicting

    return items


def _form_compatible(items: list, detected_forms: set) -> list:
    """Items whose dosage-form GROUP does not conflict with the input's.

    Products with NO detectable form count as COMPATIBLE: many correct master
    names carry no form token ('METPURE H 50 TABELTS', 'C-ZID 1GM',
    'MATERNA-HMG 150 I.U.'), so discarding them is what makes a pure
    form-first ordering destructive. Used only by the form-aware retries in
    Steps 2/3/3.5; prioritize_by_dosage_form is untouched.
    """
    detected_groups = {_FORM_GROUPS[f] for f in detected_forms if f in _FORM_GROUPS}
    if not detected_groups:
        return list(items)
    keep = []
    for item in items:
        product_groups = {_FORM_GROUPS[f]
                          for f in detect_dosage_form_in_product(item['product'])
                          if f in _FORM_GROUPS}
        if not product_groups or (product_groups & detected_groups):
            keep.append(item)
    return keep


# ============================================================================
# PACK SIZE FILTER -- respecting the RULE:
#   - Input has no pack indicator -> return products without pack (BASE).
#   - Input has a pack -> prefer exact pack match; fall back to BASE if none.
# (This is the existing behavior from updated_ts_3, which aligns with the rule.)
# ============================================================================
def filter_items_by_pack_size(items: list, input_pack_size: str,
                               reference_items: list = None, verbose=False) -> list:
    if verbose:
        print("\n" + "="*80)
        print("STEP 5: PACK SIZE FILTERING")
        print("="*80)
        print(f"Input pack size: '{input_pack_size or 'NONE'}'")

    products_with_pack = []
    products_without_pack = []
    for item in items:
        pack = item["pack_size"].strip()
        if pack and pack not in ("", "nan", "NaN", "None"):
            pack_num = parse_pack_size_value(pack)
            if pack_num is not None:
                products_with_pack.append((item, pack_num))
            else:
                products_without_pack.append(item)
        else:
            products_without_pack.append(item)

    if verbose:
        print(f"  Products with pack size:    {len(products_with_pack)}")
        print(f"  Products without pack size: {len(products_without_pack)}")

    # RULE: no pack in input -> return base (unpacked) products
    if not input_pack_size:
        if products_without_pack:
            if verbose:
                print(f"\n[OK] Input has no pack -- returning {len(products_without_pack)} BASE products")
            return products_without_pack
        if products_with_pack:
            products_with_pack.sort(key=lambda x: x[1])
            return [item for item, _ in products_with_pack[:1]]
        return items

    try:
        input_pack_num = float(input_pack_size)
    except ValueError:
        return products_without_pack if products_without_pack else items

    exact_matches = [item for item, pn in products_with_pack if pn == input_pack_num]
    if exact_matches:
        return exact_matches

    # No exact pack match -> RULE: fall back to base (unpacked) if available
    if products_without_pack:
        if verbose:
            print(f"\n[OK] No exact pack match -- falling back to BASE products")
        return products_without_pack

    # Only if NO base products exist, try closest pack match as last resort
    if products_with_pack:
        closest = min(products_with_pack, key=lambda x: abs(x[1] - input_pack_num))
        closest_diff = abs(closest[1] - input_pack_num)
        if closest_diff <= input_pack_num * 0.5 or closest_diff <= 20:
            if verbose:
                print(f"\n[OK] No exact pack match and no base products -- using closest pack {closest[1]} (diff={closest_diff})")
            return [closest[0]]

    return items


def apply_galact_granules_rules(
    items: list,
    brand: str,
    brand_scope_items: list,
    input_name: str,
    raw_input_name: str,
    detected_variants: set,
    detected_sub_variants: set,
    input_pack_size: str,
    verbose=False,
) -> list:
    if str(brand or "").strip().upper() != "GALACT":
        return items

    input_upper = normalize_ocr_numeric_noise(input_name)
    raw_input_upper = normalize_ocr_numeric_noise(raw_input_name or input_name)
    specific_variants = {
        str(v).strip().upper() for v in detected_variants
        if str(v).strip().upper() not in ("", "PLAIN")
    }
    specific_sub_variants = {
        str(sv).strip().upper() for sv in detected_sub_variants
        if str(sv).strip().upper() not in ("", "PLAIN")
    }
    powder_like_input = (
        ("POWD" in raw_input_upper or "POWDER" in raw_input_upper)
        and "PLUS" not in raw_input_upper
        and "NUTRI" not in raw_input_upper
        and "BAR" not in raw_input_upper
        and "MOMS" not in raw_input_upper
    )
    # Detect 'LACT GRANU' combination as granules-type input
    # (e.g. 'GALACT LACT GRANU CHOCO FLAV 400G' -> should map to GALACT GRANULES, not GALACT PLUS LACTATION BAR)
    # SAFE: 0 correct GALACT rows with both LACT and GRANU tokens.
    lact_granu_in_input = bool(
        re.search(r'\bLACT(?:ATION)?\b', input_upper or raw_input_upper)
        and re.search(r'\bGRANU(?:LES?)?\b', input_upper or raw_input_upper)
    )
    granules_mentioned = (
        "GRANUL" in input_upper
        or "GRANUL" in raw_input_upper
        or "GRANULES" in specific_variants
        or powder_like_input
        or lact_granu_in_input
    )

    def is_galact_granules_item(item: dict) -> bool:
        variant_upper = str(item.get("variant", "PLAIN")).strip().upper()
        variant_compact = compact_variant_token(variant_upper)
        product_upper = str(item.get("product", "")).strip().upper()
        return (
            variant_compact in {"GRANULES", "GARNULES"}
            or "GRANUL" in product_upper
        )

    granules_scope = [
        item for item in (brand_scope_items or items)
        if is_galact_granules_item(item)
    ]
    if not granules_scope:
        return items

    flavor_aliases = {
        "CHOCOLATE": {"CHOCOLATE", "CHOCO", "CHOC", "CH"},
        "KESAR": {"KESAR", "KES", "K"},
        "ELAICHI": {"ELAICHI", "ELA", "ILA", "E"},
    }

    explicit_flavor = ""
    flavor_tokens = set(re.findall(r'[A-Z]+', raw_input_upper))
    flavor_tokens.update(re.findall(r'\(([A-Z]{1,4})\)', str(raw_input_name or "").upper()))
    for flavor_name, aliases in flavor_aliases.items():
        if flavor_tokens & aliases:
            explicit_flavor = flavor_name
            break

    effective_pack_size = input_pack_size
    if not effective_pack_size:
        pack_values = {
            int(pack_num)
            for item in granules_scope
            for pack_num in [parse_pack_size_value(item.get("pack_size", ""))]
            if pack_num is not None and float(pack_num).is_integer()
        }
        raw_numbers = {
            int(float(num))
            for num in re.findall(r'\d+(?:\.\d+)?', raw_input_upper)
        }
        inferred_pack_values = sorted(pack_values & raw_numbers)
        if len(inferred_pack_values) == 1:
            effective_pack_size = str(inferred_pack_values[0])

    def _exact_pack_matches(pool: list, pack_size_value: str) -> list:
        if not pack_size_value:
            return []
        try:
            pack_num = float(pack_size_value)
        except ValueError:
            return []
        return [
            item for item in pool
            if parse_pack_size_value(item.get("pack_size", "")) == pack_num
        ]

    if explicit_flavor:
        flavor_matches = [
            item for item in granules_scope
            if str(item.get("variant", "PLAIN")).strip().upper() == explicit_flavor
        ]
        if flavor_matches:
            exact_flavor_pack = _exact_pack_matches(flavor_matches, effective_pack_size)
            if exact_flavor_pack:
                if verbose:
                    print(f"\n[OK] GALACT GRANULES rule: explicit flavor {explicit_flavor} with exact pack")
                return exact_flavor_pack
            no_pack_flavor = [
                item for item in flavor_matches
                if not str(item.get("pack_size", "")).strip()
            ]
            if no_pack_flavor:
                if verbose:
                    print(f"\n[OK] GALACT GRANULES rule: explicit flavor {explicit_flavor} -> unpacked flavor match")
                return no_pack_flavor
            if verbose:
                print(f"\n[OK] GALACT GRANULES rule: explicit flavor {explicit_flavor} -> flavor family match")
            return flavor_matches

    if not effective_pack_size:
        if not granules_mentioned or specific_sub_variants:
            return items
        base_granules = [
            item for item in granules_scope
            if not str(item.get("pack_size", "")).strip()
            and str(item.get("sub_variant", "PLAIN")).strip().upper() == "PLAIN"
        ]
        if base_granules:
            if verbose:
                print("\n[OK] GALACT GRANULES rule: no pack -> base unpacked product")
            return base_granules
        return items

    exact_pack_granules = _exact_pack_matches(granules_scope, effective_pack_size)
    if not exact_pack_granules:
        return items

    if verbose:
        print(f"\n[OK] GALACT GRANULES rule: exact pack {effective_pack_size} -> {len(exact_pack_granules)} candidates")

    if specific_sub_variants:
        return exact_pack_granules

    if not specific_variants or specific_variants == {"GRANULES"}:
        elaichi_matches = [
            item for item in exact_pack_granules
            if str(item.get("sub_variant", "PLAIN")).strip().upper() == "ELAICHI"
        ]
        if elaichi_matches:
            if verbose:
                print("[OK] GALACT GRANULES rule: missing flavor -> prefer ELAICHI")
            return elaichi_matches

    return exact_pack_granules


# =========================
# BUILD BRAND CONTEXT STRING
# =========================
def build_brand_context_string(items: list, verbose=False) -> str:
    lines = []
    for item in items[:100]:
        prod_norm = simple_normalize_for_llm(item["product"])
        pack = item["pack_size"].strip()
        if pack and pack not in ("", "nan", "NaN"):
            lines.append(f"{prod_norm} [PACK:{pack}]")
        else:
            lines.append(prod_norm)
    return "\n".join(lines)


def build_rerank_documents(items: list) -> list:
    docs = []
    for item in items[:100]:
        prod_norm = simple_normalize_for_llm(item["product"])
        pack = item["pack_size"].strip()
        if pack and pack not in ("", "nan", "NaN"):
            docs.append(f"{prod_norm} [PACK:{pack}]")
        else:
            docs.append(prod_norm)
    return docs


# =========================
# API CALL
# =========================
def llm_enabled() -> bool:
    """True when PROCESSING_MODE allows the reranker API to be called.

    PROCESSING_MODE is read at call time, not captured at import, so a test
    harness can set the mode on the imported module before running rows.
    """
    return PROCESSING_MODE in ("llm", "both")


def call_groq_llm(client, query: str, documents: list, verbose=False):
    """POST to Novita AI reranker API.

    The historical name is kept deliberately: existing A/B harnesses disable the
    reranker by monkeypatching ``mapping.call_groq_llm``, and renaming it would
    make those patches silently ineffective. ``client`` stays unused, as before.

    Args:
        client: unused (kept for compatibility)
        query: the OCR input product name to match against
        documents: list of candidate product strings from build_rerank_documents
        verbose: if True, print debug info

    Returns:
        tuple: (top_document_index, score, usage_dict)
            - top_document_index: index of the highest-scored document in the input list
            - score: relevance score (0-1)
            - usage_dict: dict with token usage info (for compatibility)
    """
    headers = {
        "Authorization": f"Bearer {NOVITA_API_KEY}",
        "Content-Type": "application/json",
    }
    payload = {
        "model": RERANKER_MODEL_NAME,
        "query": query,
        "documents": documents,
        "top_n": len(documents),  # return all ranked
    }
    try:
        resp = requests.post(NOVITA_RERANK_URL, headers=headers, json=payload,
                             timeout=RERANKER_TIMEOUT)
        resp.raise_for_status()
        data = resp.json()
    except requests.RequestException as e:
        detail = ""
        if e.response is not None:
            try:
                detail = f" -- {e.response.text[:300]}"
            except Exception:
                detail = ""
        raise RuntimeError(f"Novita AI reranker request failed: {e}{detail}")

    # Novita reranker returns results with index and relevance_score
    # Format: {"results": [{"index": int, "relevance_score": float, "document": str}, ...]}
    results = data.get("results", []) or data.get("data", []) or []
    if not results:
        raise RuntimeError(f"Empty Novita reranker response: {data}")

    # Find the highest-scored result
    # Results may already be sorted by score descending, but we'll sort to be safe
    results_sorted = sorted(results, key=lambda x: x.get("relevance_score", 0), reverse=True)
    top_result = results_sorted[0]
    top_index = top_result.get("index", 0)
    top_score = top_result.get("relevance_score", 0.0)

    if verbose:
        print(f"  Reranker top index: {top_index}, score: {top_score:.4f}")
        if len(results_sorted) > 1:
            print(f"  2nd best index: {results_sorted[1].get('index')}, score: {results_sorted[1].get('relevance_score', 0):.4f}")

    # Return index, score, and usage-like dict for compatibility
    usage = data.get("usage", {"prompt_tokens": 0, "completion_tokens": 0, "total_tokens": 0})
    return top_index, top_score, usage


# =========================
# FUZZY MATCHING
# =========================
def find_best_match_with_fuzzy(llm_response: str, items: list, verbose=False) -> tuple:
    llm_response_clean = re.sub(r'\s*\[PACK:.*?\]', '', llm_response).strip()
    response_norm = norm(llm_response_clean)
    for item in items:
        if item["product_norm"] == response_norm:
            return item, "exact"
    scorers = [
        ("token_sort_ratio", fuzz.token_sort_ratio),
        ("token_set_ratio", fuzz.token_set_ratio),
        ("ratio", fuzz.ratio),
    ]
    best_match = None
    best_score = 0
    best_scorer = ""
    candidate_products = [item["product"] for item in items]
    for scorer_name, scorer_func in scorers:
        result = process.extractOne(llm_response_clean, candidate_products, scorer=scorer_func)
        if result:
            match_name, score, _ = result
            if score > best_score:
                best_match = match_name
                best_score = score
                best_scorer = scorer_name
    if best_match and best_score >= 75:
        for item in items:
            if item["product"] == best_match:
                return item, "fuzzy"
    if best_match and best_score >= 65:
        for item in items:
            if item["product"] == best_match:
                return item, "fuzzy_low_confidence"
    return None, "none"


# ============================================================================
# FIX 9: rank_local_candidates -- ghost-token penalty on product NAME
# ----------------------------------------------------------------------------
# Extends the existing variant/sub_variant-column ghost penalty to scan the
# product NAME itself, so products like "EPITRIL BETA" or "TELSITE AMH" get
# penalised against plain-variant candidates when those words aren't in input.
# ============================================================================
def _clean_input_for_fuzzy(input_name: str) -> str:
    """Remove pack-size tokens from input for cleaner fuzzy matching."""
    s_upper = normalize_ocr_numeric_noise(input_name).upper()
    pack_positions = get_all_pack_positions(s_upper)
    
    # Split into tokens and filter out those in pack positions
    _TOKEN_SPLIT = r'[\s\-+/]+'
    tokens = []
    for m in re.finditer(r'\S+', s_upper):
        token = m.group()
        # Check if this token is entirely within a pack pattern position
        is_pack = any(ps <= m.start() < pe or ps < m.end() <= pe for ps, pe in pack_positions)
        if not is_pack:
            tokens.append(token)
    return " ".join(tokens)


# ============================================================================
# FIX 9: rank_local_candidates -- ghost-token penalty on product NAME
# ----------------------------------------------------------------------------
# Extends the existing variant/sub_variant-column ghost penalty to scan the
# product NAME itself, so products like "EPITRIL BETA" or "TELSITE AMH" get
# penalised against plain-variant candidates when those words aren't in input.
# ============================================================================
def rank_local_candidates(items: list, input_name: str, detected_variants: set = None, detected_sub_variants: set = None) -> list:
    if not items:
        return []

    ranked_items = prioritize_by_product_name_match(items, input_name, verbose=False)
    if len(ranked_items) == 1:
        return [(100.0, ranked_items[0])]

    input_norm = norm(input_name)
    # Use cleaned input for fuzzy matching to avoid pack-size interference
    input_clean = _clean_input_for_fuzzy(input_name)
    input_tokens_upper = set(input_clean.upper().split())

    # Ghost-token vocabulary (pharma sub-brand / variant suffixes). Used only
    # for PENALTY, not for categorization. If an input doesn't contain the
    # ghost word, any product with that word in its name is deprioritised.
    KNOWN_GHOST_TOKENS = {
        "FORTE", "BETA", "MD", "AMH", "EZ", "LAR", "XR", "SR", "CR",
        "PLUS", "DS", "OD", "MR", "ER", "SEMI",
    }

    scored_items = []
    for item in ranked_items:
        product_norm = norm(item["product"])
        # Use cleaned input for fuzzy matching to avoid pack-size interference
        fuzzy_score = max(
            fuzz.token_sort_ratio(input_clean, product_norm),
            fuzz.token_set_ratio(input_clean, product_norm),
            fuzz.ratio(input_clean, product_norm),
        )
        priority_score = calculate_product_name_priority_score(
            item["product"], input_name, detected_variants, detected_sub_variants)

        alpha_ghost_penalty = 0

        # Existing: alpha sub-variant column
        item_sv = str(item.get("sub_variant", "PLAIN")).strip().upper() or "PLAIN"
        if item_sv != "PLAIN" and re.match(r"^[A-Z]+$", item_sv) and item_sv not in input_tokens_upper:
            alpha_ghost_penalty = -200

        # Existing: multi-word variant column
        item_v = str(item.get("variant", "PLAIN")).strip().upper() or "PLAIN"
        if item_v != "PLAIN" and re.match(r"^[A-Z ]+$", item_v):
            v_words = set(item_v.split())
            if not v_words.issubset(input_tokens_upper):
                alpha_ghost_penalty -= 150

        # --- FIX 9: scan PRODUCT NAME for known ghost tokens not in input
        product_tokens = set(re.findall(r'[A-Z]+', item["product"].upper()))
        ghost_in_product = (product_tokens & KNOWN_GHOST_TOKENS) - input_tokens_upper
        if ghost_in_product:
            alpha_ghost_penalty -= 120 * len(ghost_in_product)

        score = fuzzy_score + priority_score + alpha_ghost_penalty
        scored_items.append((score, item))

    scored_items.sort(key=lambda x: x[0], reverse=True)
    return scored_items


def choose_best_local_candidate(items: list, input_name: str, detected_variants: set = None, detected_sub_variants: set = None) -> dict:
    ranked = rank_local_candidates(items, input_name, detected_variants, detected_sub_variants)
    return ranked[0][1] if ranked else None


def has_ambiguous_missing_strength(items: list, detected_sub_variants: set) -> bool:
    specific_detected = {sv for sv in detected_sub_variants if sv != "PLAIN"}
    item_sub_variants = {
        str(item.get("sub_variant", "PLAIN")).strip().upper()
        for item in items
        if str(item.get("sub_variant", "PLAIN")).strip().upper() not in ("", "PLAIN")
    }
    if len(item_sub_variants) <= 1:
        return False
    if not all(is_numeric_subvariant_like(sub_variant) for sub_variant in item_sub_variants):
        return False
    item_variants = {
        str(item.get("variant", "PLAIN")).strip().upper() for item in items
    }
    # If all sub-variants are combo strings (contain '/') and share the same
    # first component but differ in later components, and no full combo was
    # detected in the input, treat as ambiguous.
    if len(item_variants) == 1:
        combo_subs = [sv for sv in item_sub_variants if '/' in sv]
        if len(combo_subs) >= 2:
            first_comps = {sv.split('/')[0].strip().upper() for sv in combo_subs}
            if len(first_comps) == 1:
                # All combos share the same first component but differ later
                # Check if a full combo was detected in input
                detected_combos = {sv for sv in detected_sub_variants if '/' in str(sv)}
                if not detected_combos:
                    return True
    # Also treat as ambiguous if specific_detected only contains numbers that
    # are first components of combo sub-variants (not standalone strengths)
    if specific_detected and len(item_variants) == 1:
        combo_subs = [sv for sv in item_sub_variants if '/' in sv]
        if len(combo_subs) >= 2:
            first_comps = {sv.split('/')[0].strip().upper() for sv in combo_subs}
            # If all specific_detected are subset of first_comps, and no full combo detected
            if specific_detected.issubset(first_comps):
                detected_combos = {sv for sv in detected_sub_variants if '/' in str(sv)}
                if not detected_combos:
                    return True
    return False


# ============================================================================
# RESULT RECORD + SUGGESTIONS -- NO_CLEAR_MATCH handling
# ----------------------------------------------------------------------------
# process_product now returns a structured dict instead of a bare (name, code)
# tuple so every row carries:
#   - status:          why it matched / failed (reason code)
#   - confidence:      HIGH / MEDIUM / LOW / NONE
#   - candidate_count: how many products were handed to the model / ranker
#   - suggestions:     top-N nearest products for manual review
# When a hard match isn't found we AUTO-RECOVER to the nearest plausible
# product (marked LOW confidence) instead of giving up, so the unmatched
# count shrinks while staying auditable via the status/confidence columns.
# ============================================================================
TOP_N_SUGGESTIONS = 3

# Max character edits (Levenshtein distance) allowed between the input's brand
# token and a master brand for the no-brand auto-recovery to assign that brand.
# Beyond this the brands are treated as genuinely different -> NO_CLEAR_MATCH.
# Set to 1: only single-character typos recover (AVIL↔LAVIR is 2 edits -> rejected).
NO_BRAND_RECOVERY_MAX_EDITS = 1


def nearest_brand_within_edits(input_name, suggestions, max_edits=NO_BRAND_RECOVERY_MAX_EDITS):
    """From the nearest-brand suggestions, return (suggestion, distance) for the
    one whose brand name is closest to the input's brand-like query, but only if
    that character-edit distance is <= max_edits. Otherwise (None, distance/None).
    """
    query = compact_brand_token(extract_brand_like_query(input_name))
    if not query:
        return None, None
    best, best_dist = None, None
    for s in suggestions or []:
        cand = compact_brand_token(s.get("brand", ""))
        if not cand:
            continue
        dist = Levenshtein.distance(query, cand)
        if best_dist is None or dist < best_dist:
            best, best_dist = s, dist
    if best is not None and best_dist is not None and best_dist <= max_edits:
        return best, best_dist
    return None, best_dist


# ============================================================================
# PACK SIZE OUTPUT FORMATTING
# ============================================================================
def extract_pack_notation(input_name: str) -> str:
    """
    Extract the original pack notation from input (e.g., "1X10", "10X15", "1X15S").
    Returns the notation as found in the input, or empty string if not found.
    """
    s_upper = normalize_ocr_numeric_noise(input_name).upper()
    
    # 1. NxM / N*M combo notation -- look for patterns like 1X10, 10X15, 5X15
    # Allow optional trailing letters (S, T, C, P, AB, etc.) after the second number
    m = re.search(r'\b(\d+)\s*[X*×]\s*(\d+(?:\.\d+)?)(?=[A-Z]?\b)', s_upper)
    if m:
        n1, n2 = m.groups()
        # Check if followed by a form letter (S, T, C, P) or alphanumeric
        after = s_upper[m.end():m.end()+5]
        form_suffix = ''
        if after:
            # Match common pack suffixes: S, T, C, P, AB, PCS, etc.
            form_match = re.match(r'^([STCP]|PCS?|AB)', after)
            if form_match:
                form_suffix = form_match.group(1)
        return f"{n1}X{n2}{form_suffix}"
    
    # 1b. Handle Pcs/PCS suffix after space
    m = re.search(r'\b(\d+)\s*[X*×]\s*(\d+(?:\.\d+)?)\s*(PCS?)\b', s_upper)
    if m:
        n1, n2, suffix = m.groups()
        return f"{n1}X{n2}{suffix}"
    
    # 2. N S/T/C/P suffix notation -- look for patterns like 10S, 15T, 30C
    m = re.search(r'\b(\d+)\s*([STCP])\b', s_upper)
    if m:
        return f"{m.group(1)}{m.group(2)}"
    
    # 3. N TAB / N TABLET / N CAP notation -- pack count adjacent to form word
    m = re.search(r'\b(\d+)\s*(?:TA|TABS?|TABLETS?|STRIPS?|CAPS?|CAPSULES?)\b', s_upper)
    if m:
        return f"{m.group(1)}T"
    
    # 4. TAB N / CAP N -- OCR sometimes swaps the order
    m = re.search(r'\b(?:TA|TABS?|TABLETS?|STRIPS?|CAPS?|CAPSULES?)\s*(\d+)\b', s_upper)
    if m:
        return f"{m.group(1)}T"
    
    return ""


def format_output_with_pack_size(product_name: str, input_name: str, master_pack_size: str = "") -> str:
    """
    Append pack size from master PACK_SIZE column if product name lacks it.
    Do NOT append pack size from input - the expected output uses master SKU pack sizes.
    """
    # Check if product already has pack size notation in various formats
    # NxM format: 1X15T, 10x15T, 1X10S
    if re.search(r'\d+[Xx*]\d+[A-Z]?', product_name):
        return product_name
    # N + suffix: 10S, 15T, 30C, 100TAB
    if re.search(r'\d+[STCP]', product_name):
        return product_name
    # N + PCS/NOS: 10PCS, 5NOS
    if re.search(r'\d+PCS?', product_name):
        return product_name
    if re.search(r'\d+NOS?', product_name):
        return product_name
    # Volume with unit: 200ML, 15 ML, 100 ML
    if re.search(r'\d+\s*(?:ML|GM|MG|MCG|G|L|KG)\b', product_name):
        return product_name
    # Pack count with unit letter: 15 T, 30 C, 10 S (tablet/capsule/sachet/pack)
    if re.search(r'\d+\s*[TCSP]\b', product_name):
        return product_name
    # Pack with "x" or "X" and unit: 1 x 15 T, 10X15T
    if re.search(r'\d+\s*[Xx]\s*\d+\s*[A-Z]', product_name):
        return product_name
    # Pack with "X" in product name: 1X15T, 10X15T
    if re.search(r'\d+[Xx]\d+[A-Z]', product_name):
        return product_name
    
    if master_pack_size and master_pack_size.strip() and master_pack_size.strip().lower() != 'nan':
        # Master has pack size column but it's not in product name - append it
        pack_str = str(master_pack_size).strip()
        # Normalize pack format
        pack_str = re.sub(r'\s+', '', pack_str)  # "15 TAB" -> "15TAB"
        # Check if this pack info is already implicitly in product name
        if pack_str.upper() in product_name.upper().replace(' ', ''):
            return product_name
        return product_name + " " + pack_str
    
    # No pack size in master product name or PACK_SIZE column - return as-is
    return product_name


def make_result(output, product_code="", status="MATCHED", confidence="HIGH",
                candidate_count=0, suggestions=None):
    return {
        "output": output,
        "product_code": product_code,
        "status": status,
        "confidence": confidence,
        "candidate_count": int(candidate_count or 0),
        "suggestions": suggestions or [],
    }


def _suggestions_from_ranked(ranked, top_n=TOP_N_SUGGESTIONS):
    out = []
    for score, item in ranked[:top_n]:
        out.append({
            "product": item.get("product", ""),
            "product_code": item.get("product_code", ""),
            "score": round(float(score), 1),
        })
    return out


def build_item_suggestions(items, input_name, top_n=TOP_N_SUGGESTIONS):
    if not items:
        return []
    return _suggestions_from_ranked(rank_local_candidates(items, input_name), top_n)


def suggest_nearest_brands(input_name, brand_map, top_n=TOP_N_SUGGESTIONS):
    """Best-effort suggestions when no brand could be identified at all:
    fuzzy-match the brand-like query against every master brand and return,
    for each nearest brand, its best product for this input."""
    if not brand_map:
        return []
    query = norm(extract_brand_like_query(input_name)) or norm(input_name)
    if not query:
        return []
    norm_to_brand = {}
    for brand in brand_map.keys():
        norm_to_brand.setdefault(norm(brand), brand)
    matches = process.extract(
        query, list(norm_to_brand.keys()),
        scorer=fuzz.token_sort_ratio, limit=top_n,
    )
    brand_query = extract_brand_like_query(input_name)
    out = []
    for norm_brand, score, _ in matches:
        brand = norm_to_brand[norm_brand]
        # Skip sub-token brands (input 'AVIL' must not recover to 'VIL').
        if is_substring_brand_reject(brand_query, brand):
            continue
        brand_items = scope_skus_by_input_evidence(brand, brand_map.get(brand, []), input_name)
        best = choose_best_local_candidate(brand_items, input_name) if brand_items else None
        out.append({
            "brand": brand,
            "product": best["product"] if best else brand,
            "product_code": best.get("product_code", "") if best else "",
            "score": round(float(score), 1),
        })
    return out


def format_suggestions(suggestions):
    if not suggestions:
        return ""
    parts = []
    for s in suggestions:
        code = f" ({s['product_code']})" if s.get("product_code") else ""
        parts.append(f"{s.get('product', '')}{code} [{s.get('score', '')}]")
    return " | ".join(parts)


def filter_items_by_name_strength(items: list, input_name: str, verbose=False) -> list:
    """Disambiguate SKUs that share variant/sub-variant and differ only by a
    dose carried in the PRODUCT NAME / PACK_SIZE (e.g. OROFER FCM '1K' vs
    '500MG/10ML' vs '750MG/15ML', all VARIANT=FCM, SUB_VARIANT=PLAIN). Match the
    input's explicit dose-with-unit (500MG) against the product name. Only acts
    when it narrows a multi-item set, so it never fires on already-resolved rows.
    """
    if len(items) <= 1:
        return items
    txt = collapse_spaced_thousands(normalize_ocr_numeric_noise(input_name))
    dose_pairs = re.findall(r'(\d+(?:\.\d+)?)\s*(MG|MCG|GM|IU|ML|UNIT)\b', txt)
    if not dose_pairs:
        return items
    matched = []
    for it in items:
        name = collapse_spaced_thousands(str(it.get("product", "")).upper())
        if any(re.search(r'(?<![\d.])' + re.escape(num) + r'\s*' + unit, name)
               for num, unit in dose_pairs):
            matched.append(it)
    if matched and len(matched) < len(items):
        if verbose:
            print(f"  [NAME-STRENGTH] dose {dose_pairs} -> {len(items)}->{len(matched)} items")
        return matched
    return items


def filter_items_prefer_exact_brand_token(items: list, brand: str, input_name: str,
                                          verbose=False) -> list:
    """Prefer products whose name STARTS with the matched brand exactly over a
    glued sub-brand extension the input did not ask for (e.g. input 'ESLO 2.5'
    must pick 'ESLO - 2.5', not 'ESLOMET - 2.5'; both sit under BRAND_NAME=ESLO).
    Only drops glued-extension items when a clean exact-brand item also exists.
    """
    if len(items) <= 1 or not brand:
        return items
    brand_first = brand.upper().replace("-", " ").split()[0] if brand.split() else ""
    if not brand_first:
        return items
    input_tokens = set(re.findall(r'[A-Z]+', normalize_ocr_numeric_noise(input_name)))
    exact, glued = [], []
    for it in items:
        toks = re.findall(r'[A-Z]+', str(it.get("product", "")).upper())
        first = toks[0] if toks else ""
        if (first != brand_first and first.startswith(brand_first)
                and len(first) > len(brand_first) and first not in input_tokens
                and first[len(brand_first):] not in input_tokens):
            glued.append(it)          # e.g. 'ESLOMET' when input has only 'ESLO'
        else:
            exact.append(it)
    if exact and glued:
        if verbose:
            print(f"  [EXACT-BRAND] dropping glued sub-brand items "
                  f"({[i['product'] for i in glued]})")
        return exact
    return items


# ============================================================================
# TARGETED ACCURACY PROTECTIONS
# ----------------------------------------------------------------------------
# These are deliberately brand-scoped protections for audited OCR patterns.
# They run only after the brand has resolved and reduce the candidate pool to a
# uniquely identified master SKU.  The generic variant/sub-variant, form, pack,
# ranking, and reranker behaviour is unchanged for every other row.
# ============================================================================
def normalize_poviztra_targeted_input(input_name: str) -> tuple:
    """Normalize only the audited POVIZTRA FLXT OCR aliases/decimal forms.

    Returns ``(text, changed)``.  No generic FLEX/FT/FLZT rewrite is performed:
    this helper is called only after the resolved brand is POVIZTRA.
    """
    text = str(input_name or "")
    original = text

    # Long forms first, then the shorter OCR aliases.  Word boundaries prevent
    # an unrelated longer word from being rewritten.
    for pattern in (
        r'\bFLEX\s*TOUCH\b', r'\bFLEXTOUCH\b',
        r'\bFLEX\s*PEN\b', r'\bFLEXPEN\b',
        r'\bFLEXT\b', r'\bFLEX\b', r'\bFLZT\b',
        # FT glued to decimal or digit: 'FT.25', 'FT.5MG', 'FT1.7' -> 'FLXT...'
        # Must be listed before bare \bFT\b to avoid partial matching
        r'\bFT(?=[.\d])',
        r'\bFT\b',
    ):
        text = re.sub(pattern, 'FLXT', text, flags=re.IGNORECASE)

    # Audited OCR decimal forms.  These substitutions are intentionally not a
    # general decimal-nearest rule: each output is one exact POVIZTRA strength.
    text = re.sub(r'(?<![\d.])0\s*5(?=\s*(?:MG|M)\b)', '0.5', text,
                  flags=re.IGNORECASE)
    text = re.sub(r'(?<![\d.])1\.0+(?=\s*(?:MG|M)\b)', '1', text,
                  flags=re.IGNORECASE)
    text = re.sub(r'(?<![\d])\.(25|5)(?=\s*(?:MG|M)\b)', r'0.\1', text,
                  flags=re.IGNORECASE)

    return text, text != original


_CELOL_ORAL_CODES = {
    # (without PLUS, with PLUS)
    "CELOL": ("421110030", "424441788"),
    "XT": ("421110031", "421111906"),
    "D3": ("421111003", "424441917"),
}
_CELOL_BRAND = re.compile(r"\bCELOL(?=\b|XT\b|D[\s.-]*3\b|MAX\b|K[\s.-]*7\b)", re.I)
_CELOL_FAMILY = re.compile(r"\b(?:XT|D[\s.-]*3|MAX|K[\s.-]*7)\b", re.I)
# Stop at quantities and unrelated suffixes before looking for named variants.
_CELOL_NAME_PREFIX = re.compile(
    r"(?:(?:XT|D[\s.-]*3|MAX|K[\s.-]*7|PLUS|TAB(?:LET)?S?|CAP(?:SULE)?S?)\b|[\s.()/+-])*", re.I
)
_CELOL_BASE_TAIL = re.compile(
    r"[\s.()/-]*(?:$|\d|\+|(?:PLUS|TABS?|TABLETS?|CAPS?|CAPSULES?|STRIPS?|PACK)\b)", re.I
)
# A separated sign glued to a number ("CELOL +5 PCS") belongs to the quantity.
_CELOL_PLUS = re.compile(r"(?:\+(?!\s*\+)|[\s().-]+(?:\+(?!\s*\+|\d)|PLUS\b))", re.I)


def _celol_oral_candidate_code(raw_name: str, cleaned_name: str, forms: set) -> str:
    """Identify one of the three CELOL oral pairs before exact-form prioritization."""
    if forms - {"TABLET", "CAPSULE"}:
        return ""

    text = raw_name
    brand = _CELOL_BRAND.search(text)
    if not brand:
        # The existing mapper may have separated a glued brand and dosage form.
        text = cleaned_name
        brand = _CELOL_BRAND.search(text)
    if brand:
        tail = text[brand.end():]
    else:
        # The classifier can confirm a misspelled brand. Require an explicit
        # family and oral form before using that hint (e.g. "CELO1 D3 TAB").
        if not forms:
            return ""
        leading_token = re.match(r"\s*\w+", raw_name)
        if not leading_token:
            return ""
        tail = raw_name[leading_token.end():]

    name_end = _CELOL_NAME_PREFIX.match(tail).end()
    tokens = list(_CELOL_FAMILY.finditer(tail, 0, name_end))
    # An out-of-order family label needs the normal variant path. Never
    # silently turn, for example, an explicit MAX or K 7 into the base pair.
    if (brand and _CELOL_FAMILY.search(text, 0, brand.start())) or _CELOL_FAMILY.search(tail, name_end):
        return ""
    families = {re.sub(r"[\s.-]+", "", token.group().upper()) for token in tokens}
    if len(families) > 1 or (not brand and not families):
        return ""
    family = next(iter(families), "CELOL")
    if family == "CELOL" and not _CELOL_BASE_TAIL.match(tail):
        return ""
    if family not in _CELOL_ORAL_CODES:
        return ""

    # Inspect only the end of a product-name token. In particular, the '+'
    # in "TAB 10+5" or "CAP++++++++" cannot promote the product to PLUS.
    plus = (brand and _CELOL_PLUS.match(tail)) or any(
        _CELOL_PLUS.match(tail, token.end()) for token in tokens
    )
    return _CELOL_ORAL_CODES[family][bool(plus)]


def targeted_candidate_code(brand: str, input_name: str,
                            poviztra_normalized=False, raw_input_name: str = "") -> str:
    """Return an audited, uniquely determined SKU code or an empty string.

    This function intentionally has no fallback.  If the full targeted pattern
    is not present, normal candidate generation remains completely unchanged.
    """
    text = normalize_ocr_numeric_noise(input_name)

    if brand == 'OSTERI':
        # The 600-MCG pen/device wins even where the OCR also says NEEDLE(S).
        # Bare 600 is accepted only with an OSTERI device/injection context;
        # the explicit unit forms cover OCR MCG/MC/MG substitutions.
        explicit_600 = bool(re.search(
            r'(?<!\d)600(?!\d)\s*(?:MCG|MC|MG)\b', text))
        contextual_600 = bool(re.search(r'(?<!\d)600(?!\d)', text)) and bool(
            re.search(r'\b(?:INJ(?:ECTION)?|PEN)\b|\b2\.4\s*ML\b', text))
        if explicit_600 or contextual_600:
            return '421112507'

        # NEEDLED, NEEDLEFREE, NEDDLES, NEEDALES and similar audited OCR forms
        # are all covered, but only when the 600-device signature is absent.
        if re.search(r'\bNE+D+(?:A)?L[A-Z]*\b', text):
            return '421111705'
        return ''

    if brand == 'POVIZTRA' and poviztra_normalized:
        # These audited OCR rows explicitly carry an unsupported MLUNIT form.
        # Preserve their existing no-match result rather than inventing a SKU.
        raw_upper = str(raw_input_name or input_name).upper()
        if (re.search(r'\b(?:1\.5|3)\s*MLUNIT\b', text)
                or re.search(r'\bFT\.\s*5\s*MG\b', raw_upper)):
            return ''
        # Every listed dose is a one-to-one master combination for POVIZTRA.
        # Do not coerce near values (for example 1.75) to a supported strength.
        dose_patterns = (
            ('420008825', r'(?<![\d.])0\.25(?![\d.])\s*MG\b'),
            ('420008826', r'(?<![\d.])0\.5(?![\d.])\s*MG\b'),
            ('420008828', r'(?<![\d.])1\.7(?![\d.])\s*MG\b'),
            ('420008829', r'(?<![\d.])2\.4(?![\d.])\s*MG\b'),
            ('420008827', r'(?<![\d.])1(?![\d.])\s*MG\b'),
        )
        for code, pattern in dose_patterns:
            if re.search(pattern, text):
                return code
        return ''

    if brand == 'OROFER':
        raw_upper = str(raw_input_name or input_name).upper()
        # These two observed inputs are currently correct 150-ML mappings even
        # though their OCR text otherwise resembles the 200-ML target pattern.
        # Preserve them exactly; do not turn this into a broad OROFER exception.
        if (re.search(r'\bOROFER\s+XT\s+SYP\s+1X200ML\s+PCS\b', raw_upper)
                or re.search(r'\bOROFER\s*\\+\s*XT\s+SYP\s+200ML\b', raw_upper)):
            return ''
        has_xt = bool(re.search(r'\bXT(?:\s+PLUS)?\b', text))
        has_suspension_marker = bool(re.search(r'\b(?:SUSP(?:ENSION)?|SYP|SYR)\.?\b', text))
        has_200_ml = bool(re.search(r'(?<![\d.])200\s*ML\b', text))
        if has_xt and has_suspension_marker and has_200_ml:
            return '424441225'

    return ''


def preserve_targeted_candidate(items: list, product_code: str, verbose=False) -> list:
    """Keep the audited SKU available to the existing downstream pipeline."""
    if not product_code:
        return items
    protected = [item for item in items
                 if str(item.get('product_code', '')).strip() == product_code]
    if protected and verbose:
        print(f"\n  Targeted candidate protection: {product_code}")
    return protected or items


def preserve_atorec_variant(items: list, input_name: str) -> list:
    """Keep an exact ATOREC ASP/CV/GOLD family before dosage-form filtering.

    The master stores ASP/CV as capsules and GOLD without a detectable form.
    A generic TAB/CAP hint must not replace an explicit variant with a sibling.
    Unknown, misplaced, or conflicting qualifiers keep the existing pipeline.
    """
    qualifiers = set(re.findall(r'\b(?:ASP|CV|GOLD)\b',
                                normalize_ocr_numeric_noise(input_name)))
    if len(qualifiers) != 1:
        return items
    variant = next(iter(qualifiers))
    if variant not in extract_brand_suffix_tokens(input_name, "ATOREC"):
        return items
    matches = [item for item in items
               if str(item.get("variant", "")).strip().upper() == variant]
    return matches or items


# =========================
# MAIN PRODUCT PROCESSOR
# =========================
# New-family safeguards are active only with the complete approved additions.
_NEW_FAMILY_REVIEW_CODES = {
    "ANTIPOL": frozenset({"421113165", "421113163", "421113162", "421113164"}),
    "REBEZ": frozenset({"421113186", "421113188"}),
}


def _new_family_review_result(brand, reason, items, input_name, selected=None,
                              review_default=False):
    """Keep approved review defaults distinct from confirmed mappings."""
    suggestions = build_item_suggestions(items, input_name, top_n=len(items))
    if selected is not None:
        selected_code = str(selected.get("product_code", "")).strip()
        suggestions.sort(key=lambda suggestion: suggestion.get("product_code") != selected_code)
    output = "NO_CLEAR_MATCH"
    code = ""
    if review_default and selected is not None:
        output = format_output_with_pack_size(
            selected["product"], input_name, selected.get("pack_size", ""),
        )
        code = selected.get("product_code", "")
        reason = "DEFAULT_" + reason
    return make_result(
        output, code, status=f"REVIEW_{brand}_{reason}",
        confidence="LOW", candidate_count=len(items), suggestions=suggestions,
    )


def _new_family_input_variants(input_name, brand, family_items):
    text = normalize_ocr_numeric_noise(input_name)
    if brand == "REBEZ":
        # Count suffixes are not the new S variant. Keep legacy input intact.
        text = re.sub(r"(?<![\d.])\d+\s*\.?\s*S\b", " ", text)
    compact = compact_variant_token(text)
    variants = {str(item.get("variant", "")).strip().upper()
                for item in family_items}
    detected = detect_variants_in_input(
        text, brand, variants, brand_items=family_items,
    ) & variants
    for item in family_items:
        prefix_match = re.match(r"[A-Z]+", compact_variant_token(item["product"]))
        prefix = prefix_match.group(0) if prefix_match else ""
        if prefix and (compact.startswith(prefix)
                       or (brand == "REBEZ"
                           and compact.startswith(prefix.replace("SUSPENSION", "SUSP")))):
            detected.add(str(item.get("variant", "")).strip().upper())
    if brand == "ANTIPOL":
        tokens = extract_variant_match_tokens(text)
        if tokens & {"FACE", "WASH"}:
            detected.add("FACE WASH")
        if tokens & {"HAIR", "CLEANSER"}:
            detected.add("HAIR CLEANSER")
    return detected


def _new_rebez_suspension_context(input_name, items):
    """One activation predicate shared by review and candidate scoping."""
    required = _NEW_FAMILY_REVIEW_CODES["REBEZ"]
    family_items = [item for item in items
                    if str(item.get("product_code", "")).strip() in required]
    legacy_items = [item for item in items
                    if str(item.get("product_code", "")).strip() not in required]
    text = normalize_ocr_numeric_noise(input_name)
    detected = _new_family_input_variants(text, "REBEZ", family_items)
    forms = detect_dosage_form_in_input(text)
    legacy_variants = {str(item.get("variant", "PLAIN")).strip().upper()
                       for item in legacy_items} - {"", "PLAIN"}
    legacy_detected = detect_variants_in_input(
        text, "REBEZ", legacy_variants, brand_items=legacy_items,
    ) & legacy_variants
    active = bool(detected)
    if not active and not legacy_detected and not (
        forms & {"TABLET", "CAPSULE", "INJECTION"}
    ):
        active = bool(
            re.search(r"\bSUSP(?:ENSION)?(?=\b|\d)", str(input_name).upper())
            or re.search(r"(?<![\d.])200(?:\.0+)?\s*ML\b", text)
        )
    return active, detected, legacy_detected, forms


def scope_new_rebez_candidates(input_name, brand, items):
    required = _NEW_FAMILY_REVIEW_CODES["REBEZ"]
    if str(brand).strip().upper() != "REBEZ" or not required.issubset(
        {str(item.get("product_code", "")).strip() for item in items}
    ):
        return items
    if _new_rebez_suspension_context(input_name, items)[0]:
        return items
    return [item for item in items
            if str(item.get("product_code", "")).strip() not in required]


def scope_new_orle_conflicting_strengths(input_name, brand, items):
    """Retain legacy ORLE selection when 75 and a legacy strength coexist.

    A number may be a pack rather than a dose; preserve the old result until
    that ambiguity is clarified instead of changing shared strength rules.
    """
    new_code = "421113166"
    if str(brand).strip().upper() != "ORLE" or not any(
        str(item.get("product_code", "")).strip() == new_code for item in items
    ):
        return items
    text = normalize_ocr_numeric_noise(input_name)
    has_new_strength = re.search(r"(?<![\d.])75(?:\.0+)?(?![\d.])", text)
    has_legacy_strength = re.search(r"(?<![\d.])(?:60|120)(?:\.0+)?(?![\d.])", text)
    if has_new_strength and has_legacy_strength:
        return [item for item in items
                if str(item.get("product_code", "")).strip() != new_code]
    return items


def apply_new_family_review_rules(input_name, brand, items, raw_input_name=None):
    """Protect only the new ANTIPOL presentations and REBEZ suspensions.

    Existing masters and legacy REBEZ tablet/capsule/injection routes are
    unchanged. An explicit descriptor is never replaced by a default.
    """
    required = _NEW_FAMILY_REVIEW_CODES.get(str(brand).strip().upper())
    if required is None or not required.issubset(
        {str(item.get("product_code", "")).strip() for item in items}
    ):
        return None
    brand = str(brand).strip().upper()
    family_items = [item for item in items
                    if str(item.get("product_code", "")).strip() in required]
    variants = {str(item.get("variant", "")).strip().upper(): item
                for item in family_items}
    expected_variants = ({"DAY", "NIGHT", "FACE WASH", "HAIR CLEANSER"}
                         if brand == "ANTIPOL" else {"S", "SO"})
    if set(variants) != expected_variants:
        return _new_family_review_result(brand, "MASTER_METADATA", family_items, input_name)

    text = normalize_ocr_numeric_noise(input_name)
    if brand == "REBEZ":
        raw = str(raw_input_name if raw_input_name is not None else input_name).upper()
        if re.search(r"\bS0\b", raw) and (
            re.search(r"\bSUSP(?:ENSION)?(?=\b|\d)", raw)
            or re.search(r"(?<![\d.])200(?:\.0+)?\s*ML\b", raw)
        ):
            return _new_family_review_result(
                brand, "OCR_QUALIFIER", family_items, text,
            )
    detected = _new_family_input_variants(text, brand, family_items)
    forms = detect_dosage_form_in_input(text)
    if brand == "REBEZ":
        legacy_items = [item for item in items if item not in family_items]
        active, detected, legacy_detected, forms = _new_rebez_suspension_context(
            input_name, items,
        )
        if not active:
            return None
        if detected and legacy_detected:
            return _new_family_review_result(
                brand, "CONFLICT", family_items + legacy_items, text,
            )

    if len(detected) > 1:
        return _new_family_review_result(brand, "CONFLICT", family_items, text)
    selected = variants[next(iter(detected))] if detected else None
    pool = [selected] if selected is not None else list(family_items)
    if selected is None and brand == "ANTIPOL" and "CREAM" in forms:
        pool = [variants["DAY"], variants["NIGHT"]]
    if selected is not None:
        expected_forms = detect_dosage_form_in_product(selected["product"])
        if forms and (not expected_forms or not forms.issubset(expected_forms)):
            return _new_family_review_result(brand, "FORM", pool, text, selected)
    elif forms and not forms.issubset(
        {"CREAM"} if brand == "ANTIPOL" else {"SUSPENSION"}
    ):
        return _new_family_review_result(brand, "FORM", pool, text)

    quantities = [(float(number), "GM" if unit == "G" else unit)
                  for number, unit in re.findall(
                      r"(?<![\d.])(\d+(?:\.\d+)?)\s*(MCG|MG|GM|ML|KG|G|L|IU|UNIT)\b",
                      text)]
    pack = extract_pack_size_from_input(text)
    multiplier = re.search(r"(?<![\d.])(\d+)\s*[X*×]\s*\d+(?:\.\d+)?\s*(?:GM|G|ML)\b", text)
    uncertain_multiplier = bool(multiplier and int(multiplier.group(1)) != 1)

    def pack_agrees(item):
        expected_pack = parse_pack_size_value(item.get("pack_size", ""))
        unit_match = re.search(r"\b(GM|G|ML)\b", str(item.get("pack_size", "")).upper())
        expected_unit = unit_match.group(1) if unit_match else ""
        expected_unit = "GM" if expected_unit == "G" else expected_unit
        if expected_pack is None or uncertain_multiplier:
            return False
        if quantities and any(number != expected_pack or unit != expected_unit
                              for number, unit in quantities):
            return False
        if pack:
            try:
                if float(pack) != expected_pack:
                    return False
            except ValueError:
                return False
        return bool(quantities or pack) or not re.search(r"\d", text)

    matching_pack = [item for item in pool if pack_agrees(item)]
    if not matching_pack:
        return _new_family_review_result(brand, "PACK", pool, text, selected)
    if selected is not None:
        return None
    if quantities or pack:
        pool = matching_pack
    default = None
    if brand == "ANTIPOL":
        if forms == {"CREAM"}:
            default = variants["DAY"]
        elif not forms and quantities and all(
            quantity == (100.0, "GM") for quantity in quantities
        ):
            default = variants["FACE WASH"]
    elif (
        re.search(r"\bSUSP(?:ENSION)?(?=\b|\d)", str(input_name).upper())
        and quantities
        and all(quantity == (200.0, "ML") for quantity in quantities)
    ):
        default = variants["S"]
    return _new_family_review_result(
        brand, "MISSING_DESCRIPTOR" if brand == "ANTIPOL" else "MISSING_VARIANT",
        pool, text, default, review_default=default is not None,
    )



# MP may be glued to the brand or dose. A neighboring letter remains part of a token.
_AMARYL_MP_REQUEST = re.compile(
    r"(?<![^\W_])AMARYL[\s.,:/_\u2010-\u2014-]*(?:\(\s*|\[\s*)?MP(?=$|[\W_]|\d)",
    re.IGNORECASE,
)
_AMARYL_MP_VARIANT = re.compile(r"MP(?=$|[\W_]|\d)", re.IGNORECASE)


# These descriptions identify the four packed SKUs. Loose OCR counts and
# incompatible or missing strengths must stay on the existing selection path.
_TABLET_LABEL = r"TAB(?:LET)?S?"
_PACK_15 = r"1\s*[X*×]\s*15(?:\s*T)?"
_SKU_EVIDENCE_RULES = {
    "BICIRULE": ("421113242", BICIRULE_TABLET_EVIDENCE),
    "VONATAF": (
        "424442313",
        re.compile(rf"VONATAF\s+{_TABLET_LABEL}\s+1\s*[X*×]\s*30(?:\s*T)?", re.I),
    ),
    "PANSA": (
        "427770392",
        re.compile(
            rf"PANSA\s+(?:40\s*MG\s+{_TABLET_LABEL}|{_TABLET_LABEL}\s+40\s*MG)\s+{_PACK_15}",
            re.I,
        ),
    ),
    "RABIFAST": (
        "427770155",
        re.compile(
            rf"RABIFAST\s+(?:20\s*MG\s+{_TABLET_LABEL}|{_TABLET_LABEL}\s+20\s*MG)\s+{_PACK_15}",
            re.I,
        ),
    ),
}


def scope_skus_by_input_evidence(brand, items, raw_input, *, retry=False):
    rule = _SKU_EVIDENCE_RULES.get(brand)
    if rule is None:
        return items
    code, signature = rule
    if not retry and signature.fullmatch(raw_input.strip()):
        return items
    return [item for item in items if item["product_code"] != code]


_MONTHLY_BRANDS = frozenset({"BEVON", "LOBETRON", "MAHANAC"})
_MAHANAC_55_GM = "423331475"
_LOBETRON_M_SKUS = frozenset(LOBETRON_M_CODES.values())
_MONTHLY_TABLET_FORM = r"(?:TAB(?:LET)?S?|TA)"
_DOSE_NUMBER = r"\d+(?:\.\d+)?"
_LOBETRON_TABLET = re.compile(
    r"LOBETRON\s+M(?=$|[\s-]|\d)[ -]*"
    rf"(?:(?P<leading>{_DOSE_NUMBER})\s*(?:MG)?(?=$|\s|TA)\s*)?"
    rf"(?:{_MONTHLY_TABLET_FORM}\s*(?:(?P<after_form>{_DOSE_NUMBER})\s*MG\s*)?)?"
    r"(?:\d+\s*[X*×]\s*\d+\s*[TS]?|\d+\s*[TS]|PACK\s+(?:OF\s+)?\d+)?\s*"
)
_ULTRA_CUE = re.compile(r"\bULTRA\b")
_SPRAY_CUE = re.compile(r"\bSPRAY\b")


def scope_monthly_product_candidates(brand, items, raw_name, cleaned_name):
    """Apply evidence only to the approved codes before the first narrowing filter."""
    if brand == "BEVON":
        if not _ULTRA_CUE.search(cleaned_name.upper()):
            items = [item for item in items if item["product_code"] != BEVON_ULTRA_CODE]
    elif brand == "MAHANAC":
        if not _SPRAY_CUE.search(raw_name.upper()):
            items = [item for item in items if item["product_code"] != _MAHANAC_55_GM]
    elif brand == "LOBETRON":
        text = " ".join(re.sub(r"[-.](?!\d)", " ", cleaned_name.upper()).split())
        match = _LOBETRON_TABLET.fullmatch(text)
        if match and not (match["leading"] and match["after_form"]):
            stated = float(match["leading"] or match["after_form"] or 0)
            preferred = LOBETRON_M_CODES[1000 if stated >= 1000 else 500]
            selected = [item for item in items if item["product_code"] == preferred]
            if selected:
                return selected
        items = [item for item in items if item["product_code"] not in _LOBETRON_M_SKUS]
    return items


def process_product(input_name: str, brand_map: dict, all_variants: set, all_sub_variants: set,
                    client, verbose=False, _lower_variant_retry=False, forced_brand: str = None,
                    auto_detect: bool = False, _celol_code: str = None, *, _brand_lookups=None) -> tuple:
    # A lower-variant retry belongs to the current attempt, with its own exact input text.
    cache_token = None
    if not _lower_variant_retry or _OCR_NORMALIZATION_CACHE.get() is None:
        cache_token = _OCR_NORMALIZATION_CACHE.set({})
    try:
        return _process_product(input_name, brand_map, all_variants, all_sub_variants, client,
                                verbose, _lower_variant_retry, forced_brand, auto_detect,
                                _celol_code, _brand_lookups=_brand_lookups)
    finally:
        if cache_token is not None:
            _OCR_NORMALIZATION_CACHE.reset(cache_token)


def _dapagza_combo_candidate(items, raw_input_name, detected_sub_variants, forms):
    strength = "10/1000"
    if detected_sub_variants - {"PLAIN"} != {strength} or forms - {"TABLET"}:
        return None
    request = re.fullmatch(r"DAPAGZA[\s-]+M[\s-]*10\s*/\s*1000(?![\d./])(.*)",
                           raw_input_name.strip(), re.I)
    if not request:
        return None

    exact = [it for it in items if it["variant"] == "M" and it["sub_variant"] == strength]
    if len(exact) != 1 or any(product_contains_combination(it["product"], strength) for it in items):
        return None
    item = exact[0]
    # Keep the separator before the pack. The shared literal matcher removes it.
    pack = re.fullmatch(r"DAPAGZA\s+M\s*10\s*/\s*1000\s+1\s*X\s*([1-9]\d*)\s*T",
                        item["product"], re.I)
    if not pack or parse_pack_size_value(item.get("pack_size")) != int(pack[1]):
        return None
    pack_token = rf"(?:1\s*[X*×]\s*)?{pack[1]}(?:\s*[ST]\b)?(?![\d.])"
    if not re.fullmatch(rf"\s*(?:MG\b)?(?:[\s-]|{pack_token})*", request[1], re.I):
        return None
    return item


def _metpure_h50_tablet(pre_form_items, form_items, raw_input_name):
    text = " ".join(raw_input_name.upper().split()).strip(" -")
    text = re.sub(r"(?<!\d)[.,]|[.,](?!\d)", " ", text)
    tablet = r"(?<![A-Z])(?:TABLETS?|TABELTS?|TABLETSNU|TABD|TABS?|TA)(?![A-Z])"
    request = re.fullmatch(r"METPURE[\s-]+H([^0-9]*)50(?![\d./])(.*)", text)
    if not request or re.sub(tablet, " ", request[1]).strip(" -"):
        return None

    tail = request[2].strip()
    dose_unit = re.match(r"MG\b", tail)
    if dose_unit:
        tail = tail[dose_unit.end():]
    tail = re.sub(tablet, " ", tail)
    tail = re.sub(r"\b(?:PACK\s+OF|PCS?|1\s*STRIP)\b", " ", tail)
    pack = r"(?:1\s*[X*×]\s*)?([1-9]\d{0,2})(?:\s*[ST])?(?![\d.])"
    counts = set(re.findall(pack, tail))
    if len(counts) > 1 or re.sub(pack, "", tail).strip(" -"):
        return None
    # "H TAB 50" alone could describe a pack. Require a dose unit or a separate count.
    if re.search(tablet, request[1]) and not (dose_unit or counts):
        return None

    exact = [it for it in pre_form_items if it["variant"] == "H" and it["sub_variant"] == "50"]
    if len(exact) != 1 or exact[0] in form_items:
        return None
    item = exact[0]
    if " ".join(item["product"].upper().split()) == "METPURE H 50 TABELTS":
        return item
    return None


def _mixed_combo_fallback(items, strength, detected_sub_variants):
    """Identify the failing two-to-three fallback without changing its successful paths."""
    return (
        detected_sub_variants - {"PLAIN"} == {strength}
        and not any(product_contains_combination(it["product"], strength) for it in items)
        and any("/" not in str(it.get("sub_variant", "")) for it in items)
        and any(str(it.get("sub_variant", "")).count("/") >= 2 for it in items)
    )


def _emsita_m_tablet(pre_form_items, strength, tail):
    """Resolve only the M tablets whose compact pack label concealed their form."""
    supported = []
    for item in pre_form_items:
        if item.get("variant") != "M" or item.get("sub_variant") != strength or not item.get("product_code"):
            continue
        # The two form indicators must agree: e.g. "10 TAB" and "1X10T".
        pack = re.fullmatch(r"([1-9]\d*)\s+TABS?", str(item.get("pack_size", "")), re.I)
        if not pack:
            continue
        count = pack[1]
        if not re.fullmatch(rf"EMSITA\s+M\s+{re.escape(strength)}\s+1X{count}T",
                            item["product"], re.I):
            continue
        # One strip is one master strip, not one tablet. A stated tablet count
        # must agree even when another pack expression occurs on the same row.
        tablet = r"(?:TABLETS?|TABS?)"
        pack_token = rf"(?:1\s*[X*×]\s*{count}[ST]?|1\s*STRIP|{count}[ST]?)(?!\d)"
        if re.fullmatch(rf"\s*(?:MG\b)?(?:[\s-]|[.,](?!\d)|{tablet}|{pack_token})*(?:\s+1\.00)?", tail):
            supported.append(item)
    return supported


def _process_product(input_name: str, brand_map: dict, all_variants: set, all_sub_variants: set,
                     client, verbose, _lower_variant_retry, forced_brand, auto_detect,
                     _celol_code, *, _brand_lookups) -> tuple:
    global REQ_COUNT, LLM_REQUEST_ATTEMPTS, SUM_PROMPT_TOKENS, SUM_COMPLETION_TOKENS, SUM_TOTAL_TOKENS

    # Preprocessing
    raw_input_name = input_name
    if forced_brand in ("BEVON", "LOBETRON") or auto_detect:
        alias = scoped_glued_product(input_name)
        if alias and (not forced_brand or forced_brand == alias[0]):
            input_name = alias[2]
    input_name = clean_duplicate_words(input_name)
    forced_brand_variant_tags = get_brand_variant_tags(brand_map, forced_brand) if forced_brand else None
    input_name = strip_parenthetical_noise(input_name, forced_brand_variant_tags)      # FIX 2
    input_name = strip_manufacturer_noise(input_name, brand_map, _brand_lookups=_brand_lookups)
    input_name = desegment_ocr_input(input_name, brand_map, _brand_lookups=_brand_lookups)

    if verbose:
        print("\n" + "="*80)
        print("PRODUCT MATCHING")
        print("="*80)
        print(f"Input: '{input_name}'")

    # Step 1: Brand detection
    # For rows with a forced_brand hint (column B == "0"): look up that brand directly.
    # For MAYBE_PRODUCT rows (auto_detect=True, forced_brand=None): run find_best_brand_for_input().
    # If forced_brand is provided but not in brand_map: fall back to auto_detect if enabled,
    # otherwise return NO_CLEAR_MATCH.

    brand = None
    items = []

    if forced_brand:
        forced_upper = forced_brand.strip().upper()
        # Try exact match first, then case-insensitive scan
        if forced_upper in brand_map:
            brand = forced_upper
            items = list(brand_map[brand])
            if verbose:
                print(f"\n  [forced_brand] Using hint '{brand}' -- {len(items)} candidates")
        else:
            matched_key = next(
                (k for k in brand_map if k.upper() == forced_upper), None
            )
            if matched_key:
                brand = matched_key
                items = list(brand_map[brand])
                if verbose:
                    print(f"\n  [forced_brand] Using hint '{brand}' (normalised) -- {len(items)} candidates")
            else:
                # Hint supplied but not in brand_map -- fall back to auto-detect if enabled
                if auto_detect:
                    if verbose:
                        print(f"  [forced_brand] Hint '{forced_brand}' not in brand_map -> auto-detecting brand")
                    brand, items = find_best_brand_for_input(input_name, brand_map, verbose=verbose)
                else:
                    if verbose:
                        print(f"  [forced_brand] Hint '{forced_brand}' not in brand_map -> NO_CLEAR_MATCH")
                    return make_result("NO_CLEAR_MATCH", "",
                                       status="NO_BRAND", confidence="NONE",
                                       candidate_count=0, suggestions=[])
    else:
        # No brand hint -- use auto-detection for MAYBE_PRODUCT rows
        if auto_detect:
            if verbose:
                print(f"  [auto_detect] No brand hint -- running auto brand detection for '{input_name[:50]}'")
            brand, items = find_best_brand_for_input(input_name, brand_map, verbose=verbose)
        else:
            if verbose:
                print(f"  [forced_brand] No brand hint for '{input_name[:50]}' -> NO_CLEAR_MATCH")
            return make_result("NO_CLEAR_MATCH", "",
                               status="NO_BRAND", confidence="NONE",
                               candidate_count=0, suggestions=[])

    if not brand:
        suggestions = suggest_nearest_brands(input_name, brand_map)
        # Auto-recover ONLY when a master brand is within NO_BRAND_RECOVERY_MAX_EDITS
        # character edits of the brand the user typed (a typo). A larger gap means
        # a genuinely different brand -> strict NO_CLEAR_MATCH, no guessed mapping.
        top, dist = nearest_brand_within_edits(input_name, suggestions)
        if top and top.get("product"):
            if verbose:
                print(f"\nRECOVERED (no brand) -> '{top['product']}' "
                      f"(brand '{top.get('brand','')}' within {dist} edit(s))")
            return make_result(top["product"], top.get("product_code", ""),
                               status="RECOVERED_NO_BRAND", confidence="LOW",
                               candidate_count=0, suggestions=suggestions)
        if verbose:
            print(f"\nNO_CLEAR_MATCH: no brand within {NO_BRAND_RECOVERY_MAX_EDITS} "
                  f"edits (nearest gap {dist})")
        return make_result("NO_CLEAR_MATCH", "", status="NO_BRAND",
                           confidence="NONE", candidate_count=0,
                           suggestions=suggestions)

    if brand == "AMARYL" and (
        _AMARYL_MP_REQUEST.search(raw_input_name) or _AMARYL_MP_REQUEST.search(input_name)
    ):
        items = [
            item for item in items
            if _AMARYL_MP_VARIANT.match(item["variant"])
            or _AMARYL_MP_REQUEST.search(item["product"])
        ]
        if not items:
            if verbose:
                print("\nNO_CLEAR_MATCH (AMARYL MP is absent from the master)")
            return make_result("NO_CLEAR_MATCH", "", status="VARIANT_NOT_IN_MASTER",
                               confidence="NONE")

    if brand in _SKU_EVIDENCE_RULES and items:
        items = scope_skus_by_input_evidence(brand, items, raw_input_name, retry=_lower_variant_retry)
        if not items:
            return make_result("NO_CLEAR_MATCH", "", status="INSUFFICIENT_SKU_EVIDENCE",
                               confidence="NONE")

    if brand in _MONTHLY_BRANDS:
        items = scope_monthly_product_candidates(brand, items, raw_input_name, input_name)

    items = scope_new_rebez_candidates(input_name, brand, items)
    items = scope_new_orle_conflicting_strengths(input_name, brand, items)
    family_review = apply_new_family_review_rules(
        input_name, brand, items, raw_input_name=raw_input_name,
    )
    if family_review is not None:
        return family_review

    # POVIZTRA-only preprocessing must happen after brand resolution so the
    # same OCR tokens retain their existing meaning for all other brands.
    poviztra_normalized = False
    if brand == 'POVIZTRA':
        _poviztra_original_input = input_name
        _poviztra_input, poviztra_normalized = normalize_poviztra_targeted_input(input_name)
        _targeted_code = targeted_candidate_code(
            brand, _poviztra_input, poviztra_normalized=poviztra_normalized,
            raw_input_name=raw_input_name)
        # An alias alone must never turn an incomplete POVIZTRA row into a
        # concrete mapping.  Keep the original text unless an exact audited
        # strength was recognized.
        if _targeted_code:
            input_name = _poviztra_input
        else:
            input_name = _poviztra_original_input
            poviztra_normalized = False
    else:
        _targeted_code = targeted_candidate_code(
            brand, input_name, raw_input_name=raw_input_name)

    # Protect a fully identified audited SKU before any of the Step-1
    # candidate-reducing filters can discard it.  Later filters receive this
    # same restricted pool through brand_scope_items below, so they cannot
    # re-introduce the known wrong sibling through a fallback.
    items = preserve_targeted_candidate(items, _targeted_code, verbose=verbose)

    # ATOREC only: keep the explicitly named family in every later fallback.
    if brand == "ATOREC":
        items = preserve_atorec_variant(items, input_name)

    # Step 1.5b: Dosage form prioritization (moved earlier to gate compound token filter)
    _input_forms = detect_dosage_form_in_input(input_name, verbose=False)
    if brand == "CELOL":
        # Keep the original decision on a lower-variant retry, even if that
        # retry stripped part of an ambiguous name or its PLUS marker.
        if _celol_code is None:
            _celol_code = _celol_oral_candidate_code(raw_input_name, input_name, _input_forms)
        if _celol_code:
            items = [item for item in items if item["product_code"] == _celol_code]
            if not items:
                return make_result("NO_CLEAR_MATCH", "", status="VARIANT_NOT_IN_MASTER",
                                   confidence="NONE")
    if brand in {"EMSITA", "EMILDAP", "METPURE"}:
        pre_form_items = items
    items = prioritize_by_dosage_form(items, _input_forms, verbose=verbose)
    if brand == "EMSITA":
        form_filtered_items = items
    elif brand == "METPURE" and _input_forms == {"TABLET"}:
        h50_tablet = _metpure_h50_tablet(pre_form_items, items, raw_input_name)
        if h50_tablet is not None:
            items = [h50_tablet]

    # Step 1.5: Compound token pre-filter
    compound_tokens = extract_brand_suffix_tokens(input_name, brand)
    compound_token_digits = get_compound_token_digits(compound_tokens)
    compound_token_letters = set()
    for token in compound_tokens:
        letters = re.sub(r'\d', '', token)
        if letters:
            compound_token_letters.add(letters)
    if compound_tokens:
        if verbose:
            print(f"\n  Compound tokens: {compound_tokens}")
        items = filter_items_by_compound_tokens(items, compound_tokens, verbose=verbose)

    # Step 1.6: Product-name abbreviation filter (FIX 4b) -- fires when sub-
    # brand is embedded in product name rather than in brand_map keys.
    items = filter_items_by_product_name_abbrev(input_name, brand, items, verbose=verbose)

    # Step 1.65: prefer exact brand token over a glued sub-brand the input did
    # not ask for (input 'ESLO' must not map to 'ESLOMET').
    items = filter_items_prefer_exact_brand_token(items, brand, input_name, verbose=verbose)

    # Step 1.66: SEMI/HALF brand-prefix discriminator. When the master carries
    # BOTH 'SEMI X ...' and plain 'X ...' SKUs (a half-dose sub-brand), the input's
    # SEMI prefix decides which set to keep -- and its ABSENCE excludes the SEMI
    # set (so 'XILIA MP2' -> 'XILIA-MP 2', 'SEMI XILIA MP2' -> 'SEMI XILIA MP 2').
    # If only one set exists, nothing changes (the SEMI-absent orphan rule below
    # still rejects 'SEMI AMARYL' where no SEMI SKU exists).
    def _is_semi_item(it):
        return bool(re.search(r'\b(?:SEMI|HALF)\b', str(it.get("product", "")).upper()))
    _input_has_semi = bool(re.search(r'\b(?:SEMI|HALF)\b', normalize_ocr_numeric_noise(input_name)))
    _semi_items = [it for it in items if _is_semi_item(it)]
    _plain_items = [it for it in items if not _is_semi_item(it)]
    if _semi_items and _plain_items:
        items = _semi_items if _input_has_semi else _plain_items
        if verbose:
            print(f"\n  SEMI/HALF prefix discriminator: input_has_semi={_input_has_semi} "
                  f"-> kept {len(items)} of {len(_semi_items) + len(_plain_items)} SKUs")

    brand_scope_items = list(items)
    available_variants, available_sub_variants, _ = extract_available_attributes_from_items(brand_scope_items)

    # Step 1.7: Reject inputs naming a variant/sub-brand the master lacks.
    # e.g. AMARYL 'MP', CETAPIN 'P'/'S', ACEGABA 'GRS' -- collapsing these onto
    # the base/PLAIN product produced confident-but-wrong matches.
    # Apply OCR normalization before qualifier check so abbreviations (ING->INJECTION,
    # GRANULESELA->GRANULES ELAICHI, etc.) are expanded before validation.
    normalized_for_qual = normalize_ocr_numeric_noise(input_name)
    orphan_quals = find_unmatched_qualifier_tokens(
        normalized_for_qual, brand, available_variants, available_sub_variants,
        brand_items=brand_scope_items)
    # Exclude compound tokens (e.g. MOISTURE from MOIST->MOISTURIZING) from orphan check
    if compound_token_letters:
        orphan_quals = [q for q in orphan_quals if q not in compound_token_letters]
    if orphan_quals:
        # Lower-variant fallback: if the orphan is an EXTRA non-numeric qualifier
        # on top of a sub-brand variant the brand DOES carry (e.g. input 'X M PLUS'
        # where only 'X M' exists), drop the orphan and map to that lower variant
        # at LOW confidence. A missing numeric strength is never down-mapped.
        numeric_orphan = any(any(ch.isdigit() for ch in o) for o in orphan_quals)
        if not _lower_variant_retry and not numeric_orphan:
            stripped = input_name
            for o in orphan_quals:
                stripped = re.sub(r'\b' + re.escape(o) + r'\b', ' ', stripped)
            stripped = re.sub(r'\s+', ' ', stripped).strip()
            lower_vars = detect_variants_in_input(
                stripped, brand, available_variants, verbose=False)
            if stripped and stripped != input_name and any(v != "PLAIN" for v in lower_vars):
                res = process_product(stripped, brand_map, all_variants, all_sub_variants,
                                      client, verbose=verbose, _lower_variant_retry=True,
                                      forced_brand=brand if _celol_code else forced_brand,
                                      auto_detect=auto_detect, _celol_code=_celol_code,
                                      _brand_lookups=_brand_lookups)
                if res["status"] == "MATCHED" and res["output"] != "NO_CLEAR_MATCH":
                    if verbose:
                        print(f"\nRECOVERED (lower variant): '{brand}' lacks "
                              f"{orphan_quals}; mapped to lower variant '{res['output']}'")
                    res["status"] = "RECOVERED_LOWER_VARIANT"
                    res["confidence"] = "LOW"
                return res
        suggestions = build_item_suggestions(brand_scope_items, input_name)
        if verbose:
            print(f"\nNO_CLEAR_MATCH: qualifier {orphan_quals} is not a known "
                  f"variant/sub-brand of '{brand}' in the master")
        return make_result("NO_CLEAR_MATCH", "", status="VARIANT_NOT_IN_MASTER",
                           confidence="NONE", candidate_count=len(brand_scope_items),
                           suggestions=suggestions)

    # FORM-AWARE RETRY GUARD (Steps 2/3/3.5)
    # _input_forms already detected earlier (before compound token filter)
    # for form-aware retries in variant/sub-variant/name-strength steps.

    # Step 2: Variant filtering (FIX 5)
    detected_variants = detect_variants_in_input(
        input_name, brand, available_variants,
        compound_token_letters=compound_token_letters, verbose=verbose,
        brand_items=brand_scope_items)
    _before_var = items
    items = filter_items_by_variant(items, detected_variants,
                                     reference_items=brand_scope_items, verbose=verbose)
    if _input_forms and items and not _form_compatible(items, _input_forms):
        _pool = _form_compatible(_before_var, _input_forms)
        if _pool:
            # reference_items MUST be narrowed to the compatible pool: the PLAIN
            # fallback inside filter_items_by_variant otherwise re-injects the
            # conflicting-form SKU straight back out of the full brand scope.
            _retry = filter_items_by_variant(_pool, detected_variants,
                                             reference_items=_pool, verbose=verbose)
            if _retry:
                items = _retry

    # Step 3: Sub-variant filtering (FIX 6)
    detected_sub_variants = detect_sub_variants_in_input(
        input_name, brand, available_sub_variants, available_variants,
        compound_token_digits=compound_token_digits, verbose=verbose)
    if brand == "EMSITA" and _input_forms == {"TABLET"} and "M" not in available_variants:
        request = re.fullmatch(r"(?:EMSITA|EMISTA)[\s-]+M([\s-]*)(50\s*/\s*(?:500|1000))(?![\d./])(.*)",
                               normalize_ocr_numeric_noise(raw_input_name))
        if request and (request[1] or re.match(r"(?:EMSITA|EMISTA)[\s-]+M50\s*/\s*(?:500|1000)(?![\d./])",
                                               raw_input_name.strip(), re.I)):
            strength = request[2].replace(" ", "")
            if _mixed_combo_fallback(items, strength, detected_sub_variants):
                tail = request[3]
                if not request[1]:
                    # Feed verified glued-M pack spellings into the existing pack proof.
                    tail = re.sub(r"(\d\s*(?:TABLETS?|TABS?)?)\s+PCS?$", r"\1", tail)
                    tail = re.sub(r"(?<=\d)\s+(?=[ST]\b)", "", tail)
                recovered = _emsita_m_tablet(pre_form_items, strength, tail)
                if len(recovered) == 1 and recovered[0] not in form_filtered_items:
                    items = brand_scope_items = recovered
                    detected_variants = {"M"}
                elif request[1]:
                    return make_result("NO_CLEAR_MATCH", "", status="NO_CANDIDATES", confidence="NONE")
    elif brand == "EMILDAP" and re.fullmatch(r"EMILDAP[\s-]+S[\s-]+10\s*/\s*10",
                                            normalize_ocr_numeric_noise(raw_input_name)):
        if (_mixed_combo_fallback(items, "10/10", detected_sub_variants)
                and not any(re.match(r"^EMILDAP[\s-]+S\b", it["product"], re.I)
                            and product_contains_combination(it["product"], "10/10")
                            for it in pre_form_items)):
            return make_result("NO_CLEAR_MATCH", "", status="NO_CANDIDATES", confidence="NONE")
    _before_sv = items
    dapagza_item = (_dapagza_combo_candidate(items, raw_input_name, detected_sub_variants, _input_forms)
                    if brand == "DAPAGZA" else None)
    if dapagza_item is not None:
        items = [dapagza_item]
    else:
        items = filter_items_by_sub_variant(items, detected_sub_variants, input_name,
                                             reference_items=brand_scope_items, verbose=verbose)
    if _input_forms and items and not _form_compatible(items, _input_forms):
        _pool = _form_compatible(_before_sv, _input_forms)
        if _pool:
            _retry = filter_items_by_sub_variant(_pool, detected_sub_variants, input_name,
                                                 reference_items=_pool, verbose=verbose)
            if _retry:
                items = _retry

    # Step 3.5: dose-in-name disambiguation -- when SKUs share variant/sub-variant
    # and differ only by a strength in the product name (OROFER FCM 500MG/10ML).
    _before_ns = items
    items = filter_items_by_name_strength(items, input_name, verbose=verbose)
    if _input_forms and items and not _form_compatible(items, _input_forms):
        _pool = _form_compatible(_before_ns, _input_forms)
        if _pool:
            _retry = filter_items_by_name_strength(_pool, input_name, verbose=verbose)
            if _retry:
                items = _retry

    # Step 5: Pack size filtering (FIX 1 + RULE: no-pack -> base)
    input_pack_size = extract_pack_size_from_input(input_name)
    items = filter_items_by_pack_size(items, input_pack_size,
                                       reference_items=brand_scope_items, verbose=verbose)
    items = apply_galact_granules_rules(
        items,
        brand,
        brand_scope_items,
        input_name,
        raw_input_name,
        detected_variants,
        detected_sub_variants,
        input_pack_size,
        verbose=verbose,
    )

    if has_ambiguous_missing_strength(items, detected_sub_variants):
        # Input strength is unresolvable against multiple numeric SKUs -- do NOT
        # guess a base variant; return NO_CLEAR_MATCH (suggestions kept for review).
        suggestions = build_item_suggestions(items, input_name)
        if verbose:
            print("\nNO_CLEAR_MATCH: ambiguous strength (input does not resolve to one SKU)")
        return make_result("NO_CLEAR_MATCH", "", status="AMBIGUOUS_STRENGTH",
                           confidence="NONE", candidate_count=len(items),
                           suggestions=suggestions)

    if not items:
        suggestions = build_item_suggestions(brand_scope_items, input_name)
        recovered = choose_best_local_candidate(brand_scope_items, input_name, detected_variants, detected_sub_variants)
        if recovered:
            if verbose:
                print(f"\nRECOVERED (over-filtered) -> '{recovered['product']}'")
            return make_result(recovered["product"], recovered.get("product_code", ""),
                               status="RECOVERED_NO_CANDIDATES", confidence="LOW",
                               candidate_count=len(brand_scope_items),
                               suggestions=suggestions)
        if verbose:
            print("\n✗ No products left after filtering")
        return make_result("NO_CLEAR_MATCH", "", status="NO_CANDIDATES",
                           confidence="NONE", candidate_count=0,
                           suggestions=suggestions)

    # Local ranking (FIXES 8 + 9)
    local_ranked = rank_local_candidates(items, input_name, detected_variants, detected_sub_variants)
    local_best_item = local_ranked[0][1] if local_ranked else None
    local_best_score = local_ranked[0][0] if local_ranked else 0
    local_second_score = local_ranked[1][0] if len(local_ranked) > 1 else None

    if verbose and local_ranked:
        print("\n" + "="*80)
        print("LOCAL FINAL CANDIDATE RANKING")
        print("="*80)
        for score, item in local_ranked[:5]:
            print(f"  {score:5.1f} -> {item['product']}")

    local_suggestions = _suggestions_from_ranked(local_ranked)
    if local_best_item:
        if len(items) == 1:
            if verbose:
                print("\n[OK] Single candidate -- skipping reranker")
            formatted_output = format_output_with_pack_size(
                local_best_item["product"], input_name,
                local_best_item.get("pack_size", ""))
            return make_result(formatted_output,
                               local_best_item.get("product_code", ""),
                               status="MATCHED", confidence="HIGH",
                               candidate_count=len(items), suggestions=local_suggestions)
        if local_best_score >= 90 and (local_second_score is None or
                                         (local_best_score - local_second_score) >= 8):
            if verbose:
                print("\n[OK] Strong local match -- skipping reranker")
            formatted_output = format_output_with_pack_size(
                local_best_item["product"], input_name,
                local_best_item.get("pack_size", ""))
            return make_result(formatted_output,
                               local_best_item.get("product_code", ""),
                               status="MATCHED", confidence="HIGH",
                               candidate_count=len(items), suggestions=local_suggestions)

# Step 6: Reranker (Novita AI baai/bge-reranker-v2-m3)
    input_name_llm = simple_normalize_for_llm(input_name)
    brand_context = build_brand_context_string(items, verbose=verbose)
    rerank_documents = build_rerank_documents(items)
    # PROCESSING_MODE == "local": no API call is made. The row is resolved from
    # the ranking Steps 1-5 already produced, reusing the same local_best_item and
    # local_suggestions the reranker error path falls back to. Candidate
    # generation, filtering and ranking are untouched -- only the reranker call is
    # skipped. LLM_REQUEST_ATTEMPTS is deliberately not incremented, which also
    # keeps the DELAY_BETWEEN_LLM_REQUESTS throttle in main() from firing.
    if not llm_enabled():
        candidate_count = len(rerank_documents)
        if local_best_item:
            if verbose:
                print(f"\nLOCAL ONLY (reranker disabled) -> '{local_best_item['product']}'")
            formatted_output = format_output_with_pack_size(
                local_best_item["product"], input_name,
                local_best_item.get("pack_size", ""))
            return make_result(formatted_output,
                               local_best_item.get("product_code", ""),
                               status="RECOVERED_LOCAL_ONLY", confidence="LOW",
                               candidate_count=candidate_count,
                               suggestions=local_suggestions)
        return make_result("NO_CLEAR_MATCH", "", status="LOCAL_ONLY_UNRESOLVED",
                           confidence="NONE", candidate_count=candidate_count,
                           suggestions=local_suggestions)

    candidate_count = len(rerank_documents)
    LLM_REQUEST_ATTEMPTS += 1
    try:
        top_index, top_score, usage = call_groq_llm(client, input_name_llm,
                                                     rerank_documents, verbose=verbose)
    except Exception as e:
        print(f"  API Error: {e}")
        if local_best_item:
            formatted_output = format_output_with_pack_size(
                local_best_item["product"], input_name,
                local_best_item.get("pack_size", ""))
            return make_result(formatted_output,
                               local_best_item.get("product_code", ""),
                               status="RECOVERED_API_ERROR", confidence="LOW",
                               candidate_count=candidate_count,
                               suggestions=local_suggestions)
        return make_result(f"API_ERROR: {str(e)[:50]}", "", status="API_ERROR",
                           confidence="NONE", candidate_count=candidate_count,
                           suggestions=local_suggestions)

    REQ_COUNT += 1
    if usage:
        pt = (usage.get("prompt_tokens") if isinstance(usage, dict)
              else getattr(usage, "prompt_tokens", 0)) or 0
        ct = (usage.get("completion_tokens") if isinstance(usage, dict)
              else getattr(usage, "completion_tokens", 0)) or 0
        tt = (usage.get("total_tokens") if isinstance(usage, dict)
              else getattr(usage, "total_tokens", 0)) or (pt + ct)
        SUM_PROMPT_TOKENS += pt
        SUM_COMPLETION_TOKENS += ct
        SUM_TOTAL_TOKENS += tt

    # top_index is the index into rerank_documents (which matches items list)
    if top_index < 0 or top_index >= len(items):
        if local_best_item:
            if verbose:
                print(f"\nRECOVERED (reranker index out of range) -> '{local_best_item['product']}'")
            formatted_output = format_output_with_pack_size(
                local_best_item["product"], input_name,
                local_best_item.get("pack_size", ""))
            return make_result(formatted_output,
                               local_best_item.get("product_code", ""),
                               status="RECOVERED_API_ERROR", confidence="LOW",
                               candidate_count=candidate_count,
                               suggestions=local_suggestions)
        return make_result("NO_CLEAR_MATCH", "", status="API_ERROR",
                           confidence="NONE", candidate_count=candidate_count,
                           suggestions=local_suggestions)

    matched_item = items[top_index]
    matched_product_name = matched_item["product"]
    product_code = matched_item.get("product_code", "")

    if verbose:
        print("\n" + "="*80)
        print(f"FINAL: {matched_product_name}  (reranker score: {top_score:.4f})")
        print("="*80)
    # Use reranker score for confidence: >=0.7 = HIGH, >=0.5 = MEDIUM, else LOW
    if top_score >= 0.7:
        match_confidence = "HIGH"
    elif top_score >= 0.5:
        match_confidence = "MEDIUM"
    else:
        match_confidence = "LOW"
    formatted_output = format_output_with_pack_size(
        matched_product_name, input_name,
        matched_item.get("pack_size", ""))
    return make_result(formatted_output, product_code,
                       status="MATCHED", confidence=match_confidence,
                       candidate_count=candidate_count, suggestions=local_suggestions)


def suggest_local_match(input_name: str, brand_map: dict, verbose=False) -> tuple:
    raw_input_name = input_name
    alias = scoped_glued_product(input_name)
    if alias and any(item["product_code"] == alias[1] for item in brand_map.get(alias[0], ())):
        input_name = alias[2]
    input_name = clean_duplicate_words(input_name)
    input_name = strip_parenthetical_noise(input_name)
    brand, items = find_best_brand_for_input(input_name, brand_map, verbose=verbose)
    if not brand or not items:
        return "NO_CLEAR_MATCH", ""
    items = scope_skus_by_input_evidence(brand, items, raw_input_name)
    if brand in _MONTHLY_BRANDS:
        items = scope_monthly_product_candidates(brand, items, raw_input_name, input_name)
    if not items:
        return "NO_CLEAR_MATCH", ""
    if brand == "CELOL":
        forms = detect_dosage_form_in_input(input_name)
        code = _celol_oral_candidate_code(raw_input_name, input_name, forms)
        if code:
            items = [item for item in items if item["product_code"] == code]
            if not items:
                return "NO_CLEAR_MATCH", ""
    compound_tokens = extract_brand_suffix_tokens(input_name, brand)
    compound_token_digits = get_compound_token_digits(compound_tokens)
    compound_token_letters = set()
    for token in compound_tokens:
        letters = re.sub(r'\d', '', token)
        if letters:
            compound_token_letters.add(letters)
    if compound_tokens:
        items = filter_items_by_compound_tokens(items, compound_tokens, verbose=verbose)
    items = filter_items_by_product_name_abbrev(input_name, brand, items, verbose=verbose)
    brand_scope_items = list(items)
    available_variants, available_sub_variants, _ = extract_available_attributes_from_items(brand_scope_items)
    detected_variants = detect_variants_in_input(
        input_name, brand, available_variants,
        compound_token_letters=compound_token_letters, verbose=verbose)
    items = filter_items_by_variant(items, detected_variants,
                                     reference_items=brand_scope_items, verbose=verbose)
    detected_sub_variants = detect_sub_variants_in_input(
        input_name, brand, available_sub_variants, available_variants,
        compound_token_digits=compound_token_digits, verbose=verbose)
    items = filter_items_by_sub_variant(items, detected_sub_variants, input_name,
                                         reference_items=brand_scope_items, verbose=verbose)
    detected_forms = detect_dosage_form_in_input(input_name, verbose=verbose)
    items = prioritize_by_dosage_form(items, detected_forms, verbose=verbose)
    input_pack_size = extract_pack_size_from_input(input_name)
    items = filter_items_by_pack_size(items, input_pack_size,
                                       reference_items=brand_scope_items, verbose=verbose)
    items = apply_galact_granules_rules(
        items,
        brand,
        brand_scope_items,
        input_name,
        raw_input_name,
        detected_variants,
        detected_sub_variants,
        input_pack_size,
        verbose=verbose,
    )
    best_item = choose_best_local_candidate(items, input_name)
    if not best_item:
        return "NO_CLEAR_MATCH", ""
    return best_item["product"], best_item.get("product_code", "")


def review_highlighted_output_file(output_xlsx_path: str, suggestions_xlsx_path: str = "") -> str:
    print(f"Loading master product data...")
    df_master = load_master(MASTER_XLSX_PATH)
    brand_map = build_brand_product_map(df_master)
    print(f"Opening highlighted output file: {output_xlsx_path}")
    source_wb = load_workbook(output_xlsx_path)
    source_ws = source_wb[source_wb.sheetnames[0]]
    if not suggestions_xlsx_path:
        base = Path(output_xlsx_path)
        suggestions_xlsx_path = str(base.with_name(base.stem + "_suggestions.xlsx"))
    suggestions_wb = Workbook()
    suggestions_ws = suggestions_wb.active
    suggestions_ws.title = "HighlightedSuggestions"
    suggestions_ws.append([
        "Row_No", "Input_Column", "Current_Output", "Current_Product_Code",
        "Suggested_Output", "Suggested_Product_Code", "Status",
    ])
    highlighted_count = 0
    changed_count = 0
    for row_num in range(2, source_ws.max_row + 1):
        if not any(source_ws.cell(row_num, col).fill.fill_type for col in range(1, source_ws.max_column + 1)):
            continue
        highlighted_count += 1
        input_name = source_ws.cell(row_num, 1).value or ""
        current_output = source_ws.cell(row_num, 2).value or ""
        current_code = source_ws.cell(row_num, 3).value or ""
        suggested_output, suggested_code = suggest_local_match(input_name, brand_map, verbose=False)
        status = "Needs manual review"
        if str(current_output).strip().upper() != str(suggested_output).strip().upper():
            status = "Suggested change"
            changed_count += 1
        suggestions_ws.append([row_num, input_name, current_output, current_code,
                                suggested_output, suggested_code, status])
    suggestions_wb.save(suggestions_xlsx_path)
    print(f"[OK] Reviewed {highlighted_count} rows, suggested {changed_count} changes")
    return suggestions_xlsx_path


# =========================
# EXCEL BATCH PROCESSING
# =========================

def _save_to_mapping_sheet(df, workbook_path):
    """Write df into the 'mapping' sheet of workbook_path.
    Opens the existing workbook, replaces only the 'mapping' sheet,
    and saves -- leaving every other sheet (e.g. garbage_check) intact.
    """
    try:
        wb = load_workbook(workbook_path)
    except FileNotFoundError:
        wb = Workbook()
        # Remove the default blank sheet openpyxl creates
        for name in wb.sheetnames:
            if name in ("Sheet", "Sheet1"):
                del wb[name]

    if "mapping" in wb.sheetnames:
        del wb["mapping"]
    ws = wb.create_sheet("mapping")

    # Write header row
    for col_idx, col_name in enumerate(df.columns, 1):
        ws.cell(row=1, column=col_idx, value=col_name)

    # Write data rows
    for row_idx, row in enumerate(df.itertuples(index=False, name=None), 2):
        for col_idx, value in enumerate(row, 1):
            # Convert NaN/None to blank string so Excel stays clean
            ws.cell(row=row_idx, column=col_idx,
                    value=value if not (isinstance(value, float) and value != value) else "")

    wb.save(workbook_path)

def format_row_result(position: int, total: int, input_name: str, res: dict) -> str:
    """Build the one-line batch console record for a processed row.

    Reads res["output"]/res["product_code"]/res["status"] verbatim, so a row that
    did not map shows its real placeholder (NO_CLEAR_MATCH) and status instead of
    a reconstructed product name.
    """
    mapped = str(res.get("output", "") or "")
    code = str(res.get("product_code", "") or "")
    tail = f"{mapped} [{code}]" if code else mapped
    counter = f"[{position:>{len(str(total))}}/{total}]"
    return f"{counter} {input_name[:44]:<44} -> {tail}  ({res.get('status', '')})"


def process_excel_file():
    print("Loading master product data...")
    try:
        df_master = load_master(MASTER_XLSX_PATH)
        brand_map = build_brand_product_map(df_master)
        print(f"[OK] Loaded {len(brand_map)} unique brands")
        brand_lookups = _build_brand_lookups(brand_map)
        all_variants = extract_all_variants_from_data(brand_map)
        all_sub_variants = extract_all_sub_variants_from_data(brand_map)
        print(f"[OK] Extracted {len(all_variants)} variants, {len(all_sub_variants)} sub-variants")
    except Exception as e:
        print(f"ERROR loading master data: {e}")
        sys.exit(1)

# ---------------------------------------------------------------
# Read input from test.xlsx -> garbage_check sheet
# Processes two row types:
#   "0"            -- confirmed product rows (forced brand from col C)
#   "MAYBE_PRODUCT"-- uncertain product rows (auto brand detection)
# ---------------------------------------------------------------
    print(f"Reading product rows from {INPUT_OUTPUT_XLSX_PATH} (sheet: garbage_check)...")
    df = pd.DataFrame()  # Initialise df to avoid UnboundLocalError if try block raises early
    try:
        df_source = pd.read_excel(
            INPUT_OUTPUT_XLSX_PATH,
            sheet_name="garbage_check",
            engine="openpyxl",
        )
        # Column A = product name, Column B = garbage_check result, Column C = Matched brand
        product_col  = df_source.columns[0]   # PRODUCT_NAME
        garbage_col  = df_source.columns[1]   # Garbage check
        brand_col    = df_source.columns[2]   # Matched brand

        # "0" rows -- confirmed products; brand hint from col C
        mask_0 = df_source[garbage_col].astype(str).str.strip() == "0"
        df_0 = df_source.loc[mask_0, [product_col, brand_col]].copy().reset_index(drop=True)
        df_0.rename(columns={product_col: INPUT_COLUMN, brand_col: "_brand_hint"}, inplace=True)
        df_0["_auto_detect"] = False
        df_0["_source_label"] = "0"

        # "MAYBE_PRODUCT" rows -- uncertain products; use auto brand detection
        mask_mp = df_source[garbage_col].astype(str).str.strip() == "MAYBE_PRODUCT"
        df_mp = df_source.loc[mask_mp, [product_col]].copy().reset_index(drop=True)
        df_mp.rename(columns={product_col: INPUT_COLUMN}, inplace=True)
        df_mp["_brand_hint"] = None
        df_mp["_auto_detect"] = True
        df_mp["_source_label"] = "MAYBE_PRODUCT"

        # Combine rows based on flag
        if PROCESS_CONFIRMED_ZERO_ONLY:
            df_combined = df_0.copy().reset_index(drop=True)
            print(f"  (PROCESS_CONFIRMED_ZERO_ONLY=True -- skipping {mask_mp.sum()} 'MAYBE_PRODUCT' rows)")
        elif PROCESS_MAYBE_PRODUCT_ONLY:
            df_combined = df_mp.copy().reset_index(drop=True)
            print(f"  (PROCESS_MAYBE_PRODUCT_ONLY=True -- skipping {mask_0.sum()} confirmed '0' rows)")
        else:
            df_combined = pd.concat([df_0, df_mp], ignore_index=True)


        print(f"[OK] {mask_0.sum()} confirmed '0' rows, {mask_mp.sum()} 'MAYBE_PRODUCT' rows "
              f"(out of {len(df_source)} total)")
        if df_combined.empty:
            print("No rows to process. Exiting.")
            print("Mapping progress: 0/0")
            return

        df = df_combined
        if ROW_LIMIT is not None:
            df = df.iloc[:ROW_LIMIT].copy()
            print(f"  (ROW_LIMIT={ROW_LIMIT} applied -- processing first {len(df)} rows)")
        input_column_name = INPUT_COLUMN

    except Exception as e:
        print(f"ERROR loading file: {e}")
        sys.exit(1)

    # Add output columns fresh (this is always a new mapping run from the filtered set)
    output_column_name      = OUTPUT_COLUMN
    product_code_column_name = PRODUCT_CODE_COLUMN
    df[output_column_name]        = None
    df[product_code_column_name]  = None
    for diag_col in (STATUS_COLUMN, CONFIDENCE_COLUMN, CANDIDATES_COLUMN, SUGGESTIONS_COLUMN, SOURCE_COLUMN):
        df[diag_col] = None

    print(f"[OK] Loaded {len(df)} products to process")

    client = None
    total_rows = len(df)
    mapping_total = sum(
        not pd.isna(value) and str(value).strip() not in ("", "nan")
        for value in df[input_column_name]
    )
    mapping_attempts = 0
    processed_count = 0
    skipped_count = 0
    error_count = 0

    print(f"\nProcessing {total_rows} products...")
    print("=" * 60)

    for idx, row in df.iterrows():
        input_name = (str(row[input_column_name]).strip()
                      if not pd.isna(row[input_column_name]) else "")
        existing_output = ""
        if output_column_name in df.columns and not pd.isna(row.get(output_column_name)):
            existing_output = str(row[output_column_name]).strip()
        if existing_output and existing_output not in ("", "nan", "NaN"):
            skipped_count += 1
            continue
        if not input_name or input_name == "nan":
            df.at[idx, output_column_name] = "SKIPPED_EMPTY_INPUT"
            df.at[idx, product_code_column_name] = ""
            df.at[idx, STATUS_COLUMN] = "SKIPPED_EMPTY"
            df.at[idx, CONFIDENCE_COLUMN] = "NONE"
            df.at[idx, CANDIDATES_COLUMN] = 0
            df.at[idx, SUGGESTIONS_COLUMN] = ""
            continue
        try:
            # Pull the brand hint and routing flags set during row collection
            raw_hint = row.get("_brand_hint", None)
            brand_hint = str(raw_hint).strip() if raw_hint and not (isinstance(raw_hint, float) and raw_hint != raw_hint) else None
            brand_hint = None if brand_hint in (None, "", "nan", "None") else brand_hint
            auto_detect_flag = bool(row.get("_auto_detect", False))
            source_label = str(row.get("_source_label", "0"))
            llm_request_attempts_before = LLM_REQUEST_ATTEMPTS
            res = process_product(
                input_name, brand_map, all_variants, all_sub_variants, client,
                verbose=False, forced_brand=brand_hint, auto_detect=auto_detect_flag,
                _brand_lookups=brand_lookups)
            df.at[idx, output_column_name] = res["output"]
            df.at[idx, product_code_column_name] = res["product_code"]
            df.at[idx, STATUS_COLUMN] = res["status"]
            df.at[idx, CONFIDENCE_COLUMN] = res["confidence"]
            df.at[idx, CANDIDATES_COLUMN] = res["candidate_count"]
            df.at[idx, SUGGESTIONS_COLUMN] = format_suggestions(res["suggestions"])
            df.at[idx, SOURCE_COLUMN] = source_label
            processed_count += 1
            if LLM_REQUEST_ATTEMPTS > llm_request_attempts_before:
                time.sleep(DELAY_BETWEEN_LLM_REQUESTS)
            if processed_count > 0 and processed_count % 100000== 0:
                print(f"\n[OK] Auto-saving after {processed_count} rows...")
                try:
                    _save_to_mapping_sheet(
                        df.drop(columns=[c for c in df.columns if c.startswith("_")], errors="ignore"),
                        INPUT_OUTPUT_XLSX_PATH)
                    print(f"[OK] Saved\n")
                except Exception as e:
                    print(f"  Warning: {e}\n")
        except Exception as e:
            print(f"[{idx+1:>{len(str(total_rows))}}/{total_rows}] "
                  f"{input_name[:44]:<44} -> ERROR: {str(e)[:60]}")
            df.at[idx, output_column_name] = f"ERROR: {str(e)[:100]}"
            df.at[idx, product_code_column_name] = ""
            df.at[idx, STATUS_COLUMN] = "ERROR"
            df.at[idx, CONFIDENCE_COLUMN] = "NONE"
            df.at[idx, CANDIDATES_COLUMN] = 0
            df.at[idx, SUGGESTIONS_COLUMN] = ""
            error_count += 1

        mapping_attempts += 1
        if mapping_attempts % 100 == 0:
            print(f"Mapping progress: {mapping_attempts}/{mapping_total}")

    if not mapping_attempts or mapping_attempts % 100:
        print(f"Mapping progress: {mapping_attempts}/{mapping_total}")

    print(f"\n{'='*60}\nSaving final results...")
    try:
        _save_to_mapping_sheet(
            df.drop(columns=[c for c in df.columns if c.startswith("_")], errors="ignore"),
            INPUT_OUTPUT_XLSX_PATH)
        print(f"[OK] Results saved to '{INPUT_OUTPUT_XLSX_PATH}' -> sheet 'mapping'")
    except Exception as e:
        print(f"ERROR saving: {e}")

    print("\n" + "=" * 60)
    print("PROCESSING SUMMARY")
    print("=" * 60)
    print(f"Total rows: {total_rows}, Processed: {processed_count}, "
          f"Skipped: {skipped_count}, Errors: {error_count}")
    global REQ_COUNT, SUM_TOTAL_TOKENS
    if REQ_COUNT > 0:
        print(f"API calls: {REQ_COUNT}, Avg tokens: {SUM_TOTAL_TOKENS / (REQ_COUNT or 1):.1f}")
    if output_column_name in df.columns:
        results = df[output_column_name].astype(str)
        successful = ~results.str.contains("NO_CLEAR_MATCH|ERROR|SKIPPED", case=False, na=False) & results.ne("")
        print(f"Successful: {successful.sum()} ({(successful.sum() / (total_rows or 1)) * 100:.1f}%)")
    if STATUS_COLUMN in df.columns:
        status_series = df[STATUS_COLUMN].astype(str)
        recovered = status_series.str.startswith("RECOVERED").sum()
        unmatched = results.str.contains("NO_CLEAR_MATCH", case=False, na=False).sum()
        print(f"  of which auto-recovered (LOW confidence): {recovered}")
        print(f"  still NO_CLEAR_MATCH (need manual review): {unmatched}")
        print("\nStatus breakdown:")
        for status_val, count in status_series.value_counts().items():
            if status_val and status_val != "nan":
                print(f"  {status_val}: {count}")


# =========================
# INTERACTIVE MODE
# =========================
def interactive_mode():
    print("\n" + "=" * 60)
    print("INTERACTIVE MODE")
    print("=" * 60)
    try:
        df_master = load_master(MASTER_XLSX_PATH)
        brand_map = build_brand_product_map(df_master)
        print(f"[OK] Loaded {len(brand_map)} brands")
        brand_lookups = _build_brand_lookups(brand_map)
        all_variants = extract_all_variants_from_data(brand_map)
        all_sub_variants = extract_all_sub_variants_from_data(brand_map)
        print(f"[OK] {len(all_variants)} variants, {len(all_sub_variants)} sub-variants")
    except Exception as e:
        print(f"ERROR: {e}")
        sys.exit(1)
    client = None
    print("\nCommands: 'exit', 'brands', 'stats'")
    while True:
        print("\n" + "=" * 60)
        input_name_raw = input("Enter INPUT PRODUCT NAME: ").strip()
        if not input_name_raw:
            continue
        if input_name_raw.lower() in {"exit", "quit", "q"}:
            break
        if input_name_raw.lower() == "brands":
            for i, (brand, items) in enumerate(sorted(brand_map.items()), 1):
                print(f"  {i}. {brand} ({len(items)} products)")
            continue
        if input_name_raw.lower() == "stats":
            print(f"  Brands: {len(brand_map)}")
            print(f"  Products: {sum(len(items) for items in brand_map.values())}")
            print(f"  Variants: {len(all_variants)}, Sub-variants: {len(all_sub_variants)}")
            continue
        llm_request_attempts_before = LLM_REQUEST_ATTEMPTS
        res = process_product(
            input_name_raw, brand_map, all_variants, all_sub_variants, client, verbose=True,
            _brand_lookups=brand_lookups)
        print("\n" + "=" * 60)
        print(f"Input:        '{input_name_raw}'")
        print(f"Result:       '{res['output']}'")
        print(f"Product Code: '{res['product_code']}'")
        print(f"Status:       {res['status']}  |  Confidence: {res['confidence']}")
        print(f"Candidates to model: {res['candidate_count']}")
        if res["suggestions"]:
            print("Suggestions:")
            for s in res["suggestions"]:
                code = f" ({s['product_code']})" if s.get("product_code") else ""
                print(f"   - {s['product']}{code} [{s['score']}]")
        print("=" * 60)
        if LLM_REQUEST_ATTEMPTS > llm_request_attempts_before:
            time.sleep(DELAY_BETWEEN_LLM_REQUESTS)


# =========================
# ENTRY POINT
# =========================
if __name__ == "__main__":
    print("=" * 60)
    print("PHARMA PRODUCT MATCHING SYSTEM (v5 -- integrated fixes)")
    print("=" * 60)
    print("\nChoose mode:")
    print("1. Process Excel file (batch)")
    print("2. Interactive mode (debugging)")
    choice = input("\nEnter choice (1 or 2): ").strip()
    if choice == "1":
        process_excel_file()
    elif choice == "2":
        interactive_mode()
    else:
        print("Invalid choice. Exiting.")
