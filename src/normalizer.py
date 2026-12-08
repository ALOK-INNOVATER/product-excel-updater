"""Text, alias, synonym, and unit/pack-size normalization helpers."""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Optional

from .config import (
    CATALOG_NOISE_PHRASES,
    DESCRIPTOR_STOPWORDS,
    HINDI_PACK_MAP,
    SYNONYM_GROUPS,
)

# Precompile regexes
_DEVANAGARI_RE = re.compile(r"[\u0900-\u097F]+")
_PACK_SUFFIX_RE = re.compile(
    r"(?:,|\s|-)+\b\d+(?:\.\d+)?\s*(?:pc|pcs|piece|pieces|kg|kgs|gm|gms|g|ml|ltr|l|bundle|bundles|punnet)\b\.?",
    re.IGNORECASE,
)
_RANGE_WEIGHT_RE = re.compile(
    r"(\d+(?:\.\d+)?)\s*[-–to]+\s*(\d+(?:\.\d+)?)\s*(kg|gm|gms|g|ml|ltr|l)\b",
    re.IGNORECASE,
)
_SINGLE_WEIGHT_RE = re.compile(
    r"(\d+(?:\.\d+)?)\s*(kg|kgs|gm|gms|g|ml|ltr|l|pc|pcs|piece|pieces|bundle|bundles|punnet)\b",
    re.IGNORECASE,
)
_REFUND_NOTE_RE = re.compile(r"\([^)]*(?:refund|return|glass\s*jar|offer|pre-?order|delivery)[^)]*\)", re.IGNORECASE)
_NON_ALNUM_RE = re.compile(r"[^a-z0-9\s]+")
_MULTI_SPACE_RE = re.compile(r"\s+")

# Build quick lookup from term -> group index
_TERM_TO_GROUP: dict[str, int] = {}
for _idx, _group in enumerate(SYNONYM_GROUPS):
    for _term in _group:
        _TERM_TO_GROUP[_term.lower()] = _idx


@dataclass(frozen=True)
class CanonicalPack:
    """Canonical representation of a pack quantity and unit family."""

    value: Optional[float]
    unit: str  # 'gm', 'ml', 'piece', 'bundle', 'punnet', 'unknown'
    raw_text: str = ""
    approx_range_gm: Optional[tuple[float, float]] = None

    @property
    def family(self) -> str:
        if self.unit == "gm":
            return "weight"
        if self.unit == "ml":
            return "volume"
        if self.unit in ("piece", "bundle", "punnet"):
            return self.unit
        return "unknown"


def to_canonical_unit(qty: Optional[float], unit_str: Optional[str]) -> tuple[Optional[float], str]:
    """Convert raw quantity & unit string (including combined forms like '250gm') to canonical base units."""
    if unit_str is None:
        return qty, "unknown"
    raw = str(unit_str).strip().lower()
    if not raw or raw == "none":
        return qty, "unknown"

    # Handle combined unit strings like '250gm'
    m = re.match(r"^(\d+(?:\.\d+)?)\s*([a-z]+)$", raw)
    if m:
        embedded_val = float(m.group(1))
        raw_unit = m.group(2)
        if qty is None or qty == embedded_val:
            qty = embedded_val
        raw = raw_unit

    if raw in ("kg", "kgs", "kilogram", "kilograms"):
        return (float(qty) * 1000.0 if qty is not None else None), "gm"
    if raw in ("gm", "gms", "g", "gram", "grams"):
        return (float(qty) if qty is not None else None), "gm"
    if raw in ("ltr", "l", "liter", "liters", "litre", "litres"):
        return (float(qty) * 1000.0 if qty is not None else None), "ml"
    if raw in ("ml", "milliliter", "millilitre"):
        return (float(qty) if qty is not None else None), "ml"
    if raw in ("pc", "pcs", "piece", "pieces", "unit", "nos"):
        return (float(qty) if qty is not None else None), "piece"
    if raw in ("bundle", "bundles", "bunch"):
        return (float(qty) if qty is not None else None), "bundle"
    if raw in ("punnet", "punnets"):
        return (float(qty) if qty is not None else None), "punnet"
    return qty, raw


def parse_pack_from_text(text: Optional[str]) -> Optional[CanonicalPack]:
    """Extract pack size/weight from descriptive text such as child_product_name."""
    if not text:
        return None
    s = str(text).strip()
    if not s or s == "-":
        return None

    # Check range weights like '950 - 1050 gm' or '450-550 gm'
    rm = _RANGE_WEIGHT_RE.search(s)
    if rm:
        low = float(rm.group(1))
        high = float(rm.group(2))
        unit_raw = rm.group(3)
        low_c, canon_u = to_canonical_unit(low, unit_raw)
        high_c, _ = to_canonical_unit(high, unit_raw)
        if low_c is not None and high_c is not None and canon_u == "gm":
            mid = (low_c + high_c) / 2.0
            return CanonicalPack(value=mid, unit="gm", raw_text=s, approx_range_gm=(low_c, high_c))

    # Check single explicit weight/unit like '250 gm', '1 kg'
    sm = _SINGLE_WEIGHT_RE.search(s)
    if sm:
        val, canon_u = to_canonical_unit(float(sm.group(1)), sm.group(2))
        return CanonicalPack(value=val, unit=canon_u, raw_text=s)

    # Check Hindi phrases (longest match first, whitespace-normalized)
    norm_s = _MULTI_SPACE_RE.sub(" ", s).strip()
    for phrase, (val, canon_u) in sorted(HINDI_PACK_MAP.items(), key=lambda kv: -len(kv[0])):
        if re.search(rf"(?:^|\s){re.escape(phrase)}(?:\s|$)", norm_s):
            return CanonicalPack(value=val, unit=canon_u, raw_text=s)

    return None


def resolve_catalog_pack(
    qty: Optional[float],
    unit_str: Optional[str],
    child_name: Optional[str],
) -> CanonicalPack:
    """Resolve the effective canonical pack of a catalog row from (quantity, unit, child_product_name)."""
    val, canon_u = to_canonical_unit(qty, unit_str)
    child_pack = parse_pack_from_text(child_name)
    approx_range = child_pack.approx_range_gm if child_pack else None

    if canon_u == "unknown" and child_pack is not None:
        return child_pack

    # If catalog unit is 'piece' (e.g. Papaya 1 Piece with child='950 - 1050 gm'), retain piece AND approx weight range
    if canon_u == "piece" and approx_range is None and child_pack and child_pack.unit == "gm" and child_pack.value:
        approx_range = (child_pack.value * 0.9, child_pack.value * 1.1)

    return CanonicalPack(
        value=val,
        unit=canon_u,
        raw_text=f"{qty} {unit_str or ''}".strip(),
        approx_range_gm=approx_range,
    )


def strip_noise_and_clean(text: str) -> str:
    """Clean a product name by removing Devanagari text, refund notes, pack suffixes, and noise tags."""
    s = _DEVANAGARI_RE.sub(" ", text)
    s = _REFUND_NOTE_RE.sub(" ", s)
    s = _PACK_SUFFIX_RE.sub(" ", s)
    s = s.lower()
    for phrase in CATALOG_NOISE_PHRASES:
        s = re.sub(rf"\b{re.escape(phrase)}\b", " ", s)
    # Remove single stray trailing letters like ' d' in 'Bottle Gourd/Lauki (Desi) - Natural d'
    s = re.sub(r"\s+[a-z]\s*$", " ", s)
    s = _NON_ALNUM_RE.sub(" ", s)
    s = _MULTI_SPACE_RE.sub(" ", s).strip()
    return s


def extract_aliases(raw_name: Optional[str]) -> list[str]:
    """Split a catalog/farmer product name into cleaned alias variants (e.g. slash/parenthetical alternatives)."""
    if not raw_name:
        return []
    text = str(raw_name).strip()
    # Remove Devanagari and refund notes before splitting
    no_dev = _DEVANAGARI_RE.sub(" ", text)
    no_notes = _REFUND_NOTE_RE.sub(" ", no_dev)

    # First collect the full cleaned string
    candidates: list[str] = []
    full_clean = strip_noise_and_clean(no_notes)
    if full_clean:
        candidates.append(full_clean)

    # Extract parenthetical contents separately (e.g., 'Palak (Spinach)' or 'Sapota (Cricket Ball)')
    parens = re.findall(r"\(([^)]+)\)", no_notes)
    outside_parens = re.sub(r"\([^)]*\)", " ", no_notes)

    for segment in [outside_parens, *parens]:
        # Split on '/', '|', ','
        for part in re.split(r"[/|,]", segment):
            cleaned = strip_noise_and_clean(part)
            if cleaned and cleaned not in candidates:
                candidates.append(cleaned)

    return candidates


def tokenize(text: str, drop_stopwords: bool = True) -> list[str]:
    """Tokenize cleaned text into core tokens, optionally removing descriptor stopwords."""
    tokens = [t for t in text.split() if t]
    if not drop_stopwords:
        return tokens
    filtered = [t for t in tokens if t not in DESCRIPTOR_STOPWORDS]
    return filtered if filtered else tokens


def expand_synonym_aliases(clean_phrase: str) -> list[str]:
    """Generate synonym-expanded variants of a cleaned phrase (for bilingual/regional matching)."""
    variants = [clean_phrase]
    lower = clean_phrase.lower()
    for group in SYNONYM_GROUPS:
        for term in group:
            if re.search(rf"\b{re.escape(term)}\b", lower):
                for alt in group:
                    if alt != term:
                        replaced = re.sub(rf"\b{re.escape(term)}\b", alt, lower)
                        replaced = _MULTI_SPACE_RE.sub(" ", replaced).strip()
                        if replaced and replaced not in variants:
                            variants.append(replaced)
    return variants


def same_synonym_group(a: str, b: str) -> bool:
    """Return True if two tokens or short phrases belong to the same synonym group."""
    ga = _TERM_TO_GROUP.get(a.lower())
    gb = _TERM_TO_GROUP.get(b.lower())
    return ga is not None and ga == gb
