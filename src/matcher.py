"""Intelligent product matching engine with bilingual aliases, token similarity, and variant resolution."""

from __future__ import annotations

from dataclasses import dataclass, field
from difflib import SequenceMatcher
from typing import Optional

import jellyfish

from .config import MatchConfig, NON_PRODUCE_CATEGORIES, PRODUCE_CATEGORIES
from .io_utils import FarmerRow, ProductRow
from .normalizer import (
    CanonicalPack,
    expand_synonym_aliases,
    extract_aliases,
    resolve_catalog_pack,
    same_synonym_group,
    strip_noise_and_clean,
    to_canonical_unit,
    tokenize,
)


@dataclass
class ParentGroup:
    """Group of catalog variant rows sharing a parent product name and category."""

    key: tuple[str, str, str]
    parent_name: str
    category: str
    sub_category: str
    aliases: list[str]
    variants: list[ProductRow] = field(default_factory=list)


@dataclass
class ParentCandidate:
    """Scored candidate parent product for a farmer extract query."""

    group: ParentGroup
    score: float
    name_score: float
    category_adj: float
    best_query_alias: str
    best_catalog_alias: str
    reason: str


@dataclass
class MatchOutcome:
    """Final matching and variant-disambiguation decision for one Farmer Extract row."""

    farmer_row: FarmerRow
    status: str  # 'MATCHED', 'AMBIGUOUS', 'UNMATCHED'
    matched_product: Optional[ProductRow]
    confidence: float
    match_reason: str
    candidates: list[ParentCandidate]
    variant_notes: str = ""


def _token_similarity(a: str, b: str) -> float:
    """Compute similarity between two single normalized tokens (0.0 to 1.0)."""
    if a == b or same_synonym_group(a, b):
        return 1.0
    max_len = max(len(a), len(b))
    if max_len == 0:
        return 0.0
    seq = SequenceMatcher(None, a, b).ratio()
    dl_sim = 1.0 - (jellyfish.damerau_levenshtein_distance(a, b) / max_len)
    # Only blend Jaro-Winkler for longer tokens so short words (e.g. 'gobi' vs 'godi') are not inflated
    if min(len(a), len(b)) >= 6:
        jw = jellyfish.jaro_winkler_similarity(a, b)
        return max(dl_sim, 0.75 * seq + 0.25 * jw)
    return max(dl_sim, seq)


def _bipartite_token_score(q_tokens: list[str], c_tokens: list[str]) -> tuple[float, float]:
    """
    Compute word-order-invariant symmetric token coverage (F1) and worst-covered query token score.
    Returns (f1_score, min_query_token_score).
    """
    if not q_tokens or not c_tokens:
        return 0.0, 0.0

    # Pairwise similarities
    pairs: list[tuple[float, int, int]] = []
    q_best = [0.0] * len(q_tokens)
    c_best = [0.0] * len(c_tokens)

    for qi, qt in enumerate(q_tokens):
        for ci, ct in enumerate(c_tokens):
            sim = _token_similarity(qt, ct)
            pairs.append((sim, qi, ci))
            if sim > q_best[qi]:
                q_best[qi] = sim
            if sim > c_best[ci]:
                c_best[ci] = sim

    # Greedy 1-to-1 assignment for symmetric F1
    pairs.sort(key=lambda x: x[0], reverse=True)
    used_q: set[int] = set()
    used_c: set[int] = set()
    matched_q_scores = [0.0] * len(q_tokens)
    matched_c_scores = [0.0] * len(c_tokens)

    for sim, qi, ci in pairs:
        if qi not in used_q and ci not in used_c and sim >= 0.55:
            used_q.add(qi)
            used_c.add(ci)
            matched_q_scores[qi] = sim
            matched_c_scores[ci] = sim

    q_cov = sum(matched_q_scores) / len(q_tokens)
    c_cov = sum(matched_c_scores) / len(c_tokens)
    f1 = (2.0 * q_cov * c_cov / (q_cov + c_cov)) if (q_cov + c_cov) > 0 else 0.0
    min_q = min(q_best)
    return f1, min_q


def _phrase_similarity(q_alias: str, c_alias: str) -> float:
    """Hybrid phrase similarity combining exact match, sorted-token string match, and bipartite tokens."""
    if q_alias == c_alias:
        return 1.0

    qt = tokenize(q_alias, drop_stopwords=True)
    ct = tokenize(c_alias, drop_stopwords=True)
    if not qt or not ct:
        return 0.0

    if sorted(qt) == sorted(ct):
        return 0.99

    f1_tok, min_q = _bipartite_token_score(qt, ct)
    q_sorted = " ".join(sorted(qt))
    c_sorted = " ".join(sorted(ct))
    sort_seq = SequenceMatcher(None, q_sorted, c_sorted).ratio()
    if min(len(q_sorted), len(c_sorted)) >= 6:
        sort_jw = jellyfish.jaro_winkler_similarity(q_sorted, c_sorted)
        sorted_blend = 0.85 * sort_seq + 0.15 * sort_jw
    else:
        sorted_blend = sort_seq

    base = 0.65 * f1_tok + 0.35 * sorted_blend

    # Penalize heavily if a core query token has no reasonable match in the candidate (prevents 'Lettuce Green' -> 'Green Grapes')
    if min_q < 0.65:
        base *= 0.60
    elif min_q < 0.78:
        base *= 0.85

    return round(min(base, 1.0), 4)


def _category_adjustment(farmer_cat: str, prod_cat: str, prod_sub: str) -> tuple[float, str]:
    """Compute category compatibility adjustment and explanation."""
    fc = farmer_cat.strip().lower()
    pc = prod_cat.strip().lower()
    ps = prod_sub.strip().lower()

    if pc == "not used" or ps == "not used":
        return -0.12, "Catalog item marked 'Not Used'"

    if fc in PRODUCE_CATEGORIES:
        if pc in NON_PRODUCE_CATEGORIES or ps in NON_PRODUCE_CATEGORIES:
            return -0.45, f"Incompatible category '{prod_cat}/{prod_sub}' for produce '{farmer_cat}'"
        if fc == ps or fc == pc:
            return 0.03, f"Exact category match '{prod_cat}/{prod_sub}'"
        if pc in PRODUCE_CATEGORIES or ps in PRODUCE_CATEGORIES:
            return 0.01, f"Compatible produce category '{prod_cat}/{prod_sub}'"

    if fc and (fc == ps or fc == pc):
        return 0.03, f"Exact category match '{prod_cat}/{prod_sub}'"
    return 0.0, "Neutral category"


def _build_catalog_aliases(parent_name: str) -> list[str]:
    """Extract primary aliases (outside parens / slash-split) plus full cleaned name for a catalog product."""
    import re

    no_dev = re.sub(r"[\u0900-\u097F]+", " ", parent_name)
    no_notes = re.sub(
        r"\([^)]*(?:refund|return|glass\s*jar|offer|pre-?order|delivery)[^)]*\)",
        " ",
        no_dev,
        flags=re.IGNORECASE,
    )
    aliases: list[str] = []

    full_clean = strip_noise_and_clean(no_notes)
    if full_clean:
        aliases.append(full_clean)

    outside_parens = re.sub(r"\([^)]*\)", " ", no_notes)
    for part in re.split(r"[/|]", outside_parens):
        cleaned = strip_noise_and_clean(part)
        if cleaned and cleaned not in aliases:
            aliases.append(cleaned)

    # Also include explicit slash-separated parts inside or full extract_aliases when helpful
    for extra in extract_aliases(no_notes):
        # Only add parenthetical alias if the outside text was not a drink/soup/combo
        if extra not in aliases and len(extra.split()) >= 2:
            aliases.append(extra)

    return aliases


def group_catalog_products(products: list[ProductRow]) -> list[ParentGroup]:
    """Group catalog variant rows by normalized parent name and category."""
    groups: dict[tuple[str, str, str], ParentGroup] = {}
    for row in products:
        key = (
            " ".join(row.parent_name.split()).lower(),
            row.category.strip().lower(),
            row.sub_category.strip().lower(),
        )
        if key not in groups:
            groups[key] = ParentGroup(
                key=key,
                parent_name=row.parent_name.strip(),
                category=row.category.strip(),
                sub_category=row.sub_category.strip(),
                aliases=_build_catalog_aliases(row.parent_name),
            )
        groups[key].variants.append(row)
    return list(groups.values())


def _farmer_pack(farmer_row: FarmerRow) -> CanonicalPack:
    """Resolve Farmer Extract pack size & unit into canonical form."""
    qty = farmer_row.pack_size if farmer_row.pack_size is not None else 1.0
    val, unit = to_canonical_unit(qty, farmer_row.unit)
    return CanonicalPack(value=val, unit=unit, raw_text=f"{qty} {farmer_row.unit}".strip())


def _variant_pack_compatibility(f_pack: CanonicalPack, c_pack: CanonicalPack) -> tuple[str, float, str]:
    """
    Compare Farmer Extract pack against a catalog variant pack.
    Returns (compatibility_level, score_0_to_1, explanation).
    Levels: 'EXACT', 'APPROX_RANGE', 'SINGLE_COMPAT', 'MISMATCH'
    """
    # Exact same unit family and within 5% quantity
    if f_pack.unit == c_pack.unit and f_pack.value is not None and c_pack.value is not None:
        max_v = max(f_pack.value, c_pack.value, 1e-9)
        rel_diff = abs(f_pack.value - c_pack.value) / max_v
        if rel_diff <= 0.05:
            return "EXACT", 1.0, f"Exact pack match ({f_pack.value:g} {f_pack.unit} == {c_pack.value:g} {c_pack.unit})"
        return "MISMATCH", 0.2, f"Pack size mismatch: farmer {f_pack.value:g} {f_pack.unit} vs catalog {c_pack.value:g} {c_pack.unit}"

    # Weight vs Piece with approx weight range (e.g. Papaya 1 kg vs 1 Piece '950 - 1050 gm')
    if f_pack.unit == "gm" and f_pack.value is not None and c_pack.approx_range_gm is not None:
        low, high = c_pack.approx_range_gm
        if low * 0.9 <= f_pack.value <= high * 1.1:
            return (
                "APPROX_RANGE",
                0.92,
                f"Weight {f_pack.value:g} gm matches catalog description '{c_pack.raw_text}' ({low:g}-{high:g} gm)",
            )

    return "MISMATCH", 0.3, f"Unit/pack difference: farmer '{f_pack.raw_text}' vs catalog '{c_pack.raw_text}'"


def _disambiguate_variants(
    farmer_row: FarmerRow,
    group: ParentGroup,
) -> tuple[Optional[ProductRow], str, str]:
    """
    Select the matching variant within a matched ParentGroup, or report ambiguity.
    Returns (selected_row_or_None, status_override_or_empty, note).
    """
    variants = group.variants
    f_pack = _farmer_pack(farmer_row)

    scored_variants: list[tuple[ProductRow, str, float, str]] = []
    for v in variants:
        c_pack = resolve_catalog_pack(v.quantity, v.unit, v.child_name)
        level, v_score, v_note = _variant_pack_compatibility(f_pack, c_pack)
        scored_variants.append((v, level, v_score, v_note))

    exact_hits = [item for item in scored_variants if item[1] in ("EXACT", "APPROX_RANGE")]

    if len(exact_hits) == 1:
        row, level, _, note = exact_hits[0]
        return row, "MATCHED", note

    if len(exact_hits) > 1:
        desc = "; ".join(f"Row {r.row_num} ({r.quantity} {r.unit} / '{r.child_name}')" for r, _, _, _ in exact_hits)
        return None, "AMBIGUOUS", f"Multiple catalog variants match pack '{f_pack.raw_text}': {desc}"

    # Zero exact pack hits
    if len(variants) == 1:
        only_row, level, v_score, note = scored_variants[0]
        # If single variant has completely mismatched weight (e.g. only 500gm exists but farmer has 250gm), flag!
        c_pack = resolve_catalog_pack(only_row.quantity, only_row.unit, only_row.child_name)
        if f_pack.unit == c_pack.unit and f_pack.value != c_pack.value:
            return (
                None,
                "AMBIGUOUS",
                f"Single catalog variant on Row {only_row.row_num} has different pack size ({only_row.quantity} {only_row.unit} vs farmer {f_pack.raw_text}).",
            )
        return (
            None,
            "AMBIGUOUS",
            f"Single catalog variant on Row {only_row.row_num} has incompatible unit/pack ({note}).",
        )

    variant_desc = "; ".join(
        f"Row {r.row_num} ({r.quantity} {r.unit}, price={r.price}, mrp={r.mrp_price})"
        for r in variants
    )
    return (
        None,
        "AMBIGUOUS",
        f"Matched parent '{group.parent_name}' ({len(variants)} variants: {variant_desc}), "
        f"but none match farmer pack '{f_pack.raw_text}'.",
    )


def match_farmer_row(
    farmer_row: FarmerRow,
    groups: list[ParentGroup],
    cfg: MatchConfig = MatchConfig(),
) -> MatchOutcome:
    """Match one Farmer Extract row against grouped catalog products."""
    raw_aliases = extract_aliases(farmer_row.product_name)
    if not raw_aliases:
        return MatchOutcome(
            farmer_row=farmer_row,
            status="UNMATCHED",
            matched_product=None,
            confidence=0.0,
            match_reason="Product name became empty after normalization.",
            candidates=[],
        )

    query_aliases: list[str] = []
    for a in raw_aliases:
        for exp in expand_synonym_aliases(a):
            if exp not in query_aliases:
                query_aliases.append(exp)

    candidates: list[ParentCandidate] = []
    for g in groups:
        best_name = 0.0
        best_qa = ""
        best_ca = ""
        for qa in query_aliases:
            for ca in g.aliases:
                sim = _phrase_similarity(qa, ca)
                if sim > best_name:
                    best_name = sim
                    best_qa = qa
                    best_ca = ca

        if best_name < 0.45:
            continue

        cat_adj, cat_reason = _category_adjustment(farmer_row.category, g.category, g.sub_category)
        total = max(0.0, min(1.0, round(best_name + cat_adj, 4)))
        candidates.append(
            ParentCandidate(
                group=g,
                score=total,
                name_score=best_name,
                category_adj=cat_adj,
                best_query_alias=best_qa,
                best_catalog_alias=best_ca,
                reason=f"name_sim={best_name:.3f} ('{best_qa}' ~ '{best_ca}'); {cat_reason}",
            )
        )

    candidates.sort(key=lambda c: (c.score, c.name_score), reverse=True)
    top_candidates = candidates[:5]

    if not top_candidates or top_candidates[0].score < cfg.review_threshold:
        reject_note = ""
        if top_candidates:
            best = top_candidates[0]
            reject_note = (
                f" Highest rejected candidate: '{best.group.parent_name}' "
                f"(score={best.score:.3f}, {best.reason})."
            )
        return MatchOutcome(
            farmer_row=farmer_row,
            status="UNMATCHED",
            matched_product=None,
            confidence=top_candidates[0].score if top_candidates else 0.0,
            match_reason="No catalog product met minimum similarity threshold." + reject_note,
            candidates=top_candidates,
        )

    top = top_candidates[0]

    # Never auto-update a 'Not Used' catalog entry unless explicitly allowed
    if not cfg.allow_not_used_auto_update and top.group.category.lower() == "not used":
        return MatchOutcome(
            farmer_row=farmer_row,
            status="AMBIGUOUS",
            matched_product=None,
            confidence=top.score,
            match_reason=f"Top match '{top.group.parent_name}' is in 'Not Used' category; manual review required.",
            candidates=top_candidates,
        )

    # Check ambiguity across top parent candidates (excluding 'Not Used' & incompatible non-produce if top is strong active produce)
    if len(top_candidates) > 1:
        second = top_candidates[1]
        both_active = second.group.category.lower() != "not used"
        if both_active and (top.score - second.score) < cfg.ambiguity_margin:
            return MatchOutcome(
                farmer_row=farmer_row,
                status="AMBIGUOUS",
                matched_product=None,
                confidence=top.score,
                match_reason=(
                    f"Close parent candidates: '{top.group.parent_name}' ({top.score:.3f}) vs "
                    f"'{second.group.parent_name}' ({second.score:.3f})."
                ),
                candidates=top_candidates,
            )

    if top.score < cfg.auto_match_threshold:
        return MatchOutcome(
            farmer_row=farmer_row,
            status="AMBIGUOUS",
            matched_product=None,
            confidence=top.score,
            match_reason=(
                f"Moderate confidence ({top.score:.3f} < {cfg.auto_match_threshold:.2f}) for "
                f"'{top.group.parent_name}'; flagged for manual review."
            ),
            candidates=top_candidates,
        )

    # High-confidence parent match -> resolve specific variant/pack size
    selected_row, v_status, v_note = _disambiguate_variants(farmer_row, top.group)
    if v_status == "AMBIGUOUS" or selected_row is None:
        return MatchOutcome(
            farmer_row=farmer_row,
            status="AMBIGUOUS",
            matched_product=None,
            confidence=top.score,
            match_reason=f"Matched parent '{top.group.parent_name}' ({top.score:.3f}), variant unresolved.",
            candidates=top_candidates,
            variant_notes=v_note,
        )

    return MatchOutcome(
        farmer_row=farmer_row,
        status="MATCHED",
        matched_product=selected_row,
        confidence=top.score,
        match_reason=f"Matched '{selected_row.parent_name}' (Row {selected_row.row_num}, score={top.score:.3f}).",
        candidates=top_candidates,
        variant_notes=v_note,
    )
