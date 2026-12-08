"""Config-driven multi-stage product matching, disambiguation, and reconciliation engine."""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from typing import Literal

from src.io_handler import FarmerRow, ProductRow, _clean_number
from src.normalizer import (
    DomainRules,
    NormalizedName,
    PackSpec,
    normalize_product_name,
    parse_pack_spec,
)

logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class CandidateEvaluation:
    """Detailed scoring outcome for one active catalogue SKU against a Farmer row."""

    product: ProductRow
    name_score: float
    pack_score: float
    category_score: float
    total_score: float
    pack_match_type: str
    product_pack_display: str
    rejection_reason: str | None = None


@dataclass
class ReconciliationRecord:
    """Final reconciliation decision and audit trail for one Farmer Extract row."""

    farmer: FarmerRow
    farmer_pack_display: str
    status: Literal["MATCHED", "AMBIGUOUS", "UNMATCHED"]
    matched_product: ProductRow | None
    match_score: float
    match_reason: str
    recommended_action: str
    candidates: list[CandidateEvaluation] = field(default_factory=list)
    old_price: float | int | None = None
    new_price: float | int | None = None
    old_mrp: float | int | None = None
    new_mrp: float | int | None = None
    old_stock: float | int | None = None
    stock_delta: float | int | None = None
    new_stock: float | int | None = None
    warnings: list[str] = field(default_factory=list)


def is_product_active(product: ProductRow, rules: DomainRules) -> bool:
    """Return True if the SKU is active and not in an inactive ('Not Used') category."""
    if product.status.strip().lower() in rules.inactive_statuses:
        return False
    if product.category.strip().lower() in rules.inactive_categories:
        return False
    if product.sub_category.strip().lower() in rules.inactive_categories:
        return False
    return True


def evaluate_category_compatibility(
    farmer_category: str,
    product: ProductRow,
    rules: DomainRules,
) -> tuple[bool, float, str | None]:
    """Check whether a Farmer category is compatible with a Product row's category."""
    f_cat = farmer_category.strip().lower()
    p_cat = product.category.strip().lower()
    p_sub = product.sub_category.strip().lower()

    rule = rules.category_compatibility.get(f_cat)
    if not rule:
        # Unknown farmer category: allow with neutral score unless product is non-food/drink
        if p_sub in {"drinks", "pickles"} or p_cat in {"personal care", "puja (prayer) samagri"}:
            return False, 0.0, f"Incompatible category ({product.category} / {product.sub_category})"
        return True, 0.6, None

    allowed_cats = {c.lower() for c in rule.get("allowed_categories", [])}
    preferred_subs = {s.lower() for s in rule.get("preferred_subcategories", [])}
    disallowed_subs = {s.lower() for s in rule.get("disallowed_subcategories", [])}

    if allowed_cats and p_cat not in allowed_cats:
        return False, 0.0, f"Category mismatch ({farmer_category} vs {product.category})"

    if p_sub in disallowed_subs:
        return False, 0.0, f"Sub-category mismatch ({farmer_category} vs {product.sub_category})"

    if p_sub in preferred_subs:
        return True, 1.0 if p_sub == f_cat else 0.92, None

    return True, 0.80, None


def _check_modifier_guardrails(
    q_norm: NormalizedName,
    p_norm: NormalizedName,
) -> str | None:
    """Reject pairs with conflicting colors, processed forms, plant parts, or hard varieties."""
    # 1. Processed-form guardrail (e.g. 'Beetroot' vs 'Kanji Traditional Drink (Beetroot)')
    proc_diff = q_norm.processed_form_modifiers ^ p_norm.processed_form_modifiers
    if proc_diff:
        return f"Processed-form conflict: {sorted(proc_diff)}"

    # 2. Plant-part guardrail (e.g. 'Banana' vs 'Banana Flower')
    part_diff = q_norm.plant_part_modifiers ^ p_norm.plant_part_modifiers
    if part_diff:
        return f"Plant-part conflict: {sorted(part_diff)}"

    # 3. Color conflict guardrail (e.g. 'Yellow Capsicum' vs 'Red Capsicum')
    if q_norm.color_modifiers and p_norm.color_modifiers:
        if q_norm.color_modifiers != p_norm.color_modifiers:
            return (
                f"Color conflict: {sorted(q_norm.color_modifiers)} vs "
                f"{sorted(p_norm.color_modifiers)}"
            )
    elif q_norm.color_modifiers ^ p_norm.color_modifiers:
        # One side specifies a color and the other doesn't — only allow if it's an embedded
        # variety-name color like 'Lettuce Green' vs 'Green Lettuce', handled above when both have it.
        diff = q_norm.color_modifiers ^ p_norm.color_modifiers
        return f"Unmatched color qualifier: {sorted(diff)}"

    # 4. Hard variety modifier guardrail (e.g. 'Palak' vs 'Malbar Spinach', 'Rose' vs 'Water')
    var_diff = q_norm.hard_variety_modifiers ^ p_norm.hard_variety_modifiers
    if var_diff:
        return f"Variety modifier conflict: {sorted(var_diff)}"

    return None


def _fuzzy_token_overlap(tokens_a: list[str], tokens_b: list[str]) -> float:
    """Symmetric fuzzy token similarity resilient to minor spelling typos."""
    if not tokens_a or not tokens_b:
        return 0.0

    def avg_best(src: list[str], dst: list[str]) -> float:
        scores: list[float] = []
        for t in src:
            if t in dst:
                scores.append(1.0)
            else:
                best = max(SequenceMatcher(None, t, d).ratio() for d in dst)
                scores.append(best if best >= 0.78 else 0.0)
        return sum(scores) / len(scores)

    return 0.5 * (avg_best(tokens_a, tokens_b) + avg_best(tokens_b, tokens_a))


def _score_alias_pair(a_tokens: list[str], b_tokens: list[str]) -> float:
    """Compute word-order-invariant + fuzzy similarity between two token lists."""
    if not a_tokens or not b_tokens:
        return 0.0

    set_a = set(a_tokens)
    set_b = set(b_tokens)
    if set_a == set_b:
        return 1.0

    sorted_seq = SequenceMatcher(
        None,
        " ".join(sorted(a_tokens)),
        " ".join(sorted(b_tokens)),
    ).ratio()
    fuzzy_tok = _fuzzy_token_overlap(a_tokens, b_tokens)

    return round(0.50 * sorted_seq + 0.50 * fuzzy_tok, 4)


def compute_name_similarity(
    q_norm: NormalizedName,
    p_norm: NormalizedName,
    rules: DomainRules,
) -> float:
    """Score best alias alignment between Farmer name and Catalogue product name."""
    best = 0.0

    def variants(token_list: list[str]) -> list[list[str]]:
        out = [token_list]
        no_leaf = [t for t in token_list if t not in rules.optional_leaf_nouns]
        if no_leaf and no_leaf != token_list:
            out.append(no_leaf)
        return out

    q_variants = [v for alias in q_norm.aliases for v in variants(alias)] + [
        v for alias in q_norm.aliases_no_origin for v in variants(alias)
    ]
    p_variants = [v for alias in p_norm.aliases for v in variants(alias)] + [
        v for alias in p_norm.aliases_no_origin for v in variants(alias)
    ]

    for qa in q_variants:
        for pa in p_variants:
            score = _score_alias_pair(qa, pa)
            # Slight preference for exact origin retention over origin-stripped fallback
            if score > best:
                best = score

    return best


def reconcile_pack_size(
    f_pack: PackSpec | None,
    p_primary: PackSpec | None,
    p_embedded: PackSpec | None,
    tolerance_pct: float,
) -> tuple[float, str]:
    """Compare Farmer PackSpec against Product primary & embedded weight specs."""
    if f_pack is None or p_primary is None:
        return 0.0, "UNKNOWN"

    # 1. Direct same-family comparison
    if f_pack.family == p_primary.family:
        if p_primary.is_range and p_primary.min_value is not None and p_primary.max_value is not None:
            if p_primary.min_value <= f_pack.value <= p_primary.max_value:
                return 0.96, "RANGE_MATCH"
        diff_pct = abs(f_pack.value - p_primary.value) / max(f_pack.value, p_primary.value, 1e-9)
        if diff_pct <= 0.02:
            return 1.0, "EXACT"
        if diff_pct <= tolerance_pct:
            return 0.94, "RANGE_MATCH"
        return 0.0, "MISMATCH"

    # 2. Cross-family reconciliation via embedded weight range in child_product_name
    # e.g., Farmer: 1 kg vs Product: 1 Piece with child_product_name='950 - 1050 gm'
    if p_embedded is not None and f_pack.family == p_embedded.family:
        if p_embedded.is_range and p_embedded.min_value is not None and p_embedded.max_value is not None:
            if p_embedded.min_value * (1 - 0.02) <= f_pack.value <= p_embedded.max_value * (1 + 0.02):
                return 0.92, "EMBEDDED_RANGE_MATCH"
        diff_pct = abs(f_pack.value - p_embedded.value) / max(f_pack.value, p_embedded.value, 1e-9)
        if diff_pct <= tolerance_pct:
            return 0.90, "EMBEDDED_RANGE_MATCH"
        return 0.0, "MISMATCH"

    return 0.0, "UNIT_MISMATCH"


def reconcile_catalogue(
    farmer_rows: list[FarmerRow],
    product_rows: list[ProductRow],
    rules: DomainRules,
    stock_mode: Literal["pack_count", "delivered_qty"] = "pack_count",
) -> tuple[list[ReconciliationRecord], dict[int, dict[str, float | int]]]:
    """Run multi-stage matching and compute safe in-place updates for unique matches."""
    min_name_score = float(rules.thresholds.get("min_name_score", 0.72))
    tolerance_pct = float(rules.thresholds.get("pack_size_tolerance_pct", 0.10))
    tie_margin = float(rules.thresholds.get("tie_margin", 0.03))
    large_price_pct = float(rules.thresholds.get("large_price_change_pct", 0.30))

    active_products = [p for p in product_rows if is_product_active(p, rules)]
    logger.info(
        "Catalogue loaded: %d total rows, %d active SKUs (%d inactive skipped)",
        len(product_rows),
        len(active_products),
        len(product_rows) - len(active_products),
    )

    # Pre-normalize active catalogue entries once
    indexed_products: list[tuple[ProductRow, NormalizedName, PackSpec | None, PackSpec | None]] = []
    for p in active_products:
        p_norm = normalize_product_name(p.parent_product_name, rules)
        p_primary, p_embedded = parse_pack_spec(p.quantity, p.unit, p.child_product_name, rules)
        indexed_products.append((p, p_norm, p_primary, p_embedded))

    records: list[ReconciliationRecord] = []
    updates: dict[int, dict[str, float | int]] = {}

    for f in farmer_rows:
        f_norm = normalize_product_name(f.product_name, rules)
        f_pack, _ = parse_pack_spec(f.pack_size, f.unit, None, rules)
        f_pack_display = f_pack.format_human() if f_pack else f"{f.pack_size:g} {f.unit}"

        name_candidates: list[CandidateEvaluation] = []
        rejected_notes: list[str] = []

        for p, p_norm, p_primary, p_embedded in indexed_products:
            cat_ok, cat_score, cat_reason = evaluate_category_compatibility(
                f.product_category, p, rules
            )
            if not cat_ok:
                continue

            guard_reason = _check_modifier_guardrails(f_norm, p_norm)
            if guard_reason:
                # Keep note only if base name tokens overlapped meaningfully (helpful for audit)
                if f_norm.all_tokens & p_norm.all_tokens:
                    rejected_notes.append(
                        f"Row {p.excel_row} ({p.parent_product_name}): {guard_reason}"
                    )
                continue

            name_score = compute_name_similarity(f_norm, p_norm, rules)
            if name_score < min_name_score:
                continue

            pack_score, pack_match_type = reconcile_pack_size(
                f_pack, p_primary, p_embedded, tolerance_pct
            )
            total_score = round(0.55 * name_score + 0.35 * pack_score + 0.10 * cat_score, 4)
            p_pack_disp = p_primary.format_human() if p_primary else f"{p.quantity} {p.unit}"
            if p_embedded and p_primary and p_embedded.family != p_primary.family:
                p_pack_disp = f"{p_pack_disp} ({p_embedded.raw_text})"

            name_candidates.append(
                CandidateEvaluation(
                    product=p,
                    name_score=name_score,
                    pack_score=pack_score,
                    category_score=cat_score,
                    total_score=total_score,
                    pack_match_type=pack_match_type,
                    product_pack_display=p_pack_disp,
                )
            )

        name_candidates.sort(key=lambda c: (c.pack_score, c.total_score), reverse=True)
        pack_compatible = [c for c in name_candidates if c.pack_score > 0]

        if not name_candidates:
            reason = "No active compatible SKU matched product name"
            if rejected_notes:
                reason = f"{reason} (guarded: {'; '.join(rejected_notes[:2])})"
            records.append(
                ReconciliationRecord(
                    farmer=f,
                    farmer_pack_display=f_pack_display,
                    status="UNMATCHED",
                    matched_product=None,
                    match_score=0.0,
                    match_reason=reason,
                    recommended_action=(
                        f"Onboard '{f.product_name}' ({f_pack_display}) as a new SKU under "
                        f"Veggies & Fruits / {f.product_category}"
                    ),
                )
            )
            continue

        if not pack_compatible:
            cand_summary = ", ".join(
                f"pid={c.product.product_id} (Row {c.product.excel_row}: {c.product_pack_display})"
                for c in name_candidates
            )
            records.append(
                ReconciliationRecord(
                    farmer=f,
                    farmer_pack_display=f_pack_display,
                    status="AMBIGUOUS",
                    matched_product=None,
                    match_score=name_candidates[0].name_score,
                    match_reason=(
                        f"Name matched active SKU(s) [{cand_summary}], but none match "
                        f"Farmer pack size ({f_pack_display})"
                    ),
                    recommended_action=(
                        f"Do not overwrite existing variants. Create a new '{f_pack_display}' "
                        f"child SKU under '{name_candidates[0].product.parent_product_name}' "
                        f"or confirm Farmer pack size."
                    ),
                    candidates=name_candidates,
                )
            )
            continue

        # Check for ties among pack-compatible candidates
        top = pack_compatible[0]
        if len(pack_compatible) > 1:
            runner_up = pack_compatible[1]
            if (top.total_score - runner_up.total_score) <= tie_margin:
                tied = [
                    c for c in pack_compatible if (top.total_score - c.total_score) <= tie_margin
                ]
                tied_desc = ", ".join(
                    f"pid={c.product.product_id} (Row {c.product.excel_row}, score={c.total_score:.3f})"
                    for c in tied
                )
                records.append(
                    ReconciliationRecord(
                        farmer=f,
                        farmer_pack_display=f_pack_display,
                        status="AMBIGUOUS",
                        matched_product=None,
                        match_score=top.total_score,
                        match_reason=f"Multiple active SKUs tied on name and pack size: {tied_desc}",
                        recommended_action="Disambiguate duplicate active SKUs manually before updating.",
                        candidates=pack_compatible,
                    )
                )
                continue

        # Unique high-confidence match!
        matched = top.product
        stock_delta_raw = f.count_of_pack if stock_mode == "pack_count" else f.delivered_qnty
        stock_delta = _clean_number(stock_delta_raw)

        # Accumulate cleanly if multiple farmer rows hit the same catalogue row
        if matched.excel_row in updates:
            prev_stock = updates[matched.excel_row]["stock"]
            old_stock_base = prev_stock
            new_stock = _clean_number(float(prev_stock) + float(stock_delta))
            warnings_list = [f"Multiple Farmer rows updated Row {matched.excel_row}; stock accumulated"]
        else:
            old_stock_base = _clean_number(matched.stock)
            new_stock = _clean_number(float(matched.stock) + float(stock_delta))
            warnings_list = []

        new_price = _clean_number(f.sale_price)
        new_mrp = _clean_number(f.mrp)

        if float(new_price) > float(new_mrp):
            warnings_list.append(f"Sale Price ({new_price}) exceeds MRP ({new_mrp})")

        if float(matched.price) > 0:
            pct_diff = abs(float(new_price) - float(matched.price)) / float(matched.price)
            if pct_diff >= large_price_pct:
                warnings_list.append(
                    f"Large price change: {matched.price} -> {new_price} ({pct_diff * 100:.1f}%)"
                )

        if f.count_of_pack_source == "computed_fallback":
            warnings_list.append("Count of Pack computed via fallback (Delivered Qnty / Pack Size)")

        updates[matched.excel_row] = {
            "price": new_price,
            "mrp_price": new_mrp,
            "stock": new_stock,
        }

        reason = (
            f"Matched '{matched.parent_product_name}' "
            f"(name={top.name_score:.2f}, pack={top.pack_match_type}, cat={top.category_score:.2f})"
        )
        records.append(
            ReconciliationRecord(
                farmer=f,
                farmer_pack_display=f_pack_display,
                status="MATCHED",
                matched_product=matched,
                match_score=top.total_score,
                match_reason=reason,
                recommended_action="Updated price, mrp_price, and stock in-place",
                candidates=name_candidates,
                old_price=_clean_number(matched.price),
                new_price=new_price,
                old_mrp=_clean_number(matched.mrp_price),
                new_mrp=new_mrp,
                old_stock=old_stock_base,
                stock_delta=stock_delta,
                new_stock=new_stock,
                warnings=warnings_list,
            )
        )

    return records, updates
