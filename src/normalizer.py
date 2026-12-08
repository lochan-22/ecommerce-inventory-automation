"""Text normalization, alias extraction, synonym canonicalization, and unit/pack parser."""

from __future__ import annotations

import json
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class PackSpec:
    """Normalized pack-size / unit specification."""

    value: float
    unit: str
    family: str
    min_value: float | None = None
    max_value: float | None = None
    raw_text: str = ""

    @property
    def is_range(self) -> bool:
        return self.min_value is not None and self.max_value is not None

    def format_human(self) -> str:
        if self.family == "mass":
            if self.value >= 1000 and self.value % 1000 == 0:
                return f"{int(self.value // 1000)} kg"
            if self.value >= 1000:
                return f"{self.value / 1000:g} kg"
            return f"{self.value:g} gm"
        if self.family == "volume":
            if self.value >= 1000 and self.value % 1000 == 0:
                return f"{int(self.value // 1000)} ltr"
            if self.value >= 1000:
                return f"{self.value / 1000:g} ltr"
            return f"{self.value:g} ml"
        return f"{self.value:g} {self.unit}"


@dataclass(frozen=True)
class NormalizedName:
    """Structured normalized representation of a product name and its aliases."""

    raw: str
    aliases: list[list[str]]
    aliases_no_origin: list[list[str]]
    all_tokens: set[str]
    color_modifiers: set[str]
    hard_variety_modifiers: set[str]
    plant_part_modifiers: set[str]
    processed_form_modifiers: set[str]
    origin_modifiers: set[str]
    inline_pack: PackSpec | None = None


class DomainRules:
    """Config-driven domain rules loaded from config/domain_rules.json."""

    def __init__(self, config_path: Path) -> None:
        raw = json.loads(config_path.read_text(encoding="utf-8"))
        self.raw_config: dict[str, Any] = raw
        self.inactive_categories: set[str] = {
            c.strip().lower() for c in raw.get("inactive_categories", [])
        }
        self.inactive_statuses: set[str] = {
            s.strip().lower() for s in raw.get("inactive_statuses", [])
        }
        self.noise_phrases: list[str] = sorted(
            [p.strip().lower() for p in raw.get("noise_phrases", [])],
            key=len,
            reverse=True,
        )
        self.optional_leaf_nouns: set[str] = {
            w.strip().lower() for w in raw.get("optional_leaf_nouns", [])
        }
        self.origin_qualifiers: set[str] = {
            w.strip().lower() for w in raw.get("origin_qualifiers", [])
        }

        self.single_synonyms: dict[str, str] = {}
        self.phrase_synonyms: list[tuple[str, str]] = []
        for group in raw.get("synonym_groups", []):
            canonical = group[-1].strip().lower().replace(" ", "_")
            for term in group:
                t = term.strip().lower()
                if " " in t:
                    self.phrase_synonyms.append((t, canonical))
                else:
                    self.single_synonyms[t] = canonical
        self.phrase_synonyms.sort(key=lambda pair: len(pair[0]), reverse=True)

        self.conflict_modifier_groups: dict[str, set[str]] = {
            k: {v.strip().lower() for v in vals}
            for k, vals in raw.get("conflict_modifier_groups", {}).items()
        }
        self.hard_variety_modifiers: set[str] = {
            m.strip().lower() for m in raw.get("hard_variety_modifiers", [])
        }
        self.plant_part_modifiers: set[str] = {
            m.strip().lower() for m in raw.get("plant_part_modifiers", [])
        }
        self.processed_form_modifiers: set[str] = {
            m.strip().lower() for m in raw.get("processed_form_modifiers", [])
        }
        self.unit_aliases: dict[str, str] = {
            k.strip().lower(): v.strip().lower()
            for k, v in raw.get("unit_aliases", {}).items()
        }
        self.hindi_pack_descriptors: list[tuple[re.Pattern[str], float, str]] = [
            (re.compile(item["pattern"]), float(item["value"]), str(item["unit"]).lower())
            for item in raw.get("hindi_pack_descriptors", [])
        ]
        self.category_compatibility: dict[str, dict[str, list[str]]] = raw.get(
            "category_compatibility", {}
        )
        self.thresholds: dict[str, float] = raw.get("thresholds", {})


_INLINE_PACK_RE = re.compile(
    r"(?:,|\(|-)?\s*(?:\b\d+(?:\.\d+)?\s*(?:pc|pcs|piece|pieces|kg|kgs|gm|gms|g|ml|ltr|l|bundle|bundles|punnet)\b)\s*\)?",
    re.IGNORECASE,
)
_PRICE_PAREN_RE = re.compile(
    r"\(\s*(?:rs\.?\s*\d+|\d+\s*rs)\b[^)]*\)",
    re.IGNORECASE,
)
_RANGE_WEIGHT_RE = re.compile(
    r"(\d+(?:\.\d+)?)\s*[-–to]+\s*(\d+(?:\.\d+)?)\s*(kg|kgs|gm|gms|grams|gram|g|ml|ltr|ltrs|l|liter|liters|litre|litres)\b",
    re.IGNORECASE,
)
_SINGLE_WEIGHT_RE = re.compile(
    r"\b(\d+(?:\.\d+)?)\s*(kg|kgs|gm|gms|grams|gram|g|ml|ltr|ltrs|l|liter|liters|litre|litres|pc|pcs|piece|pieces|bundle|bundles|punnet)\b",
    re.IGNORECASE,
)
_UNIT_EMBEDDED_RE = re.compile(
    r"^(\d+(?:\.\d+)?)\s*([a-zA-Z]+)$"
)


def is_unit_embedded_anomaly(unit_str: str | None) -> bool:
    """Return True if unit embeds a leading numeric quantity (e.g. '250gm')."""
    if not unit_str:
        return False
    return bool(_UNIT_EMBEDDED_RE.match(unit_str.strip()))


def _unit_to_base(unit_str: str, rules: DomainRules) -> tuple[str, str, float]:
    """Map raw unit string to (canonical_unit, family, multiplier_to_base)."""
    u = unit_str.strip().lower()
    canonical = rules.unit_aliases.get(u, u)
    if canonical == "kg":
        return "gm", "mass", 1000.0
    if canonical == "gm":
        return "gm", "mass", 1.0
    if canonical == "ltr":
        return "ml", "volume", 1000.0
    if canonical == "ml":
        return "ml", "volume", 1.0
    if canonical in ("piece", "bundle", "punnet"):
        return canonical, canonical, 1.0
    return canonical, canonical, 1.0


def parse_weight_from_text(text: str | None, rules: DomainRules) -> PackSpec | None:
    """Extract an embedded weight/volume/count spec or range from free text."""
    if not text or not text.strip():
        return None
    cleaned = unicodedata.normalize("NFKC", text).strip()

    # 1. Check numeric range like '950 - 1050 gm' or '450-550 gm'
    m_range = _RANGE_WEIGHT_RE.search(cleaned)
    if m_range:
        low = float(m_range.group(1))
        high = float(m_range.group(2))
        unit_raw = m_range.group(3)
        base_unit, family, mult = _unit_to_base(unit_raw, rules)
        low_b, high_b = low * mult, high * mult
        mid = (low_b + high_b) / 2.0
        return PackSpec(
            value=mid,
            unit=base_unit,
            family=family,
            min_value=low_b,
            max_value=high_b,
            raw_text=m_range.group(0).strip(),
        )

    # 2. Check single numeric unit like '250gm' or '1 pc'
    m_single = _SINGLE_WEIGHT_RE.search(cleaned)
    if m_single:
        val = float(m_single.group(1))
        unit_raw = m_single.group(2)
        base_unit, family, mult = _unit_to_base(unit_raw, rules)
        return PackSpec(
            value=val * mult,
            unit=base_unit,
            family=family,
            raw_text=m_single.group(0).strip(),
        )

    # 3. Check Hindi pack descriptors (e.g. 'ढाई सौ ग्राम', 'आधा किलो')
    for pattern, val, unit_raw in rules.hindi_pack_descriptors:
        m_hi = pattern.search(cleaned)
        if m_hi:
            base_unit, family, mult = _unit_to_base(unit_raw, rules)
            return PackSpec(
                value=val * mult,
                unit=base_unit,
                family=family,
                raw_text=m_hi.group(0).strip(),
            )

    return None


def parse_pack_spec(
    quantity: float | int | None,
    unit: str | None,
    child_name: str | None,
    rules: DomainRules,
) -> tuple[PackSpec | None, PackSpec | None]:
    """Return (primary_pack_spec, embedded_text_spec) handling non-standard units like '250gm'."""
    embedded = parse_weight_from_text(child_name, rules)
    primary: PackSpec | None = None

    if quantity is not None and unit is not None and str(unit).strip():
        qty_val = float(quantity)
        unit_raw = str(unit).strip()

        # Handle non-standard unit strings like '250gm' where quantity=250 and unit='250gm'
        m_emb_unit = _UNIT_EMBEDDED_RE.match(unit_raw)
        if m_emb_unit:
            emb_val = float(m_emb_unit.group(1))
            emb_unit = m_emb_unit.group(2)
            base_unit, family, mult = _unit_to_base(emb_unit, rules)
            if abs(qty_val - emb_val) < 1e-6 or qty_val == 1.0:
                primary = PackSpec(
                    value=emb_val * mult,
                    unit=base_unit,
                    family=family,
                    raw_text=f"{quantity} {unit_raw}",
                )
            else:
                primary = PackSpec(
                    value=qty_val * emb_val * mult,
                    unit=base_unit,
                    family=family,
                    raw_text=f"{quantity} {unit_raw}",
                )
        else:
            base_unit, family, mult = _unit_to_base(unit_raw, rules)
            if qty_val > 0:
                primary = PackSpec(
                    value=qty_val * mult,
                    unit=base_unit,
                    family=family,
                    raw_text=f"{quantity} {unit_raw}",
                )

    if primary is None and embedded is not None:
        primary = embedded

    return primary, embedded


def strip_inline_pack(text: str, rules: DomainRules) -> tuple[str, PackSpec | None]:
    """Strip inline pack suffixes such as ', 1 pc' or '(500gm)' and return extracted PackSpec."""
    inline_pack = parse_weight_from_text(text, rules)
    cleaned = _PRICE_PAREN_RE.sub(" ", text)
    cleaned = _RANGE_WEIGHT_RE.sub(" ", cleaned)
    cleaned = _INLINE_PACK_RE.sub(" ", cleaned)
    return cleaned, inline_pack


def split_aliases(text: str) -> list[str]:
    """Split slash-separated product aliases while keeping meaningful parts."""
    normalized = unicodedata.normalize("NFKC", text)
    parts = [p.strip(" -–—.,:;()[]{}") for p in normalized.split("/")]
    return [p for p in parts if p]


def _clean_and_tokenize(text: str, rules: DomainRules) -> list[str]:
    txt = unicodedata.normalize("NFKC", text).lower()
    # Replace punctuation/arrows with spaces while keeping letters/digits/Devanagari/underscore
    txt = re.sub(r"[=>\-–—•|/\\,.;:()\[\]{}]+", " ", txt)
    txt = re.sub(r"\s+", " ", txt).strip()

    # Apply multi-word phrase synonyms before stripping noise phrases
    for phrase, canonical in rules.phrase_synonyms:
        txt = re.sub(rf"\b{re.escape(phrase)}\b", canonical, txt)

    # Strip configured noise phrases (longest-first)
    for noise in rules.noise_phrases:
        txt = re.sub(rf"\b{re.escape(noise)}\b", " ", txt)

    txt = re.sub(r"\s+", " ", txt).strip()
    if not txt:
        return []

    tokens: list[str] = []
    for raw_tok in txt.split():
        tok = rules.single_synonyms.get(raw_tok, raw_tok)
        tokens.append(tok)
    return tokens


def normalize_product_name(text: str, rules: DomainRules) -> NormalizedName:
    """Normalize a product name into alias token lists and guardrail modifier sets."""
    stripped_text, inline_pack = strip_inline_pack(text, rules)
    raw_aliases = split_aliases(stripped_text)
    if not raw_aliases:
        raw_aliases = [stripped_text]

    aliases: list[list[str]] = []
    aliases_no_origin: list[list[str]] = []
    all_tokens: set[str] = set()

    for alias_str in raw_aliases:
        toks = _clean_and_tokenize(alias_str, rules)
        if not toks:
            continue
        # Remove consecutive duplicate tokens if synonym expansion caused one
        deduped: list[str] = []
        for t in toks:
            if t not in deduped:
                deduped.append(t)
        aliases.append(deduped)
        no_origin = [t for t in deduped if t not in rules.origin_qualifiers]
        aliases_no_origin.append(no_origin if no_origin else deduped)
        all_tokens.update(deduped)

    if not aliases:
        fallback = _clean_and_tokenize(text, rules)
        aliases = [fallback] if fallback else [[]]
        aliases_no_origin = aliases
        all_tokens.update(fallback)

    # Also check raw unstripped tokens for modifier guardrails (e.g. 'Raw' or 'Drink')
    raw_lower_tokens = set(re.findall(r"[a-z]+", unicodedata.normalize("NFKC", text).lower()))
    check_tokens = all_tokens | raw_lower_tokens

    color_set = rules.conflict_modifier_groups.get("colors", set())
    return NormalizedName(
        raw=text,
        aliases=aliases,
        aliases_no_origin=aliases_no_origin,
        all_tokens=all_tokens,
        color_modifiers=check_tokens & color_set,
        hard_variety_modifiers=check_tokens & rules.hard_variety_modifiers,
        plant_part_modifiers=check_tokens & rules.plant_part_modifiers,
        processed_form_modifiers=check_tokens & rules.processed_form_modifiers,
        origin_modifiers=check_tokens & rules.origin_qualifiers,
        inline_pack=inline_pack,
    )
