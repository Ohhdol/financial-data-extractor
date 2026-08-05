"""Finds DART account labels that don't match any candidate in
DART_ACCOUNT_MAP — the raw material for the ontology-discovery agent's
proposals (ADR 0015)."""
from __future__ import annotations


def _is_mapped(label: str, candidates: list[str]) -> bool:
    norm_label = label.strip().replace(" ", "")
    for cand in candidates:
        c_norm = cand.replace(" ", "")
        if c_norm == norm_label:
            return True
        # Substring match only if candidate is at start or surrounded by delimiters
        if len(c_norm) >= 3 and (
            norm_label.startswith(c_norm) or
            f"({c_norm})" in norm_label or
            f"{c_norm})" in norm_label or
            f"({c_norm}" in norm_label
        ):
            return True
    return False


def find_unmapped_labels(raw_rows: list[dict], account_map: dict[str, list[str]]) -> list[dict]:
    all_candidates = [c for candidates in account_map.values()
                       for c in candidates]
    unmapped = []
    seen = set()
    for row in raw_rows:
        label = (row.get("account_nm") or "").strip()
        amount = (row.get("thstrm_amount") or "").strip()
        if not label or not amount or amount in ("-", "—"):
            continue
        if label in seen:
            continue
        if not _is_mapped(label, all_candidates):
            unmapped.append({
                "label": label,
                "sj_div": row.get("sj_div", ""),
                "sample_amount": amount,
            })
            seen.add(label)
    return unmapped
