"""Flat registry — SBA dimensions and bank-statement payer names."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Mapping

import yaml


def _normalize_name(value: str) -> str:
    return re.sub(r"\s+", " ", value.upper().strip())


def _compact_name(value: str) -> str:
    """Normalize names ignoring spaces/hyphens/punctuation for fuzzy matching."""
    return re.sub(r"[^A-Z0-9]", "", value.upper())


ALLOWED_FLAT_NUMBERS: set[str] = {
    f"A{floor}{unit:02d}" for floor in range(0, 4) for unit in range(1, 21)
} | {
    f"B{floor}{unit:02d}" for floor in range(0, 4) for unit in range(1, 13)
} | {
    f"C{floor}{unit:02d}" for floor in range(0, 4) for unit in range(1, 19)
}


def is_allowed_flat_no(flat_no: str | None) -> bool:
    if not flat_no:
        return False
    normalized = flat_no.upper().replace("-", "").replace(" ", "")
    return normalized in ALLOWED_FLAT_NUMBERS


@dataclass
class FlatInfo:
    flat_no: str
    block: str
    sqft: int
    payer_names: list[str] = field(default_factory=list)
    upi_ids: list[str] = field(default_factory=list)
    notes: str = ""

    @property
    def maintenance_amount(self) -> float:
        return 0.0  # set by registry using rate


@dataclass
class FlatsRegistry:
    meta: dict[str, Any]
    flats: dict[str, FlatInfo]
    unmapped_payers: list[dict[str, Any]]
    _payer_index: dict[str, str] = field(default_factory=dict, repr=False)

    @classmethod
    def load(cls, path: Path, dimensions_path: Path | None = None) -> "FlatsRegistry":
        with path.open(encoding="utf-8") as handle:
            raw: dict[str, Any] = yaml.safe_load(handle)

        flats_raw = dict(raw.get("flats", {}))
        block_files = raw.get("block_files", {})
        if block_files:
            for block, block_file in block_files.items():
                block_path = Path(block_file)
                if not block_path.is_absolute():
                    block_path = path.parent / block_path
                with block_path.open(encoding="utf-8") as handle:
                    block_raw = yaml.safe_load(handle) or {}
                block_flats = block_raw.get("flats", block_raw)
                if not isinstance(block_flats, Mapping):
                    raise ValueError(f"Expected a flat mapping in {block_path}")
                for flat_no, entry in block_flats.items():
                    if flat_no in flats_raw:
                        raise ValueError(f"Duplicate flat {flat_no} in registry files")
                    flats_raw[flat_no] = entry

        sqft_map: dict[str, int] = {}
        if dimensions_path and dimensions_path.exists():
            with dimensions_path.open(encoding="utf-8") as handle:
                dim_raw = yaml.safe_load(handle)
            sqft_map = {
                flat_no.upper(): int(sqft)
                for flat_no, sqft in dim_raw.get("dimensions", {}).items()
            }

        flats: dict[str, FlatInfo] = {}
        for flat_no, entry in flats_raw.items():
            flat_key = flat_no.upper().replace("-", "").replace(" ", "")
            if flat_key not in ALLOWED_FLAT_NUMBERS:
                continue
            sqft = sqft_map.get(flat_key, int(entry.get("sqft", 0)))
            flats[flat_key] = FlatInfo(
                flat_no=flat_key,
                block=entry.get("block", flat_no[0]),
                sqft=sqft,
                payer_names=entry.get("payer_names", []) or [],
                upi_ids=entry.get("upi_ids", []) or [],
                notes=entry.get("notes", "") or "",
            )

        registry = cls(
            meta=raw.get("meta", {}),
            flats=flats,
            unmapped_payers=raw.get("unmapped_payers", {}).get("entries", []),
        )
        registry._build_payer_index()
        return registry

    def _build_payer_index(self) -> None:
        index: dict[str, str] = {}
        for flat_no, info in self.flats.items():
            for name in info.payer_names:
                normalized = _normalize_name(name)
                if normalized:
                    index[normalized] = flat_no
        self._payer_index = index

    def lookup_by_upi_id(self, narration: str) -> FlatInfo | None:
        """Find a unique flat whose configured UPI ID occurs in the narration."""
        normalized_narration = narration.casefold()
        matches: dict[str, FlatInfo] = {}
        for flat_no, info in self.flats.items():
            for upi_id in info.upi_ids:
                upi_id = upi_id.strip()
                if upi_id and re.search(
                    rf"(?<![\w.+-]){re.escape(upi_id)}(?![\w.+-])",
                    normalized_narration,
                    re.IGNORECASE,
                ):
                    matches[flat_no] = info
                    break

        return next(iter(matches.values())) if len(matches) == 1 else None

    def get(self, flat_no: str | None) -> FlatInfo | None:
        if not flat_no:
            return None
        normalized = flat_no.upper().replace("-", "").replace(" ", "")
        if normalized not in ALLOWED_FLAT_NUMBERS:
            return None
        return self.flats.get(normalized)

    def lookup_by_payer(self, payer_name: str) -> FlatInfo | None:
        normalized = _normalize_name(payer_name)
        compact = _compact_name(payer_name)
        if not normalized and not compact:
            return None

        flat_no = self._payer_index.get(normalized)
        if flat_no:
            return self.flats[flat_no]

        for key, candidate_flat in self._payer_index.items():
            if normalized and (normalized in key or key in normalized):
                return self.flats[candidate_flat]

        if compact:
            for key, candidate_flat in self._payer_index.items():
                compact_key = _compact_name(key)
                if compact_key and (
                    compact == compact_key
                    or compact in compact_key
                    or compact_key in compact
                ):
                    return self.flats[candidate_flat]

        return None

    def resolve_flat(
        self, flat_no: str | None, payer_name: str, narration: str = ""
    ) -> tuple[str | None, FlatInfo | None]:
        info = self.get(flat_no)
        if info:
            return info.flat_no, info

        info = self.lookup_by_upi_id(narration)
        if info:
            return info.flat_no, info

        info = self.lookup_by_payer(payer_name)
        if info:
            return info.flat_no, info

        normalized = (flat_no or "").upper().replace("-", "").replace(" ", "")
        if normalized and normalized not in ALLOWED_FLAT_NUMBERS:
            return None, None
        return (normalized or None), None

    def maintenance_amount(self, flat_no: str) -> float | None:
        info = self.get(flat_no)
        if not info or not info.sqft:
            return None
        rate = self.meta.get("maintenance_rate_per_sqft", 2.5)
        return round(info.sqft * rate, 2)
