"""Domain models, severity escalation presets, watchlists, and PyInstaller-safe resource helpers."""

from __future__ import annotations

import json
import sys
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Any


class PipelineCancelledError(Exception):
    """Raised when a user cooperatively cancels an in-progress consolidation run."""


def get_base_dir() -> Path:
    """Return base project path, supporting both source runs and PyInstaller bundles."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(getattr(sys, "_MEIPASS"))
    return Path(__file__).resolve().parent.parent


def get_resource_path(relative_path: str) -> Path:
    """Resolve a relative resource path (e.g. 'config/default_rules.json')."""
    candidate = Path(relative_path)
    if candidate.is_absolute() and candidate.exists():
        return candidate
    cwd_path = Path.cwd() / relative_path
    if cwd_path.exists():
        return cwd_path
    return get_base_dir() / relative_path


def load_default_rules_json(config_path: Path | None = None) -> dict[str, Any]:
    """Load default validation rules and alias dictionary from JSON."""
    path = config_path or get_resource_path("config/default_rules.json")
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


ALL_RULE_IDS: tuple[str, ...] = ("R1", "R2", "R3", "R4", "R5", "R6", "R7", "R8", "R9", "R10", "R11", "R12", "R13")

RULE_SEVERITY_LEVELS: tuple[str, ...] = ("HIGHLIGHT", "ERROR", "WARNING", "OFF")

DEFAULT_RULE_SEVERITIES: dict[str, str] = {
    "R1": "ERROR",
    "R2": "ERROR",
    "R3": "ERROR",
    "R4": "ERROR",
    "R5": "ERROR",
    "R6": "WARNING",
    "R7": "WARNING",
    "R8": "WARNING",
    "R9": "ERROR",
    "R10": "WARNING",
    "R11": "WARNING",
    "R12": "WARNING",
    "R13": "WARNING",
}

RULE_TIERS: tuple[tuple[str, str, tuple[str, ...]], ...] = (
    (
        "Tier 1 — Structural & Roster Completeness",
        "Catches missing core columns, blank POS fields, and non-reporting outlets.",
        ("R1", "R2", "R9"),
    ),
    (
        "Tier 2 — Transaction & Period Integrity",
        "Eliminates double-pasted receipts, math discrepancies, and stale dates.",
        ("R3", "R4", "R5"),
    ),
    (
        "Tier 3 — Commercial & Statistical Guardrails",
        "Surfaces unmarked negative values, decimal price typos, and barcode-in-quantity outliers.",
        ("R6", "R7", "R8"),
    ),
    (
        "Tier 4 — Commercial Performance & Stability",
        "Uses rolling history, robust statistics, and concentration checks to detect deterioration and instability.",
        ("R10", "R11", "R12", "R13"),
    ),
)

AUDIT_PRESETS: dict[str, dict[str, Any]] = {
    "standard": {
        "label": "Standard Weekly Audit",
        "description": "Balanced 13-rule retail check (+/- $0.01 math tolerance, +/- 30% SKU price band, 500-unit cap).",
        "rounding_tolerance": 0.01,
        "price_deviation_pct": 0.30,
        "max_single_line_qty": 500,
        "qty_outlier_multiplier": 10.0,
        "rule_severities": dict(DEFAULT_RULE_SEVERITIES),
        "tier4_rolling_weeks": 8,
        "tier4_min_samples": 4,
        "tier4_drop_pct": 0.30,
        "tier4_bottom_pct": 10.0,
        "tier4_cv_threshold": 0.35,
        "tier4_outlier_modified_z": 3.5,
        "tier4_iqr_multiplier": 1.5,
        "tier4_concentration_change_pct": 0.10,
        "tier4_min_peer_samples": 8,
    },
    "strict": {
        "label": "Strict Financial Close",
        "description": "Tighter month-end thresholds ($0.00 exact math, +/- 20% SKU price band, R6/R7 escalated to HIGHLIGHT).",
        "rounding_tolerance": 0.00,
        "price_deviation_pct": 0.20,
        "max_single_line_qty": 250,
        "qty_outlier_multiplier": 8.0,
        "rule_severities": {
            **DEFAULT_RULE_SEVERITIES,
            "R6": "HIGHLIGHT",
            "R7": "HIGHLIGHT",
            "R10": "ERROR",
            "R11": "ERROR",
            "R12": "ERROR",
            "R13": "ERROR",
        },
        "tier4_rolling_weeks": 8,
        "tier4_min_samples": 4,
        "tier4_drop_pct": 0.20,
        "tier4_bottom_pct": 10.0,
        "tier4_cv_threshold": 0.25,
        "tier4_outlier_modified_z": 3.0,
        "tier4_iqr_multiplier": 1.5,
        "tier4_concentration_change_pct": 0.08,
        "tier4_min_peer_samples": 8,
    },
    "errors_only": {
        "label": "Critical Errors Only",
        "description": "Runs hard ERROR rules (R1-R5, R9) and mutes statistical WARNING advisories (R6-R8).",
        "rounding_tolerance": 0.01,
        "price_deviation_pct": 0.30,
        "max_single_line_qty": 500,
        "qty_outlier_multiplier": 10.0,
        "rule_severities": {
            "R1": "ERROR",
            "R2": "ERROR",
            "R3": "ERROR",
            "R4": "ERROR",
            "R5": "ERROR",
            "R6": "OFF",
            "R7": "OFF",
            "R8": "OFF",
            "R9": "ERROR",
            "R10": "OFF",
            "R11": "OFF",
            "R12": "OFF",
            "R13": "OFF",
        },
        "tier4_rolling_weeks": 8,
        "tier4_min_samples": 4,
        "tier4_drop_pct": 0.30,
        "tier4_bottom_pct": 10.0,
        "tier4_cv_threshold": 0.35,
        "tier4_outlier_modified_z": 3.5,
        "tier4_iqr_multiplier": 1.5,
        "tier4_concentration_change_pct": 0.10,
        "tier4_min_peer_samples": 8,
    },
}

CANONICAL_COLUMNS: tuple[str, ...] = (
    "Transaction_ID",
    "Store_ID",
    "Store_Name",
    "Sale_Date",
    "SKU_Code",
    "Category",
    "Quantity",
    "Unit_Price",
    "Discount",
    "Reported_Sales",
)


def parse_code_list(raw: str | list[str] | None) -> list[str]:
    """Normalize comma/semicolon/whitespace-separated Store_ID or SKU_Code tokens to uppercase list."""
    if not raw:
        return []
    if isinstance(raw, list):
        tokens = [str(x).strip().upper() for x in raw if str(x).strip()]
    else:
        normalized = str(raw).replace(";", ",").replace("\n", ",")
        tokens = [tok.strip().upper() for tok in normalized.split(",") if tok.strip()]
    seen: set[str] = set()
    out: list[str] = []
    for t in tokens:
        if t not in seen:
            seen.add(t)
            out.append(t)
    return out


@dataclass
class CustomWatchlistConfig:
    """User-defined special highlight & materiality triggers (Rule W1)."""

    enabled: bool = False
    severity: str = "HIGHLIGHT"  # HIGHLIGHT, ERROR, or WARNING
    watch_stores: list[str] = field(default_factory=list)
    watch_skus: list[str] = field(default_factory=list)
    max_discount_pct: float = 0.0  # e.g. 0.25 flags Discount / Gross > 25%; 0 = off
    high_value_threshold: float = 0.0  # e.g. 250.0 flags |Reported_Sales| >= $250; 0 = off

    def has_active_conditions(self) -> bool:
        return bool(
            self.enabled
            and (
                self.watch_stores
                or self.watch_skus
                or self.max_discount_pct > 0.0
                or self.high_value_threshold > 0.0
            )
        )


@dataclass
class ValidationConfig:
    """Runtime configuration for consolidation, rule severity policy, and custom watchlists."""

    period_start: date
    period_end: date
    rounding_tolerance: float = 0.01
    price_deviation_pct: float = 0.30
    max_single_line_qty: int = 500
    qty_outlier_multiplier: float = 10.0
    tier4_rolling_weeks: int = 8
    tier4_min_samples: int = 4
    tier4_drop_pct: float = 0.30
    tier4_bottom_pct: float = 10.0
    tier4_cv_threshold: float = 0.35
    tier4_outlier_modified_z: float = 3.5
    tier4_iqr_multiplier: float = 1.5
    tier4_concentration_change_pct: float = 0.10
    tier4_min_peer_samples: int = 8
    enabled_rules: dict[str, bool] = field(
        default_factory=lambda: {rid: True for rid in ALL_RULE_IDS}
    )
    rule_severities: dict[str, str] = field(default_factory=dict)
    watchlist: CustomWatchlistConfig = field(default_factory=CustomWatchlistConfig)
    roster_path: Path | None = None
    rules_json_path: Path | None = None

    def __post_init__(self) -> None:
        merged_sev = dict(DEFAULT_RULE_SEVERITIES)
        for rid, sev in (self.rule_severities or {}).items():
            s_up = str(sev).strip().upper()
            if s_up in RULE_SEVERITY_LEVELS:
                merged_sev[rid] = s_up
        # Synchronize enabled_rules <-> rule_severities cleanly
        for rid in ALL_RULE_IDS:
            if rid in self.enabled_rules and not self.enabled_rules[rid]:
                merged_sev[rid] = "OFF"
            elif merged_sev.get(rid) == "OFF":
                self.enabled_rules[rid] = False
            else:
                self.enabled_rules[rid] = True
        self.rule_severities = merged_sev

    def effective_severity(self, rule_id: str) -> str:
        """Return effective severity ('HIGHLIGHT', 'ERROR', 'WARNING', or 'OFF') for a rule."""
        if not self.enabled_rules.get(rule_id, True):
            return "OFF"
        sev = self.rule_severities.get(rule_id, DEFAULT_RULE_SEVERITIES.get(rule_id, "ERROR")).upper()
        return sev if sev in RULE_SEVERITY_LEVELS else "ERROR"

    def set_rule_severity(self, rule_id: str, severity: str) -> None:
        """Update a rule's severity/escalation level and keep enabled_rules in sync."""
        sev = severity.strip().upper()
        if sev not in RULE_SEVERITY_LEVELS:
            sev = DEFAULT_RULE_SEVERITIES.get(rule_id, "ERROR")
        self.rule_severities[rule_id] = sev
        self.enabled_rules[rule_id] = sev != "OFF"

    def is_enabled(self, rule_id: str) -> bool:
        """Return True if the specified validation rule is active (not OFF)."""
        return self.effective_severity(rule_id) != "OFF"

    @classmethod
    def from_preset(
        cls,
        preset_key: str,
        period_start: date,
        period_end: date,
        roster_path: Path | None = None,
    ) -> ValidationConfig:
        """Construct a ValidationConfig from one of AUDIT_PRESETS."""
        preset = AUDIT_PRESETS.get(preset_key, AUDIT_PRESETS["standard"])
        sevs = dict(preset["rule_severities"])
        enabled = {rid: (sevs.get(rid, "ERROR") != "OFF") for rid in ALL_RULE_IDS}
        return cls(
            period_start=period_start,
            period_end=period_end,
            rounding_tolerance=float(preset["rounding_tolerance"]),
            price_deviation_pct=float(preset["price_deviation_pct"]),
            max_single_line_qty=int(preset["max_single_line_qty"]),
            qty_outlier_multiplier=float(preset["qty_outlier_multiplier"]),
            tier4_rolling_weeks=int(preset["tier4_rolling_weeks"]),
            tier4_min_samples=int(preset["tier4_min_samples"]),
            tier4_drop_pct=float(preset["tier4_drop_pct"]),
            tier4_bottom_pct=float(preset["tier4_bottom_pct"]),
            tier4_cv_threshold=float(preset["tier4_cv_threshold"]),
            tier4_outlier_modified_z=float(preset["tier4_outlier_modified_z"]),
            tier4_iqr_multiplier=float(preset["tier4_iqr_multiplier"]),
            tier4_concentration_change_pct=float(preset["tier4_concentration_change_pct"]),
            tier4_min_peer_samples=int(preset["tier4_min_peer_samples"]),
            enabled_rules=enabled,
            rule_severities=sevs,
            roster_path=roster_path,
        )

    def to_policy_dict(self) -> dict[str, Any]:
        """Serialize rule severities, tolerances, and watchlist conditions to a portable JSON dict."""
        return {
            "rounding_tolerance": self.rounding_tolerance,
            "price_deviation_pct": self.price_deviation_pct,
            "max_single_line_qty": self.max_single_line_qty,
            "qty_outlier_multiplier": self.qty_outlier_multiplier,
            "tier4_rolling_weeks": self.tier4_rolling_weeks,
            "tier4_min_samples": self.tier4_min_samples,
            "tier4_drop_pct": self.tier4_drop_pct,
            "tier4_bottom_pct": self.tier4_bottom_pct,
            "tier4_cv_threshold": self.tier4_cv_threshold,
            "tier4_outlier_modified_z": self.tier4_outlier_modified_z,
            "tier4_iqr_multiplier": self.tier4_iqr_multiplier,
            "tier4_concentration_change_pct": self.tier4_concentration_change_pct,
            "tier4_min_peer_samples": self.tier4_min_peer_samples,
            "rule_severities": dict(self.rule_severities),
            "watchlist": {
                "enabled": self.watchlist.enabled,
                "severity": self.watchlist.severity,
                "watch_stores": list(self.watchlist.watch_stores),
                "watch_skus": list(self.watchlist.watch_skus),
                "max_discount_pct": self.watchlist.max_discount_pct,
                "high_value_threshold": self.watchlist.high_value_threshold,
            },
        }

    def apply_policy_dict(self, data: dict[str, Any]) -> None:
        """Load rule severities, thresholds, and watchlist settings from a saved JSON dict."""
        if "rounding_tolerance" in data:
            self.rounding_tolerance = float(data["rounding_tolerance"])
        if "price_deviation_pct" in data:
            self.price_deviation_pct = float(data["price_deviation_pct"])
        if "max_single_line_qty" in data:
            self.max_single_line_qty = int(data["max_single_line_qty"])
        if "qty_outlier_multiplier" in data:
            self.qty_outlier_multiplier = float(data["qty_outlier_multiplier"])
        for key, cast in (
            ("tier4_rolling_weeks", int),
            ("tier4_min_samples", int),
            ("tier4_drop_pct", float),
            ("tier4_bottom_pct", float),
            ("tier4_cv_threshold", float),
            ("tier4_outlier_modified_z", float),
            ("tier4_iqr_multiplier", float),
            ("tier4_concentration_change_pct", float),
            ("tier4_min_peer_samples", int),
        ):
            if key in data:
                setattr(self, key, cast(data[key]))
        for rid, sev in data.get("rule_severities", {}).items():
            if rid in ALL_RULE_IDS:
                self.set_rule_severity(rid, str(sev))
        wl = data.get("watchlist")
        if isinstance(wl, dict):
            self.watchlist = CustomWatchlistConfig(
                enabled=bool(wl.get("enabled", False)),
                severity=str(wl.get("severity", "HIGHLIGHT")).upper(),
                watch_stores=parse_code_list(wl.get("watch_stores")),
                watch_skus=parse_code_list(wl.get("watch_skus")),
                max_discount_pct=float(wl.get("max_discount_pct", 0.0)),
                high_value_threshold=float(wl.get("high_value_threshold", 0.0)),
            )


@dataclass
class FileManifestEntry:
    """Audit record for an expected store or scanned input file."""

    store_id: str
    store_name: str
    region: str
    source_file: str
    source_sheet: str
    header_row: int | None
    total_rows: int = 0
    passed_rows: int = 0
    highlight_rows: int = 0
    warning_rows: int = 0
    error_rows: int = 0
    ingestion_status: str = "OK"
    notes: str = ""


@dataclass
class FileLevelException:
    """File-level or store-level anomaly (e.g. R1 structural error or R9 missing/empty store)."""

    store_id: str
    store_name: str
    severity: str
    rule_id: str
    source_file: str
    source_sheet: str
    original_row_num: int | str
    diagnostic_message: str
    recommended_action: str


@dataclass
class PipelineResult:
    """Complete output container produced by the consolidation and validation pipeline."""

    master_df: Any  # pandas.DataFrame
    anomalies_df: Any  # pandas.DataFrame
    manifest_df: Any  # pandas.DataFrame
    kpis: dict[str, Any]
    timings: dict[str, float]
    output_files: dict[str, Path]
    analytics: dict[str, Any] = field(default_factory=dict)
