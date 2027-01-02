"""Unit tests for Module B: 9-Rule Anomaly Detection, Custom Escalation, Watchlist (W1) & Non-Destructive Guarantee."""

from __future__ import annotations

from datetime import date
from typing import Any

import pandas as pd

from src.models import FileLevelException, FileManifestEntry, ValidationConfig
from src.validator import validate_consolidated_data


def _make_row(**overrides: Any) -> dict[str, Any]:
    base = {
        "Transaction_ID": "TXN-001",
        "Store_ID": "S001",
        "Store_Name": "Orchard Ion",
        "Sale_Date": "2026-11-24",
        "SKU_Code": "SKU-100",
        "Category": "Beverages",
        "Quantity": 2,
        "Unit_Price": 10.00,
        "Discount": 0.00,
        "Reported_Sales": 20.00,
        "Remarks": None,
        "Source_File": "S001_Orchard.xlsx",
        "Source_Sheet": "Sales",
        "Original_Row_Num": 2,
    }
    base.update(overrides)
    return base


def _cfg(**kwargs: Any) -> ValidationConfig:
    cfg = ValidationConfig(period_start=date(2026, 11, 23), period_end=date(2026, 11, 29), **kwargs)
    return cfg


def test_r2_r3_r4_r5_and_non_destructive_preservation() -> None:
    rows = [
        _make_row(Transaction_ID="TXN-OK", Original_Row_Num=2),
        _make_row(Transaction_ID="TXN-OK", Original_Row_Num=3),  # R3 intra-store duplicate
        _make_row(Transaction_ID="TXN-OK", Store_ID="S002", Source_File="S002.xlsx", Original_Row_Num=8),  # R3 cross-store
        _make_row(Transaction_ID="TXN-MATH", Quantity=3, Unit_Price=100.0, Reported_Sales=250.0, Original_Row_Num=4),  # R4
        _make_row(Transaction_ID="TXN-BADDATE", Sale_Date="2026-02-30", Original_Row_Num=5),  # R5 invalid date
        _make_row(Transaction_ID="TXN-OLD", Sale_Date="2026-11-01", Original_Row_Num=6),  # R5 out-of-period
        _make_row(Transaction_ID=None, Reported_Sales=None, Original_Row_Num=7),  # R2 critical null
    ]
    raw_df = pd.DataFrame(rows)
    manifests = [
        FileManifestEntry("S001", "Orchard Ion", "Central", "S001_Orchard.xlsx", "Sales", 1, total_rows=6),
        FileManifestEntry("S002", "MBS", "Central", "S002.xlsx", "Sales", 1, total_rows=1),
    ]
    cfg = _cfg()
    cfg.set_rule_severity("R9", "OFF")

    master_df, anom_df, _ = validate_consolidated_data(raw_df, manifests, [], {}, cfg)

    # First TXN-OK stays PASS; the two duplicates trigger R3
    s001_r2 = master_df[(master_df["Source_File"] == "S001_Orchard.xlsx") & (master_df["Original_Row_Num"] == 2)].iloc[0]
    assert s001_r2["Validation_Status"] == "PASS"

    dup_intra = master_df[(master_df["Source_File"] == "S001_Orchard.xlsx") & (master_df["Original_Row_Num"] == 3)].iloc[0]
    assert "R3" in dup_intra["Triggered_Rules"]
    assert "S001_Orchard.xlsx Row 2" in dup_intra["Diagnostic_Message"]

    dup_cross = master_df[master_df["Source_File"] == "S002.xlsx"].iloc[0]
    assert "R3" in dup_cross["Triggered_Rules"]

    # R4 preserves raw 250.00 without modifying it to 300.00 and computes exact $50.00 Impact_Amount
    r4_row = master_df[master_df["Transaction_ID"] == "TXN-MATH"].iloc[0]
    assert float(r4_row["Reported_Sales"]) == 250.00
    assert "R4" in r4_row["Triggered_Rules"]
    assert "-$50.00" in r4_row["Diagnostic_Message"]

    r4_anom = anom_df[anom_df["Transaction_ID"] == "TXN-MATH"].iloc[0]
    assert float(r4_anom["Impact_Amount"]) == 50.00
    assert r4_anom["Review_Status"] == "Pending Review"

    # R5 preserves raw "2026-02-30"
    r5_inv = master_df[master_df["Transaction_ID"] == "TXN-BADDATE"].iloc[0]
    assert r5_inv["Sale_Date"] == "2026-02-30"
    assert "R5" in r5_inv["Triggered_Rules"]

    r5_old = master_df[master_df["Transaction_ID"] == "TXN-OLD"].iloc[0]
    assert "R5" in r5_old["Triggered_Rules"]

    r2_row = master_df[master_df["Original_Row_Num"] == 7].iloc[0]
    assert "R2" in r2_row["Triggered_Rules"]
    assert len(anom_df) == 6


def test_r6_return_exemption_and_r7_r8_statistical_rules() -> None:
    rows = [
        _make_row(Transaction_ID=f"TXN-B{i}", Quantity=2, Unit_Price=10.00, Reported_Sales=20.00, Original_Row_Num=i + 1)
        for i in range(1, 7)
    ]
    rows.extend([
        _make_row(Transaction_ID="TXN-RET1", Quantity=-1, Unit_Price=10.00, Reported_Sales=-10.00, Remarks="Customer Refund", Original_Row_Num=20),
        _make_row(Transaction_ID="TXN-NEG", Quantity=-2, Unit_Price=10.00, Reported_Sales=-20.00, Remarks=None, Original_Row_Num=21),
        _make_row(Transaction_ID="TXN-FREE", Quantity=1, Unit_Price=0.00, Reported_Sales=0.00, Original_Row_Num=22),
        _make_row(Transaction_ID="TXN-SHIFT", Quantity=1, Unit_Price=100.00, Reported_Sales=100.00, Original_Row_Num=23),
        _make_row(Transaction_ID="TXN-QTY", Quantity=750, Unit_Price=10.00, Reported_Sales=7500.00, Original_Row_Num=24),
    ])

    raw_df = pd.DataFrame(rows)
    manifests = [FileManifestEntry("S001", "Orchard Ion", "Central", "S001_Orchard.xlsx", "Sales", 1, total_rows=len(rows))]
    cfg = _cfg()
    cfg.set_rule_severity("R9", "OFF")

    master_df, _, _ = validate_consolidated_data(raw_df, manifests, [], {}, cfg)
    by_txn = master_df.set_index("Transaction_ID")

    assert by_txn.loc["TXN-RET1", "Validation_Status"] == "PASS"
    assert "R6" in by_txn.loc["TXN-NEG", "Triggered_Rules"]
    assert "R6" in by_txn.loc["TXN-FREE", "Triggered_Rules"]
    assert "R7" in by_txn.loc["TXN-SHIFT", "Triggered_Rules"]
    assert "R8" in by_txn.loc["TXN-QTY", "Triggered_Rules"]


def test_r9_missing_and_empty_stores_plus_r1_propagation() -> None:
    raw_df = pd.DataFrame([_make_row(Transaction_ID="TXN-1")])
    manifests = [
        FileManifestEntry("S001", "Orchard Ion", "Central", "S001.xlsx", "Sales", 1, total_rows=1),
        FileManifestEntry("S002", "MBS", "Central", "S002_Empty.xlsx", "Sales", 1, total_rows=0, ingestion_status="EMPTY_FILE_R9"),
    ]
    r1_exc = [
        FileLevelException("S003", "Bugis", "ERROR", "R1", "S003_Bad.xlsx", "Sales", 1, "[R1] Missing Quantity", "Fix headers")
    ]
    roster = {
        "S001": {"Store_ID": "S001", "Store_Name": "Orchard Ion", "Region": "Central"},
        "S002": {"Store_ID": "S002", "Store_Name": "MBS", "Region": "Central"},
        "S003": {"Store_ID": "S003", "Store_Name": "Bugis", "Region": "Central"},
        "S004": {"Store_ID": "S004", "Store_Name": "VivoCity", "Region": "Central"},
    }

    _, anom_df, man_df = validate_consolidated_data(raw_df, manifests, r1_exc, roster, _cfg())

    rules_flagged = set(anom_df["Triggered_Rules"].tolist())
    assert "R1" in rules_flagged
    assert "R9" in rules_flagged
    s004_man = man_df[man_df["Store_ID"] == "S004"].iloc[0]
    assert s004_man["Ingestion_Status"] == "MISSING_SUBMISSION_R9"


def test_custom_rule_escalation_highlight_off_and_policy_json_roundtrip() -> None:
    rows = [
        _make_row(Transaction_ID="TXN-CLEAN", Original_Row_Num=2),
        _make_row(Transaction_ID="TXN-NEG", Quantity=-1, Unit_Price=15.0, Reported_Sales=-15.0, Remarks=None, Original_Row_Num=3),  # R6
        _make_row(Transaction_ID="TXN-MATH", Quantity=2, Unit_Price=20.0, Reported_Sales=30.0, Original_Row_Num=4),  # R4
        _make_row(Transaction_ID="TXN-BULK", Quantity=900, Unit_Price=10.0, Reported_Sales=9000.0, Original_Row_Num=5),  # R8
    ]
    raw_df = pd.DataFrame(rows)
    manifests = [FileManifestEntry("S001", "Orchard Ion", "Central", "S001_Orchard.xlsx", "Sales", 1, total_rows=len(rows))]

    cfg = _cfg()
    cfg.set_rule_severity("R9", "OFF")
    cfg.set_rule_severity("R6", "HIGHLIGHT")  # Escalate normally-WARNING R6 to top-tier HIGHLIGHT
    cfg.set_rule_severity("R4", "WARNING")    # Downgrade normally-ERROR R4 to WARNING
    cfg.set_rule_severity("R8", "OFF")        # Mute R8 completely

    # Verify JSON policy serialization round-trip preserves every setting
    policy_payload = cfg.to_policy_dict()
    restored = _cfg()
    restored.apply_policy_dict(policy_payload)
    assert restored.effective_severity("R6") == "HIGHLIGHT"
    assert restored.effective_severity("R4") == "WARNING"
    assert restored.effective_severity("R8") == "OFF"

    master_df, anom_df, man_df = validate_consolidated_data(raw_df, manifests, [], {}, restored)
    by_txn = master_df.set_index("Transaction_ID")

    assert by_txn.loc["TXN-NEG", "Validation_Status"] == "HIGHLIGHT"
    assert by_txn.loc["TXN-MATH", "Validation_Status"] == "WARNING"
    assert by_txn.loc["TXN-BULK", "Validation_Status"] == "PASS"
    # HIGHLIGHT sorts above WARNING in Actionable_Anomalies and records in manifest
    assert anom_df.iloc[0]["Severity"] == "HIGHLIGHT"
    assert int(man_df.iloc[0]["Flagged_Rows"]) == 2
    assert "1 Highlighted" in str(man_df.iloc[0]["Notes"])


def test_w1_custom_watchlist_stores_skus_discount_and_high_value() -> None:
    rows = [
        _make_row(Transaction_ID="TXN-NORM", Store_ID="S001", SKU_Code="SKU-100", Quantity=1, Unit_Price=20.0, Discount=0.0, Reported_Sales=20.0, Original_Row_Num=2),
        _make_row(Transaction_ID="TXN-STORE", Store_ID="S009", SKU_Code="SKU-100", Quantity=1, Unit_Price=20.0, Discount=0.0, Reported_Sales=20.0, Original_Row_Num=3),
        _make_row(Transaction_ID="TXN-SKU", Store_ID="S001", SKU_Code="SKU-VIP", Quantity=1, Unit_Price=50.0, Discount=0.0, Reported_Sales=50.0, Original_Row_Num=4),
        _make_row(Transaction_ID="TXN-DISC", Store_ID="S001", SKU_Code="SKU-100", Quantity=1, Unit_Price=100.0, Discount=40.0, Reported_Sales=60.0, Original_Row_Num=5),
        _make_row(Transaction_ID="TXN-HVAL", Store_ID="S001", SKU_Code="SKU-100", Quantity=50, Unit_Price=60.0, Discount=0.0, Reported_Sales=3000.0, Original_Row_Num=6),
    ]
    raw_df = pd.DataFrame(rows)
    manifests = [
        FileManifestEntry("S001", "Orchard Ion", "Central", "S001.xlsx", "Sales", 1, total_rows=4),
        FileManifestEntry("S009", "Great World", "Central", "S009.xlsx", "Sales", 1, total_rows=1),
    ]
    cfg = _cfg()
    cfg.set_rule_severity("R9", "OFF")
    cfg.set_rule_severity("R7", "OFF")
    cfg.set_rule_severity("R8", "OFF")
    cfg.watchlist.enabled = True
    cfg.watchlist.severity = "HIGHLIGHT"
    cfg.watchlist.watch_stores = ["S009"]
    cfg.watchlist.watch_skus = ["SKU-VIP"]
    cfg.watchlist.max_discount_pct = 0.25
    cfg.watchlist.high_value_threshold = 2500.0

    master_df, anom_df, _ = validate_consolidated_data(raw_df, manifests, [], {}, cfg)
    by_txn = master_df.set_index("Transaction_ID")

    assert by_txn.loc["TXN-NORM", "Validation_Status"] == "PASS"
    for tid in ("TXN-STORE", "TXN-SKU", "TXN-DISC", "TXN-HVAL"):
        assert by_txn.loc[tid, "Validation_Status"] == "HIGHLIGHT"
        assert "W1" in by_txn.loc[tid, "Triggered_Rules"]

    # Zero Silent Modification: raw figures on high-discount and high-value rows remain untouched
    assert float(by_txn.loc["TXN-DISC", "Reported_Sales"]) == 60.0
    assert float(by_txn.loc["TXN-HVAL", "Reported_Sales"]) == 3000.0
    assert len(anom_df) == 4
