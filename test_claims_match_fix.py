"""Regression tests for the Claims Register false-match fix.
Run from the GIMS folder:  python -m pytest test_claims_match_fix.py -q   (or: python test_claims_match_fix.py)"""
import pandas as pd
import claims_register_processor as crp

REG = pd.DataFrame([
    # 2026 policy of ANOTHER insured that shares serial 00417 with the 2025 Kamal claim below
    ("IGI GENERAL INSURANCE LIMITED",     "2026/06/FSDVMCOT00417", "2026/06/FSDVMCOT00417", "Yes", 60, "KB ENTERPRISES"),
    ("Security General Insurance Fsd Br.", "2026/06/FSDVMCOT00417", "2026/06/FSDVMCOT00417", "No",  40, "KB ENTERPRISES"),
    # normal policy, stored without the vehicle suffix
    ("IGI GENERAL INSURANCE LIMITED",     "2026/07/FSDVPCOP00339", "2026/07/FSDVPCOP00339", "Yes", 60, "KB ENTERPRISES"),
    ("Security General Insurance Fsd Br.", "2026/07/FSDVPCOP00339", "2026/07/FSDVPCOP00339", "No",  40, "KB ENTERPRISES"),
], columns=["Ins", "Base", "Doc", "Leader", "Share", "Insured"])

def _match(ref, insured):
    idx = crp._build_policy_index(REG, "Base", "Doc")
    return crp.match_one_claim(
        ref, REG, "Ins", "Base", "Doc", "Leader", "Share", idx,
        siblings_index=crp._build_siblings_index(REG, "Base"),
        claim_insured=insured, insured_col="Insured")

def test_old_year_other_insured_is_not_matched():
    # the real bug: 2025 policy of KAMAL must NOT inherit KB ENTERPRISES' Security share
    assert _match("2025/08/FSDVPCOP00417-1", "KAMAL LIMITED")["status"] == "Not Matched"

def test_exact_reference_with_vehicle_suffix_still_matches():
    r = _match("2026/07/FSDVPCOP00339-1", "KB ENTERPRISES")
    assert r["status"] == "Matched" and r["coinsurers"][0]["share_pct"] == 40

def test_fuzzy_match_same_period_same_insured_still_allowed():
    # reference differs slightly (class letters) but period + insured agree -> genuine fuzzy match
    assert _match("2026/07/FSDVMCOP00339", "KB ENTERPRISES")["status"] == "Matched"

def test_same_serial_same_month_different_insured_rejected():
    assert _match("2026/06/FSDVPCOP00417", "SOME OTHER COMPANY LTD")["status"] == "Not Matched"

import numpy as np

def test_blank_claim_insured_does_not_block_fuzzy_match():
    # an empty Insured cell arrives as NaN - it must NOT be treated as the word "NAN"
    assert _match("2026/07/FSDVMCOP00339", np.nan)["status"] == "Matched"

def test_blank_register_insured_does_not_block_fuzzy_match():
    reg = REG.copy(); reg["Insured"] = np.nan
    idx = crp._build_policy_index(reg, "Base", "Doc")
    r = crp.match_one_claim("2026/07/FSDVMCOP00339", reg, "Ins", "Base", "Doc", "Leader", "Share", idx,
                            siblings_index=crp._build_siblings_index(reg, "Base"),
                            claim_insured="KB ENTERPRISES", insured_col="Insured")
    assert r["status"] == "Matched"

def test_exact_reference_matches_even_if_insured_spelled_differently():
    assert _match("2026/06/FSDVMCOT00417", "KAMAL LIMITED")["status"] == "Matched"

def test_match_claims_end_to_end_autodetects_insured_columns():
    claims = pd.DataFrame({
        "Policy/PMD #": ["2026/07/FSDVPCOP00339-1", "2025/08/FSDVPCOP00417-1", "2026/07/FSDVMCOP00339"],
        "Insured": ["KB ENTERPRISES", "KAMAL LIMITED", "KB ENTERPRISES"],
        "Claim Paid": [1000.0, 2000.0, 500.0],
        "Claim O/S": [0.0, 0.0, 0.0],
    })
    reg = REG.rename(columns={"Ins": "Ins", "Base": "Base Doc No", "Doc": "Document No"})
    m, u = crp.match_claims(claims, "Policy/PMD #", reg, "Ins", "Base Doc No", "Document No", "Leader", "Share",
                            claim_paid_col="Claim Paid", claim_os_col="Claim O/S")
    assert sorted(m["Policy/PMD #"]) == ["2026/07/FSDVMCOP00339", "2026/07/FSDVPCOP00339-1"]
    assert list(m["Coinsurer Share of Claim Paid"].sort_values()) == [200.0, 400.0]
    assert len(u) == 1 and u.iloc[0]["Policy/PMD #"] == "2025/08/FSDVPCOP00417-1"
    assert u.iloc[0]["Reason"] == crp.REASON_FUZZY_REJECTED

if __name__ == "__main__":
    for n, f in list(globals().items()):
        if n.startswith("test_"):
            f(); print("PASS", n)
