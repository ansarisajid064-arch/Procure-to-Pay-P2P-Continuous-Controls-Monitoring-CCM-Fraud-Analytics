"""
Unit tests: a tiny synthetic dataset where every rule has a known answer.
Run:  python -m pytest -q test_p2p_ccm.py     (or)   python test_p2p_ccm.py
"""
import pandas as pd
from p2p_ccm import (Config, Data, build_findings, audit_approval_limit, audit_duplicates,
                     audit_ghost_coi, audit_split_pos, audit_three_way_match)

def mk() -> Data:
    emp = pd.DataFrame({
        "employee_id": ["E1", "E2"], "full_name": ["Ann Lee", "Bo Chan"], "department": ["Ops", "Ops"],
        "job_title": ["Mgr", "Mgr"], "po_approval_limit_usd": [5000, 5000],
        "bank_account_no": ["ACCT-0001", "ACCT-0002"], "phone_number": ["+91-9810000001", "+91-9810000002"],
        "address": ["1 Main Street, Pune", "2 Main Street, Pune"]})
    ven = pd.DataFrame({
        "vendor_id": ["V1", "V2", "V3"], "vendor_name": ["Alpha", "Bravo", "Gamma"], "category": ["x"] * 3,
        "bank_account_no": ["VB1", "acct 0001", "VB3"],                      # V2 == E1's bank (reformatted)
        "phone_number": ["+91-8000000001", "+91-8000000002", "+91 98100 00002"],  # V3 == E2's phone (reformatted)
        "address": ["10 Park Road", "11 Park Road", "12 Park Road"], "vendor_status": ["Active"] * 3})
    d = pd.to_datetime
    po = pd.DataFrame({
        "po_id": ["P1", "P2", "P3", "P4"], "vendor_id": ["V1", "V1", "V3", "V3"],
        "requestor_emp_id": ["E1", "E1", "E2", "E2"], "approver_emp_id": ["E1", "E1", "E2", "E2"],
        "department": ["Ops"] * 4, "po_date": d(["2026-01-01", "2026-01-02", "2026-02-01", "2026-03-01"]),
        "po_amount_usd": [4900.0, 4950.0, 1000.0, 6000.0], "po_status": ["Approved"] * 4})
    gr = pd.DataFrame({"grn_id": ["G3", "G4"], "po_id": ["P3", "P4"], "vendor_id": ["V3", "V3"],
                       "receipt_date": d(["2026-02-05", "2026-03-05"]), "received_amount_usd": [1000.0, 6000.0],
                       "receipt_status": ["Completed"] * 2})
    inv = pd.DataFrame({
        "invoice_id": ["I1", "I2", "I3", "I4", "I5"], "invoice_number": ["INV-101", "INV-101A", "INV-500", "INV-600", "INV-700"],
        "po_id": ["P3", "P3", "PX", "P4", "P1"], "vendor_id": ["V3", "V3", "V1", "V3", "V1"],
        "invoice_date": d(["2026-02-06", "2026-02-07", "2026-02-08", "2026-03-06", "2026-01-10"]),
        "payment_date": d(["2026-02-10", "2026-02-11", "2026-02-12", "2026-03-10", "2026-01-20"]),
        "invoice_amount_usd": [1000.0, 1000.0, 2000.0, 6000.0, 4900.0], "payment_status": ["Paid"] * 5})
    return Data(emp, ven, po, gr, inv)

def rules(findings) -> set:
    return {f["rule_code"] for f in findings}

def test_three_way_match():
    out, _ = audit_three_way_match(mk(), Config())
    by = {(f["rule_code"], f["invoice_id"]) for f in out}
    assert ("NO_PO", "I3") in by                       # PO 'PX' does not exist
    assert ("NO_GRN", "I5") in by                      # P1 never received
    assert ("OVER_PO", "I2") in by and ("OVER_PO", "I1") not in by   # 2nd invoice on P3 breaches the PO
    assert not any(f["invoice_id"] == "I4" for f in out)             # clean 3-way match

def test_split_pos():
    out, detail = audit_split_pos(mk(), Config())
    assert {f["po_id"] for f in out} == {"P1", "P2"}   # 4,900 + 4,950 within 48h vs 5,000 limit
    assert detail.cluster_total_usd.iloc[0] == 9850.0

def test_duplicates():
    out, _ = audit_duplicates(mk(), Config())
    assert "DUP_EXACT" in rules(out) or "DUP_INVNO_NEAR" in rules(out)   # INV-101 vs INV-101A
    assert all(f["invoice_id"] == "I2" for f in out)                    # later invoice is the duplicate

def test_ghost_coi():
    out, _ = audit_ghost_coi(mk(), Config())
    pairs = {(f["rule_code"], f["vendor_id"], f["employee_id"]) for f in out}
    assert ("COI_BANK", "V2", "E1") in pairs           # formatting differences are normalised away
    assert ("COI_PHONE", "V3", "E2") in pairs

def test_approval_limit():
    out, _, s2 = audit_approval_limit(mk(), Config())
    assert [f["po_id"] for f in out] == ["P4"]         # 6,000 > 5,000 limit
    assert int(s2.self_approved_pos.sum()) == 4

def test_scoring_pipeline():
    D, c = mk(), Config()
    parts = [audit_three_way_match(D, c)[0], audit_split_pos(D, c)[0], audit_duplicates(D, c)[0],
             audit_ghost_coi(D, c)[0], audit_approval_limit(D, c)[0]]
    df = build_findings(parts)
    assert df.finding_id.is_unique and (df.risk_points > 0).all()

if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_") and callable(fn) and fn.__module__ == "__main__":
            fn(); print("PASS", name)
