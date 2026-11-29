#!/usr/bin/env python3
"""
P2P Continuous Controls Monitoring (CCM) & Fraud Analytics
==========================================================
Runs automated audit tests over five procure-to-pay tables and produces an
exception report (Excel + CSV).

  T1  Three-way match failures      (invoice vs PO vs goods receipt)
  T2  Split POs / threshold avoidance
  T3  Duplicate payments            (exact + near-duplicate invoice numbers)
  T4  Ghost vendors / conflict of interest (vendor vs employee master)
  S1  PO above approver's limit            (supplementary)
  S2  Self-approved POs (SoD)              (supplementary, dataset-level)

Usage:
    python p2p_ccm.py --data-dir data --out-dir output
    python p2p_ccm.py --tolerance 0.05 --split-band 0.85

Requires: pandas, openpyxl; optional: rapidfuzz (falls back to difflib).
Exceptions are indicators that need investigation, not findings of fraud.
"""
from __future__ import annotations

import argparse
import re
import sqlite3
from collections import Counter
from dataclasses import dataclass, asdict
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:  # fast fuzzy matching if available
    from rapidfuzz import fuzz

    def similarity(a: str, b: str) -> float:
        return float(fuzz.ratio(a, b))
except ImportError:  # pragma: no cover
    def similarity(a: str, b: str) -> float:
        return SequenceMatcher(None, a, b).ratio() * 100


# --------------------------------------------------------------------------
# 1. CONFIGURATION  (every threshold lives here - nothing is buried in tests)
# --------------------------------------------------------------------------
@dataclass
class Config:
    match_tolerance_pct: float = 0.02   # invoice may exceed PO / GRN by this %
    split_band: float = 0.90            # "just below" limit = 90%..100% of limit
    split_window_days: int = 2          # POs to same vendor within N days (48h)
    dup_amount_window_days: int = 7     # same vendor+amount paid within N days
    invno_fuzzy_cutoff: float = 92.0    # invoice-number similarity (0-100)
    addr_fuzzy_cutoff: float = 90.0     # address similarity (0-100)
    near_amount_pct: float = 0.01       # "same amount" for fuzzy dup evidence
    escalate_excess_pct: float = 0.40   # OVER_PO / OVER_GRN become High above this excess
    common_amount_share: float = 0.05   # amounts in >5% of invoices are "standard prices":
                                        # ignored by DUP_AMT_7D (too many coincidences)
    vendor_repeat_points: int = 2       # vendor score: each repeat finding of a rule already hit...
    vendor_repeat_cap: int = 20         # ...adds this many points, capped here per vendor


# Rule catalogue: rule_code -> (test_id, default severity, risk points, meaning)
RULES = {
    "NO_PO":                 ("T1", "High",   30, "Invoice references a PO that is missing from the PO master"),
    "NO_GRN":                ("T1", "High",   25, "Invoice for a PO with no goods receipt recorded"),
    "OVER_PO":               ("T1", "Medium", 20, "Cumulative invoiced amount exceeds PO amount beyond tolerance"),
    "OVER_GRN":              ("T1", "Medium", 15, "Cumulative invoiced amount exceeds goods received beyond tolerance"),
    "PAID_BEFORE_GRN":       ("T1", "Medium", 10, "Payment made before the first goods receipt"),
    "VENDOR_MISMATCH":       ("T1", "High",   30, "Invoice vendor differs from the PO vendor"),
    "PO_NOT_APPROVED":       ("T1", "High",   25, "Invoice against a PO that is not in Approved status"),
    "SPLIT_PO":              ("T2", "High",   30, "Multiple POs to one vendor within the window, each just under an approval limit"),
    "DUP_EXACT":             ("T3", "High",   40, "Same vendor, amount and payment date on two invoices"),
    "DUP_INVNO_NEAR":        ("T3", "High",   30, "Near-identical invoice numbers for the same vendor"),
    "DUP_AMT_7D":            ("T3", "Low",     5, "Same vendor and amount paid within the window under different numbers"),
    "COI_BANK":              ("T4", "High",   60, "Vendor bank account equals an employee bank account"),
    "COI_PHONE":             ("T4", "Medium", 25, "Vendor phone number equals an employee phone number"),
    "COI_ADDRESS":           ("T4", "Medium", 25, "Vendor address equals an employee address"),
    "COI_ADDRESS_NEAR":      ("T4", "Low",    10, "Vendor address is a close fuzzy match to an employee address"),
    "VENDOR_SHARED_BANK":    ("T4", "High",   50, "Two vendors share a bank account"),
    "VENDOR_SHARED_PHONE":   ("T4", "Medium", 15, "Two vendors share a phone number"),
    "VENDOR_SHARED_ADDR":    ("T4", "Medium", 15, "Two vendors share an address"),
    "INACTIVE_VENDOR_PAID":  ("T4", "High",   30, "Invoice for a vendor flagged Inactive"),
    "APPROVAL_LIMIT_BREACH": ("S1", "Medium", 10, "PO value above the approver's personal limit"),
}
TEST_NAMES = {
    "T1": "Three-Way Match Failures",
    "T2": "Split POs (Threshold Avoidance)",
    "T3": "Duplicate Payments",
    "T4": "Ghost Vendors / Conflict of Interest",
    "S1": "Approval Limit Breaches",
}
TIER_THRESHOLDS = {"Critical": 85, "High": 55, "Medium": 30}  # vendor risk points


# --------------------------------------------------------------------------
# 2. LOAD & VALIDATE
# --------------------------------------------------------------------------
@dataclass
class Data:
    emp: pd.DataFrame
    ven: pd.DataFrame
    po: pd.DataFrame
    gr: pd.DataFrame
    inv: pd.DataFrame

    @property
    def vname(self) -> dict:
        return dict(zip(self.ven.vendor_id, self.ven.vendor_name))

    @property
    def ename(self) -> dict:
        return dict(zip(self.emp.employee_id, self.emp.full_name))


def load_data(data_dir: Path) -> Data:
    def rd(name, dates=()):
        df = pd.read_csv(data_dir / name, parse_dates=list(dates))
        for c in df.columns:
            if df[c].dtype == object or str(df[c].dtype).startswith("str"):
                df[c] = df[c].astype(str).str.strip()
        return df

    return Data(
        emp=rd("employees.csv"),
        ven=rd("vendors.csv"),
        po=rd("purchase_orders.csv", ["po_date"]),
        gr=rd("goods_receipts.csv", ["receipt_date"]),
        inv=rd("invoices.csv", ["invoice_date", "payment_date"]),
    )


def data_quality(D: Data) -> tuple[list[tuple], list[tuple]]:
    """Return (record_counts, integrity_checks) as lists of tuples."""
    counts = [
        ("Employees", len(D.emp)), ("Vendors", len(D.ven)),
        ("Purchase orders", len(D.po)), ("Goods receipts", len(D.gr)),
        ("Invoices", len(D.inv)),
        ("Paid invoices", int((D.inv.payment_status == "Paid").sum())),
        ("Pending invoices", int((D.inv.payment_status == "Pending").sum())),
        ("Paid invoice value (USD)", float(D.inv.loc[D.inv.payment_status == "Paid", "invoice_amount_usd"].sum())),
        ("PO value (USD)", float(D.po.po_amount_usd.sum())),
    ]
    inv_per_po = D.inv.groupby("po_id").size()
    self_appr = int((D.po.requestor_emp_id == D.po.approver_emp_id).sum())
    checks = [
        ("Null values across all tables", int(sum(df.isna().sum().sum() for df in (D.emp, D.ven, D.po, D.gr, D.inv))), "Should be 0"),
        ("Duplicate primary keys", int(D.inv.invoice_id.duplicated().sum() + D.po.po_id.duplicated().sum()
                                       + D.gr.grn_id.duplicated().sum() + D.ven.vendor_id.duplicated().sum()
                                       + D.emp.employee_id.duplicated().sum()), "Should be 0"),
        ("Invoices whose PO is not in PO master", int((~D.inv.po_id.isin(D.po.po_id)).sum()), "Orphan invoices - see T1 NO_PO"),
        ("Invoices whose vendor is not in vendor master", int((~D.inv.vendor_id.isin(D.ven.vendor_id)).sum()), "Should be 0"),
        ("POs whose vendor is not in vendor master", int((~D.po.vendor_id.isin(D.ven.vendor_id)).sum()), "Should be 0"),
        ("POs whose approver is not in employee master", int((~D.po.approver_emp_id.isin(D.emp.employee_id)).sum()), "Should be 0"),
        ("Goods receipts whose PO is not in PO master", int((~D.gr.po_id.isin(D.po.po_id)).sum()), "Should be 0"),
        ("POs with more than one invoice", int((inv_per_po[inv_per_po.index.isin(D.po.po_id)] > 1).sum()), "Possible double billing - see T1/T3"),
        ("POs approved by their own requestor", self_appr, f"{self_appr / max(len(D.po), 1):.0%} of POs - segregation-of-duties issue (S2); may be a data-generation artefact"),
        ("Vendors with no purchase orders", int((~D.ven.vendor_id.isin(D.po.vendor_id)).sum()), "Dormant vendors - review if Inactive"),
    ]
    return counts, checks


# --------------------------------------------------------------------------
# 3. HELPERS
# --------------------------------------------------------------------------
def f(row: dict, **kw) -> dict:
    """Build a finding row with rule metadata filled in."""
    rule = row["rule_code"]
    test_id, sev, _, _ = RULES[rule]
    base = dict(test_id=test_id, test_name=TEST_NAMES[test_id], severity=sev,
                po_id="", invoice_id="", employee_id="", payment_status="", amount_usd=0.0)
    base.update(row)
    base.update(kw)
    return base


def norm_invno(s: str) -> str:
    """'INV-101A' / 'inv 101' / 'INV-101-DUP' -> 'INV101'."""
    s = re.sub(r"[^A-Z0-9]", "", s.upper())
    return re.sub(r"(?<=\d)[A-Z]+$", "", s)


def norm_acct(s: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", s.upper())


def norm_phone(s: str) -> str:
    return re.sub(r"\D", "", s)[-10:]


def norm_addr(s: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]", " ", s.lower())).strip()


def d(x):
    return "" if pd.isna(x) else pd.Timestamp(x).strftime("%Y-%m-%d")


# --------------------------------------------------------------------------
# 4. AUDIT TESTS
# --------------------------------------------------------------------------
def audit_three_way_match(D: Data, cfg: Config):
    """T1: invoice vs PO vs goods receipt. Tests Paid AND Pending invoices
    (pending ones can still be blocked - the preventive use of CCM)."""
    tol = cfg.match_tolerance_pct
    grn = D.gr.groupby("po_id").agg(grn_total=("received_amount_usd", "sum"),
                                    first_receipt=("receipt_date", "min"))
    inv = D.inv.copy()
    inv["po_id"] = inv.po_id.fillna("")
    inv = inv.sort_values(["po_id", "invoice_date", "payment_date", "invoice_id"])
    inv["run_total"] = inv.groupby("po_id").invoice_amount_usd.cumsum()
    m = inv.merge(D.po[["po_id", "vendor_id", "po_amount_usd", "po_status"]]
                  .rename(columns={"vendor_id": "po_vendor"}), on="po_id", how="left")
    m = m.merge(grn, left_on="po_id", right_index=True, how="left")

    out, vn = [], D.vname
    detail_rows = []
    for r in m.itertuples(index=False):
        has_po, has_grn = pd.notna(r.po_amount_usd), pd.notna(r.grn_total)
        fails = []   # (rule, amount, severity override, text)
        if not has_po:
            fails.append(("NO_PO", r.invoice_amount_usd, None,
                          f"Invoice {r.invoice_number} cites {r.po_id}, which is not in the PO master "
                          f"(${r.invoice_amount_usd:,.2f}, {r.payment_status.lower()})."))
        else:
            if not has_grn:
                fails.append(("NO_GRN", r.invoice_amount_usd, None,
                              f"{r.po_id} (${r.po_amount_usd:,.2f}) has no goods receipt; invoice "
                              f"${r.invoice_amount_usd:,.2f} is {r.payment_status.lower()}."))
            if r.run_total > r.po_amount_usd * (1 + tol):
                ex = min(r.invoice_amount_usd, r.run_total - r.po_amount_usd)
                sev = "High" if ex / r.po_amount_usd >= cfg.escalate_excess_pct else None
                fails.append(("OVER_PO", ex, sev,
                              f"Cumulative invoiced ${r.run_total:,.2f} exceeds PO ${r.po_amount_usd:,.2f} "
                              f"by ${ex:,.2f} ({ex / r.po_amount_usd:.1%}); tolerance {tol:.0%}."))
            if r.vendor_id != r.po_vendor:
                fails.append(("VENDOR_MISMATCH", r.invoice_amount_usd, None,
                              f"Invoice vendor {r.vendor_id} differs from PO vendor {r.po_vendor}."))
            if r.po_status != "Approved":
                fails.append(("PO_NOT_APPROVED", r.invoice_amount_usd, None,
                              f"PO status is '{r.po_status}'."))
        if has_grn:
            if r.run_total > r.grn_total * (1 + tol):
                ex = min(r.invoice_amount_usd, r.run_total - r.grn_total)
                sev = "High" if ex / r.grn_total >= cfg.escalate_excess_pct else None
                fails.append(("OVER_GRN", ex, sev,
                              f"Cumulative invoiced ${r.run_total:,.2f} exceeds goods received "
                              f"${r.grn_total:,.2f} by ${ex:,.2f} ({ex / r.grn_total:.1%})."))
            if r.payment_status == "Paid" and pd.notna(r.payment_date) and r.payment_date < r.first_receipt:
                fails.append(("PAID_BEFORE_GRN", r.invoice_amount_usd, None,
                              f"Paid {d(r.payment_date)} before first receipt {d(r.first_receipt)}."))
        if not fails:
            continue
        for rule, amt, sev, text in fails:
            kw = dict(rule_code=rule, vendor_id=r.vendor_id, vendor_name=vn.get(r.vendor_id, ""),
                      po_id=r.po_id, invoice_id=r.invoice_id, payment_status=r.payment_status,
                      amount_usd=round(float(amt), 2), detail=text)
            if sev:
                kw["severity"] = sev
            out.append(f(kw))
        detail_rows.append({
            "invoice_id": r.invoice_id, "invoice_number": r.invoice_number, "po_id": r.po_id,
            "vendor_id": r.vendor_id, "vendor_name": vn.get(r.vendor_id, ""),
            "invoice_date": r.invoice_date, "payment_date": r.payment_date,
            "payment_status": r.payment_status, "invoice_amount_usd": r.invoice_amount_usd,
            "po_amount_usd": r.po_amount_usd if has_po else None,
            "grn_total_usd": r.grn_total if has_grn else None,
            "cumulative_invoiced_usd": r.run_total,
            "failed_rules": ", ".join(x[0] for x in fails),
            "recommended_action": "BLOCK PAYMENT - hold until matched" if r.payment_status == "Pending"
                                  else "Investigate / consider recovery",
        })
    detail = pd.DataFrame(detail_rows).sort_values(["payment_status", "invoice_amount_usd"],
                                                    ascending=[False, False]).reset_index(drop=True) \
        if detail_rows else pd.DataFrame()
    return out, detail


def audit_split_pos(D: Data, cfg: Config):
    """T2: POs to the same vendor within N days, each just under an approval tier,
    whose combined value exceeds that tier. Tiers = distinct approval limits."""
    tiers = sorted(D.emp.po_approval_limit_usd.unique())
    out, rows, cid = [], [], 0
    vn = D.vname
    for T in tiers:
        c = D.po[(D.po.po_amount_usd >= cfg.split_band * T) & (D.po.po_amount_usd < T)] \
            .sort_values(["vendor_id", "po_date", "po_id"]).reset_index(drop=True)
        parent = list(range(len(c)))

        def find(x):
            while parent[x] != x:
                parent[x] = parent[parent[x]]
                x = parent[x]
            return x

        for _, g in c.groupby("vendor_id"):
            idx = g.index.tolist()
            for a in range(len(idx)):
                for b in range(a + 1, len(idx)):
                    if abs((c.po_date[idx[b]] - c.po_date[idx[a]]).days) <= cfg.split_window_days:
                        parent[find(idx[a])] = find(idx[b])
        c["grp"] = [find(i) for i in range(len(c))]
        for (vendor, _), g in c.groupby(["vendor_id", "grp"]):
            total = g.po_amount_usd.sum()
            if len(g) < 2 or total <= T:
                continue
            cid += 1
            cluster = f"SPL-{cid:03d}"
            span = (g.po_date.max() - g.po_date.min()).days
            for r in g.itertuples(index=False):
                text = (f"{cluster}: {len(g)} POs to {vendor} {'on the same day' if span == 0 else f'over {span} day(s)'}, total ${total:,.2f} "
                        f"vs ${T:,.0f} limit; this PO ${r.po_amount_usd:,.2f} = {r.po_amount_usd / T:.1%} of limit.")
                out.append(f(dict(rule_code="SPLIT_PO", vendor_id=vendor, vendor_name=vn.get(vendor, ""),
                                  po_id=r.po_id, employee_id=r.approver_emp_id,
                                  amount_usd=round(float(r.po_amount_usd), 2), detail=text)))
                rows.append({
                    "cluster_id": cluster, "limit_tier_usd": T, "vendor_id": vendor,
                    "vendor_name": vn.get(vendor, ""), "po_id": r.po_id, "po_date": r.po_date,
                    "po_amount_usd": r.po_amount_usd, "pct_of_limit": r.po_amount_usd / T,
                    "requestor_emp_id": r.requestor_emp_id, "approver_emp_id": r.approver_emp_id,
                    "cluster_po_count": len(g), "cluster_total_usd": total,
                    "cluster_exceeds_limit_by_usd": total - T, "span_days": span,
                })
    detail = pd.DataFrame(rows)
    return out, detail


def audit_duplicates(D: Data, cfg: Config):
    """T3: pairs of invoices from the same vendor that look like the same bill."""
    inv = D.inv.copy()
    inv["norm"] = inv.invoice_number.map(norm_invno)
    inv["raw"] = inv.invoice_number.map(lambda s: re.sub(r"[^A-Z0-9]", "", s.upper()))
    inv = inv.sort_values(["invoice_date", "payment_date", "invoice_id"])
    vn, out, rows, n = D.vname, [], [], 0
    near = cfg.near_amount_pct
    amt_share = inv.invoice_amount_usd.round(2).value_counts(normalize=True)
    for vendor, g in inv.groupby("vendor_id"):
        recs = list(g.itertuples(index=False))
        for i in range(len(recs)):
            for j in range(i + 1, len(recs)):
                a, b = recs[i], recs[j]
                same_amt = abs(a.invoice_amount_usd - b.invoice_amount_usd) < 0.005
                near_amt = abs(a.invoice_amount_usd - b.invoice_amount_usd) <= near * max(a.invoice_amount_usd, b.invoice_amount_usd)
                both_paid = a.payment_status == "Paid" and b.payment_status == "Paid"
                pay_gap = abs((b.payment_date - a.payment_date).days)
                sim = similarity(a.raw, b.raw)
                same_po = a.po_id == b.po_id
                rule = None
                if both_paid and same_amt and pay_gap == 0:
                    rule = "DUP_EXACT"
                elif a.norm == b.norm or (sim >= cfg.invno_fuzzy_cutoff and (same_po or near_amt)):
                    rule = "DUP_INVNO_NEAR"
                elif (both_paid and same_amt and pay_gap <= cfg.dup_amount_window_days
                      and amt_share.get(round(a.invoice_amount_usd, 2), 0) <= cfg.common_amount_share):
                    rule = "DUP_AMT_7D"
                if not rule:
                    continue
                n += 1
                evidence = (f"{a.invoice_number} vs {b.invoice_number}: similarity {sim:.0f}%, "
                            f"{'same' if same_po else 'different'} PO, "
                            f"{'same' if same_amt else 'different'} amount, paid {pay_gap} day(s) apart.")
                out.append(f(dict(rule_code=rule, vendor_id=vendor, vendor_name=vn.get(vendor, ""),
                                  po_id=b.po_id, invoice_id=b.invoice_id, payment_status=b.payment_status,
                                  amount_usd=round(float(b.invoice_amount_usd), 2),
                                  detail=f"Likely duplicate of {a.invoice_id}. {evidence}")))
                rows.append({
                    "pair_id": f"DUP-{n:03d}", "rule_code": rule, "vendor_id": vendor,
                    "vendor_name": vn.get(vendor, ""), "original_invoice": a.invoice_id,
                    "original_invoice_no": a.invoice_number, "duplicate_invoice": b.invoice_id,
                    "duplicate_invoice_no": b.invoice_number,
                    "po_original": a.po_id, "po_duplicate": b.po_id,
                    "amount_original_usd": a.invoice_amount_usd, "amount_duplicate_usd": b.invoice_amount_usd,
                    "payment_date_original": a.payment_date, "payment_date_duplicate": b.payment_date,
                    "days_apart": pay_gap, "status_original": a.payment_status,
                    "status_duplicate": b.payment_status, "number_similarity_pct": round(sim, 1),
                    "evidence": evidence,
                })
    return out, pd.DataFrame(rows)


def audit_ghost_coi(D: Data, cfg: Config):
    """T4: vendor master vs employee master (+ vendor-vs-vendor, inactive paid)."""
    ven, emp, vn = D.ven.copy(), D.emp.copy(), D.vname
    for df in (ven, emp):
        df["bank_n"], df["ph_n"], df["addr_n"] = (df.bank_account_no.map(norm_acct),
                                                    df.phone_number.map(norm_phone),
                                                    df.address.map(norm_addr))
    paid = D.inv[D.inv.payment_status == "Paid"].groupby("vendor_id").invoice_amount_usd.sum()
    npo = D.po.groupby("vendor_id").size()

    # --- vendor x employee signals ---------------------------------------
    signals: dict[tuple, dict] = {}
    for v in ven.itertuples(index=False):
        for e in emp.itertuples(index=False):
            hit = {}
            if v.bank_n == e.bank_n:
                hit["COI_BANK"] = (v.bank_account_no, e.bank_account_no)
            if v.ph_n == e.ph_n:
                hit["COI_PHONE"] = (v.phone_number, e.phone_number)
            if v.addr_n == e.addr_n:
                hit["COI_ADDRESS"] = (v.address, e.address)
            else:
                vt, et = v.addr_n.split(" ", 1), e.addr_n.split(" ", 1)
                # fuzzy only when the street number matches -> avoids template false positives
                if vt[0] == et[0] and len(vt) > 1 and len(et) > 1 and \
                        similarity(v.addr_n, e.addr_n) >= cfg.addr_fuzzy_cutoff:
                    hit["COI_ADDRESS_NEAR"] = (v.address, e.address)
            if hit:
                signals[(v.vendor_id, e.employee_id)] = hit

    out, rows = [], []
    priority = ["COI_BANK", "COI_PHONE", "COI_ADDRESS", "COI_ADDRESS_NEAR"]
    vstat = dict(zip(ven.vendor_id, ven.vendor_status))
    for (vid, eid), hit in signals.items():
        e = emp[emp.employee_id == eid].iloc[0]
        touched = D.po[(D.po.vendor_id == vid) & ((D.po.requestor_emp_id == eid) | (D.po.approver_emp_id == eid))]
        n_sig = len(hit)
        escalate = n_sig >= 2 or len(touched) > 0
        primary = next(r for r in priority if r in hit)
        paid_v = float(paid.get(vid, 0.0))
        for rule, (vv, ev) in hit.items():
            text = (f"Vendor {vid} ({vn.get(vid, '')}) {rule.replace('COI_', '').lower().replace('_', ' ')} "
                    f"matches employee {eid} ({e.full_name}): vendor '{vv}' vs employee '{ev}'. "
                    f"Signals: {n_sig}; POs to vendor touched by this employee: {len(touched)}; "
                    f"paid to vendor ${paid_v:,.2f}.")
            kw = dict(rule_code=rule, vendor_id=vid, vendor_name=vn.get(vid, ""), employee_id=eid,
                      amount_usd=round(paid_v, 2) if rule == primary else 0.0, detail=text)
            if escalate:
                kw["severity"] = "High"
            out.append(f(kw))
        rows.append({
            "vendor_id": vid, "vendor_name": vn.get(vid, ""), "vendor_status": vstat.get(vid, ""),
            "counterparty_type": "Employee", "counterparty_id": eid, "counterparty_name": e.full_name,
            "department": e.department, "signals": ", ".join(hit),
            "matched_bank_vendor": hit.get("COI_BANK", ("", ""))[0], "matched_bank_employee": hit.get("COI_BANK", ("", ""))[1],
            "matched_phone": hit.get("COI_PHONE", ("", ""))[0],
            "matched_address": hit.get("COI_ADDRESS", hit.get("COI_ADDRESS_NEAR", ("", "")))[0],
            "pos_to_vendor": int(npo.get(vid, 0)), "pos_touched_by_employee": len(touched),
            "paid_to_vendor_usd": paid_v, "severity": "High" if escalate else RULES[primary][1],
        })

    # --- vendor x vendor shared identifiers ------------------------------
    for col, rule in (("bank_n", "VENDOR_SHARED_BANK"), ("ph_n", "VENDOR_SHARED_PHONE"), ("addr_n", "VENDOR_SHARED_ADDR")):
        dup = ven[ven.duplicated(col, keep=False)]
        for key, g in dup.groupby(col):
            ids = g.vendor_id.tolist()
            for vid in ids:
                others = [x for x in ids if x != vid]
                out.append(f(dict(rule_code=rule, vendor_id=vid, vendor_name=vn.get(vid, ""),
                                  amount_usd=round(float(paid.get(vid, 0.0)), 2),
                                  detail=f"Vendor {vid} shares {col.replace('_n', '')} with {', '.join(others)}.")))
                rows.append({"vendor_id": vid, "vendor_name": vn.get(vid, ""), "vendor_status": vstat.get(vid, ""),
                             "counterparty_type": "Vendor", "counterparty_id": ", ".join(others),
                             "counterparty_name": "", "signals": rule, "paid_to_vendor_usd": float(paid.get(vid, 0.0)),
                             "pos_to_vendor": int(npo.get(vid, 0)), "severity": RULES[rule][1]})

    # --- invoices for Inactive vendors -----------------------------------
    inactive = set(ven.loc[ven.vendor_status.str.lower() == "inactive", "vendor_id"])
    for r in D.inv[D.inv.vendor_id.isin(inactive)].itertuples(index=False):
        out.append(f(dict(rule_code="INACTIVE_VENDOR_PAID", vendor_id=r.vendor_id,
                          vendor_name=vn.get(r.vendor_id, ""), po_id=r.po_id, invoice_id=r.invoice_id,
                          payment_status=r.payment_status, amount_usd=round(float(r.invoice_amount_usd), 2),
                          detail=f"Invoice {r.invoice_number} for Inactive vendor {r.vendor_id}.")))
    detail = pd.DataFrame(rows)
    if not detail.empty:
        detail = detail.sort_values("paid_to_vendor_usd", ascending=False).reset_index(drop=True)
    return out, detail


def audit_approval_limit(D: Data, cfg: Config):
    """S1: PO above the approver's own limit.  S2: self-approval summary."""
    p = D.po.merge(D.emp[["employee_id", "full_name", "po_approval_limit_usd"]],
                   left_on="approver_emp_id", right_on="employee_id", how="left")
    br = p[p.po_amount_usd > p.po_approval_limit_usd]
    vn, out, rows = D.vname, [], []
    for r in br.itertuples(index=False):
        ex = r.po_amount_usd - r.po_approval_limit_usd
        out.append(f(dict(rule_code="APPROVAL_LIMIT_BREACH", vendor_id=r.vendor_id,
                          vendor_name=vn.get(r.vendor_id, ""), po_id=r.po_id, employee_id=r.approver_emp_id,
                          amount_usd=round(float(ex), 2),
                          detail=f"PO ${r.po_amount_usd:,.2f} approved by {r.approver_emp_id} ({r.full_name}) "
                                 f"whose limit is ${r.po_approval_limit_usd:,.0f} (over by ${ex:,.2f}).")))
        rows.append({"po_id": r.po_id, "po_date": r.po_date, "vendor_id": r.vendor_id,
                     "vendor_name": vn.get(r.vendor_id, ""), "approver_emp_id": r.approver_emp_id,
                     "approver_name": r.full_name, "approver_limit_usd": r.po_approval_limit_usd,
                     "po_amount_usd": r.po_amount_usd, "excess_usd": ex,
                     "self_approved": r.requestor_emp_id == r.approver_emp_id})
    self_df = p[p.requestor_emp_id == p.approver_emp_id]
    s2 = (self_df.groupby(["approver_emp_id", "full_name", "po_approval_limit_usd"])
          .agg(self_approved_pos=("po_id", "count"), total_value_usd=("po_amount_usd", "sum"))
          .reset_index().sort_values("total_value_usd", ascending=False))
    return out, pd.DataFrame(rows), s2


# --------------------------------------------------------------------------
# 5. SCORING
# --------------------------------------------------------------------------
def build_findings(parts: list[list[dict]]) -> pd.DataFrame:
    rows = [r for part in parts for r in part]
    df = pd.DataFrame(rows)
    df["risk_points"] = df.rule_code.map(lambda r: RULES[r][2])
    sev_rank = {"High": 0, "Medium": 1, "Low": 2}
    df = df.sort_values(by=["test_id", "severity", "amount_usd"],
                        key=lambda s: s.map(sev_rank) if s.name == "severity" else s,
                        ascending=[True, True, False]).reset_index(drop=True)
    df.insert(0, "finding_id", [f"F{i + 1:04d}" for i in range(len(df))])
    cols = ["finding_id", "test_id", "test_name", "severity", "rule_code", "risk_points", "vendor_id",
            "vendor_name", "po_id", "invoice_id", "employee_id", "payment_status", "amount_usd", "detail"]
    return df[cols]


def vendor_ranking(D: Data, findings: pd.DataFrame, cfg: Config) -> pd.DataFrame:
    g = findings.groupby("vendor_id").agg(findings=("finding_id", "count"),
                                          tests=("test_id", lambda s: ", ".join(sorted(set(s)))),
                                          rules=("rule_code", lambda s: ", ".join(sorted(set(s)))),
                                          amount=("amount_usd", "sum")).reset_index()
    # points = weight of each DISTINCT rule hit + capped bonus for repeats (volume alone can't dominate)
    def score(row):
        rules = set(row.rules.split(", "))
        extra = row.findings - len(rules)
        return sum(RULES[r][2] for r in rules) + min(cfg.vendor_repeat_cap, cfg.vendor_repeat_points * extra)
    g["points"] = g.apply(score, axis=1)
    paid = D.inv[D.inv.payment_status == "Paid"].groupby("vendor_id").invoice_amount_usd.sum()
    g = g.merge(D.ven[["vendor_id", "vendor_name", "category", "vendor_status"]], on="vendor_id", how="left")
    g["paid_to_vendor_usd"] = g.vendor_id.map(paid).fillna(0.0)
    return g.sort_values(["points", "amount"], ascending=False).reset_index(drop=True)


# --------------------------------------------------------------------------
# 6. SQL CROSS-CHECK  (same tests in SQL must reproduce Python's counts)
# --------------------------------------------------------------------------
def sql_crosscheck(D: Data, findings: pd.DataFrame, sql_path: Path, s2_count: int):
    if not sql_path.exists():
        return []
    con = sqlite3.connect(":memory:")
    for name, df in (("employees", D.emp), ("vendors", D.ven), ("purchase_orders", D.po),
                     ("goods_receipts", D.gr), ("invoices", D.inv)):
        x = df.copy()
        for c in x.columns:  # store dates as ISO text, as SQLite expects
            if pd.api.types.is_datetime64_any_dtype(x[c]):
                x[c] = x[c].dt.strftime("%Y-%m-%d")
        x.to_sql(name, con, index=False)
    text = sql_path.read_text()
    blocks = re.split(r"^-- name:\s*(\w+)\s*$", text, flags=re.M)[1:]
    py = findings.groupby("rule_code").size().to_dict()
    result = []
    for name, body in zip(blocks[0::2], blocks[1::2]):
        rows = con.execute(body.strip().rstrip(";")).fetchall()
        sql_counts = Counter(r[0] for r in rows)
        if name == "s2_self_approval":
            result.append((name, "SELF_APPROVED_PO", sql_counts.get("SELF_APPROVED_PO", 0), s2_count))
            continue
        # SQL covers exact/normalised variants only - compare the rules it implements
        for rule in sorted(sql_counts.keys() | {r for r, (t, *_) in RULES.items()
                                                if name.startswith(t.lower()) and r in _sql_rules(body)}):
            result.append((name, rule, sql_counts.get(rule, 0), py.get(rule, 0)))
    con.close()
    return result


def _sql_rules(body: str) -> set:
    return set(re.findall(r"'([A-Z_0-9]+)'", body)) & set(RULES)


# --------------------------------------------------------------------------
# 7. EXCEL REPORT
# --------------------------------------------------------------------------
FONT = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F3864")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
SEV_FILL = {"High": PatternFill("solid", fgColor="F8CBAD"), "Medium": PatternFill("solid", fgColor="FFE699"),
            "Low": PatternFill("solid", fgColor="E2EFDA")}
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00;(#,##0.00);"-"'


def style_header(ws, row, ncols, start_col=1):
    for c in range(start_col, start_col + ncols):
        x = ws.cell(row=row, column=c)
        x.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
        x.fill = HDR_FILL
        x.border = BORDER
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


TOKENS = {"po": "PO", "pos": "POs", "id": "ID", "usd": "(USD)", "grn": "GRN", "pct": "%", "emp": "Emp",
          "coi": "COI", "invno": "Invoice No", "no": "No"}


def pretty(col: str) -> str:
    return " ".join(TOKENS.get(t, t.capitalize()) for t in col.split("_"))


def write_table(ws, df: pd.DataFrame, top: int = 1, widths: dict | None = None, wrap: tuple = ()):
    """Write a DataFrame with header styling, formats and widths. Returns last row."""
    widths = widths or {}
    cols = list(df.columns)
    for j, c in enumerate(cols, 1):
        ws.cell(row=top, column=j, value=pretty(c))
    style_header(ws, top, len(cols))
    for i, rec in enumerate(df.itertuples(index=False), top + 1):
        for j, (c, v) in enumerate(zip(cols, rec), 1):
            if isinstance(v, pd.Timestamp):
                v = None if pd.isna(v) else v.to_pydatetime().date()
            elif v is pd.NaT or (isinstance(v, float) and pd.isna(v)):
                v = None
            elif hasattr(v, "item"):
                v = v.item()
            x = ws.cell(row=i, column=j, value=v)
            x.font = Font(name=FONT, size=10)
            x.border = BORDER
            x.alignment = Alignment(vertical="top", wrap_text=c in wrap,
                                    horizontal="left" if isinstance(v, str) else None)
            if c.endswith("_usd") or c == "amount":
                x.number_format = MONEY
            elif c.startswith("pct_"):
                x.number_format = "0.0%"
            elif hasattr(v, "year"):
                x.number_format = "yyyy-mm-dd"
            if c == "severity" and v in SEV_FILL:
                x.fill = SEV_FILL[v]
                x.alignment = Alignment(horizontal="center", vertical="top")
    for j, c in enumerate(cols, 1):
        w = widths.get(c)
        if w is None:
            longest = max([len(str(c))] + [len(str(x)) for x in df[c].head(200)]) if len(df) else len(str(c))
            w = min(max(11, longest + 2), 28)
        ws.column_dimensions[get_column_letter(j)].width = w
    # row heights for wrapped text columns
    for c in wrap:
        if c in cols and len(df):
            j, w = cols.index(c) + 1, widths.get(c, 60)
            for i, v in enumerate(df[c], top + 1):
                lines = max(1, -(-len(str(v)) // int(w * 1.05)))
                ws.row_dimensions[i].height = max(ws.row_dimensions[i].height or 15, 14 * lines + 2)
    ws.freeze_panes = ws.cell(row=top + 1, column=1)
    if len(df):
        ws.auto_filter.ref = f"A{top}:{get_column_letter(len(cols))}{top + len(df)}"
    return top + len(df)


def put(ws, ref, value, bold=False, fill=None, fmt=None, color=None, wrap=False, size=10, italic=False, align=None):
    x = ws[ref]
    x.value = value
    x.font = Font(name=FONT, bold=bold, size=size, color=color, italic=italic)
    if fill:
        x.fill = fill
    if fmt:
        x.number_format = fmt
    x.alignment = Alignment(wrap_text=wrap, vertical="top", horizontal=align)
    return x


def write_excel(path: Path, cfg: Config, D: Data, findings, vendors, details, s2, dq_counts, dq_checks, xcheck):
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_vr = wb.create_sheet("Vendor Risk")
    ws_t = {k: wb.create_sheet(n) for k, n in (("T1", "T1 Three-Way Match"), ("T2", "T2 Split POs"),
                                                ("T3", "T3 Duplicates"), ("T4", "T4 Ghost-COI"),
                                                ("S", "Supplementary"))}
    ws_all = wb.create_sheet("All Findings")
    ws_rules = wb.create_sheet("Rules")
    ws_dq = wb.create_sheet("Data Quality")

    # ---- Rules (editable weights; All Findings looks these up) ----------
    put(ws_rules, "A1", "Rule catalogue & risk weights (blue = editable input; changes flow to All Findings, Vendor Risk and Summary). "
                        "Vendor score = weight of each DISTINCT rule hit + capped bonus for repeats.", bold=True, size=11)
    hdr = ["Rule Code", "Test", "Default Severity", "Risk Points", "What it detects"]
    for j, h in enumerate(hdr, 1):
        ws_rules.cell(row=2, column=j, value=h)
    style_header(ws_rules, 2, len(hdr))
    for i, (rule, (tid, sev, pts, desc)) in enumerate(RULES.items(), 3):
        for j, v in enumerate([rule, tid, sev, pts, desc], 1):
            x = ws_rules.cell(row=i, column=j, value=v)
            x.font = Font(name=FONT, size=10, color="0000FF" if j == 4 else None)
            x.border = BORDER
        if sev in SEV_FILL:
            ws_rules.cell(row=i, column=3).fill = SEV_FILL[sev]
    rules_last = 2 + len(RULES)
    for col, w in zip("ABCDE", (26, 8, 16, 12, 80)):
        ws_rules.column_dimensions[col].width = w
    put(ws_rules, "G2", "Vendor risk tier (points ≥)", bold=True, fill=SUB_FILL)
    ws_rules["H2"].fill = SUB_FILL
    for r, (k, v) in enumerate(TIER_THRESHOLDS.items(), 3):
        put(ws_rules, f"G{r}", k)
        put(ws_rules, f"H{r}", v, color="0000FF")
    put(ws_rules, "G7", "Parameters used in this run", bold=True, fill=SUB_FILL)
    ws_rules["H7"].fill = SUB_FILL
    prow = {}
    for r, (k, v) in enumerate(asdict(cfg).items(), 8):
        put(ws_rules, f"G{r}", k)
        put(ws_rules, f"H{r}", v, color="0000FF")
        prow[k] = r
    ws_rules.column_dimensions["G"].width = 28
    ws_rules.column_dimensions["H"].width = 10

    # ---- All Findings ----------------------------------------------------
    fcols = list(findings.columns)
    wf = findings.copy()
    last_all = write_table(ws_all, wf, widths={"detail": 90, "test_name": 30, "vendor_name": 26, "finding_id": 10,
                                               "test_id": 8, "rule_code": 24, "severity": 10}, wrap=("detail",))
    L = {c: get_column_letter(i + 1) for i, c in enumerate(fcols)}
    for i in range(2, last_all + 1):  # live lookup of risk points from the Rules sheet
        x = ws_all[f"{L['risk_points']}{i}"]
        x.value = f"=INDEX(Rules!$D$3:$D${rules_last},MATCH({L['rule_code']}{i},Rules!$A$3:$A${rules_last},0))"
        x.font = Font(name=FONT, size=10)
        x.border = BORDER
    rng = lambda col: f"'All Findings'!${L[col]}$2:${L[col]}${last_all}"

    # ---- Data Quality ----------------------------------------------------
    put(ws_dq, "A1", "Data quality, integrity checks and SQL cross-validation", bold=True, size=12)
    put(ws_dq, "A3", "Record counts (source: input CSVs)", bold=True, fill=SUB_FILL)
    ws_dq["B3"].fill = SUB_FILL
    dqrow = {}
    for r, (k, v) in enumerate(dq_counts, 4):
        put(ws_dq, f"A{r}", k)
        put(ws_dq, f"B{r}", v, fmt=MONEY if "USD" in k else "#,##0", color="0000FF")
        dqrow[k] = r
    r0 = 4 + len(dq_counts) + 1
    put(ws_dq, f"A{r0}", "Integrity check", bold=True, fill=SUB_FILL)
    put(ws_dq, f"B{r0}", "Result", bold=True, fill=SUB_FILL)
    put(ws_dq, f"C{r0}", "Note", bold=True, fill=SUB_FILL)
    for r, (k, v, note) in enumerate(dq_checks, r0 + 1):
        put(ws_dq, f"A{r}", k)
        put(ws_dq, f"B{r}", v, fmt="#,##0", color="0000FF")
        put(ws_dq, f"C{r}", note, wrap=True)
    r1 = r0 + len(dq_checks) + 2
    put(ws_dq, f"A{r1}", "SQL cross-check (p2p_tests.sql vs Python)", bold=True, fill=SUB_FILL)
    for c, h in zip("BCD", ("SQL rows", "Python rows", "Match?")):
        put(ws_dq, f"{c}{r1}", h, bold=True, fill=SUB_FILL)
    for r, (q, rule, s, p) in enumerate(xcheck, r1 + 1):
        put(ws_dq, f"A{r}", f"{q} / {rule}")
        put(ws_dq, f"B{r}", s, fmt="#,##0")
        put(ws_dq, f"C{r}", p, fmt="#,##0")
        put(ws_dq, f"D{r}", f'=IF(B{r}=C{r},"OK","DIFF - see note")', align="center")
    if xcheck:
        put(ws_dq, f"A{r1 + len(xcheck) + 2}",
            "Note: SQL implements exact/normalised matching only; Python adds fuzzy matching (invoice numbers, addresses). "
            "A DIFF on those rules means fuzzy logic found extra candidates.", wrap=True, italic=True)
    ws_dq.column_dimensions["A"].width = 52
    ws_dq.column_dimensions["B"].width = 16
    ws_dq.column_dimensions["C"].width = 70
    ws_dq.column_dimensions["D"].width = 18

    # ---- Detail tabs -----------------------------------------------------
    t1, t2, t3, t4, s1 = (details[k] for k in ("T1", "T2", "T3", "T4", "S1"))
    write_table(ws_t["T1"], t1, widths={"recommended_action": 36, "failed_rules": 30, "vendor_name": 26})
    write_table(ws_t["T2"], t2, widths={"vendor_name": 26})
    write_table(ws_t["T3"], t3, widths={"evidence": 70, "vendor_name": 26}, wrap=("evidence",))
    write_table(ws_t["T4"], t4, widths={"vendor_name": 26, "signals": 26, "matched_address": 34})
    sup = ws_t["S"]
    put(sup, "A1", "S1 - POs above the approver's personal limit", bold=True, size=11)
    end1 = write_table(sup, s1, top=2, widths={"vendor_name": 26, "approver_name": 22})
    sup.freeze_panes = None
    sup.auto_filter.ref = None
    top2 = end1 + 3
    pct = int(round(100 * dq_checks[8][1] / max(len(D.po), 1)))
    put(sup, f"A{top2 - 1}", f"S2 - Segregation of duties: {dq_checks[8][1]} of {len(D.po)} POs ({pct}%) were approved by their own requestor (by approver, largest value first)", bold=True, size=11)
    write_table(sup, s2, top=top2, widths={"full_name": 22})
    sup.freeze_panes = None
    sup.auto_filter.ref = None

    # ---- Vendor Risk -----------------------------------------------------
    put(ws_vr, "A1", "Vendors ranked by risk points (live formulas over 'All Findings': distinct-rule weights + capped repeat bonus)", bold=True, size=11)
    vh = ["Rank", "Vendor ID", "Vendor Name", "Category", "Status", "Findings", "Risk Points", "Risk Tier",
          "Amount At Issue (USD)", "Paid To Vendor (USD)", "Tests Hit", "Rules Triggered"]
    for j, h in enumerate(vh, 1):
        ws_vr.cell(row=3, column=j, value=h)
    style_header(ws_vr, 3, len(vh))
    first, last = 4, 3 + len(vendors)
    RA, RD = f"Rules!$A$3:$A${rules_last}", f"Rules!$D$3:$D${rules_last}"
    for i, r in enumerate(vendors.itertuples(index=False), first):
        hit = f"(COUNTIFS({rng('vendor_id')},B{i},{rng('rule_code')},{RA})>0)"
        pts = (f"=SUMPRODUCT({hit}*{RD})+MIN(Rules!$H${prow['vendor_repeat_cap']},"
               f"Rules!$H${prow['vendor_repeat_points']}*(F{i}-SUMPRODUCT(--{hit})))")
        vals = [f"=RANK(G{i},$G${first}:$G${last},0)", r.vendor_id, r.vendor_name, r.category, r.vendor_status,
                f"=COUNTIF({rng('vendor_id')},B{i})", pts,
                f'=IF(G{i}>=Rules!$H$3,"Critical",IF(G{i}>=Rules!$H$4,"High",IF(G{i}>=Rules!$H$5,"Medium","Low")))',
                f"=SUMIF({rng('vendor_id')},B{i},{rng('amount_usd')})", r.paid_to_vendor_usd, r.tests, r.rules]
        for j, v in enumerate(vals, 1):
            x = ws_vr.cell(row=i, column=j, value=v)
            x.font = Font(name=FONT, size=10)
            x.border = BORDER
            x.alignment = Alignment(vertical="top", wrap_text=(j == 12))
            if j in (9, 10):
                x.number_format = MONEY
    for col, w in zip("ABCDEFGHIJKL", (7, 11, 26, 24, 10, 10, 12, 11, 20, 20, 12, 60)):
        ws_vr.column_dimensions[col].width = w
    ws_vr.freeze_panes = "A4"
    ws_vr.auto_filter.ref = f"A3:L{last}"
    from openpyxl.formatting.rule import CellIsRule
    for tier, colour in (("Critical", "F4B084"), ("High", "FFE699"), ("Medium", "FFF2CC"), ("Low", "E2EFDA")):
        ws_vr.conditional_formatting.add(f"H{first}:H{last}", CellIsRule(operator="equal", formula=[f'"{tier}"'],
                                                                        fill=PatternFill("solid", bgColor=colour, fgColor=colour)))
    for i in range(first, last + 1):
        ws_vr[f"H{i}"].alignment = Alignment(horizontal="center", vertical="top")

    # ---- Summary ---------------------------------------------------------
    ws = ws_sum
    put(ws, "A1", "P2P Continuous Controls Monitoring - Exception Report", bold=True, size=16)
    put(ws, "A2", f"Generated {datetime.now():%Y-%m-%d %H:%M} | Source: employees, vendors, purchase_orders, goods_receipts, invoices (CSV) | "
                  "Exceptions are indicators for investigation, not conclusions of fraud.", italic=True, color="595959")
    ws.merge_cells("A2:G2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 30
    put(ws, "A4", "Population tested", bold=True, fill=SUB_FILL)
    ws["B4"].fill = SUB_FILL
    kp = [("Invoices tested", "Invoices", "#,##0"), ("Paid invoices", "Paid invoices", "#,##0"),
          ("Pending invoices (still blockable)", "Pending invoices", "#,##0"),
          ("Paid invoice value (USD)", "Paid invoice value (USD)", MONEY),
          ("Purchase orders", "Purchase orders", "#,##0"), ("Vendors", "Vendors", "#,##0")]
    for r, (lab, key, fmt) in enumerate(kp, 5):
        put(ws, f"A{r}", lab)
        put(ws, f"B{r}", f"='Data Quality'!B{dqrow[key]}", fmt=fmt, color="008000")
    r = 5 + len(kp) + 1
    hdrs = ["Test", "Name", "Findings", "High", "Medium", "Low", "Amount At Issue (USD)"]
    for j, h in enumerate(hdrs, 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, len(hdrs))
    tfirst = r + 1
    for i, (tid, name) in enumerate(TEST_NAMES.items(), tfirst):
        put(ws, f"A{i}", tid, bold=True)
        put(ws, f"B{i}", name)
        put(ws, f"C{i}", f"=COUNTIF({rng('test_id')},A{i})")
        for col, sev in zip("DEF", ("High", "Medium", "Low")):
            put(ws, f"{col}{i}", f'=COUNTIFS({rng("test_id")},$A{i},{rng("severity")},"{sev}")')
        put(ws, f"G{i}", f"=SUMIF({rng('test_id')},A{i},{rng('amount_usd')})", fmt=MONEY)
    tlast = tfirst + len(TEST_NAMES) - 1
    tot = tlast + 1
    put(ws, f"A{tot}", "Total (rules overlap: not de-duplicated)", bold=True)
    put(ws, f"B{tot}", "")
    for col in "CDEFG":
        put(ws, f"{col}{tot}", f"=SUM({col}{tfirst}:{col}{tlast})", bold=True, fmt=MONEY if col == "G" else None)
    for col in "ABCDEFG":
        ws[f"{col}{tot}"].fill = SUB_FILL
        for rr in range(r, tot + 1):
            ws[f"{col}{rr}"].border = BORDER
    put(ws, f"A{tot + 1}", "Amount at issue = unmatched / excess / duplicated invoice value, cumulative PO value in split clusters, "
                           "or total paid to a conflict-of-interest vendor (counted once per pair). S2 (self-approval) is dataset-level; see 'Supplementary'.",
        italic=True, color="595959", wrap=True)
    ws.merge_cells(f"A{tot + 1}:G{tot + 1}")
    ws.row_dimensions[tot + 1].height = 44

    r = tot + 3
    if len(t1):
        tc = {c: get_column_letter(i + 1) for i, c in enumerate(t1.columns)}
        rg = lambda c: f"'T1 Three-Way Match'!${tc[c]}$2:${tc[c]}${len(t1) + 1}"
        put(ws, f"A{r}", "T1 de-duplicated: distinct invoices flagged", bold=True, fill=SUB_FILL)
        ws[f"B{r}"].fill = SUB_FILL
        blk = [("Invoices failing at least one match rule", f"=COUNTA({rg('invoice_id')})", "#,##0"),
               ("  of which already Paid", f'=COUNTIF({rg("payment_status")},"Paid")', "#,##0"),
               ("  of which Pending (block payment now)", f'=COUNTIF({rg("payment_status")},"Pending")', "#,##0"),
               ("Gross value of flagged Paid invoices (USD)", f'=SUMIF({rg("payment_status")},"Paid",{rg("invoice_amount_usd")})', MONEY),
               ("Gross value of flagged Pending invoices (USD)", f'=SUMIF({rg("payment_status")},"Pending",{rg("invoice_amount_usd")})', MONEY)]
        for k, (lab, fx, fm) in enumerate(blk, r + 1):
            put(ws, f"A{k}", lab)
            put(ws, f"B{k}", fx, fmt=fm)
        r = r + len(blk) + 2
    for j, h in enumerate(["Rule", "Test", "Findings", "Amount At Issue (USD)"], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, 4)
    used = [k for k in RULES if k in set(findings.rule_code)]
    for i, rule in enumerate(used, r + 1):
        put(ws, f"A{i}", rule)
        put(ws, f"B{i}", RULES[rule][0])
        put(ws, f"C{i}", f"=COUNTIF({rng('rule_code')},A{i})")
        put(ws, f"D{i}", f"=SUMIF({rng('rule_code')},A{i},{rng('amount_usd')})", fmt=MONEY)
        for col in "ABCD":
            ws[f"{col}{i}"].border = BORDER

    r = r + len(used) + 3
    put(ws, f"A{r - 1}", "Top 10 vendors by risk points (see 'Vendor Risk')", bold=True, size=11)
    for j, h in enumerate(["Rank", "Vendor", "Vendor Name", "Risk Points", "Risk Tier", "Findings"], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, 6)
    for k in range(min(10, len(vendors))):
        i, src = r + 1 + k, first + k
        for col, scol, fmt in (("A", "A", None), ("B", "B", None), ("C", "C", None), ("D", "G", None), ("E", "H", None), ("F", "F", None)):
            put(ws, f"{col}{i}", f"='Vendor Risk'!{scol}{src}")
            ws[f"{col}{i}"].border = BORDER
    ws.column_dimensions["A"].width = 38
    for col, w in zip("BCDEFG", (36, 28, 12, 12, 12, 24)):
        ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False
    from openpyxl.worksheet.properties import PageSetupProperties
    for w_ in wb.worksheets:
        w_.sheet_properties.tabColor = "1F3864" if w_.title == "Summary" else None
        w_.page_setup.orientation = "landscape"
        w_.page_setup.fitToWidth, w_.page_setup.fitToHeight = 1, 0
        w_.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    wb.save(path)


# --------------------------------------------------------------------------
# 8. MAIN
# --------------------------------------------------------------------------
def run(data_dir: Path, out_dir: Path, sql_path: Path, cfg: Config):
    out_dir.mkdir(parents=True, exist_ok=True)
    D = load_data(data_dir)
    dq_counts, dq_checks = data_quality(D)

    f1, t1 = audit_three_way_match(D, cfg)
    f2, t2 = audit_split_pos(D, cfg)
    f3, t3 = audit_duplicates(D, cfg)
    f4, t4 = audit_ghost_coi(D, cfg)
    f5, s1, s2 = audit_approval_limit(D, cfg)

    findings = build_findings([f1, f2, f3, f4, f5])
    vendors = vendor_ranking(D, findings, cfg)
    xcheck = sql_crosscheck(D, findings, sql_path, int(s2.self_approved_pos.sum()) if len(s2) else 0)

    details = {"T1": t1, "T2": t2, "T3": t3, "T4": t4, "S1": s1}
    for name, df in (("all_findings", findings), ("vendor_risk", vendors), ("t1_three_way_match", t1),
                     ("t2_split_pos", t2), ("t3_duplicates", t3), ("t4_ghost_coi", t4), ("s1_approval_breach", s1)):
        df.to_csv(out_dir / f"{name}.csv", index=False)
    xlsx = out_dir / "P2P_CCM_Exception_Report.xlsx"
    write_excel(xlsx, cfg, D, findings, vendors, details, s2, dq_counts, dq_checks, xcheck)

    print(f"Findings: {len(findings)}  | vendors flagged: {len(vendors)}")
    print(findings.groupby(["test_id", "rule_code"]).agg(n=("finding_id", "count"), usd=("amount_usd", "sum")).to_string())
    if xcheck:
        print("\nSQL cross-check (rule: SQL vs Python):")
        for q, rule, s, p in xcheck:
            print(f"  {rule:<24} SQL={s:<4} Python={p:<4} {'OK' if s == p else 'DIFF'}")
    print(f"\nReport: {xlsx}")
    return findings, vendors


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="P2P continuous controls monitoring")
    ap.add_argument("--data-dir", default="data", type=Path)
    ap.add_argument("--out-dir", default="output", type=Path)
    ap.add_argument("--sql", default="sql/p2p_tests.sql", type=Path)
    ap.add_argument("--tolerance", type=float, default=Config.match_tolerance_pct)
    ap.add_argument("--split-band", type=float, default=Config.split_band)
    ap.add_argument("--split-window-days", type=int, default=Config.split_window_days)
    a = ap.parse_args()
    run(a.data_dir, a.out_dir, a.sql,
        Config(match_tolerance_pct=a.tolerance, split_band=a.split_band, split_window_days=a.split_window_days))
