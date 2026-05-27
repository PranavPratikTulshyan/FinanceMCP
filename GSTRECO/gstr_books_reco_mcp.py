"""
GST Intelligence Suite — MCP Server for CA Firms
=================================================
Six analytical tools over Combined_GSTR2A.xlsx and Combined_Purchase_Register.xlsx.
Data is loaded once at startup (from pickle cache) so every query is fast.

Tools
-----
1. get_gstin               — Look up GSTIN by vendor name
2. itc_reconciliation      — Find invoices present in books but missing from GSTR2A (ITC at risk)
3. amount_mismatch_check   — Find invoices where amounts differ between books and GSTR2A
4. vendor_compliance_score — Score vendors by GST filing compliance, flag defaulters
5. duplicate_invoice_check — Detect duplicate invoices in either file
6. monthly_itc_summary     — Month-wise ITC available (GSTR2A) vs booked (Purchase Register)
"""

import difflib
from pathlib import Path

import pandas as pd
from mcp.server.fastmcp import FastMCP

DATA_DIR = Path(__file__).parent
mcp = FastMCP("GST Intelligence")


# ── Data loading ──────────────────────────────────────────────────────────────

def _load_with_cache(xlsx_path: Path, sentinel_col: str) -> pd.DataFrame:
    """
    Load DataFrame from pickle if cache is fresh AND contains sentinel_col.
    sentinel_col is a column that only exists in the full (all-columns) dataset,
    so any old partial-column cache is automatically rebuilt.
    """
    cache = xlsx_path.with_suffix(".pkl")
    if cache.exists() and cache.stat().st_mtime >= xlsx_path.stat().st_mtime:
        df = pd.read_pickle(cache)
        if sentinel_col in df.columns:
            return df
    df = pd.read_excel(xlsx_path, dtype=str)
    df.to_pickle(cache)
    return df


_gstr2a = _load_with_cache(DATA_DIR / "Combined_GSTR2A.xlsx", "GSTR_3B_Filing_Status")
_pr     = _load_with_cache(DATA_DIR / "Combined_Purchase_Register.xlsx", "GSTR Filed")

_gstr2a["_name_lower"] = _gstr2a["Legal_Name_Of Supplier"].str.strip().str.lower()
_pr["_name_lower"]     = _pr["Supplier Name"].str.strip().str.lower()


# ── Shared utilities ──────────────────────────────────────────────────────────

def _norm_inv(s) -> str:
    """Normalise invoice number: strip, uppercase, remove leading zeros for pure-numeric values."""
    if pd.isna(s) or str(s).strip() in ("", "nan"):
        return ""
    v = str(s).strip().upper()
    return str(int(v)) if v.isdigit() else v


def _f(s) -> float:
    """Safe string-to-float conversion; returns 0.0 on failure."""
    try:
        return float(str(s).replace(",", "").strip())
    except (ValueError, TypeError):
        return 0.0


def _m3(s) -> str:
    """Extract 3-letter month abbreviation: 'Apr-21' → 'Apr', 'Apr' → 'Apr'."""
    return str(s).strip()[:3].capitalize() if not pd.isna(s) and str(s).strip() not in ("", "nan") else ""


def _vendor_filter(df: pd.DataFrame, vendor_name: str) -> pd.DataFrame:
    if not vendor_name:
        return df
    q = vendor_name.strip().lower()
    return df[df["_name_lower"].str.contains(q, regex=False, na=False)]


def _build_keys(df: pd.DataFrame, gstin_col: str, inv_col: str) -> pd.DataFrame:
    """Add a _key column (GSTIN/NormInvoice) and drop rows where either part is empty."""
    d = df[
        df[gstin_col].notna() & (df[gstin_col].str.strip().replace("nan", "") != "") &
        df[inv_col].notna()
    ].copy()
    d["_norm_inv"] = d[inv_col].apply(_norm_inv)
    d = d[d["_norm_inv"] != ""]
    d["_key"] = d[gstin_col].str.strip() + "/" + d["_norm_inv"]
    return d


# ── Tool 1: GSTIN Lookup ──────────────────────────────────────────────────────

@mcp.tool()
def get_gstin(vendor_name: str) -> str:
    """
    Look up the GSTIN (GST Identification Number) of a vendor or supplier by name.

    WHEN TO CALL THIS TOOL
    Use whenever the user wants to find a vendor's GST registration number, such as:
      - "What is the GSTIN of [vendor name]?"
      - "Find the GST number of [supplier]"
      - "What is the GST registration for [company]?"
      - "Give me GSTIN for [partial name]"

    HOW IT WORKS
    1. Searches GSTR2A → column 'Legal_Name_Of Supplier' (returns GSTIN_of_Supplier).
    2. If not found, falls back to Purchase Register → 'Supplier Name' (returns Vendor_GST_REG).
    3. Partial names work (e.g. "RAJSHREE" will find "RAJSHREE ROADLINES").
    4. Fuzzy matching handles minor typos as a last resort.

    Args:
        vendor_name: Full or partial vendor/supplier name. Case-insensitive.
                     A single keyword is sufficient (e.g. "RAJSHREE").

    Returns:
        Vendor name(s) and GSTIN(s) with the source file and match type.
        If nothing found, suggests trying a shorter keyword.
    """
    def _search(df, name_col, gstin_col):
        q = vendor_name.strip().lower()
        mask = df["_name_lower"].str.contains(q, regex=False, na=False)
        hits = df[mask][[name_col, gstin_col]].drop_duplicates(subset=[gstin_col])
        valid = hits[hits[gstin_col].notna() & (hits[gstin_col].str.strip().replace("nan", "") != "")]
        if not valid.empty:
            return [{"vendor_name": r[name_col].strip(), "gstin": r[gstin_col].strip(), "match": "exact"}
                    for r in valid.to_dict("records")]
        close = difflib.get_close_matches(q, df["_name_lower"].dropna().unique().tolist(), n=5, cutoff=0.5)
        if not close:
            return []
        hits = df[df["_name_lower"].isin(close)][[name_col, gstin_col]].drop_duplicates(subset=[gstin_col])
        return [{"vendor_name": r[name_col].strip(), "gstin": r[gstin_col].strip(), "match": "fuzzy"}
                for r in hits.to_dict("records")]

    results = _search(_gstr2a, "Legal_Name_Of Supplier", "GSTIN_of_Supplier")
    source  = "GSTR2A"
    if not results:
        results = _search(_pr, "Supplier Name", "Vendor_GST_REG")
        source  = "Purchase Register"
    if not results:
        return (f"No vendor matching '{vendor_name}' found.\n"
                "Tip: Try a shorter keyword, e.g. just one word from the company name.")

    lines = [f"Source: {source} ({results[0]['match']} match)\n"]
    for r in results:
        lines.append(f"Vendor : {r['vendor_name']}")
        lines.append(f"GSTIN  : {r['gstin']}")
        lines.append("")
    return "\n".join(lines).strip()


# ── Tool 2: ITC Reconciliation ────────────────────────────────────────────────

@mcp.tool()
def itc_reconciliation(vendor_name: str = None, month: str = None) -> str:
    """
    Reconcile invoices between Purchase Register and GSTR2A to identify ITC risk.

    WHEN TO CALL THIS TOOL
    Use for any question about reconciliation between books and GSTR2A:
      - "Which invoices are missing from GSTR2A?" / "Do the ITC reconciliation"
      - "Which vendors have not filed their returns?"
      - "What is my ITC at risk?" / "How much ITC can I lose?"
      - "Which invoices are in my books but not in GSTR2A?"
      - "Which invoices are in GSTR2A but not in my Purchase Register?"
      - "Show me the reconciliation for [vendor name] / [month]"
      - "What is the unreconciled ITC?"

    HOW IT WORKS
    Match key = GSTIN + normalised Invoice Number (leading zeros stripped for pure-numeric).

    Three categories:
      MATCHED         — Invoice in both files → safe, ITC claimable
      ITC AT RISK     — Invoice in Purchase Register but NOT in GSTR2A
                        → vendor has not filed GSTR-1; ITC cannot be claimed
      NOT BOOKED      — Invoice in GSTR2A but NOT in Purchase Register
                        → missed ITC opportunity; vendor filed but you haven't booked it

    Without vendor_name: returns aggregate summary + top 10 vendors by ITC at risk.
    With vendor_name:    returns invoice-level detail for that specific vendor.

    Args:
        vendor_name: Optional. Partial vendor name to filter (e.g. "RAJSHREE").
                     If None, returns full cross-vendor summary.
        month:       Optional. 3-letter month abbreviation e.g. "Apr", "May", "Jun".
                     Filters GSTR2A by filing period and PR by Month column.

    Returns:
        Reconciliation report with counts, ITC amounts at risk, and vendor breakdown.
    """
    g = _gstr2a.copy()
    p = _pr.copy()

    if month:
        m3 = _m3(month)
        g = g[g["GSTR_1_5_Filing_Period"].apply(_m3) == m3]
        p = p[p["Month"].apply(_m3) == m3]

    if vendor_name:
        g = _vendor_filter(g, vendor_name)
        p = _vendor_filter(p, vendor_name)

    g = _build_keys(g, "GSTIN_of_Supplier",  "Inv_CN_DN_Number_Final")
    p = _build_keys(p, "Vendor_GST_REG",      "Invoice_Number")

    g_keys       = set(g["_key"])
    p_keys       = set(p["_key"])
    matched_keys = p_keys & g_keys
    pr_only_keys = p_keys - g_keys   # ITC at risk
    g_only_keys  = g_keys - p_keys   # not booked in books

    mf = f" | Month: {_m3(month)}" if month else ""

    # ── Summary mode (no vendor filter) ──
    if not vendor_name:
        pr_only = p[p["_key"].isin(pr_only_keys)].copy()
        pr_only["_itc"] = (pr_only["Integrated Tax"].apply(_f)
                           + pr_only["Central Tax"].apply(_f)
                           + pr_only["State Tax"].apply(_f))
        total_itc_risk = pr_only["_itc"].sum()

        lines = [f"=== ITC RECONCILIATION SUMMARY{mf} ===\n"]
        lines.append(f"  PR Invoices with valid GSTIN : {len(p_keys):>6}")
        lines.append(f"  GSTR2A Invoices              : {len(g_keys):>6}")
        lines.append(f"  Matched (Reconciled)         : {len(matched_keys):>6}")
        lines.append(f"  ITC AT RISK (PR only)        : {len(pr_only_keys):>6}  ₹{total_itc_risk:>14,.2f}")
        lines.append(f"  Not Booked in Books (2A only): {len(g_only_keys):>6}")
        lines.append("")

        if not pr_only.empty:
            top = (pr_only
                   .groupby(["Vendor_GST_REG", "Supplier Name"])
                   .agg(invoices=("_key", "count"), itc_risk=("_itc", "sum"))
                   .reset_index()
                   .sort_values("itc_risk", ascending=False)
                   .head(10))
            lines.append("Top 10 Vendors — Highest ITC at Risk:")
            lines.append(f"  {'Vendor':<40} {'GSTIN':<17} {'Inv':>5} {'ITC at Risk':>14}")
            lines.append("  " + "-" * 80)
            for r in top.to_dict("records"):
                lines.append(f"  {str(r['Supplier Name'])[:38]:<40} {r['Vendor_GST_REG']:<17}"
                              f" {r['invoices']:>5} ₹{r['itc_risk']:>13,.2f}")
        return "\n".join(lines)

    # ── Vendor detail mode ──
    pr_only  = p[p["_key"].isin(pr_only_keys)]
    g_only   = g[g["_key"].isin(g_only_keys)]
    matched  = p[p["_key"].isin(matched_keys)]

    lines = [f"=== RECONCILIATION: {vendor_name.upper()}{mf} ===\n"]
    lines.append(f"  Matched                : {len(matched)}")
    lines.append(f"  ITC at Risk (PR only)  : {len(pr_only)}")
    lines.append(f"  Not Booked (2A only)   : {len(g_only)}")
    lines.append("")

    if not pr_only.empty:
        lines.append("ITC AT RISK — In Purchase Register but MISSING from GSTR2A:")
        lines.append(f"  {'Invoice No':<22} {'Date':<14} {'Taxable':>12} {'IGST':>10} {'CGST':>10} {'SGST':>10}")
        lines.append("  " + "-" * 82)
        for r in pr_only.to_dict("records"):
            lines.append(f"  {str(r.get('Invoice_Number','')):<22}"
                          f"{str(r.get('Invoice_Date_Text','')):<14}"
                          f"₹{_f(r.get('Total Taxable', 0)):>11,.2f}"
                          f"₹{_f(r.get('Integrated Tax', 0)):>9,.2f}"
                          f"₹{_f(r.get('Central Tax', 0)):>9,.2f}"
                          f"₹{_f(r.get('State Tax', 0)):>9,.2f}")
        lines.append("")

    if not g_only.empty:
        lines.append("NOT BOOKED IN BOOKS — In GSTR2A but MISSING from Purchase Register:")
        lines.append(f"  {'Invoice No':<22} {'Date':<14} {'Taxable':>12} {'Total Tax':>12}")
        lines.append("  " + "-" * 62)
        for r in g_only.to_dict("records"):
            lines.append(f"  {str(r.get('Inv_CN_DN_Number_Final','')):<22}"
                          f"{str(r.get('Inv_CN_DN_Date_Original','')):<14}"
                          f"₹{_f(r.get('Taxable_Value_Rs', 0)):>11,.2f}"
                          f"₹{_f(r.get('Total_Tax', 0)):>11,.2f}")
    return "\n".join(lines)


# ── Tool 3: Amount Mismatch Check ─────────────────────────────────────────────

@mcp.tool()
def amount_mismatch_check(vendor_name: str = None, month: str = None) -> str:
    """
    Find invoices where tax/taxable amounts in Purchase Register differ from GSTR2A.

    WHEN TO CALL THIS TOOL
    Use for any question about amount differences or discrepancies between books and GSTR2A:
      - "Where do the amounts differ between my books and GSTR2A?"
      - "Show me amount mismatches" / "Find discrepancies in invoice amounts"
      - "Which invoices have different taxable values?"
      - "Find invoices where IGST / CGST / SGST doesn't match"
      - "Show amount differences for [vendor name]"
      - "Are there any invoices with wrong tax amounts?"
      - "Invoices where value in GSTR2A doesn't match my books"

    NOTE: This tool only checks MATCHED invoices (same GSTIN + Invoice No in both files).
    For invoices that are entirely missing, use itc_reconciliation instead.

    HOW IT WORKS
    1. Identifies invoices present in BOTH files (matched by GSTIN + Invoice Number).
    2. Compares four amounts: Taxable Value, IGST, CGST, SGST.
       GSTR2A columns : Taxable_Value_Rs | IGST_Rs | CGST_Rs | SGST_Rs
       PR columns     : Total Taxable    | Integrated Tax | Central Tax | State Tax
    3. Flags any difference greater than ₹1 (tolerance for rounding errors).

    Without vendor_name: summary of total mismatches + top discrepancies by amount.
    With vendor_name:    invoice-level detail for that vendor (max 50 shown).

    Args:
        vendor_name: Optional. Partial vendor name to filter results.
        month:       Optional. 3-letter month abbreviation e.g. "Apr", "May".

    Returns:
        List of mismatched invoices showing both values, the difference, and total gap.
    """
    g = _gstr2a.copy()
    p = _pr.copy()

    if month:
        m3 = _m3(month)
        g = g[g["GSTR_1_5_Filing_Period"].apply(_m3) == m3]
        p = p[p["Month"].apply(_m3) == m3]

    if vendor_name:
        g = _vendor_filter(g, vendor_name)
        p = _vendor_filter(p, vendor_name)

    g = _build_keys(g, "GSTIN_of_Supplier", "Inv_CN_DN_Number_Final")
    p = _build_keys(p, "Vendor_GST_REG",    "Invoice_Number")

    matched_keys = set(g["_key"]) & set(p["_key"])
    if not matched_keys:
        return "No matched invoices found for the given filter. Cannot check amounts."

    g_m = (g[g["_key"].isin(matched_keys)]
           .drop_duplicates("_key")
           [["_key", "Legal_Name_Of Supplier", "Taxable_Value_Rs", "IGST_Rs", "CGST_Rs",
             "SGST_Rs", "Inv_CN_DN_Number_Final"]])
    p_m = (p[p["_key"].isin(matched_keys)]
           .drop_duplicates("_key")
           [["_key", "Supplier Name", "Total Taxable", "Integrated Tax", "Central Tax",
             "State Tax", "Invoice_Number"]])

    merged = g_m.merge(p_m, on="_key")

    amount_pairs = [
        ("Taxable_Value_Rs", "Total Taxable",  "Taxable Value"),
        ("IGST_Rs",          "Integrated Tax", "IGST"),
        ("CGST_Rs",          "Central Tax",    "CGST"),
        ("SGST_Rs",          "State Tax",      "SGST"),
    ]

    mismatches = []
    for r in merged.to_dict("records"):
        diffs = {}
        for g_col, p_col, label in amount_pairs:
            gv, pv = _f(r[g_col]), _f(r[p_col])
            if abs(gv - pv) > 1.0:
                diffs[label] = {"gstr2a": gv, "pr": pv, "diff": gv - pv}
        if diffs:
            mismatches.append({
                "vendor":  str(r.get("Supplier Name", r.get("Legal_Name_Of Supplier", ""))),
                "invoice": str(r.get("Invoice_Number", r.get("Inv_CN_DN_Number_Final", ""))),
                "diffs":   diffs,
            })

    if not mismatches:
        scope = f" for {vendor_name}" if vendor_name else ""
        mf    = f" in {_m3(month)}" if month else ""
        return (f"No amount mismatches found{scope}{mf}.\n"
                f"All {len(matched_keys)} matched invoices have consistent amounts (within ₹1 rounding).")

    total_gap = sum(abs(d["diff"]) for m in mismatches for d in m["diffs"].values())
    lines = [f"=== AMOUNT MISMATCHES: {len(mismatches)} invoice(s) | Total Gap: ₹{total_gap:,.2f} ===\n"]

    for m in mismatches[:50]:
        lines.append(f"Vendor  : {m['vendor']}")
        lines.append(f"Invoice : {m['invoice']}")
        for field, v in m["diffs"].items():
            direction = "GSTR2A higher" if v["diff"] > 0 else "PR higher"
            lines.append(f"  {field:<14}: GSTR2A ₹{v['gstr2a']:>12,.2f}  |  PR ₹{v['pr']:>12,.2f}"
                          f"  |  Diff ₹{abs(v['diff']):>10,.2f}  ({direction})")
        lines.append("")

    if len(mismatches) > 50:
        lines.append(f"... and {len(mismatches) - 50} more. Pass vendor_name to drill down.")

    return "\n".join(lines)


# ── Tool 4: Vendor Compliance Score ───────────────────────────────────────────

@mcp.tool()
def vendor_compliance_score(vendor_name: str = None) -> str:
    """
    Score each vendor's GST filing compliance and identify non-compliant / defaulter vendors.

    WHEN TO CALL THIS TOOL
    Use for any question about vendor filing behaviour or GST compliance risk:
      - "Which vendors are not filing their GST returns?"
      - "Show me vendor compliance report" / "Vendor compliance scorecard"
      - "Which suppliers are non-compliant?" / "Who are the defaulters?"
      - "How compliant is [vendor name]?" / "What is the filing score of [vendor]?"
      - "Which vendors should I stop buying from due to GST risk?"
      - "Show vendors with low compliance score"
      - "Which suppliers are consistently not filing?"
      - "Identify high-risk vendors for ITC reversal"
      - "List vendors who filed vs not filed"

    HOW IT WORKS
    Uses the 'GSTR Filed' column from Purchase Register (Y = filed, N = not filed).
    For each vendor:
      Compliance % = (months where GSTR Filed = Y) / (total months in PR) × 100
    Risk categories:
      HIGH RISK  — 0%       (never filed, full defaulter)
      MEDIUM     — 1–49%    (filed sometimes, unreliable)
      LOW RISK   — 50–79%   (mostly filing, occasional gaps)
      COMPLIANT  — 80–100%  (consistent filer)

    Without vendor_name: full scorecard for all vendors, sorted worst-first.
    With vendor_name:    month-by-month breakdown for that specific vendor.

    Args:
        vendor_name: Optional. Partial name to inspect a specific vendor in detail.
                     If None, returns scorecard for all vendors.

    Returns:
        Compliance scores, risk categories, months filed/total, and ITC at risk per vendor.
    """
    p = _pr.copy()
    p = p[p["Vendor_GST_REG"].notna()
          & ~p["Vendor_GST_REG"].str.strip().isin(["", "nan"])].copy()

    if vendor_name:
        p = _vendor_filter(p, vendor_name)

    p["_m3"]    = p["Month"].apply(_m3)
    p["_filed"] = p["GSTR Filed"].fillna("N").str.strip().str.upper()
    p["_itc"]   = (p["Integrated Tax"].apply(_f)
                   + p["Central Tax"].apply(_f)
                   + p["State Tax"].apply(_f))

    vm = (p.groupby(["Vendor_GST_REG", "Supplier Name", "_m3"])
          .agg(filed=("_filed", lambda x: "Y" if "Y" in x.values else "N"),
               itc=("_itc", "sum"))
          .reset_index())

    summaries = []
    for (gstin, name), grp in vm.groupby(["Vendor_GST_REG", "Supplier Name"]):
        total   = len(grp)
        filed   = int((grp["filed"] == "Y").sum())
        at_risk = grp[grp["filed"] == "N"]["itc"].sum()
        score   = filed / total * 100 if total > 0 else 0
        risk    = ("HIGH RISK"  if score == 0
                   else "MEDIUM"    if score < 50
                   else "LOW RISK"  if score < 80
                   else "COMPLIANT")
        summaries.append({"gstin": gstin, "name": str(name), "total": total,
                           "filed": filed, "score": score, "risk": risk,
                           "at_risk": at_risk, "_grp": grp})

    summaries.sort(key=lambda x: x["score"])

    if not summaries:
        return "No vendor data found for the given filter."

    # ── Single vendor detail mode ──
    if vendor_name:
        v = summaries[0]
        month_order = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
        grp = v["_grp"].copy()
        grp["_sort"] = grp["_m3"].apply(lambda m: month_order.index(m) if m in month_order else 99)
        grp = grp.sort_values("_sort")

        lines = [f"=== COMPLIANCE DETAIL: {v['name']} ===\n"]
        lines.append(f"  GSTIN            : {v['gstin']}")
        lines.append(f"  Compliance Score : {v['score']:.0f}%  [{v['risk']}]")
        lines.append(f"  Months Filed     : {v['filed']} / {v['total']}")
        lines.append(f"  ITC at Risk      : ₹{v['at_risk']:,.2f}\n")
        lines.append(f"  {'Month':<8} {'Filed?':<10} {'ITC Amount':>14}  {'Status'}")
        lines.append("  " + "-" * 45)
        for r in grp.to_dict("records"):
            status = "OK" if r["filed"] == "Y" else "ITC AT RISK"
            lines.append(f"  {r['_m3']:<8} {r['filed']:<10} ₹{r['itc']:>13,.2f}  {status}")
        return "\n".join(lines)

    # ── Full scorecard mode ──
    lines = ["=== VENDOR COMPLIANCE SCORECARD ===\n"]
    lines.append(f"  {'Vendor':<42} {'GSTIN':<17} {'Score':>6}  {'Risk':<10} {'Months':>8}  {'ITC at Risk':>14}")
    lines.append("  " + "-" * 103)

    for v in summaries:
        lines.append(f"  {v['name'][:40]:<42} {v['gstin']:<17}"
                      f" {v['score']:>5.0f}%  {v['risk']:<10}"
                      f" {v['filed']:>3}/{v['total']:<4}"
                      f" ₹{v['at_risk']:>13,.2f}")

    total_risk = sum(v["at_risk"] for v in summaries)
    non_compliant = sum(1 for v in summaries if v["score"] < 80)
    lines.append("  " + "-" * 103)
    lines.append(f"\n  Total vendors        : {len(summaries)}")
    lines.append(f"  Non-compliant (<80%) : {non_compliant}")
    lines.append(f"  Total ITC at Risk    : ₹{total_risk:,.2f}")
    return "\n".join(lines)


# ── Tool 5: Duplicate Invoice Check ───────────────────────────────────────────

@mcp.tool()
def duplicate_invoice_check(source: str = "both") -> str:
    """
    Detect invoices that appear more than once within GSTR2A or the Purchase Register.

    WHEN TO CALL THIS TOOL
    Use for any question about duplicate entries, double booking, or ITC double-claim risk:
      - "Are there any duplicate invoices?" / "Find duplicate entries"
      - "Check for double-booked invoices" / "Double booking check"
      - "Are there any invoices entered twice?"
      - "Which invoices appear more than once in GSTR2A / Purchase Register?"
      - "Find repeated invoice numbers"
      - "Are there any ITC double claims?" / "Double ITC risk"
      - "Duplicate invoice risk report"

    HOW IT WORKS
    Match key = GSTIN + normalised Invoice Number.
    Any key appearing more than once within the same file is a duplicate.

    In GSTR2A   : duplicates may mean the supplier reported the same invoice twice,
                  or there are amendment/revised entries to investigate.
    In PR (books): duplicates likely indicate double booking — ITC may be overclaimed.

    Args:
        source: Which file to check.
                "both"   — check GSTR2A and Purchase Register (default)
                "gstr2a" — check only GSTR2A
                "pr"     — check only Purchase Register

    Returns:
        Duplicate groups with vendor name, invoice number, occurrence count, and tax impact.
    """
    lines     = []
    found_any = False

    def _check(df, gstin_col, inv_col, name_col, tax_col, label):
        nonlocal found_any
        d      = _build_keys(df, gstin_col, inv_col)
        counts = d["_key"].value_counts()
        dupes  = counts[counts > 1].index.tolist()

        lines.append(f"=== {label} ===")
        if not dupes:
            lines.append("  No duplicate invoices found.\n")
            return

        found_any = True
        lines.append(f"  {len(dupes)} duplicate invoice group(s) found:\n")
        for key in dupes[:30]:
            grp  = d[d["_key"] == key]
            name = str(grp[name_col].iloc[0])[:42]
            inv  = str(grp[inv_col].iloc[0])
            tax  = grp[tax_col].apply(_f).sum()
            months = ", ".join(sorted(
                grp["GSTR_1_5_Filing_Period"].apply(_m3).unique().tolist()
                if "GSTR_1_5_Filing_Period" in grp.columns
                else grp["Month"].apply(_m3).unique().tolist()
            ))
            lines.append(f"  Vendor  : {name}")
            lines.append(f"  Invoice : {inv}  |  Appears {len(grp)}x  |  Total Tax: ₹{tax:,.2f}  |  Months: {months}")
            lines.append("")

        if len(dupes) > 30:
            lines.append(f"  ... and {len(dupes) - 30} more duplicate groups.\n")

    src = source.lower()
    if src in ("both", "gstr2a"):
        _check(_gstr2a, "GSTIN_of_Supplier", "Inv_CN_DN_Number_Final",
               "Legal_Name_Of Supplier", "Total_Tax", "GSTR2A DUPLICATES")
    if src in ("both", "pr"):
        _check(_pr, "Vendor_GST_REG", "Invoice_Number",
               "Supplier Name", "Total_Tax", "PURCHASE REGISTER DUPLICATES")

    if not found_any:
        return "No duplicate invoices found. Both files are clean."

    return "\n".join(lines)


# ── Tool 6: Monthly ITC Summary ────────────────────────────────────────────────

@mcp.tool()
def monthly_itc_summary(month: str = None) -> str:
    """
    Compare month-wise ITC available in GSTR2A against ITC booked in Purchase Register.

    WHEN TO CALL THIS TOOL
    Use for any question about month-wise ITC analysis or tax summary by period:
      - "Give me a month-wise ITC summary" / "Monthly ITC report"
      - "How much ITC is available vs booked each month?"
      - "Show me the ITC gap by month" / "Month-wise tax reconciliation"
      - "Which months have the highest unreconciled ITC?"
      - "What is the total ITC available for [month]?"
      - "How much ITC did we book in [month]?"
      - "Show me ITC utilisation by month"
      - "Month-wise purchase tax comparison"
      - "Which month has the biggest mismatch?"

    HOW IT WORKS
    GSTR2A  → groups by GSTR-1/5 Filing Period (e.g. 'Apr-21'),
              sums Total_Tax = IGST + CGST + SGST → labelled "ITC Available"
    PR      → groups by Month column (e.g. 'Apr'),
              sums Total_Tax → labelled "ITC Booked in Books"

    Gap = ITC Available (GSTR2A) − ITC Booked (PR)
      Positive gap → More ITC available in GSTR2A than booked → MISSED ITC opportunity
      Negative gap → More booked in PR than in GSTR2A        → ITC AT RISK (vendor not filed)

    Args:
        month: Optional. 3-letter month abbreviation e.g. "Apr", "May", "Jun".
               If None, shows all available months sorted chronologically.

    Returns:
        Month-wise table: ITC Available | ITC Booked | Gap | Status, with totals row.
    """
    g = _gstr2a.copy()
    p = _pr.copy()

    g["_m"]   = g["GSTR_1_5_Filing_Period"].apply(_m3)
    g["_tax"] = g["Total_Tax"].apply(_f)
    g_monthly = (g[g["_m"] != ""]
                 .groupby("_m")["_tax"].sum()
                 .reset_index()
                 .rename(columns={"_m": "month", "_tax": "gstr2a"}))

    p["_m"]   = p["Month"].apply(_m3)
    p["_tax"] = p["Total_Tax"].apply(_f)
    p_monthly = (p[p["_m"] != ""]
                 .groupby("_m")["_tax"].sum()
                 .reset_index()
                 .rename(columns={"_m": "month", "_tax": "pr"}))

    df = g_monthly.merge(p_monthly, on="month", how="outer").fillna(0)
    df["gap"] = df["gstr2a"] - df["pr"]

    order     = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
    df["_s"]  = df["month"].apply(lambda m: order.index(m) if m in order else 99)
    df        = df.sort_values("_s").drop(columns=["_s"])

    if month:
        m3 = _m3(month)
        df = df[df["month"] == m3]
        if df.empty:
            return f"No data found for month '{month}'."

    lines = ["=== MONTH-WISE ITC SUMMARY ===\n"]
    lines.append(f"  {'Month':<8} {'ITC in GSTR2A':>16}  {'ITC in PR (Books)':>18}  {'Gap':>14}  Status")
    lines.append("  " + "-" * 68)

    for r in df.to_dict("records"):
        gap    = r["gap"]
        status = ("MISSED ITC"      if gap >  100
                  else "ITC AT RISK"    if gap < -100
                  else "OK")
        lines.append(f"  {r['month']:<8}"
                      f" ₹{r['gstr2a']:>15,.2f}"
                      f"  ₹{r['pr']:>17,.2f}"
                      f"  ₹{gap:>13,.2f}"
                      f"  {status}")

    lines.append("  " + "-" * 68)
    tg   = df["gstr2a"].sum()
    tp   = df["pr"].sum()
    tgap = df["gap"].sum()
    lines.append(f"  {'TOTAL':<8} ₹{tg:>15,.2f}  ₹{tp:>17,.2f}  ₹{tgap:>13,.2f}")

    lines.append("")
    if tgap > 0:
        lines.append(f"  Note: ₹{tgap:,.2f} of ITC available in GSTR2A is not yet booked in Purchase Register.")
    elif tgap < 0:
        lines.append(f"  Note: ₹{abs(tgap):,.2f} booked in PR has no matching GSTR2A entry — at risk of reversal.")

    return "\n".join(lines)


if __name__ == "__main__":
    mcp.run()
