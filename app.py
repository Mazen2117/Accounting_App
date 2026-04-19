import streamlit as st
import pandas as pd
import altair as alt
import openpyxl
import io
from datetime import datetime
from copy import copy

# ── Hardcoded account type classification by 3-digit prefix ─────────────────
ACCOUNT_TYPE_BY_PREFIX = {
    "101": "Asset",
    "102": "Asset",
    "103": "Asset",
    "104": "Asset",
    "105": "Asset",
    "201": "Equity",
    "202": "Liability",
    "203": "Liability",
    "301": "Expense",
    "302": "Expense",
    "401": "Revenue",
    "402": "Revenue",
}


def get_account_type(code: str) -> str:
    """Return the account type for a 9-digit code based on its 3-digit prefix."""
    prefix = str(code).strip()[:3]
    return ACCOUNT_TYPE_BY_PREFIX.get(prefix, "Other")


st.set_page_config(page_title="Tree Accounting Pro", layout="wide")
st.title("Accounting System")

uploaded_file = st.file_uploader("Upload Your Cleaned Excel File", type=["xlsx"])


# ── Save updated Excel back to session (in-memory) ─────────────────────────────
def save_to_excel_bytes():
    """Rebuild the Excel workbook bytes from session state, preserving all other sheets."""
    raw_bytes = st.session_state.original_file_bytes
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes))

    # ── Overwrite 'Entry' sheet ────────────────────────────────────────────────
    if "Entry" in wb.sheetnames:
        ws = wb["Entry"]
        ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.create_sheet("Entry")

    df_e = st.session_state.df_entries.fillna("")
    # Write header
    for col_idx, col_name in enumerate(df_e.columns, 1):
        ws.cell(row=1, column=col_idx, value=col_name)
    # Write rows
    for row_idx, row in df_e.iterrows():
        for col_idx, val in enumerate(row, 1):
            ws.cell(row=row_idx + 2, column=col_idx, value=val if not pd.isna(val) else "")

    # ── Overwrite 'Trial Balance' sheet ───────────────────────────────────────
    if "Trial Balance" in wb.sheetnames:
        ws_tb = wb["Trial Balance"]
        ws_tb.delete_rows(1, ws_tb.max_row)
    else:
        ws_tb = wb.create_sheet("Trial Balance")

    df_tb = st.session_state.df_trial_display
    for col_idx, col_name in enumerate(df_tb.columns, 1):
        ws_tb.cell(row=1, column=col_idx, value=col_name)
    for row_idx, row in df_tb.iterrows():
        for col_idx, val in enumerate(row, 1):
            ws_tb.cell(row=row_idx + 2, column=col_idx, value=val)

    # ── Overwrite 'Beg Balances' sheet ────────────────────────────────────────
    sheet_name_beg = "Beg Balances"
    if sheet_name_beg in wb.sheetnames:
        ws_beg = wb[sheet_name_beg]
        ws_beg.delete_rows(1, ws_beg.max_row)
    else:
        ws_beg = wb.create_sheet(sheet_name_beg)

    df_beg = st.session_state.manual_beg_balances
    for col_idx, col_name in enumerate(df_beg.columns, 1):
        ws_beg.cell(row=1, column=col_idx, value=col_name)
    for row_idx, row in df_beg.iterrows():
        for col_idx, val in enumerate(row, 1):
            ws_beg.cell(row=row_idx + 2, column=col_idx, value=val)

    # ── Overwrite 'Income Statement' snapshot sheet ───────────────────────────
    sn_is = "Incone Statement"
    if sn_is in wb.sheetnames:
        ws_is = wb[sn_is]
        ws_is.delete_rows(1, ws_is.max_row)
    else:
        ws_is = wb.create_sheet(sn_is)

    df_is = st.session_state.df_is_snapshot
    for col_idx, col_name in enumerate(df_is.columns, 1):
        ws_is.cell(row=1, column=col_idx, value=col_name)
    for row_idx, row in df_is.iterrows():
        for col_idx, val in enumerate(row, 1):
            ws_is.cell(row=row_idx + 2, column=col_idx, value=val)

    # ── Overwrite 'Balance Sheet' snapshot sheet ──────────────────────────────
    sn_bs = "Balance Sheet"
    if sn_bs in wb.sheetnames:
        ws_bs = wb[sn_bs]
        ws_bs.delete_rows(1, ws_bs.max_row)
    else:
        ws_bs = wb.create_sheet(sn_bs)

    df_bs = st.session_state.df_bs_snapshot
    for col_idx, col_name in enumerate(df_bs.columns, 1):
        ws_bs.cell(row=1, column=col_idx, value=col_name)
    for row_idx, row in df_bs.iterrows():
        for col_idx, val in enumerate(row, 1):
            ws_bs.cell(row=row_idx + 2, column=col_idx, value=val)

    # ── Preserve the ORIGINAL Trial Balance (clean beg balances) ───────────
    sn_orig_tb = "Original Trial Balance"
    if sn_orig_tb in wb.sheetnames:
        ws_otb = wb[sn_orig_tb]
        ws_otb.delete_rows(1, ws_otb.max_row)
    else:
        ws_otb = wb.create_sheet(sn_orig_tb)

    df_otb = st.session_state.df_trial_orig
    for col_idx, col_name in enumerate(df_otb.columns, 1):
        ws_otb.cell(row=1, column=col_idx, value=col_name)
    for row_idx, row in df_otb.iterrows():
        for col_idx, val in enumerate(row, 1):
            ws_otb.cell(row=row_idx + 2, column=col_idx, value=val)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


def auto_save():
    """Recalculate trial display and persist everything to session bytes."""
    _rebuild_trial()
    st.session_state.saved_file_bytes = save_to_excel_bytes()


def _rebuild_trial():
    """Recompute final_trial and store it in session for saving."""
    entries = st.session_state.df_entries.copy()
    entries["Dr"] = pd.to_numeric(entries["Dr"], errors="coerce").fillna(0)
    entries["Cr"] = pd.to_numeric(entries["Cr"], errors="coerce").fillna(0)
    entries["Code"] = entries["Code"].astype(str).str.strip()

    expanded_moves = []
    for _, row in entries.iterrows():
        c = row["Code"]
        if len(c) == 9:
            for lv in [c[0], c[:3], c[:6], c]:
                expanded_moves.append({"Code": lv, "Dr": row["Dr"], "Cr": row["Cr"]})

    movements = (
        pd.DataFrame(expanded_moves)
        .groupby("Code")
        .agg({"Dr": "sum", "Cr": "sum"})
        .reset_index()
        if expanded_moves
        else pd.DataFrame(columns=["Code", "Dr", "Cr"])
    )
    movements.columns = ["Code", "Move_Dr", "Move_Cr"]

    manual_beg_raw = st.session_state.manual_beg_balances
    expanded_beg = []
    for _, row in manual_beg_raw.iterrows():
        c = str(row["Code"])
        if len(c) == 9:
            for lv in [c[0], c[:3], c[:6], c]:
                expanded_beg.append(
                    {"Code": lv, "Beg_Dr": row["Beg_Dr"], "Beg_Cr": row["Beg_Cr"]}
                )

    manual_beg_sum = (
        pd.DataFrame(expanded_beg)
        .groupby("Code")
        .agg({"Beg_Dr": "sum", "Beg_Cr": "sum"})
        .reset_index()
        if expanded_beg
        else pd.DataFrame(columns=["Code", "Beg_Dr", "Beg_Cr"])
    )

    trial_beg_ex = st.session_state.df_trial_orig.copy()
    trial_beg_ex["Beg_Dr_Ex"] = pd.to_numeric(
        trial_beg_ex.iloc[:, 2], errors="coerce"
    ).fillna(0)
    trial_beg_ex["Beg_Cr_Ex"] = pd.to_numeric(
        trial_beg_ex.iloc[:, 3], errors="coerce"
    ).fillna(0)

    trial_combined_beg = pd.merge(
        trial_beg_ex[["Code", "Beg_Dr_Ex", "Beg_Cr_Ex"]],
        manual_beg_sum,
        on="Code",
        how="outer",
    ).fillna(0)
    trial_combined_beg["Beg_Dr_Agg"] = (
        trial_combined_beg["Beg_Dr_Ex"] + trial_combined_beg["Beg_Dr"]
    )
    trial_combined_beg["Beg_Cr_Agg"] = (
        trial_combined_beg["Beg_Cr_Ex"] + trial_combined_beg["Beg_Cr"]
    )

    base_tree = st.session_state.df_codes_base.copy()
    final_trial = pd.merge(
        base_tree,
        trial_combined_beg[["Code", "Beg_Dr_Agg", "Beg_Cr_Agg"]],
        on="Code",
        how="left",
    ).fillna(0)
    final_trial = pd.merge(final_trial, movements, on="Code", how="left").fillna(0)

    final_trial["Total_Dr"] = final_trial["Beg_Dr_Agg"] + final_trial["Move_Dr"]
    final_trial["Total_Cr"] = final_trial["Beg_Cr_Agg"] + final_trial["Move_Cr"]
    final_trial["Final_Dr"] = (final_trial["Total_Dr"] - final_trial["Total_Cr"]).clip(
        lower=0
    )
    final_trial["Final_Cr"] = (final_trial["Total_Cr"] - final_trial["Total_Dr"]).clip(
        lower=0
    )

    st.session_state.final_trial = final_trial

    # ── Classify accounts using hardcoded prefix mapping ────────────────────
    final_trial_typed = final_trial.copy()
    final_trial_typed["acc_type"] = final_trial_typed["Code"].apply(get_account_type)

    def _snap(acc_type_val):
        return final_trial_typed[
            (final_trial_typed["acc_type"] == acc_type_val)
            & (final_trial_typed["Code"].str.len() == 9)
        ].copy()

    # ── Build Income Statement snapshot ───────────────────────────────────────
    rev_snap = _snap("Revenue")
    exp_snap = _snap("Expense")
    rev_snap["Amount"] = rev_snap["Final_Cr"] - rev_snap["Final_Dr"]
    exp_snap["Amount"] = exp_snap["Final_Dr"] - exp_snap["Final_Cr"]

    _total_rev = rev_snap["Amount"].sum()
    _total_exp = exp_snap["Amount"].sum()
    _net_income = _total_rev - _total_exp

    is_rows = []
    is_rows.append({"Section": "REVENUE", "Code": "", "Account Name": "", "Amount": ""})
    for _, r in rev_snap[["Code", "Account Name", "Amount"]].iterrows():
        is_rows.append(
            {
                "Section": "",
                "Code": r["Code"],
                "Account Name": r["Account Name"],
                "Amount": r["Amount"],
            }
        )
    is_rows.append(
        {
            "Section": "Total Revenue",
            "Code": "",
            "Account Name": "",
            "Amount": _total_rev,
        }
    )
    is_rows.append({"Section": "", "Code": "", "Account Name": "", "Amount": ""})
    is_rows.append(
        {"Section": "EXPENSES", "Code": "", "Account Name": "", "Amount": ""}
    )
    for _, r in exp_snap[["Code", "Account Name", "Amount"]].iterrows():
        is_rows.append(
            {
                "Section": "",
                "Code": r["Code"],
                "Account Name": r["Account Name"],
                "Amount": r["Amount"],
            }
        )
    is_rows.append(
        {
            "Section": "Total Expenses",
            "Code": "",
            "Account Name": "",
            "Amount": _total_exp,
        }
    )
    is_rows.append({"Section": "", "Code": "", "Account Name": "", "Amount": ""})
    is_rows.append(
        {
            "Section": "NET INCOME" if _net_income >= 0 else "NET LOSS",
            "Code": "",
            "Account Name": "",
            "Amount": _net_income,
        }
    )
    st.session_state.df_is_snapshot = pd.DataFrame(is_rows)

    # ── Build Balance Sheet snapshot ───────────────────────────────────────────
    asset_snap = _snap("Asset")
    liab_snap  = _snap("Liability")
    eq_snap    = _snap("Equity")
    asset_snap["Amount"] = asset_snap["Final_Dr"] - asset_snap["Final_Cr"]
    liab_snap["Amount"] = liab_snap["Final_Cr"] - liab_snap["Final_Dr"]
    eq_snap["Amount"] = eq_snap["Final_Cr"] - eq_snap["Final_Dr"]

    _total_assets = asset_snap["Amount"].sum()
    _total_liab = liab_snap["Amount"].sum()
    _total_eq = eq_snap["Amount"].sum()
    _total_le = _total_liab + _total_eq + _net_income

    bs_rows = []
    bs_rows.append({"Section": "ASSETS", "Code": "", "Account Name": "", "Amount": ""})
    for _, r in asset_snap[["Code", "Account Name", "Amount"]].iterrows():
        bs_rows.append(
            {
                "Section": "",
                "Code": r["Code"],
                "Account Name": r["Account Name"],
                "Amount": r["Amount"],
            }
        )
    bs_rows.append(
        {
            "Section": "Total Assets",
            "Code": "",
            "Account Name": "",
            "Amount": _total_assets,
        }
    )
    bs_rows.append({"Section": "", "Code": "", "Account Name": "", "Amount": ""})
    bs_rows.append(
        {"Section": "LIABILITIES", "Code": "", "Account Name": "", "Amount": ""}
    )
    for _, r in liab_snap[["Code", "Account Name", "Amount"]].iterrows():
        bs_rows.append(
            {
                "Section": "",
                "Code": r["Code"],
                "Account Name": r["Account Name"],
                "Amount": r["Amount"],
            }
        )
    bs_rows.append(
        {
            "Section": "Total Liabilities",
            "Code": "",
            "Account Name": "",
            "Amount": _total_liab,
        }
    )
    bs_rows.append({"Section": "", "Code": "", "Account Name": "", "Amount": ""})
    bs_rows.append({"Section": "EQUITY", "Code": "", "Account Name": "", "Amount": ""})
    for _, r in eq_snap[["Code", "Account Name", "Amount"]].iterrows():
        bs_rows.append(
            {
                "Section": "",
                "Code": r["Code"],
                "Account Name": r["Account Name"],
                "Amount": r["Amount"],
            }
        )
    bs_rows.append(
        {"Section": "Total Equity", "Code": "", "Account Name": "", "Amount": _total_eq}
    )
    bs_rows.append(
        {
            "Section": "Net Income (Current Period)"
            if _net_income >= 0
            else "Net Loss (Current Period)",
            "Code": "",
            "Account Name": "",
            "Amount": _net_income,
        }
    )
    bs_rows.append(
        {
            "Section": "Total Liabilities + Equity",
            "Code": "",
            "Account Name": "",
            "Amount": _total_le,
        }
    )
    bs_rows.append({"Section": "", "Code": "", "Account Name": "", "Amount": ""})
    balanced = abs(_total_assets - _total_le) < 0.01
    bs_rows.append(
        {
            "Section": "✅ BALANCED"
            if balanced
            else f"⚠️ DIFFERENCE: {_total_assets - _total_le:,.2f}",
            "Code": "",
            "Account Name": "Assets = Liabilities + Equity + Net Income",
            "Amount": "",
        }
    )
    st.session_state.df_bs_snapshot = pd.DataFrame(bs_rows)

    # Build display version for saving
    mask = (
        (final_trial["Beg_Dr_Agg"] != 0)
        | (final_trial["Beg_Cr_Agg"] != 0)
        | (final_trial["Move_Dr"] != 0)
        | (final_trial["Move_Cr"] != 0)
    )
    report = final_trial[mask].copy()
    report["Beg Dr Display"] = report.apply(
        lambda x: x["Beg_Dr_Agg"] if len(str(x["Code"])) == 9 else 0, axis=1
    )
    report["Beg Cr Display"] = report.apply(
        lambda x: x["Beg_Cr_Agg"] if len(str(x["Code"])) == 9 else 0, axis=1
    )

    st.session_state.df_trial_display = (
        pd.DataFrame(
            {
                "Code": report["Code"],
                "Account Name": report["Account Name"],
                "Beg Dr": report["Beg Dr Display"],
                "Beg Cr": report["Beg Cr Display"],
                "Move Dr": report["Move_Dr"],
                "Move Cr": report["Move_Cr"],
                "Total Dr": report["Total_Dr"],
                "Total Cr": report["Total_Cr"],
                "Final Dr": report["Final_Dr"],
                "Final Cr": report["Final_Cr"],
            }
        )
        .sort_values("Code")
        .reset_index(drop=True)
    )


if uploaded_file:
    try:

        def get_clean_df(file_bytes, sheet_name):
            df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name)
            df = df.dropna(how="all").reset_index(drop=True)
            if df.columns.str.contains("Unnamed").any():
                for i in range(len(df)):
                    row_vals = [str(v).lower() for v in df.iloc[i].values]
                    if "code" in row_vals or "account" in row_vals:
                        df.columns = df.iloc[i].astype(str).str.strip()
                        df = df.iloc[i + 1 :].reset_index(drop=True)
                        break
            df.columns = [str(c).strip() for c in df.columns]
            return df

        # Store original file bytes once
        if "original_file_bytes" not in st.session_state:
            st.session_state.original_file_bytes = uploaded_file.read()
        file_bytes = st.session_state.original_file_bytes

        if "df_entries" not in st.session_state:
            st.session_state.df_entries = get_clean_df(file_bytes, "Entry")

        if "manual_beg_balances" not in st.session_state:
            try:
                st.session_state.manual_beg_balances = get_clean_df(
                    file_bytes, "Beg Balances"
                )
            except Exception:
                st.session_state.manual_beg_balances = pd.DataFrame(
                    columns=["Code", "Beg_Dr", "Beg_Cr"]
                )

        df_codes = get_clean_df(file_bytes, "Accounts Codes (2)")
        # Prefer the preserved clean "Original Trial Balance" sheet;
        # fall back to "Trial Balance" for first-time uploads.
        try:
            df_trial_orig = get_clean_df(file_bytes, "Original Trial Balance")
        except Exception:
            df_trial_orig = get_clean_df(file_bytes, "Trial Balance")

        df_codes["code"] = df_codes["code"].astype(str).str.strip()
        df_trial_orig["Code"] = df_trial_orig["Code"].astype(str).str.strip()

        code_col_tree = "code"
        name_col_tree = [c for c in df_codes.columns if "name" in c.lower()][0]

        # Store for rebuild function
        st.session_state.df_trial_orig = df_trial_orig
        base_tree = df_codes[[code_col_tree, name_col_tree]].copy()
        base_tree.columns = ["Code", "Account Name"]
        st.session_state.df_codes_base = base_tree
        st.session_state.df_codes_full = df_codes
        st.session_state.code_col_tree = code_col_tree
        st.session_state.name_col_tree = name_col_tree

        # Initialize saved bytes if not present
        if "saved_file_bytes" not in st.session_state:
            _rebuild_trial()
            st.session_state.saved_file_bytes = save_to_excel_bytes()

        # ── Build lookup helpers for compound entry ────────────────────────────
        leaf_codes_df = df_codes[df_codes[code_col_tree].str.len() == 9]
        leaf_code_list = leaf_codes_df[code_col_tree].tolist()
        # Map code -> account name for display
        code_to_name = dict(
            zip(
                leaf_codes_df[code_col_tree],
                leaf_codes_df[name_col_tree],
            )
        )
        # Build display labels: "code — name"
        leaf_options_display = [
            f"{c} — {code_to_name[c]}" for c in leaf_code_list
        ]

        # ══════════════════════════════════════════════════════════════════════
        #  SIDEBAR
        # ══════════════════════════════════════════════════════════════════════
        st.sidebar.header("Data Entry")

        # ── Export button ──────────────────────────────────────────────────────
        st.sidebar.markdown("---")
        st.sidebar.markdown("### 💾 Export Updated File")
        export_bytes = st.session_state.saved_file_bytes
        now_str = datetime.now().strftime("%Y%m%d_%H%M%S")
        st.sidebar.download_button(
            label="⬇️ Download Updated Excel",
            data=export_bytes,
            file_name=f"accounting_updated_{now_str}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

        last_saved = st.session_state.get("last_saved_time", None)
        if last_saved:
            st.sidebar.caption(f"✅ Last auto-saved: {last_saved}")
        else:
            st.sidebar.caption("💡 Changes are saved automatically.")

        st.sidebar.markdown("---")



        # ── Set Initial Balances (Beg) ─────────────────────────────────────────
        with st.sidebar.expander("Set Initial Balances (Beg)"):
            df_codes_s = st.session_state.df_codes_full
            leaf_only_beg = df_codes_s[df_codes_s[code_col_tree].str.len() == 9]
            all_options_beg = leaf_only_beg[code_col_tree].tolist()

            with st.form("beg_balance_form"):
                target_code = st.selectbox(
                    "Select Account (9 digits only)", all_options_beg
                )
                b_dr = st.number_input("Beginning Debit", min_value=0.0)
                b_cr = st.number_input("Beginning Credit", min_value=0.0)
                if st.form_submit_button("Update Balance"):
                    st.session_state.manual_beg_balances = (
                        st.session_state.manual_beg_balances[
                            st.session_state.manual_beg_balances["Code"] != target_code
                        ]
                    )
                    new_beg = pd.DataFrame(
                        [{"Code": target_code, "Beg_Dr": b_dr, "Beg_Cr": b_cr}]
                    )
                    st.session_state.manual_beg_balances = pd.concat(
                        [st.session_state.manual_beg_balances, new_beg],
                        ignore_index=True,
                    )
                    st.session_state.last_saved_time = datetime.now().strftime(
                        "%H:%M:%S"
                    )
                    auto_save()
                    st.success(f"✅ Updated {target_code} — Auto-saved!")
                    st.rerun()

        # ══════════════════════════════════════════════════════════════════════
        #  COMPOUND JOURNAL ENTRY  (replaces old simple entry)
        # ══════════════════════════════════════════════════════════════════════
        with st.sidebar.expander("📝 Post Journal Entry (Simple / Compound)", expanded=False):
            st.caption("Add as many debit and credit lines as needed. Total Dr must equal Total Cr.")

            # --- Number of lines state ---
            if "n_dr_lines" not in st.session_state:
                st.session_state.n_dr_lines = 1
            if "n_cr_lines" not in st.session_state:
                st.session_state.n_cr_lines = 1

            col_add_dr, col_add_cr = st.columns(2)
            with col_add_dr:
                if st.button("➕ Add Debit Line", use_container_width=True):
                    st.session_state.n_dr_lines += 1
                    st.rerun()
            with col_add_cr:
                if st.button("➕ Add Credit Line", use_container_width=True):
                    st.session_state.n_cr_lines += 1
                    st.rerun()

            with st.form("compound_entry_form"):
                entry_date = st.date_input("Date", datetime.now())
                explanation = st.text_input("Explanation / Narration")

                st.markdown("#### 🔴 Debit Side")
                dr_entries = []
                for i in range(st.session_state.n_dr_lines):
                    c1, c2 = st.columns([3, 1])
                    with c1:
                        dr_acct = st.selectbox(
                            f"Dr Account #{i+1}",
                            options=leaf_code_list,
                            format_func=lambda x: f"{x} — {code_to_name.get(x, '')}",
                            key=f"dr_acct_{i}",
                        )
                    with c2:
                        dr_amt = st.number_input(
                            f"Dr Amount #{i+1}",
                            min_value=0.0,
                            value=0.0,
                            step=0.01,
                            key=f"dr_amt_{i}",
                        )
                    dr_entries.append((dr_acct, dr_amt))

                st.markdown("#### 🟢 Credit Side")
                cr_entries = []
                for i in range(st.session_state.n_cr_lines):
                    c1, c2 = st.columns([3, 1])
                    with c1:
                        cr_acct = st.selectbox(
                            f"Cr Account #{i+1}",
                            options=leaf_code_list,
                            format_func=lambda x: f"{x} — {code_to_name.get(x, '')}",
                            key=f"cr_acct_{i}",
                        )
                    with c2:
                        cr_amt = st.number_input(
                            f"Cr Amount #{i+1}",
                            min_value=0.0,
                            value=0.0,
                            step=0.01,
                            key=f"cr_amt_{i}",
                        )
                    cr_entries.append((cr_acct, cr_amt))

                # ── Live totals summary ────────────────────────────────────────
                total_dr_input = sum(a for _, a in dr_entries)
                total_cr_input = sum(a for _, a in cr_entries)

                st.markdown("---")
                bal_c1, bal_c2, bal_c3 = st.columns(3)
                bal_c1.metric("Total Debit", f"{total_dr_input:,.2f}")
                bal_c2.metric("Total Credit", f"{total_cr_input:,.2f}")
                diff = total_dr_input - total_cr_input
                bal_c3.metric(
                    "Difference",
                    f"{abs(diff):,.2f}",
                    delta="✅ Balanced" if abs(diff) < 0.01 else "❌ Unbalanced",
                    delta_color="normal" if abs(diff) < 0.01 else "inverse",
                )

                submitted = st.form_submit_button("✅ Post Entry", use_container_width=True)

            # ── Process posted compound entry ──────────────────────────────────
            if submitted:
                # Filter out zero-amount lines
                dr_entries_clean = [(c, a) for c, a in dr_entries if a > 0]
                cr_entries_clean = [(c, a) for c, a in cr_entries if a > 0]

                total_dr_clean = sum(a for _, a in dr_entries_clean)
                total_cr_clean = sum(a for _, a in cr_entries_clean)

                errors = []
                if not dr_entries_clean:
                    errors.append("You must have at least one debit line with an amount > 0.")
                if not cr_entries_clean:
                    errors.append("You must have at least one credit line with an amount > 0.")
                if abs(total_dr_clean - total_cr_clean) >= 0.01:
                    errors.append(
                        f"Total Debit ({total_dr_clean:,.2f}) ≠ Total Credit ({total_cr_clean:,.2f}). "
                        "The entry must be balanced."
                    )
                # Check for same account on both sides within a single line pair
                # (allowed in compound entries — only blocked if entire entry has single Dr = single Cr same account)
                if (
                    len(dr_entries_clean) == 1
                    and len(cr_entries_clean) == 1
                    and dr_entries_clean[0][0] == cr_entries_clean[0][0]
                ):
                    errors.append("Debit & Credit cannot be the same account in a simple entry.")

                if errors:
                    for err in errors:
                        st.sidebar.error(err)
                else:
                    # Determine next journal number
                    last_no = pd.to_numeric(
                        st.session_state.df_entries["Journal No."], errors="coerce"
                    ).max()
                    new_journal_no = 1 if pd.isna(last_no) else int(last_no) + 1

                    def get_info(code):
                        info = df_codes[df_codes[code_col_tree] == code].iloc[0]
                        acc_type = get_account_type(code)
                        return info[name_col_tree], acc_type

                    new_rows = []
                    # In a proper database, Date & Explanation should exist on all lines of the same entry.
                    for code, amt in dr_entries_clean:
                        name, acc_type = get_info(code)
                        new_rows.append(
                            {
                                "Date": str(entry_date),
                                "Code": code,
                                "Account name": name,
                                "Dr": amt,
                                "Cr": 0,
                                "Journal No.": new_journal_no,
                                "Explanation": explanation,
                                "Type of Account": acc_type,
                            }
                        )

                    for code, amt in cr_entries_clean:
                        name, acc_type = get_info(code)
                        new_rows.append(
                            {
                                "Date": str(entry_date),
                                "Code": code,
                                "Account name": name,
                                "Dr": 0,
                                "Cr": amt,
                                "Journal No.": new_journal_no,
                                "Explanation": explanation,
                                "Type of Account": acc_type,
                            }
                        )

                    st.session_state.df_entries = pd.concat(
                        [st.session_state.df_entries, pd.DataFrame(new_rows)],
                        ignore_index=True,
                    )

                    # Reset line counters back to 1 for next entry
                    st.session_state.n_dr_lines = 1
                    st.session_state.n_cr_lines = 1

                    st.session_state.last_saved_time = datetime.now().strftime(
                        "%H:%M:%S"
                    )
                    auto_save()
                    st.sidebar.success(
                        f"✅ Journal Entry #{new_journal_no} posted with "
                        f"{len(dr_entries_clean)} Dr line(s) and {len(cr_entries_clean)} Cr line(s) — Auto-saved!"
                    )
                    st.rerun()

            # Reset button
            if st.sidebar.button("🔄 Reset Entry Lines", use_container_width=True):
                st.session_state.n_dr_lines = 1
                st.session_state.n_cr_lines = 1
                st.rerun()

        # ══════════════════════════════════════════════════════════════════════
        #  EDIT JOURNAL ENTRY
        #  المنطق: بنعدّل القيد مباشرة — ممكن نغيّر حسابات، مبالغ،
        #  نحول من simple لـ compound أو العكس بإضافة أو حذف سطور
        #  لازم Dr = Cr قبل الحفظ
        # ══════════════════════════════════════════════════════════════════════
        with st.sidebar.expander("✏️ Edit a Journal Entry", expanded=False):
            st.caption("اختار رقم القيد اللي عايز تعدله — تقدر تضيف أو تحذف سطور وتغيّر الحسابات والمبالغ.")

            je_for_edit = st.session_state.df_entries.copy()
            je_for_edit["Journal No."] = pd.to_numeric(je_for_edit["Journal No."], errors="coerce")

            available_journals_edit = sorted([
                int(j) for j in je_for_edit["Journal No."].dropna().unique()
            ])

            if not available_journals_edit:
                st.info("مفيش قيود متاحة للتعديل دلوقتي.")
            else:
                edit_journal_no = st.selectbox(
                    "اختار رقم القيد",
                    options=available_journals_edit,
                    format_func=lambda x: f"Journal #{x}",
                    key="edit_journal_select",
                )

                # Fetch original lines for the selected journal
                orig_lines_edit = je_for_edit[je_for_edit["Journal No."] == edit_journal_no].copy()
                orig_lines_edit["Dr"] = pd.to_numeric(orig_lines_edit["Dr"], errors="coerce").fillna(0)
                orig_lines_edit["Cr"] = pd.to_numeric(orig_lines_edit["Cr"], errors="coerce").fillna(0)

                st.markdown("**القيد الحالي:**")
                prev_cols_edit = [c for c in ["Code", "Account name", "Dr", "Cr", "Explanation"] if c in orig_lines_edit.columns]
                st.dataframe(orig_lines_edit[prev_cols_edit].reset_index(drop=True), use_container_width=True)

                # ── Initialise edit-line counters from the original entry ──────
                orig_dr_lines = orig_lines_edit[orig_lines_edit["Dr"] > 0]
                orig_cr_lines = orig_lines_edit[orig_lines_edit["Cr"] > 0]

                # Reset counters when switching to a different journal
                if st.session_state.get("_edit_target_jno") != edit_journal_no:
                    st.session_state._edit_target_jno = edit_journal_no
                    st.session_state.edit_n_dr = max(len(orig_dr_lines), 1)
                    st.session_state.edit_n_cr = max(len(orig_cr_lines), 1)

                # ── Add / Remove line buttons ─────────────────────────────────
                st.markdown("---")
                st.markdown("**تعديل عدد السطور:**")
                btn_col1, btn_col2 = st.columns(2)
                with btn_col1:
                    if st.button("➕ Add Debit Line", key="edit_add_dr", use_container_width=True):
                        st.session_state.edit_n_dr += 1
                        st.rerun()
                    if st.session_state.edit_n_dr > 1:
                        if st.button("➖ Remove Last Debit", key="edit_rm_dr", use_container_width=True):
                            st.session_state.edit_n_dr -= 1
                            st.rerun()
                with btn_col2:
                    if st.button("➕ Add Credit Line", key="edit_add_cr", use_container_width=True):
                        st.session_state.edit_n_cr += 1
                        st.rerun()
                    if st.session_state.edit_n_cr > 1:
                        if st.button("➖ Remove Last Credit", key="edit_rm_cr", use_container_width=True):
                            st.session_state.edit_n_cr -= 1
                            st.rerun()

                # ── Edit form ─────────────────────────────────────────────────
                with st.form("edit_entry_form"):
                    orig_date_val = orig_lines_edit["Date"].iloc[0] if not orig_lines_edit.empty else datetime.now()
                    try:
                        orig_date_parsed = pd.to_datetime(orig_date_val).date()
                    except Exception:
                        orig_date_parsed = datetime.now().date()
                    edit_date = st.date_input("التاريخ", orig_date_parsed, key="edit_date")

                    orig_expl = str(orig_lines_edit["Explanation"].iloc[0]) if not orig_lines_edit.empty else ""
                    edit_explanation = st.text_input("الشرح / البيان", value=orig_expl, key="edit_expl")

                    # ── Debit lines ───────────────────────────────────────────
                    st.markdown("#### 🔴 Debit Side")
                    edit_dr_entries = []
                    orig_dr_list = orig_dr_lines[["Code", "Dr"]].values.tolist()
                    for i in range(st.session_state.edit_n_dr):
                        c1, c2 = st.columns([3, 1])
                        # Default values from original if available
                        default_code = str(orig_dr_list[i][0]) if i < len(orig_dr_list) else leaf_code_list[0]
                        default_amt = float(orig_dr_list[i][1]) if i < len(orig_dr_list) else 0.0
                        default_idx = leaf_code_list.index(default_code) if default_code in leaf_code_list else 0
                        with c1:
                            ed_dr_acct = st.selectbox(
                                f"Dr Account #{i+1}",
                                options=leaf_code_list,
                                index=default_idx,
                                format_func=lambda x: f"{x} — {code_to_name.get(x, '')}",
                                key=f"edit_dr_acct_{i}",
                            )
                        with c2:
                            ed_dr_amt = st.number_input(
                                f"Dr Amount #{i+1}",
                                min_value=0.0,
                                value=default_amt,
                                step=0.01,
                                key=f"edit_dr_amt_{i}",
                            )
                        edit_dr_entries.append((ed_dr_acct, ed_dr_amt))

                    # ── Credit lines ──────────────────────────────────────────
                    st.markdown("#### 🟢 Credit Side")
                    edit_cr_entries = []
                    orig_cr_list = orig_cr_lines[["Code", "Cr"]].values.tolist()
                    for i in range(st.session_state.edit_n_cr):
                        c1, c2 = st.columns([3, 1])
                        default_code = str(orig_cr_list[i][0]) if i < len(orig_cr_list) else leaf_code_list[0]
                        default_amt = float(orig_cr_list[i][1]) if i < len(orig_cr_list) else 0.0
                        default_idx = leaf_code_list.index(default_code) if default_code in leaf_code_list else 0
                        with c1:
                            ed_cr_acct = st.selectbox(
                                f"Cr Account #{i+1}",
                                options=leaf_code_list,
                                index=default_idx,
                                format_func=lambda x: f"{x} — {code_to_name.get(x, '')}",
                                key=f"edit_cr_acct_{i}",
                            )
                        with c2:
                            ed_cr_amt = st.number_input(
                                f"Cr Amount #{i+1}",
                                min_value=0.0,
                                value=default_amt,
                                step=0.01,
                                key=f"edit_cr_amt_{i}",
                            )
                        edit_cr_entries.append((ed_cr_acct, ed_cr_amt))

                    # ── Live totals ───────────────────────────────────────────
                    total_dr_edit = sum(a for _, a in edit_dr_entries)
                    total_cr_edit = sum(a for _, a in edit_cr_entries)
                    st.markdown("---")
                    bal_e1, bal_e2, bal_e3 = st.columns(3)
                    bal_e1.metric("Total Debit", f"{total_dr_edit:,.2f}")
                    bal_e2.metric("Total Credit", f"{total_cr_edit:,.2f}")
                    diff_edit = total_dr_edit - total_cr_edit
                    bal_e3.metric(
                        "Difference",
                        f"{abs(diff_edit):,.2f}",
                        delta="✅ Balanced" if abs(diff_edit) < 0.01 else "❌ Unbalanced",
                        delta_color="normal" if abs(diff_edit) < 0.01 else "inverse",
                    )

                    submitted_edit = st.form_submit_button("💾 Save Changes", use_container_width=True)

                # ── Process the edit ──────────────────────────────────────────
                if submitted_edit:
                    # Filter zero-amount lines
                    edit_dr_clean = [(c, a) for c, a in edit_dr_entries if a > 0]
                    edit_cr_clean = [(c, a) for c, a in edit_cr_entries if a > 0]

                    total_dr_c = sum(a for _, a in edit_dr_clean)
                    total_cr_c = sum(a for _, a in edit_cr_clean)

                    edit_errors = []
                    if not edit_dr_clean:
                        edit_errors.append("لازم يكون فيه سطر debit واحد على الأقل بمبلغ > 0.")
                    if not edit_cr_clean:
                        edit_errors.append("لازم يكون فيه سطر credit واحد على الأقل بمبلغ > 0.")
                    if abs(total_dr_c - total_cr_c) >= 0.01:
                        edit_errors.append(
                            f"Total Debit ({total_dr_c:,.2f}) ≠ Total Credit ({total_cr_c:,.2f}). "
                            "القيد لازم يكون balanced."
                        )
                    if (
                        len(edit_dr_clean) == 1
                        and len(edit_cr_clean) == 1
                        and edit_dr_clean[0][0] == edit_cr_clean[0][0]
                    ):
                        edit_errors.append("Debit و Credit مينفعش يكونوا نفس الحساب في قيد بسيط.")

                    if edit_errors:
                        for err in edit_errors:
                            st.sidebar.error(err)
                    else:
                        def get_info(code):
                            info = df_codes[df_codes[code_col_tree] == code].iloc[0]
                            return info[name_col_tree], get_account_type(code)

                        new_edit_rows = []
                        edit_expl_final = edit_explanation if edit_explanation else orig_expl
                        # Append [EDITED] marker if not already present
                        if "[EDITED]" not in edit_expl_final:
                            edit_expl_final += " [EDITED]"

                        for code, amt in edit_dr_clean:
                            name, acc_type = get_info(code)
                            new_edit_rows.append({
                                "Date": str(edit_date),
                                "Code": code,
                                "Account name": name,
                                "Dr": amt,
                                "Cr": 0,
                                "Journal No.": edit_journal_no,
                                "Explanation": edit_expl_final,
                                "Type of Account": acc_type,
                            })

                        for code, amt in edit_cr_clean:
                            name, acc_type = get_info(code)
                            new_edit_rows.append({
                                "Date": str(edit_date),
                                "Code": code,
                                "Account name": name,
                                "Dr": 0,
                                "Cr": amt,
                                "Journal No.": edit_journal_no,
                                "Explanation": edit_expl_final,
                                "Type of Account": acc_type,
                            })

                        # Remove old lines of this journal entry
                        mask_keep = pd.to_numeric(
                            st.session_state.df_entries["Journal No."], errors="coerce"
                        ) != edit_journal_no
                        st.session_state.df_entries = st.session_state.df_entries[mask_keep].reset_index(drop=True)

                        # Append new edited lines
                        st.session_state.df_entries = pd.concat(
                            [st.session_state.df_entries, pd.DataFrame(new_edit_rows)],
                            ignore_index=True,
                        )

                        st.session_state.last_saved_time = datetime.now().strftime("%H:%M:%S")
                        auto_save()
                        st.sidebar.success(
                            f"✅ القيد #{edit_journal_no} اتعدل بنجاح — "
                            f"{len(edit_dr_clean)} Dr line(s) و {len(edit_cr_clean)} Cr line(s) — Auto-saved!"
                        )
                        st.rerun()

        # ── Rebuild final_trial for display ───────────────────────────────────
        _rebuild_trial()
        final_trial = st.session_state.final_trial

        def fmt(val):
            return f"{val:,.2f}" if val != 0 else "-"

        # ── Use hardcoded prefix mapping for all display dataframes ─────────
        final_trial_disp = final_trial.copy()
        final_trial_disp["acc_type"] = final_trial_disp["Code"].apply(get_account_type)

        def _disp_snap(acc_type_val):
            return final_trial_disp[
                (final_trial_disp["acc_type"] == acc_type_val)
                & (final_trial_disp["Code"].str.len() == 9)
            ].copy()

        revenue_df   = _disp_snap("Revenue")
        expense_df   = _disp_snap("Expense")
        asset_df     = _disp_snap("Asset")
        liability_df = _disp_snap("Liability")
        equity_df    = _disp_snap("Equity")

        revenue_df["Amount"]   = revenue_df["Final_Cr"]   - revenue_df["Final_Dr"]
        expense_df["Amount"]   = expense_df["Final_Dr"]   - expense_df["Final_Cr"]
        asset_df["Amount"]     = asset_df["Final_Dr"]     - asset_df["Final_Cr"]
        liability_df["Amount"] = liability_df["Final_Cr"] - liability_df["Final_Dr"]
        equity_df["Amount"]    = equity_df["Final_Cr"]    - equity_df["Final_Dr"]

        total_revenue     = revenue_df["Amount"].sum()
        total_expenses    = expense_df["Amount"].sum()
        net_income        = total_revenue - total_expenses
        total_assets      = asset_df["Amount"].sum()
        total_liabilities = liability_df["Amount"].sum()
        total_equity      = equity_df["Amount"].sum()
        total_equity_plus_ni = total_equity + net_income



        # ══════════════════════════════════════════════════════════════════════
        #  TABS
        # ══════════════════════════════════════════════════════════════════════
        t1, t2, t3, t4, t5 = st.tabs(
            [
                "📋 Trial Balance",
                "📓 Journal Entries",
                "📊 Dashboard",
                "📈 Income Statement",
                "🏦 Balance Sheet",
            ]
        )

        with t1:
            st.subheader("Hierarchical Trial Balance")
            st.dataframe(st.session_state.df_trial_display, use_container_width=True)

        with t2:
            st.subheader("General Journal Log")

            je = st.session_state.df_entries.copy()
            je["Journal No."] = pd.to_numeric(je["Journal No."], errors="coerce")
            je = je.sort_values("Journal No.").reset_index(drop=True)

            # ── Legend ─────────────────────────────────────────────────────────
            leg1, leg2, leg3 = st.columns(3)
            leg1.markdown("🟥 &nbsp;**Debit line**",        unsafe_allow_html=True)
            leg2.markdown("🟩 &nbsp;**Credit line**",       unsafe_allow_html=True)
            leg3.markdown("🟧 &nbsp;**Edited entry**",      unsafe_allow_html=True)

            def highlight_je(row):
                expl = str(row.get("Explanation", ""))
                dr_val = pd.to_numeric(row.get("Dr", 0), errors="coerce") or 0
                cr_val = pd.to_numeric(row.get("Cr", 0), errors="coerce") or 0
                is_edited = "[EDITED]" in expl

                if is_edited and dr_val > 0:
                    # Edited debit line — amber
                    return ["background-color: rgba(255, 165, 0, 0.20)"] * len(row)
                elif is_edited and cr_val > 0:
                    # Edited credit line — lighter amber
                    return ["background-color: rgba(255, 165, 0, 0.12)"] * len(row)
                elif dr_val > 0:
                    return ["background-color: rgba(255, 99, 71, 0.15)"] * len(row)
                elif cr_val > 0:
                    return ["background-color: rgba(60, 179, 113, 0.15)"] * len(row)
                return [""] * len(row)

            styled_je = je.style.apply(highlight_je, axis=1)
            st.dataframe(styled_je, use_container_width=True)

            # ── Edited entries summary table ───────────────────────────────────
            edited_rows_display = je[je["Explanation"].astype(str).str.contains(r"\[EDITED\]", na=False)]
            if not edited_rows_display.empty:
                st.markdown("---")
                st.markdown("#### ✏️ Edited Entries Summary")
                edit_summary = (
                    edited_rows_display.groupby("Journal No.")
                    .agg(
                        Date=("Date", "first"),
                        Explanation=("Explanation", "first"),
                        Total_Dr=("Dr", lambda x: pd.to_numeric(x, errors="coerce").sum()),
                        Total_Cr=("Cr", lambda x: pd.to_numeric(x, errors="coerce").sum()),
                    )
                    .reset_index()
                )
                st.dataframe(edit_summary, use_container_width=True)

        with t3:
            st.markdown(
                "<h2 style='text-align: center; color: #1f77b4;'>Financial Dashboard</h2>",
                unsafe_allow_html=True,
            )
            st.markdown("---")
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("💰 Total Revenue", f"${total_revenue:,.2f}")
            k2.metric("💸 Total Expenses", f"${total_expenses:,.2f}")
            k3.metric(
                "📊 Net Income",
                f"${net_income:,.2f}",
                delta="Profit ✅" if net_income >= 0 else "Loss ❌",
                delta_color="normal" if net_income >= 0 else "inverse",
            )
            k4.metric("🏠 Total Assets", f"${total_assets:,.2f}")
            st.markdown("---")
            col_left, col_right = st.columns(2)
            with col_left:
                st.markdown("#### 📈 Revenue vs Expenses")
                rev_exp_data = pd.DataFrame(
                    {
                        "Category": ["Revenue", "Expenses"],
                        "Amount": [total_revenue, total_expenses],
                    }
                )
                chart1 = (
                    alt.Chart(rev_exp_data)
                    .mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5)
                    .encode(
                        x=alt.X(
                            "Category:N",
                            sort=None,
                            title=None,
                            axis=alt.Axis(labelAngle=0, labelFontSize=12),
                        ),
                        y=alt.Y("Amount:Q", title="Amount ($)"),
                        color=alt.Color(
                            "Category:N",
                            scale=alt.Scale(
                                domain=["Revenue", "Expenses"],
                                range=["#2e7b32", "#d32f2f"],
                            ),
                            legend=None,
                        ),
                        tooltip=[
                            alt.Tooltip("Category:N"),
                            alt.Tooltip("Amount:Q", format="$,.2f"),
                        ],
                    )
                    .properties(height=350)
                )
                st.altair_chart(chart1, use_container_width=True)
            with col_right:
                st.markdown("#### ⚖️ Balance Sheet Overview")
                bs_data = pd.DataFrame(
                    {
                        "Category": ["Assets", "Liabilities", "Equity (incl NI)"],
                        "Amount": [
                            total_assets,
                            total_liabilities,
                            total_equity_plus_ni,
                        ],
                    }
                )
                chart2 = (
                    alt.Chart(bs_data)
                    .mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5)
                    .encode(
                        x=alt.X(
                            "Category:N",
                            sort=None,
                            title=None,
                            axis=alt.Axis(labelAngle=0, labelFontSize=12),
                        ),
                        y=alt.Y("Amount:Q", title="Amount ($)"),
                        color=alt.Color(
                            "Category:N",
                            scale=alt.Scale(
                                domain=["Assets", "Liabilities", "Equity (incl NI)"],
                                range=["#1976d2", "#ed6c02", "#9c27b0"],
                            ),
                            legend=None,
                        ),
                        tooltip=[
                            alt.Tooltip("Category:N"),
                            alt.Tooltip("Amount:Q", format="$,.2f"),
                        ],
                    )
                    .properties(height=350)
                )
                st.altair_chart(chart2, use_container_width=True)
            st.markdown("---")
            col_bot1, col_bot2 = st.columns(2)
            with col_bot1:
                st.markdown("#### 🏆 Top Revenue Sources")
                if not revenue_df.empty and total_revenue > 0:
                    top_rev = revenue_df[["Account Name", "Amount"]].sort_values(
                        "Amount", ascending=False
                    )
                    if len(top_rev) > 4:
                        other_sum = top_rev.iloc[4:]["Amount"].sum()
                        top_rev = pd.concat(
                            [
                                top_rev.head(4),
                                pd.DataFrame(
                                    [{"Account Name": "Other", "Amount": other_sum}]
                                ),
                            ]
                        )
                    donut_rev = (
                        alt.Chart(top_rev)
                        .mark_arc(innerRadius=60)
                        .encode(
                            theta=alt.Theta(field="Amount", type="quantitative"),
                            color=alt.Color(
                                field="Account Name",
                                type="nominal",
                                scale=alt.Scale(scheme="greens"),
                            ),
                            tooltip=[
                                alt.Tooltip("Account Name:N"),
                                alt.Tooltip("Amount:Q", format="$,.2f"),
                            ],
                        )
                        .properties(height=350)
                    )
                    st.altair_chart(donut_rev, use_container_width=True)
                else:
                    st.info("No revenue entries to display.")
            with col_bot2:
                st.markdown("#### 📉 Top Expense Drivers")
                if not expense_df.empty and total_expenses > 0:
                    top_exp = expense_df[["Account Name", "Amount"]].sort_values(
                        "Amount", ascending=False
                    )
                    if len(top_exp) > 4:
                        other_sum = top_exp.iloc[4:]["Amount"].sum()
                        top_exp = pd.concat(
                            [
                                top_exp.head(4),
                                pd.DataFrame(
                                    [{"Account Name": "Other", "Amount": other_sum}]
                                ),
                            ]
                        )
                    donut_exp = (
                        alt.Chart(top_exp)
                        .mark_arc(innerRadius=60)
                        .encode(
                            theta=alt.Theta(field="Amount", type="quantitative"),
                            color=alt.Color(
                                field="Account Name",
                                type="nominal",
                                scale=alt.Scale(scheme="reds"),
                            ),
                            tooltip=[
                                alt.Tooltip("Account Name:N"),
                                alt.Tooltip("Amount:Q", format="$,.2f"),
                            ],
                        )
                        .properties(height=350)
                    )
                    st.altair_chart(donut_exp, use_container_width=True)
                else:
                    st.info("No expense entries to display.")

        with t4:
            st.subheader("Income Statement")
            st.markdown("### 💰 Revenue")
            if not revenue_df.empty:
                rev_display = revenue_df[["Code", "Account Name", "Amount"]].copy()
                rev_display["Amount"] = rev_display["Amount"].apply(fmt)
                st.dataframe(
                    rev_display.reset_index(drop=True), use_container_width=True
                )
            else:
                st.info("No revenue accounts found (accounts starting with 4).")
            st.markdown("### 💸 Expenses")
            if not expense_df.empty:
                exp_display = expense_df[["Code", "Account Name", "Amount"]].copy()
                exp_display["Amount"] = exp_display["Amount"].apply(fmt)
                st.dataframe(
                    exp_display.reset_index(drop=True), use_container_width=True
                )
            else:
                st.info("No expense accounts found (accounts starting with 5).")
            st.divider()
            s1, s2, s3 = st.columns(3)
            s1.metric("Total Revenue", f"{total_revenue:,.2f}")
            s2.metric("Total Expenses", f"{total_expenses:,.2f}")
            s3.metric(
                "Net Income" if net_income >= 0 else "Net Loss",
                f"{abs(net_income):,.2f}",
                delta="Profit ✅" if net_income >= 0 else "Loss ❌",
                delta_color="normal" if net_income >= 0 else "inverse",
            )

        with t5:
            st.subheader("Balance Sheet")
            col_a, col_b = st.columns(2)
            with col_a:
                st.markdown("### 🏠 Assets")
                if not asset_df.empty:
                    a_display = asset_df[["Code", "Account Name", "Amount"]].copy()
                    a_display["Amount"] = a_display["Amount"].apply(fmt)
                    st.dataframe(
                        a_display.reset_index(drop=True), use_container_width=True
                    )
                else:
                    st.info("No asset accounts found (accounts starting with 1).")
                st.markdown(f"**Total Assets: `{total_assets:,.2f}`**")
            with col_b:
                st.markdown("### 📋 Liabilities")
                if not liability_df.empty:
                    l_display = liability_df[["Code", "Account Name", "Amount"]].copy()
                    l_display["Amount"] = l_display["Amount"].apply(fmt)
                    st.dataframe(
                        l_display.reset_index(drop=True), use_container_width=True
                    )
                else:
                    st.info("No liability accounts found (accounts starting with 2).")
                st.markdown(f"**Total Liabilities: `{total_liabilities:,.2f}`**")
                st.markdown("### 🏦 Equity")
                if not equity_df.empty:
                    e_display = equity_df[["Code", "Account Name", "Amount"]].copy()
                    e_display["Amount"] = e_display["Amount"].apply(fmt)
                    st.dataframe(
                        e_display.reset_index(drop=True), use_container_width=True
                    )
                else:
                    st.info("No equity accounts found (accounts starting with 3).")
                st.markdown(f"**Total Equity: `{total_equity:,.2f}`**")
                if net_income != 0:
                    ni_label = "➕ Net Income" if net_income >= 0 else "➖ Net Loss"
                    st.markdown(f"**{ni_label}: `{net_income:,.2f}`**")
                st.markdown(
                    f"**Total Liabilities + Equity: `{total_liabilities + total_equity_plus_ni:,.2f}`**"
                )
            st.divider()
            balance_diff = total_assets - (total_liabilities + total_equity_plus_ni)
            if abs(balance_diff) < 0.01:
                st.success(
                    f"✅ Balance Sheet is Balanced! Assets = {total_assets:,.2f}"
                )
            else:
                st.warning(
                    f"⚠️ Balance Sheet Difference: {balance_diff:,.2f} "
                    f"(Assets {total_assets:,.2f} vs L+E {total_liabilities + total_equity_plus_ni:,.2f})"
                )

    except Exception as e:
        st.error(f"Error Detail: {e}")


st.markdown("---")
footer_html = """
<div style='text-align: center; color: grey; padding: 10px;'>
    <p>جميع الحقوق محفوظة لـ <b>Mazen_Mohamed_20220363, Moaz_Muhammad_20230737</b> © 2026</p>
    <p style='font-size: 0.8em;'>⚠️ لا يسمح بنشر هذا النظام أو تداوله بدون إذن مسبق</p>
</div>
"""
st.markdown(footer_html, unsafe_allow_html=True)