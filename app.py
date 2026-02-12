import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(layout="wide")

st.title("Running Loan Investigation Calculator")
st.caption("Day-wise Interest | Interest First Adjustment | Capitalization | Multi-Policy Engine")

# =====================================================
# Utility
# =====================================================

def drop_unnamed(df):
    return df.loc[:, ~df.columns.str.contains("^Unnamed", case=False)]

# =====================================================
# Loan Engine
# =====================================================

def process_loans(master_df, repay_df):

    summary_rows = []
    ledger_rows = []

    for _, row in master_df.iterrows():

        policy = row["policy_number"]
        principal = float(row["loan_amount"])
        rate = float(row["interest_rate"])
        start_date = row["loan_start_date"]
        investigation_date = row["investigation_date"]

        previous_date = start_date
        interest_accrued = 0
        segment = 1

        policy_trans = repay_df[repay_df["policy_number"] == policy]
        policy_trans = policy_trans[
            (policy_trans["repayment_date"] >= start_date) &
            (policy_trans["repayment_date"] <= investigation_date)
        ].sort_values("repayment_date")

        # ---------------- Repayment Segments ----------------

        for _, t in policy_trans.iterrows():

            if principal <= 0:
                break

            repay_date = t["repayment_date"]
            repayment = float(t["repayment_amount"])

            days = (repay_date - previous_date).days
            interest = principal * rate * days / 365 if days > 0 else 0
            interest_accrued += interest

            opening_principal = principal

            # Interest first adjustment
            if repayment >= interest_accrued:
                repayment_remaining = repayment - interest_accrued
                interest_accrued = 0
                principal -= repayment_remaining
            else:
                interest_accrued -= repayment

            # Capitalization
            if interest_accrued > 0:
                principal += interest_accrued
                interest_accrued = 0

            if principal < 0:
                principal = 0

            ledger_rows.append({
                "Policy Number": policy,
                "Segment": segment,
                "From Date": previous_date.date(),
                "To Date": repay_date.date(),
                "Days Difference": days,
                "Opening Principal": round(opening_principal, 2),
                "Interest For Period": round(interest, 2),
                "Repayment": round(repayment, 2),
                "Closing Principal After Adjustment": round(principal, 2),
                "Outstanding On This Date": round(principal, 2)
            })

            previous_date = repay_date
            segment += 1

        # ---------------- Final Segment ----------------

        if principal > 0:
            days = (investigation_date - previous_date).days
            interest = principal * rate * days / 365 if days > 0 else 0
            total_outstanding = principal + interest
        else:
            interest = 0
            total_outstanding = 0

        ledger_rows.append({
            "Policy Number": policy,
            "Segment": segment,
            "From Date": previous_date.date(),
            "To Date": investigation_date.date(),
            "Days Difference": (investigation_date - previous_date).days,
            "Opening Principal": round(principal, 2),
            "Interest For Period": round(interest, 2),
            "Repayment": 0,
            "Closing Principal After Adjustment": round(total_outstanding, 2),
            "Outstanding On This Date": round(total_outstanding, 2)
        })

        summary_rows.append({
            **row,
            "Principal Outstanding": round(principal, 2),
            "Interest Outstanding": round(interest, 2),
            "Total Loan Outstanding": round(total_outstanding, 2)
        })

    return pd.DataFrame(summary_rows), pd.DataFrame(ledger_rows)

# =====================================================
# Excel Export
# =====================================================

def generate_excel(summary_df, ledger_df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        summary_df.to_excel(writer, sheet_name="Investigation Summary", index=False)
        ledger_df.to_excel(writer, sheet_name="Full Ledger", index=False)
    return output.getvalue()

# =====================================================
# UI
# =====================================================

uploaded_file = st.file_uploader("Upload Excel File", type=["xlsx"])

if uploaded_file:

    sheets = pd.read_excel(uploaded_file, sheet_name=None)
    sheet_names = list(sheets.keys())

    master_name = st.selectbox("Select Master Sheet", sheet_names)
    repay_name = st.selectbox("Select Repayment Sheet", sheet_names)

    master_df = drop_unnamed(sheets[master_name])
    repay_df = drop_unnamed(sheets[repay_name])

    st.subheader("Master Sheet Column Mapping")

    policy_col = st.selectbox("Policy Number", master_df.columns)
    loan_col = st.selectbox("Loan Amount", master_df.columns)
    interest_col = st.selectbox("Interest", master_df.columns)
    start_col = st.selectbox("Loan Effective Date", master_df.columns)
    inv_col = st.selectbox("Investigation Date", master_df.columns)

    st.subheader("Repayment Sheet Column Mapping")

    r_policy_col = st.selectbox("Repayment Policy Column", repay_df.columns)
    r_date_col = st.selectbox("Repayment Date", repay_df.columns)
    r_amt_col = st.selectbox("Repayment Amount", repay_df.columns)

    if st.button("Process Loan Investigation"):

        master_df = master_df.rename(columns={
            policy_col: "policy_number",
            loan_col: "loan_amount",
            interest_col: "interest_rate",
            start_col: "loan_start_date",
            inv_col: "investigation_date"
        })

        repay_df = repay_df.rename(columns={
            r_policy_col: "policy_number",
            r_date_col: "repayment_date",
            r_amt_col: "repayment_amount"
        })

        master_df["policy_number"] = pd.to_numeric(master_df["policy_number"], errors="coerce")
        master_df["loan_start_date"] = pd.to_datetime(master_df["loan_start_date"], errors="coerce")
        master_df["investigation_date"] = pd.to_datetime(master_df["investigation_date"], errors="coerce")
        master_df["loan_amount"] = pd.to_numeric(master_df["loan_amount"], errors="coerce")
        master_df["interest_rate"] = pd.to_numeric(master_df["interest_rate"], errors="coerce")

        repay_df["policy_number"] = pd.to_numeric(repay_df["policy_number"], errors="coerce")
        repay_df["repayment_date"] = pd.to_datetime(repay_df["repayment_date"], errors="coerce")
        repay_df["repayment_amount"] = pd.to_numeric(repay_df["repayment_amount"], errors="coerce")

        summary_df, ledger_df = process_loans(master_df, repay_df)

        # STORE RESULTS
        st.session_state["summary_df"] = summary_df
        st.session_state["ledger_df"] = ledger_df

# =====================================================
# DISPLAY RESULTS (Persisted)
# =====================================================

if "summary_df" in st.session_state and "ledger_df" in st.session_state:

    summary_df = st.session_state["summary_df"]
    ledger_df = st.session_state["ledger_df"]

    st.subheader("Investigation Summary")
    st.dataframe(summary_df, use_container_width=True)

    excel_data = generate_excel(summary_df, ledger_df)

    st.download_button(
        label="Download Investigation Report (Excel)",
        data=excel_data,
        file_name="Loan_Investigation_Output.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    st.subheader("Policy Drill-Down (Date-to-Date Ledger View)")

    policy_list = sorted(summary_df["policy_number"].dropna().unique())

    selected_policy = st.selectbox(
        "Select Policy Number",
        policy_list
    )

    policy_ledger = ledger_df[
        ledger_df["Policy Number"] == selected_policy
    ]

    st.dataframe(policy_ledger, use_container_width=True)
