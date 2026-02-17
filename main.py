# ============================================================
# CELLPOINT – DAILY MSM MASTER PORTAL
# ============================================================

import streamlit as st
import pandas as pd
import calendar
from datetime import date, datetime
from io import BytesIO

from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors


# ------------------------------------------------
# PAGE
# ------------------------------------------------
st.set_page_config(page_title="CELLPOINT | Daily MSM Portal", layout="wide")
st.title("📋 CELLPOINT – Daily MSM Control Portal")

# ------------------------------------------------
# HEADER INPUTS  (TWO DATES)
# ------------------------------------------------
c1, c2, c3, c4 = st.columns(4)

with c1:
    report_date = st.date_input("📄 Report Date (for PDF)", value=date.today())

with c2:
    operation_date = st.date_input("🧮 Operation Date (for calculations)", value=date.today())

with c3:
    branch = st.selectbox("Branch", ["CellPoint 1", "CellPoint 2"])

with c4:
    prepared_by = st.text_input("Prepared by (Operations)")

submission_time = st.text_input(
    "Submission Time",
    value=datetime.now().strftime("%H:%M")
)

st.markdown("---")

# ------------------------------------------------
# UPLOAD PORTALS
# ------------------------------------------------
u1, u2 = st.columns(2)

with u1:
    sales_file = st.file_uploader(
        "Upload Sales Excel",
        type=["xlsx"]
    )

with u2:
    emp_file = st.file_uploader(
        "Upload Employee Excel",
        type=["xlsx"]
    )

st.markdown("---")

# ------------------------------------------------
# ATTENDANCE
# ------------------------------------------------
st.subheader("1️⃣ Daily Attendance & Discipline")

a1, a2, a3, a4, a5 = st.columns(5)

total_staff = a1.number_input("Total Staff", min_value=0, step=1)
present = a2.number_input("Present", min_value=0, step=1)
absent = a3.number_input("Absent", min_value=0, step=1)
late = a4.number_input("Late Coming", min_value=0, step=1)
approved = a5.number_input("Approved Leave", min_value=0, step=1)

remarks = st.text_area("Key Observation / Remarks")

st.markdown("---")

# ------------------------------------------------
# WALK-IN (MANUAL ENTRY)
# ------------------------------------------------
st.subheader("5️⃣ Walk-in & Conversion Entry")

w1, w2 = st.columns(2)

total_walkins = w1.number_input("Total Walk-ins", min_value=0, step=1)
purchased_customers = w2.number_input("Purchased Customers", min_value=0, step=1)

not_purchased_customers = max(total_walkins - purchased_customers, 0)
store_conversion_pct = (
    (purchased_customers / total_walkins) * 100
    if total_walkins else 0
)

st.markdown("---")

# ------------------------------------------------
# ACTION PLAN
# ------------------------------------------------
st.subheader("Action Plan")

ap1 = st.text_input("Action 1")
ap2 = st.text_input("Action 2")
ap3 = st.text_input("Action 3")
ap4 = st.text_input("Action 4")
ap5 = st.text_input("Action 5")

st.markdown("---")

today_target = st.number_input(
    "Today Store Target",
    min_value=0.0,
    step=1000.0
)

# ------------------------------------------------
# STATUS DOT
# ------------------------------------------------
def status_logic(p):
    if p >= 91:
        return "🟢 Excellent"
    elif p >= 61:
        return "🟡 Good"
    elif p >= 31:
        return "🟠 Average"
    else:
        return "🔴 High Risk"


def status_color(z):
    if z.startswith("🟢"):
        return "green"
    elif z.startswith("🟡"):
        return "orange"
    elif z.startswith("🟠"):
        return "#d35400"
    else:
        return "red"


# ------------------------------------------------
# HELPER – COLUMN FINDER
# ------------------------------------------------
def find_col(cols, must_words):
    for c in cols:
        ok = True
        for m in must_words:
            if m not in c:
                ok = False
        if ok:
            return c
    return None


# ------------------------------------------------
# LOAD DATA
# ------------------------------------------------
if sales_file and emp_file:

    # ---------------- SALES ----------------
    sales_df = pd.read_excel(sales_file)
    sales_df.columns = sales_df.columns.astype(str).str.strip().str.upper()

    total_mask = sales_df.iloc[:, 0].astype(str).str.upper().str.contains("TOTAL")

    if not total_mask.any():
        st.error("Sales Excel must contain a TOTAL row")
        st.stop()

    total_row = sales_df[total_mask].iloc[[0]]

    monthly_target_col = find_col(sales_df.columns, ["MONTH", "TARGET"])
    total_ach_col = find_col(sales_df.columns, ["TOTAL", "ACH"])

    yesterday_ach_col = None
    for c in sales_df.columns:
        if "YESTERDAY" in c and "ACH" in c:
            yesterday_ach_col = c

    if monthly_target_col is None:
        st.error("Monthly Target column not found in sales Excel")
        st.stop()

    if total_ach_col is None:
        st.error("Total Achievement column not found in sales Excel")
        st.stop()

    if yesterday_ach_col is None:
        st.error("Yesterday Achievement column not found in sales Excel")
        st.stop()

    # ------------------------------------------------
    # IMPORTANT CHANGE → USE operation_date FOR ALL CALCULATIONS
    # ------------------------------------------------
    days_in_month = calendar.monthrange(operation_date.year, operation_date.month)[1]
    days_completed = operation_date.day

    monthly_target_total = pd.to_numeric(
        total_row[monthly_target_col], errors="coerce"
    ).iloc[0]

    total_achievement = pd.to_numeric(
        total_row[total_ach_col], errors="coerce"
    ).iloc[0]

    yesterday_achievement = pd.to_numeric(
        total_row[yesterday_ach_col], errors="coerce"
    ).iloc[0]

    # ---- Yesterday table values
    yesterday_target = monthly_target_total / days_in_month if days_in_month else 0
    shortfall_excess = yesterday_target - yesterday_achievement
    yesterday_pct = (yesterday_achievement / yesterday_target * 100) if yesterday_target else 0

    # ---- Target till date table values
    target_till_date = (monthly_target_total / days_in_month) * days_completed if days_in_month else 0
    achieved_till_date = total_achievement
    backlog_till_date = target_till_date - achieved_till_date
    ttd_pct = (achieved_till_date / target_till_date * 100) if target_till_date else 0


    # ---------------- EMPLOYEE ----------------
    df = pd.read_excel(emp_file, header=[0, 1])

    df.columns = [
        f"{a}_{b}".strip().upper()
        if "UNNAMED" not in str(a).upper()
        else b.strip().upper()
        for a, b in df.columns
    ]

    df = df.rename(columns={df.columns[0]: "SALESMAN"})
    df = df[df["SALESMAN"].astype(str).str.upper() != "TOTAL"]

    df = df.rename(columns={
        "HANDSET_TARGET": "HS_TARGET",
        "HANDSET_TOTAL ACHIEVEMENT": "HS_ACH",
        "ACCESSORIES_TARGET": "ACC_TARGET",
        "ACCESSORIES_TOTAL ACHIEVEMENT": "ACC_ACH"
    })

    df["HS_DAILY_TARGET"] = df["HS_TARGET"] / days_in_month
    df["HS_TARGET_TILL_DATE"] = df["HS_DAILY_TARGET"] * days_completed
    df["HS_ACH_TILL_DATE"] = df["HS_ACH"]
    df["HS_BACKLOG"] = df["HS_TARGET_TILL_DATE"] - df["HS_ACH_TILL_DATE"]
    df["HS_%"] = (
        df["HS_ACH_TILL_DATE"] /
        df["HS_TARGET_TILL_DATE"].replace(0, pd.NA)
    ).fillna(0) * 100
    df["HS_RISK"] = df["HS_%"].apply(status_logic)

    df["ACC_DAILY_TARGET"] = df["ACC_TARGET"] / days_in_month
    df["ACC_TARGET_TILL_DATE"] = df["ACC_DAILY_TARGET"] * days_completed
    df["ACC_ACH_TILL_DATE"] = df["ACC_ACH"]
    df["ACC_BACKLOG"] = df["ACC_TARGET_TILL_DATE"] - df["ACC_ACH_TILL_DATE"]
    df["ACC_%"] = (
        df["ACC_ACH_TILL_DATE"] /
        df["ACC_TARGET_TILL_DATE"].replace(0, pd.NA)
    ).fillna(0) * 100
    df["ACC_RISK"] = df["ACC_%"].apply(status_logic)

    df["TOTAL_DAILY_TARGET"] = df["HS_DAILY_TARGET"] + df["ACC_DAILY_TARGET"]
    df["TOTAL_TARGET_TILL_DATE"] = df["HS_TARGET_TILL_DATE"] + df["ACC_TARGET_TILL_DATE"]
    df["TOTAL_ACH_TILL_DATE"] = df["HS_ACH_TILL_DATE"] + df["ACC_ACH_TILL_DATE"]
    df["TOTAL_BACKLOG"] = df["TOTAL_TARGET_TILL_DATE"] - df["TOTAL_ACH_TILL_DATE"]
    df["TOTAL_%"] = (
        df["TOTAL_ACH_TILL_DATE"] /
        df["TOTAL_TARGET_TILL_DATE"].replace(0, pd.NA)
    ).fillna(0) * 100
    df["TOTAL_RISK"] = df["TOTAL_%"].apply(status_logic)

    risk_rank = {
        "🟢 Excellent": 1,
        "🟡 Good": 2,
        "🟠 Average": 3,
        "🔴 High Risk": 4
    }

    def sort_df(d, risk_col, pct_col):
        d = d.copy()
        d["R"] = d[risk_col].map(risk_rank)
        return d.sort_values(["R", pct_col], ascending=[True, False])

    h = sort_df(df, "HS_RISK", "HS_%")
    a = sort_df(df, "ACC_RISK", "ACC_%")
    t = sort_df(df, "TOTAL_RISK", "TOTAL_%")

    # ------------------------------------------------
    # PDF
    # ------------------------------------------------
    def build_msm_pdf():

        buf = BytesIO()

        doc = SimpleDocTemplate(
            buf, pagesize=A4,
            rightMargin=20, leftMargin=20,
            topMargin=20, bottomMargin=20
        )

        styles = getSampleStyleSheet()
        styles["Normal"].fontSize = 8
        styles["Heading2"].fontSize = 9

        elems = []

        header = """
        <para align="center">
        <font size="16"><b>CELLPOINT</b></font><br/>
        <b>DAILY SALES & OPERATIONS CONTROL REPORT</b>
        </para>
        """

        elems.append(Paragraph(header, styles["Normal"]))
        elems.append(Spacer(1, 8))

        elems.append(Paragraph(
            f"Date : {report_date}<br/>"
            f"Store : {branch}<br/>"
            f"Prepared By : {prepared_by}<br/>"
            f"Submission Time : {submission_time}",
            styles["Normal"]
        ))

        elems.append(Spacer(1, 10))

        # Attendance
        elems.append(Paragraph("1. DAILY ATTENDANCE & DISCIPLINE SUMMARY", styles["Heading2"]))

        att = Table([
            ["Total Staff", "Present", "Absent", "Late", "Approved Leave"],
            [total_staff, present, absent, late, approved]
        ])

        att.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
        elems.append(att)
        elems.append(Spacer(1, 6))
        elems.append(Paragraph(f"Key Observation : {remarks}", styles["Normal"]))
        elems.append(Spacer(1, 12))

        # Store level yesterday
        elems.append(Paragraph("2. STORE-LEVEL TARGET PERFORMANCE (YESTERDAY)", styles["Heading2"]))

        store_table = [
            ["Particulars", "Amount (₹)"],
            ["Yesterday Target", f"{yesterday_target:,.0f}"],
            ["Yesterday Achievement", f"{yesterday_achievement:,.0f}"],
            ["Shortfall / Excess", f"{shortfall_excess:,.0f}"],
            ["Achievement %", f"{yesterday_pct:.1f}%"]
        ]

        st_tbl = Table(store_table, colWidths=[220, 120])
        st_tbl.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey)
        ]))
        elems.append(st_tbl)
        elems.append(Spacer(1, 12))

        # Target till date
        elems.append(Paragraph("3. TARGET TILL DATE STATUS", styles["Heading2"]))

        ttd_table = [
            ["Particulars", "Amount (₹)"],
            ["Target Till Date", f"{target_till_date:,.0f}"],
            ["Achieved Till Date", f"{achieved_till_date:,.0f}"],
            ["Backlog Till Date", f"{backlog_till_date:,.0f}"],
            ["Achievement %", f"{ttd_pct:.1f}%"]
        ]

        ttd_tbl = Table(ttd_table, colWidths=[220, 120])
        ttd_tbl.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey)
        ]))

        elems.append(ttd_tbl)
        elems.append(Spacer(1, 12))

        name_style = ParagraphStyle("n", parent=styles["Normal"])

        def build_page(title, rows):

            elems.append(Paragraph(title, styles["Heading2"]))
            elems.append(Spacer(1, 6))

            data = [[
                "Name", "Daily Target", "Target Till Date",
                "Achieved Till Date", "Backlog", "Achievement %", "Risk"
            ]]

            for r in rows:
                data.append([
                    Paragraph(str(r[0]), name_style),
                    f"{r[1]:,.0f}", f"{r[2]:,.0f}", f"{r[3]:,.0f}",
                    f"{r[4]:,.0f}", f"{r[5]:.1f}%",
                    Paragraph(f"<font color='{status_color(r[6])}'>{r[6]}</font>", styles["Normal"])
                ])

            tbl = Table(
                data,
                repeatRows=1,
                colWidths=[110, 70, 75, 75, 70, 70, 60]
            )

            tbl.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.4, colors.black),
                ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                ("FONTSIZE", (0, 0), (-1, -1), 8)
            ]))

            elems.append(tbl)

        build_page(
            "4. HANDSET PERFORMANCE – TILL DATE",
            zip(
                h["SALESMAN"], h["HS_DAILY_TARGET"], h["HS_TARGET_TILL_DATE"],
                h["HS_ACH_TILL_DATE"], h["HS_BACKLOG"], h["HS_%"], h["HS_RISK"]
            )
        )
        elems.append(PageBreak())

        build_page(
            "5. ACCESSORIES PERFORMANCE – TILL DATE",
            zip(
                a["SALESMAN"], a["ACC_DAILY_TARGET"], a["ACC_TARGET_TILL_DATE"],
                a["ACC_ACH_TILL_DATE"], a["ACC_BACKLOG"], a["ACC_%"], a["ACC_RISK"]
            )
        )
        elems.append(Spacer(1, 12))

        build_page(
            "6. TOTAL PERFORMANCE – TILL DATE",
            zip(
                t["SALESMAN"], t["TOTAL_DAILY_TARGET"], t["TOTAL_TARGET_TILL_DATE"],
                t["TOTAL_ACH_TILL_DATE"], t["TOTAL_BACKLOG"], t["TOTAL_%"], t["TOTAL_RISK"]
            )
        )
        elems.append(PageBreak())

        # Walk-in & conversion
        elems.append(Paragraph("7. WALK-IN & CONVERSION ANALYSIS", styles["Heading2"]))

        walk_summary_table = [
            ["Particulars", "Count"],
            ["Total Walk-ins", total_walkins],
            ["Purchased Customers", purchased_customers],
            ["Not Purchased Customers", not_purchased_customers],
            ["Store Conversion %", f"{store_conversion_pct:.1f}%"]
        ]

        wt = Table(walk_summary_table, colWidths=[220, 120])
        wt.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey)
        ]))

        elems.append(wt)
        elems.append(Spacer(1, 10))

        elems.append(Paragraph("Action Plan", styles["Heading2"]))
        elems.append(Paragraph(
            f"1. {ap1}<br/>2. {ap2}<br/>3. {ap3}<br/>4. {ap4}<br/>5. {ap5}",
            styles["Normal"]
        ))

        elems.append(Spacer(1, 8))
        elems.append(Paragraph(
            f"Today Store Target : ₹ {today_target:,.0f}",
            styles["Normal"]
        ))

        doc.build(elems)
        buf.seek(0)
        return buf


    st.markdown("## 📄 Download Daily MSM Report")

    st.download_button(
        "⬇️ Download Daily MSM PDF",
        build_msm_pdf(),
        "CELLPOINT_DAILY_MSM_REPORT.pdf",
        "application/pdf"
    )

else:
    st.info("Upload Sales and Employee Excel files to generate MSM report")

