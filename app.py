import os
import uuid
import calendar
import traceback
from html import escape
from datetime import datetime
import pandas as pd
from flask import Flask, render_template, request, send_file, redirect, url_for
from io import BytesIO

# ReportLab imports
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'

# In-memory store for session data (for PDF generation)
# Key: session_id, Value: dict of report data
DATA_STORE = {}

# ------------------------------------------------
# HELPER FUNCTIONS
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

def find_col(cols, must_words):
    for c in cols:
        ok = True
        for m in must_words:
            if m not in c:
                ok = False
        if ok:
            return c
    return None

def sort_df(d, risk_col, pct_col):
    risk_rank = {
        "🟢 Excellent": 1,
        "🟡 Good": 2,
        "🟠 Average": 3,
        "🔴 High Risk": 4
    }
    d = d.copy()
    d["R"] = d[risk_col].map(risk_rank)
    return d.sort_values(["R", pct_col], ascending=[True, False])

# ------------------------------------------------
# PDF GENERATION
# ------------------------------------------------

def build_msm_pdf(data):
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
    
    # Metadata
    ctx = data['context']
    
    # Escape user inputs to prevent XML parsing errors in ReportLab
    report_date = escape(str(ctx['report_date']))
    branch = escape(str(ctx['branch']))
    prepared_by = escape(str(ctx['prepared_by']))
    submission_time = escape(str(ctx['submission_time']))
    
    elems.append(Paragraph(
        f"Date : {report_date}<br/>"
        f"Store : {branch}<br/>"
        f"Prepared By : {prepared_by}<br/>"
        f"Submission Time : {submission_time}",
        styles["Normal"]
    ))
    elems.append(Spacer(1, 10))
    
    # 1. Attendance
    elems.append(Paragraph("1. DAILY ATTENDANCE & DISCIPLINE SUMMARY", styles["Heading2"]))
    att = data['att']
    att_table_data = [
        ["Total Staff", "Present", "Absent", "Late", "Approved Leave"],
        [att['total_staff'], att['present'], att['absent'], att['late'], att['approved']]
    ]
    t_att = Table(att_table_data)
    t_att.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
    elems.append(t_att)
    elems.append(Spacer(1, 6))
    
    remarks = escape(str(att['remarks'])) if att['remarks'] else ""
    elems.append(Paragraph(f"Key Observation : {remarks}", styles["Normal"]))
    elems.append(Spacer(1, 12))
    
    # 2. Yesterday
    elems.append(Paragraph("2. STORE-LEVEL TARGET PERFORMANCE (YESTERDAY)", styles["Heading2"]))
    y = data['yesterday']
    y_table = [
        ["Particulars", "Amount (₹)"],
        ["Yesterday Target", f"{y['target']:,.0f}"],
        ["Yesterday Achievement", f"{y['ach']:,.0f}"],
        ["Shortfall / Excess", f"{y['shortfall']:,.0f}"],
        ["Achievement %", f"{y['pct']:.1f}%"]
    ]
    t_y = Table(y_table, colWidths=[220, 120])
    t_y.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey)
    ]))
    elems.append(t_y)
    elems.append(Spacer(1, 12))
    
    # 3. Till Date
    elems.append(Paragraph("3. TARGET TILL DATE STATUS", styles["Heading2"]))
    ttd = data['ttd']
    ttd_table = [
        ["Particulars", "Amount (₹)"],
        ["Target Till Date", f"{ttd['target']:,.0f}"],
        ["Achieved Till Date", f"{ttd['ach']:,.0f}"],
        ["Backlog Till Date", f"{ttd['backlog']:,.0f}"],
        ["Achievement %", f"{ttd['pct']:.1f}%"]
    ]
    t_ttd = Table(ttd_table, colWidths=[220, 120])
    t_ttd.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey)
    ]))
    elems.append(t_ttd)
    elems.append(Spacer(1, 12))
    
    # Helper for Employee Tables
    name_style = ParagraphStyle("n", parent=styles["Normal"])
    
    def build_page(title, rows_list):
        elems.append(Paragraph(title, styles["Heading2"]))
        elems.append(Spacer(1, 6))
        
        # rows_list contains dicts: {name, daily_target, ttd, ach, backlog, pct, risk}
        table_data = [[
            "Name", "Daily Target", "Target Till Date",
            "Achieved Till Date", "Backlog", "Achievement %", "Risk"
        ]]
        
        for r in rows_list:
            risk_val = r['risk']
            color_val = status_color(risk_val)
            safe_name = escape(str(r['name']))
            
            table_data.append([
                Paragraph(safe_name, name_style),
                f"{r['daily_target']:,.0f}",
                f"{r['ttd']:,.0f}",
                f"{r['ach']:,.0f}",
                f"{r['backlog']:,.0f}",
                f"{r['pct']:.1f}%",
                Paragraph(f"<font color='{color_val}'>{risk_val}</font>", styles["Normal"])
            ])
            
        tbl = Table(
            table_data,
            repeatRows=1,
            colWidths=[110, 70, 75, 75, 70, 70, 60]
        )
        tbl.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.4, colors.black),
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ("FONTSIZE", (0, 0), (-1, -1), 8)
        ]))
        elems.append(tbl)
    
    # 4. Handset
    build_page("4. HANDSET PERFORMANCE – TILL DATE", data['h_rows'])
    elems.append(PageBreak())
    
    # 5. Accessories
    build_page("5. ACCESSORIES PERFORMANCE – TILL DATE", data['a_rows'])
    elems.append(Spacer(1, 12))
    
    # 6. Total
    build_page("6. TOTAL PERFORMANCE – TILL DATE", data['t_rows'])
    elems.append(PageBreak())
    
    # 7. Walk-in
    elems.append(Paragraph("7. WALK-IN & CONVERSION ANALYSIS", styles["Heading2"]))
    w = data['walkin']
    w_table = [
        ["Particulars", "Count"],
        ["Total Walk-ins", w['total']],
        ["Purchased Customers", w['purchased']],
        ["Not Purchased Customers", w['not_purchased']],
        ["Store Conversion %", f"{w['conversion']:.1f}%"]
    ]
    t_w = Table(w_table, colWidths=[220, 120])
    t_w.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey)
    ]))
    elems.append(t_w)
    elems.append(Spacer(1, 10))
    
    # Action Plan
    elems.append(Paragraph("Action Plan", styles["Heading2"]))
    ap_list = data['action_plan']
    # Format as 1. ..., 2. ...
    # Escape action plan items
    safe_ap = [escape(str(x)) for x in ap_list if x]
    ap_text = "<br/>".join([f"{i+1}. {x}" for i, x in enumerate(safe_ap)])
    elems.append(Paragraph(ap_text, styles["Normal"]))
    
    elems.append(Spacer(1, 8))
    elems.append(Paragraph(
        f"Today Store Target : ₹ {data['today_target']:,.0f}",
        styles["Normal"]
    ))
    
    doc.build(elems)
    buf.seek(0)
    return buf

# ------------------------------------------------
# ROUTES
# ------------------------------------------------

@app.route('/')
def home():
    return render_template('index.html')

@app.route('/report', methods=['POST'])
def report():
    try:
        # 1. Get Form Inputs
        report_date = request.form.get('report_date')
        operation_date_str = request.form.get('operation_date')
        branch = request.form.get('branch')
        prepared_by = request.form.get('prepared_by')
        submission_time = request.form.get('submission_time')
        
        total_staff = int(request.form.get('total_staff') or 0)
        present = int(request.form.get('present') or 0)
        absent = int(request.form.get('absent') or 0)
        late = int(request.form.get('late') or 0)
        approved = int(request.form.get('approved') or 0)
        remarks = request.form.get('remarks')
        
        total_walkins = int(request.form.get('total_walkins') or 0)
        purchased_customers = int(request.form.get('purchased_customers') or 0)
        
        today_target = float(request.form.get('today_target') or 0)
        
        action_plan = [
            request.form.get('ap1'),
            request.form.get('ap2'),
            request.form.get('ap3'),
            request.form.get('ap4'),
            request.form.get('ap5')
        ]
        
        # 2. Process Files
        sales_file = request.files.get('sales_file')
        emp_file = request.files.get('emp_file')
        
        if not sales_file or not emp_file:
            return "Missing files", 400
            
        start_op_date = datetime.strptime(operation_date_str, '%Y-%m-%d').date()
        
        # --- PANDAS PROCESSING (Copied from main.py) ---
        
        # Sales
        sales_df = pd.read_excel(sales_file)
        sales_df.columns = sales_df.columns.astype(str).str.strip().str.upper()
        total_mask = sales_df.iloc[:, 0].astype(str).str.upper().str.contains("TOTAL")
        if not total_mask.any():
            return "Sales Excel must contain a TOTAL row", 400
            
        total_row = sales_df[total_mask].iloc[[0]]
        
        monthly_target_col = find_col(sales_df.columns, ["MONTH", "TARGET"])
        total_ach_col = find_col(sales_df.columns, ["TOTAL", "ACH"])
        
        yesterday_ach_col = None
        for c in sales_df.columns:
            if "YESTERDAY" in c and "ACH" in c:
                yesterday_ach_col = c
                
        if not all([monthly_target_col, total_ach_col, yesterday_ach_col]):
            return f"Missing columns in Sales Excel. Found: {sales_df.columns.tolist()}", 400
            
        days_in_month = calendar.monthrange(start_op_date.year, start_op_date.month)[1]
        days_completed = start_op_date.day
        
        monthly_target_total = pd.to_numeric(total_row[monthly_target_col], errors="coerce").iloc[0]
        total_achievement = pd.to_numeric(total_row[total_ach_col], errors="coerce").iloc[0]
        yesterday_achievement = pd.to_numeric(total_row[yesterday_ach_col], errors="coerce").iloc[0]
        
        # Yesterday
        yesterday_target = monthly_target_total / days_in_month if days_in_month else 0
        shortfall_excess = yesterday_target - yesterday_achievement
        yesterday_pct = (yesterday_achievement / yesterday_target * 100) if yesterday_target else 0
        
        # Till Date
        target_till_date = (monthly_target_total / days_in_month) * days_completed if days_in_month else 0
        achieved_till_date = total_achievement
        backlog_till_date = target_till_date - achieved_till_date
        ttd_pct = (achieved_till_date / target_till_date * 100) if target_till_date else 0
        
        # Employee
        df = pd.read_excel(emp_file, header=[0, 1])
        df.columns = [
            f"{a}_{b}".strip().upper() if "UNNAMED" not in str(a).upper() else b.strip().upper()
            for a, b in df.columns
        ]
        df = df.rename(columns={df.columns[0]: "SALESMAN"})
        df = df[df["SALESMAN"].astype(str).str.upper() != "TOTAL"]
        
        df = df.rename(columns={
            "HANDSET_TARGET": "HS_TARGET", "HANDSET_TOTAL ACHIEVEMENT": "HS_ACH",
            "ACCESSORIES_TARGET": "ACC_TARGET", "ACCESSORIES_TOTAL ACHIEVEMENT": "ACC_ACH"
        })
        
        # Helper for row processing
        def process_row(name, d_tgt, ttd_tgt, ach, back, pct, risk):
            return {
                'name': name, 'daily_target': d_tgt, 'ttd': ttd_tgt, 
                'ach': ach, 'backlog': back, 'pct': pct, 'risk': risk
            }
            
        df["HS_DAILY_TARGET"] = df["HS_TARGET"] / days_in_month
        df["HS_TARGET_TILL_DATE"] = df["HS_DAILY_TARGET"] * days_completed
        df["HS_ACH_TILL_DATE"] = df["HS_ACH"]
        df["HS_BACKLOG"] = df["HS_TARGET_TILL_DATE"] - df["HS_ACH_TILL_DATE"]
        df["HS_%"] = (df["HS_ACH_TILL_DATE"] / df["HS_TARGET_TILL_DATE"].replace(0, pd.NA)).fillna(0) * 100
        df["HS_RISK"] = df["HS_%"].apply(status_logic)
        
        df["ACC_DAILY_TARGET"] = df["ACC_TARGET"] / days_in_month
        df["ACC_TARGET_TILL_DATE"] = df["ACC_DAILY_TARGET"] * days_completed
        df["ACC_ACH_TILL_DATE"] = df["ACC_ACH"]
        df["ACC_BACKLOG"] = df["ACC_TARGET_TILL_DATE"] - df["ACC_ACH_TILL_DATE"]
        df["ACC_%"] = (df["ACC_ACH_TILL_DATE"] / df["ACC_TARGET_TILL_DATE"].replace(0, pd.NA)).fillna(0) * 100
        df["ACC_RISK"] = df["ACC_%"].apply(status_logic)
        
        df["TOTAL_DAILY_TARGET"] = df["HS_DAILY_TARGET"] + df["ACC_DAILY_TARGET"]
        df["TOTAL_TARGET_TILL_DATE"] = df["HS_TARGET_TILL_DATE"] + df["ACC_TARGET_TILL_DATE"]
        df["TOTAL_ACH_TILL_DATE"] = df["HS_ACH_TILL_DATE"] + df["ACC_ACH_TILL_DATE"]
        df["TOTAL_BACKLOG"] = df["TOTAL_TARGET_TILL_DATE"] - df["TOTAL_ACH_TILL_DATE"]
        df["TOTAL_%"] = (df["TOTAL_ACH_TILL_DATE"] / df["TOTAL_TARGET_TILL_DATE"].replace(0, pd.NA)).fillna(0) * 100
        df["TOTAL_RISK"] = df["TOTAL_%"].apply(status_logic)
        
        h_sorted = sort_df(df, "HS_RISK", "HS_%")
        a_sorted = sort_df(df, "ACC_RISK", "ACC_%")
        t_sorted = sort_df(df, "TOTAL_RISK", "TOTAL_%")
        
        # Serialize rows for template/pdf
        h_rows = [process_row(r['SALESMAN'], r['HS_DAILY_TARGET'], r['HS_TARGET_TILL_DATE'], r['HS_ACH_TILL_DATE'], r['HS_BACKLOG'], r['HS_%'], r['HS_RISK']) for _, r in h_sorted.iterrows()]
        a_rows = [process_row(r['SALESMAN'], r['ACC_DAILY_TARGET'], r['ACC_TARGET_TILL_DATE'], r['ACC_ACH_TILL_DATE'], r['ACC_BACKLOG'], r['ACC_%'], r['ACC_RISK']) for _, r in a_sorted.iterrows()]
        t_rows = [process_row(r['SALESMAN'], r['TOTAL_DAILY_TARGET'], r['TOTAL_TARGET_TILL_DATE'], r['TOTAL_ACH_TILL_DATE'], r['TOTAL_BACKLOG'], r['TOTAL_%'], r['TOTAL_RISK']) for _, r in t_sorted.iterrows()]
        
        # Walk-ins
        not_purchased_customers = max(total_walkins - purchased_customers, 0)
        store_conversion_pct = (purchased_customers / total_walkins * 100) if total_walkins else 0
        
        # 3. Compile Data
        session_id = str(uuid.uuid4())
        data = {
            'context': {
                'report_date': report_date,
                'branch': branch,
                'prepared_by': prepared_by,
                'submission_time': submission_time
            },
            'att': {
                'total_staff': total_staff, 'present': present, 'absent': absent,
                'late': late, 'approved': approved, 'remarks': remarks
            },
            'yesterday': {
                'target': yesterday_target, 'ach': yesterday_achievement,
                'shortfall': shortfall_excess, 'pct': yesterday_pct
            },
            'ttd': {
                'target': target_till_date, 'ach': achieved_till_date,
                'backlog': backlog_till_date, 'pct': ttd_pct
            },
            'h_rows': h_rows,
            'a_rows': a_rows,
            't_rows': t_rows,
            'walkin': {
                'total': total_walkins, 'purchased': purchased_customers,
                'not_purchased': not_purchased_customers, 'conversion': store_conversion_pct
            },
            'action_plan': action_plan,
            'today_target': today_target
        }
        
        DATA_STORE[session_id] = data
        
        # 4. Render Template
        return render_template(
            'report.html',
            session_id=session_id,
            **data
        )
    except Exception as e:
        return f"<h3>Error generating report:</h3><pre>{traceback.format_exc()}</pre>", 500

@app.route('/download_pdf/<session_id>')
def download_pdf(session_id):
    try:
        data = DATA_STORE.get(session_id)
        if not data:
            return "Session expired or invalid (Server restarted?). Please generate the report again.", 404
            
        pdf_buf = build_msm_pdf(data)
        
        return send_file(
            pdf_buf,
            as_attachment=True,
            download_name="CELLPOINT_DAILY_MSM_REPORT.pdf",
            mimetype='application/pdf'
        )
    except Exception as e:
        return f"<h3>Error generating PDF:</h3><pre>{traceback.format_exc()}</pre>", 500

if __name__ == '__main__':
    app.run(debug=True)
