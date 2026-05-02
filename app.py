import streamlit as st
import sqlite3
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import date, datetime, time
import io
import os

# ─── إعدادات الصفحة ───────────────────────────────────────────────────────────
st.set_page_config(
    page_title="متابعة السيارة",
    page_icon="🚗",
    layout="wide",
    initial_sidebar_state="expanded",
)

DB_PATH = "car_tracker.db"

# ─── تحويل التاريخ لعربي ──────────────────────────────────────────────────────
MONTHS_AR = {
    1: "يناير", 2: "فبراير", 3: "مارس", 4: "أبريل",
    5: "مايو",  6: "يونيو",  7: "يوليو", 8: "أغسطس",
    9: "سبتمبر", 10: "أكتوبر", 11: "نوفمبر", 12: "ديسمبر",
}
DAYS_AR = {
    "Monday": "الاثنين", "Tuesday": "الثلاثاء", "Wednesday": "الأربعاء",
    "Thursday": "الخميس", "Friday": "الجمعة", "Saturday": "السبت", "Sunday": "الأحد",
}

def arabic_date(dt) -> str:
    """يحول التاريخ لنص عربي جميل مثل: الجمعة ٤ أبريل ٢٠٢٦"""
    if pd.isna(dt):
        return ""
    if hasattr(dt, 'date'):
        d = dt
    else:
        d = pd.to_datetime(dt)
    day_name = DAYS_AR.get(d.strftime("%A"), d.strftime("%A"))
    month_name = MONTHS_AR.get(d.month, "")
    return f"{day_name} {d.day} {month_name} {d.year}"

def arabic_month(period_str: str) -> str:
    """يحول '2026-04' إلى 'أبريل ٢٠٢٦'"""
    try:
        y, m = period_str.split("-")
        return f"{MONTHS_AR.get(int(m), m)} {y}"
    except Exception:
        return period_str

# ─── قاعدة البيانات ───────────────────────────────────────────────────────────
def get_conn():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.execute("PRAGMA journal_mode=WAL")
    return conn

def init_db():
    with get_conn() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS records (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                يوم             TEXT,
                مسلسل           INTEGER,
                تاريخ           TEXT,
                وقت_البداية     TEXT DEFAULT '',
                وقت_النهاية     TEXT DEFAULT '',
                بداية_عداد      REAL DEFAULT 0,
                نهاية_عداد      REAL DEFAULT 0,
                كيلومترات       REAL DEFAULT 0,
                بنزين           REAL DEFAULT 0,
                زيت             REAL DEFAULT 0,
                باقة_موبايل     REAL DEFAULT 0,
                صيانة           REAL DEFAULT 0,
                أعطال           REAL DEFAULT 0,
                إجمالي_تكاليف   REAL DEFAULT 0,
                دخل             REAL DEFAULT 0,
                صافي_ربح        REAL DEFAULT 0,
                تكلفة_كيلو      REAL DEFAULT 0
            )
        """)
        # إضافة الأعمدة الجديدة إذا لم تكن موجودة (ترقية قاعدة البيانات القديمة)
        for col in ["وقت_البداية TEXT DEFAULT ''", "وقت_النهاية TEXT DEFAULT ''"]:
            try:
                conn.execute(f"ALTER TABLE records ADD COLUMN {col}")
            except Exception:
                pass
        conn.commit()

def load_data() -> pd.DataFrame:
    with get_conn() as conn:
        df = pd.read_sql("SELECT * FROM records ORDER BY تاريخ ASC, id ASC", conn)
    if df.empty:
        return df
    df["تاريخ"] = pd.to_datetime(df["تاريخ"], errors="coerce")
    for col in ["وقت_البداية", "وقت_النهاية"]:
        if col not in df.columns:
            df[col] = ""
    return df

def save_record(row: dict):
    cols = ", ".join(f'"{k}"' for k in row.keys())
    placeholders = ", ".join("?" for _ in row)
    with get_conn() as conn:
        conn.execute(f"INSERT INTO records ({cols}) VALUES ({placeholders})", list(row.values()))
        conn.commit()

def update_record(rec_id: int, row: dict):
    sets = ", ".join(f'"{k}" = ?' for k in row.keys())
    with get_conn() as conn:
        conn.execute(f"UPDATE records SET {sets} WHERE id = ?", list(row.values()) + [rec_id])
        conn.commit()

def delete_record(rec_id: int):
    with get_conn() as conn:
        conn.execute("DELETE FROM records WHERE id = ?", (rec_id,))
        conn.commit()

def calc_fields(benz, oil, mobile, maint, fault, start_km, end_km, income):
    kms   = max(0.0, float(end_km) - float(start_km))
    costs = float(benz) + float(oil) + float(mobile) + float(maint) + float(fault)
    net   = float(income) - costs
    # تكلفة الكيلو = إجمالي التكاليف ÷ الكيلومترات (مش البنزين بس)
    cost_km = round(costs / kms, 4) if kms > 0 else 0.0
    return kms, costs, net, cost_km

def calc_work_hours(start_str: str, end_str: str) -> str:
    """يحسب ساعات العمل من وقت البداية والنهاية"""
    try:
        if not start_str or not end_str:
            return ""
        t1 = datetime.strptime(start_str, "%H:%M")
        t2 = datetime.strptime(end_str, "%H:%M")
        diff = t2 - t1
        if diff.total_seconds() < 0:
            diff = diff + pd.Timedelta(days=1)
        total_mins = int(diff.total_seconds() // 60)
        h, m = divmod(total_mins, 60)
        return f"{h} س {m} د"
    except Exception:
        return ""

# ─── استيراد Excel - محسّن لتجاهل الصفوف الفارغة ────────────────────────────
def import_excel(file_bytes):
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    all_rows = []
    for sheet_name in xls.sheet_names:
        raw = pd.read_excel(xls, sheet_name=sheet_name, header=None)
        # إيجاد صف الرأس (يحتوي على "التاريخ" أو "م")
        header_row = None
        for i, row in raw.iterrows():
            vals = [str(v).strip() for v in row.values]
            if any(v in ("التاريخ", "م", "تاريخ") for v in vals):
                header_row = i
                break
        if header_row is None:
            continue
        df = pd.read_excel(xls, sheet_name=sheet_name, header=header_row)
        df = df.dropna(how="all").reset_index(drop=True)

        # تجاهل صف الإجماليات
        df = df[~df.iloc[:, 1].astype(str).str.contains("الاجمالي|إجمالي|مجموع", na=False)]

        cols = list(df.columns)
        n = len(cols)

        def gcol(df, possible_names, idx_fallback=None):
            for name in possible_names:
                if name in df.columns:
                    return df[name]
            if idx_fallback is not None and idx_fallback < n:
                return df.iloc[:, idx_fallback]
            return pd.Series([0] * len(df))

        day_col   = gcol(df, ["Unnamed: 0"], 0)
        ser_col   = gcol(df, ["م", "المسلسل"], 1)
        date_col  = gcol(df, ["التاريخ", "تاريخ"], 2)
        benz_col  = gcol(df, ["بنزين"], 4)
        oil_col   = gcol(df, ["زيت"], 5)

        has_tel = any("تليفون" in str(c) or "موبايل" in str(c) or "باقة" in str(c) for c in cols)
        if has_tel:
            tel_col   = gcol(df, ["تليفون", "باقة", "موبايل"], 6)
            maint_col = gcol(df, ["صيانه", "صيانة"], 7)
            fault_col = gcol(df, ["اعطال", "أعطال"], 8)
            inc_col   = gcol(df, ["دخل"], 13)
            start_col = gcol(df, ["بداية ", "بداية"], 15)
            end_col   = gcol(df, ["نهاية"], 16)
        else:
            tel_col   = pd.Series([0] * len(df))
            maint_col = gcol(df, ["صيانه", "صيانة"], 6)
            fault_col = gcol(df, ["اعطال", "أعطال"], 7)
            inc_col   = gcol(df, ["دخل"], 12)
            start_col = gcol(df, ["بداية ", "بداية"], 14)
            end_col   = gcol(df, ["نهاية"], 15)

        def to_f(s):
            return pd.to_numeric(s, errors="coerce").fillna(0)

        for i in range(len(df)):
            try:
                raw_date = date_col.iloc[i]
                if pd.isna(raw_date) or str(raw_date).strip() in ("", "nan", "NaT"):
                    continue
                dt = pd.to_datetime(raw_date, errors="coerce")
                if pd.isna(dt):
                    continue

                # ✅ تجاهل الصفوف الفارغة: لازم يكون فيه دخل > 0 أو مصاريف > 0
                benz_v  = float(to_f(benz_col.iloc[[i]]).iloc[0])
                oil_v   = float(to_f(oil_col.iloc[[i]]).iloc[0])
                mob_v   = float(to_f(tel_col.iloc[[i]]).iloc[0])
                maint_v = float(to_f(maint_col.iloc[[i]]).iloc[0])
                fault_v = float(to_f(fault_col.iloc[[i]]).iloc[0])
                inc_v   = float(to_f(inc_col.iloc[[i]]).iloc[0])
                start_v = float(to_f(start_col.iloc[[i]]).iloc[0])
                end_v   = float(to_f(end_col.iloc[[i]]).iloc[0])

                # تجاهل الصفوف اللي كل قيمها صفر (صفوف فارغة من الإكسل)
                if inc_v == 0 and benz_v == 0 and oil_v == 0 and maint_v == 0 and fault_v == 0 and mob_v == 0:
                    continue

                date_str = dt.strftime("%Y-%m-%d")
                day_val  = str(day_col.iloc[i]).strip()
                if day_val in ("nan", "NaT", ""):
                    day_val = DAYS_AR.get(dt.strftime("%A"), "")

                kms, costs, net, cost_km = calc_fields(benz_v, oil_v, mob_v, maint_v, fault_v, start_v, end_v, inc_v)
                ser_val = to_f(ser_col.iloc[[i]]).iloc[0]

                all_rows.append({
                    "يوم": day_val,
                    "مسلسل": int(ser_val) if ser_val > 0 else None,
                    "تاريخ": date_str,
                    "وقت_البداية": "",
                    "وقت_النهاية": "",
                    "بداية_عداد": start_v,
                    "نهاية_عداد": end_v,
                    "كيلومترات": kms,
                    "بنزين": benz_v,
                    "زيت": oil_v,
                    "باقة_موبايل": mob_v,
                    "صيانة": maint_v,
                    "أعطال": fault_v,
                    "إجمالي_تكاليف": costs,
                    "دخل": inc_v,
                    "صافي_ربح": net,
                    "تكلفة_كيلو": cost_km,
                })
            except Exception:
                continue
    return all_rows

# ─── تصدير PDF ────────────────────────────────────────────────────────────────
def export_pdf(df: pd.DataFrame) -> bytes:
    try:
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib import colors
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
        from reportlab.lib.units import cm
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        import arabic_reshaper
        from bidi.algorithm import get_display
    except ImportError:
        # fallback without Arabic reshaping
        arabic_reshaper = None

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4),
                            rightMargin=1*cm, leftMargin=1*cm,
                            topMargin=1.5*cm, bottomMargin=1.5*cm)

    story = []

    def ar(text):
        """يعالج النص العربي للعرض الصحيح في PDF"""
        try:
            import arabic_reshaper
            from bidi.algorithm import get_display
            reshaped = arabic_reshaper.reshape(str(text))
            return get_display(reshaped)
        except Exception:
            return str(text)

    # عنوان التقرير
    title_style = ParagraphStyle('title', fontSize=16, alignment=1, spaceAfter=12)
    story.append(Paragraph(ar("تقرير متابعة السيارة"), title_style))
    story.append(Spacer(1, 0.3*cm))

    # ملخص سريع
    total_days   = len(df)
    total_income = df["دخل"].sum()
    total_costs  = df["إجمالي_تكاليف"].sum()
    total_net    = df["صافي_ربح"].sum()
    total_km     = df["كيلومترات"].sum()
    avg_cpk      = df[df["تكلفة_كيلو"] > 0]["تكلفة_كيلو"].mean()

    summary_data = [
        [ar("إجمالي الأيام"), ar("إجمالي الدخل"), ar("إجمالي المصاريف"), ar("صافي الربح"), ar("إجمالي الكيلومترات"), ar("متوسط تكلفة الكيلو")],
        [str(total_days),
         f"{total_income:,.0f}",
         f"{total_costs:,.0f}",
         f"{total_net:,.0f}",
         f"{total_km:,.0f}",
         f"{avg_cpk:.3f}" if not pd.isna(avg_cpk) else "0"],
    ]

    summary_table = Table(summary_data, colWidths=[4*cm]*6)
    summary_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1e3a5f')),
        ('TEXTCOLOR',  (0,0), (-1,0), colors.white),
        ('ALIGN',      (0,0), (-1,-1), 'CENTER'),
        ('FONTSIZE',   (0,0), (-1,-1), 9),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.HexColor('#f0f4f8'), colors.white]),
        ('GRID',       (0,0), (-1,-1), 0.5, colors.HexColor('#cccccc')),
        ('TOPPADDING', (0,0), (-1,-1), 5),
        ('BOTTOMPADDING', (0,0), (-1,-1), 5),
    ]))
    story.append(summary_table)
    story.append(Spacer(1, 0.5*cm))

    # جدول البيانات
    headers = [ar(h) for h in ["التاريخ", "اليوم", "الدخل", "المصاريف", "صافي الربح", "الكيلومترات", "بنزين", "صيانة", "أعطال", "تكلفة الكيلو"]]
    table_data = [headers]

    for _, row in df.sort_values("تاريخ", ascending=False).iterrows():
        table_data.append([
            ar(arabic_date(row["تاريخ"])) if "arabic_reshaper" in dir() else str(row["تاريخ"])[:10],
            ar(str(row["يوم"])),
            f"{row['دخل']:,.0f}",
            f"{row['إجمالي_تكاليف']:,.0f}",
            f"{row['صافي_ربح']:,.0f}",
            f"{row['كيلومترات']:,.0f}",
            f"{row['بنزين']:,.0f}",
            f"{row['صيانة']:,.0f}",
            f"{row['أعطال']:,.0f}",
            f"{row['تكلفة_كيلو']:.3f}",
        ])

    col_widths = [3.8*cm, 2.5*cm, 2.5*cm, 2.5*cm, 2.5*cm, 2.5*cm, 2*cm, 2*cm, 2*cm, 2.5*cm]
    data_table = Table(table_data, colWidths=col_widths, repeatRows=1)
    data_table.setStyle(TableStyle([
        ('BACKGROUND',    (0,0), (-1,0), colors.HexColor('#1e3a5f')),
        ('TEXTCOLOR',     (0,0), (-1,0), colors.white),
        ('ALIGN',         (0,0), (-1,-1), 'CENTER'),
        ('FONTSIZE',      (0,0), (-1,-1), 7.5),
        ('ROWBACKGROUNDS',(0,1), (-1,-1), [colors.HexColor('#f5f8fc'), colors.white]),
        ('GRID',          (0,0), (-1,-1), 0.4, colors.HexColor('#dddddd')),
        ('TOPPADDING',    (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
    ]))
    story.append(data_table)

    doc.build(story)
    return buf.getvalue()

# ─── CSS والواجهة ─────────────────────────────────────────────────────────────
def apply_theme(dark: bool):
    if dark:
        bg = "#0f172a"; card_bg = "#1e293b"; text = "#f1f5f9"
        border = "#334155"; accent = "#38bdf8"; sidebar_bg = "#1e293b"
    else:
        bg = "#f0f4f8"; card_bg = "#ffffff"; text = "#1a2332"
        border = "#dde3ea"; accent = "#1d4ed8"; sidebar_bg = "#e8edf3"

    st.markdown(f"""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {{
        font-family: 'Cairo', sans-serif !important;
        direction: rtl;
        text-align: right;
        font-size: 16px !important;
    }}
    .stApp {{ background-color: {bg}; color: {text}; }}

    section[data-testid="stSidebar"] {{
        background-color: {sidebar_bg};
        border-left: 1px solid {border};
    }}
    section[data-testid="stSidebar"] * {{
        font-size: 15px !important;
    }}

    /* كروت المقاييس */
    .metric-card {{
        background: {card_bg};
        border-radius: 18px;
        padding: 22px 18px;
        border: 1px solid {border};
        box-shadow: 0 3px 12px rgba(0,0,0,0.09);
        text-align: center;
        margin-bottom: 12px;
    }}
    .metric-card .label {{
        font-size: 0.95rem;
        color: {'#94a3b8' if dark else '#64748b'};
        font-weight: 600;
        margin-bottom: 6px;
    }}
    .metric-card .value {{
        font-size: 1.8rem;
        font-weight: 800;
        color: {accent};
        line-height: 1.2;
    }}
    .metric-card .sub {{
        font-size: 0.8rem;
        color: {'#64748b' if dark else '#94a3b8'};
        margin-top: 5px;
    }}

    /* عناوين الأقسام */
    .section-title {{
        font-size: 1.25rem;
        font-weight: 700;
        color: {text};
        border-right: 5px solid {accent};
        padding-right: 14px;
        margin: 28px 0 16px 0;
        background: {'rgba(56,189,248,0.06)' if dark else 'rgba(29,78,216,0.04)'};
        padding: 10px 14px;
        border-radius: 0 8px 8px 0;
    }}

    /* بطاقات الأحداث المميزة */
    .insight-card {{
        background: {card_bg};
        border-radius: 14px;
        padding: 14px 18px;
        border: 1px solid {border};
        margin-bottom: 10px;
        font-size: 0.95rem;
        line-height: 1.6;
    }}

    /* بطاقة الساعات */
    .hours-card {{
        background: {'rgba(56,189,248,0.08)' if dark else 'rgba(29,78,216,0.05)'};
        border-radius: 14px;
        padding: 14px 18px;
        border: 1px solid {'rgba(56,189,248,0.2)' if dark else 'rgba(29,78,216,0.15)'};
        margin-bottom: 12px;
        text-align: center;
    }}

    /* النماذج */
    div[data-testid="stForm"] {{
        background: {card_bg};
        border-radius: 18px;
        padding: 22px;
        border: 1px solid {border};
        box-shadow: 0 2px 10px rgba(0,0,0,0.06);
    }}

    /* الأزرار */
    .stButton > button {{
        font-family: 'Cairo', sans-serif !important;
        font-weight: 700 !important;
        font-size: 1rem !important;
        border-radius: 10px;
        padding: 8px 20px;
        transition: all 0.2s;
    }}

    /* حقول الإدخال */
    .stSelectbox label, .stNumberInput label,
    .stDateInput label, .stTextInput label,
    .stTimeInput label, .stRadio label {{
        font-family: 'Cairo', sans-serif !important;
        font-weight: 600 !important;
        font-size: 0.95rem !important;
        color: {text} !important;
    }}
    input, select, textarea {{
        font-size: 1rem !important;
        font-family: 'Cairo', sans-serif !important;
    }}

    .stDataFrame {{ direction: rtl; font-size: 0.9rem; }}
    .stAlert {{ border-radius: 12px; font-size: 0.95rem; }}
    hr {{ border-color: {border}; }}

    .stTabs [data-baseweb="tab"] {{
        font-family: 'Cairo', sans-serif !important;
        font-weight: 600 !important;
        font-size: 1rem !important;
    }}

    /* عرض للموبايل */
    @media (max-width: 768px) {{
        .metric-card .value {{ font-size: 1.5rem; }}
        .section-title {{ font-size: 1.1rem; }}
        html, body {{ font-size: 15px !important; }}
    }}
    </style>
    """, unsafe_allow_html=True)

def metric_card(label, value, sub="", color="#38bdf8"):
    st.markdown(f"""
    <div class="metric-card">
        <div class="label">{label}</div>
        <div class="value" style="color:{color}">{value}</div>
        {"<div class='sub'>" + sub + "</div>" if sub else ""}
    </div>
    """, unsafe_allow_html=True)

def fmt_egp(v):
    return f"{'+'if v>0 else ''}{v:,.0f} ج.م"

# ─── الرئيسية ─────────────────────────────────────────────────────────────────
def page_home(df_all):
    st.markdown('<div class="section-title">📋 ملخص سريع</div>', unsafe_allow_html=True)

    if df_all.empty:
        st.info("لا توجد بيانات بعد. ابدأ بإضافة بيانات أو استيراد ملف Excel.")
        return

    df_all["شهر_فترة"] = df_all["تاريخ"].dt.to_period("M").astype(str)
    months_raw = sorted(df_all["شهر_فترة"].unique().tolist(), reverse=True)
    months_display = {arabic_month(m): m for m in months_raw}
    options = ["الكل"] + list(months_display.keys())

    sel_display = st.selectbox("🗓️ فلترة حسب الشهر", options, key="home_month")
    if sel_display == "الكل":
        dff = df_all.copy()
    else:
        dff = df_all[df_all["شهر_فترة"] == months_display[sel_display]]

    # كروت الملخص الرئيسية
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        metric_card("💰 إجمالي الدخل", fmt_egp(dff["دخل"].sum()), f"{len(dff)} يوم عمل", "#22c55e")
    with c2:
        metric_card("💸 إجمالي المصاريف", fmt_egp(dff["إجمالي_تكاليف"].sum()), "", "#f97316")
    with c3:
        net = dff["صافي_ربح"].sum()
        metric_card("📈 صافي الربح", fmt_egp(net), "", "#22c55e" if net >= 0 else "#ef4444")
    with c4:
        avg_km = dff["كيلومترات"].mean() if len(dff) > 0 else 0
        metric_card("🛣️ متوسط الكيلومترات", f"{avg_km:,.0f} كم/يوم", f"إجمالي: {dff['كيلومترات'].sum():,.0f} كم", "#a78bfa")

    # كرت تكلفة الكيلو (المحسوبة على الإجمالي مش البنزين بس)
    valid_cpk = dff[dff["تكلفة_كيلو"] > 0]["تكلفة_كيلو"]
    avg_cpk = valid_cpk.mean() if not valid_cpk.empty else 0
    c5, c6 = st.columns(2)
    with c5:
        metric_card("📍 متوسط تكلفة الكيلو", f"{avg_cpk:.3f} ج.م/كم",
                    "= إجمالي التكاليف ÷ الكيلومترات", "#fb7185")
    with c6:
        avg_daily_net = dff["صافي_ربح"].mean() if len(dff) > 0 else 0
        metric_card("📊 متوسط الربح اليومي", fmt_egp(avg_daily_net), "", "#38bdf8")

    # سجل الأيام
    st.markdown('<div class="section-title">📅 سجل الأيام</div>', unsafe_allow_html=True)
    display_df = dff[[
        "تاريخ", "يوم", "وقت_البداية", "وقت_النهاية",
        "كيلومترات", "بنزين", "زيت", "باقة_موبايل",
        "صيانة", "أعطال", "إجمالي_تكاليف", "دخل", "صافي_ربح", "تكلفة_كيلو",
    ]].copy()
    display_df["تاريخ"] = display_df["تاريخ"].apply(arabic_date)
    display_df.columns = [
        "التاريخ", "اليوم", "بداية الشغل", "نهاية الشغل",
        "الكيلومترات", "بنزين", "زيت", "باقة موبايل",
        "صيانة", "أعطال", "إجمالي التكاليف", "الدخل", "صافي الربح", "تكلفة الكيلو",
    ]
    st.dataframe(display_df.iloc[::-1], use_container_width=True, height=400)

    # تصدير Excel سريع
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as wr:
        display_df.to_excel(wr, index=False, sheet_name="البيانات")
    st.download_button("📥 تحميل Excel", data=buf.getvalue(),
                       file_name=f"تتبع_السيارة_{date.today()}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ─── إضافة / تعديل ────────────────────────────────────────────────────────────
def page_add_edit():
    tab1, tab2 = st.tabs(["➕ إضافة يوم جديد", "✏️ تعديل / حذف"])

    with tab1:
        st.markdown('<div class="section-title">➕ إضافة يوم جديد</div>', unsafe_allow_html=True)

        with st.form("add_form", clear_on_submit=True):
            c1, c2 = st.columns(2)
            with c1:
                sel_date   = st.date_input("📅 التاريخ", value=date.today())
                start_time = st.text_input("🕐 وقت بداية الشغل (مثال: 08:00)", value="", placeholder="HH:MM")
                end_time   = st.text_input("🕔 وقت نهاية الشغل (مثال: 18:00)", value="", placeholder="HH:MM")
                start_km   = st.number_input("🔢 بداية العداد", min_value=0.0, value=0.0, step=1.0)
                end_km     = st.number_input("🔢 نهاية العداد",  min_value=0.0, value=0.0, step=1.0)
                income     = st.number_input("💰 الدخل (ج.م)",  min_value=0.0, value=0.0, step=50.0)
            with c2:
                benz   = st.number_input("⛽ بنزين (ج.م)",       min_value=0.0, value=0.0, step=10.0)
                oil    = st.number_input("🛢️ زيت (ج.م)",          min_value=0.0, value=0.0, step=10.0)
                mobile = st.number_input("📱 باقة موبايل (ج.م)",  min_value=0.0, value=0.0, step=10.0)
                maint  = st.number_input("🔧 صيانة (ج.م)",        min_value=0.0, value=0.0, step=50.0)
                fault  = st.number_input("⚠️ أعطال (ج.م)",        min_value=0.0, value=0.0, step=50.0)

            # معاينة مباشرة
            kms_p, costs_p, net_p, cpk_p = calc_fields(benz, oil, mobile, maint, fault, start_km, end_km, income)
            work_hrs = calc_work_hours(start_time, end_time)

            pc1, pc2, pc3, pc4 = st.columns(4)
            pc1.metric("الكيلومترات",   f"{kms_p:,.0f} كم")
            pc2.metric("إجمالي التكاليف", f"{costs_p:,.0f} ج.م")
            pc3.metric("صافي الربح",    f"{net_p:,.0f} ج.م")
            pc4.metric("تكلفة الكيلو",  f"{cpk_p:.3f} ج.م/كم")

            if work_hrs:
                st.info(f"⏱️ ساعات العمل: **{work_hrs}**")

            submitted = st.form_submit_button("💾 حفظ", use_container_width=True, type="primary")

        if submitted:
            day_name = DAYS_AR.get(sel_date.strftime("%A"), "")
            kms, costs, net, cpk = calc_fields(benz, oil, mobile, maint, fault, start_km, end_km, income)
            df_tmp = load_data()
            ser = (int(df_tmp["مسلسل"].max()) + 1) if not df_tmp.empty and df_tmp["مسلسل"].notna().any() else 1
            save_record({
                "يوم": day_name,
                "مسلسل": ser,
                "تاريخ": sel_date.isoformat(),
                "وقت_البداية": start_time.strip(),
                "وقت_النهاية": end_time.strip(),
                "بداية_عداد": start_km,
                "نهاية_عداد": end_km,
                "كيلومترات": kms,
                "بنزين": benz,
                "زيت": oil,
                "باقة_موبايل": mobile,
                "صيانة": maint,
                "أعطال": fault,
                "إجمالي_تكاليف": costs,
                "دخل": income,
                "صافي_ربح": net,
                "تكلفة_كيلو": cpk,
            })
            st.success(f"✅ تم حفظ بيانات {arabic_date(sel_date)}")
            st.rerun()

    with tab2:
        st.markdown('<div class="section-title">✏️ تعديل / حذف سجل</div>', unsafe_allow_html=True)
        df = load_data()
        if df.empty:
            st.info("لا توجد سجلات.")
            return

        df["عرض"] = df["تاريخ"].apply(arabic_date) + " | دخل: " + df["دخل"].apply(lambda x: f"{x:,.0f}")
        sel = st.selectbox("اختر السجل للتعديل", df["عرض"].tolist())
        sel_row = df[df["عرض"] == sel].iloc[0]
        rid = int(sel_row["id"])

        with st.form("edit_form"):
            c1, c2 = st.columns(2)
            with c1:
                e_date   = st.date_input("📅 التاريخ", value=pd.to_datetime(sel_row["تاريخ"]).date())
                e_st     = st.text_input("🕐 وقت بداية الشغل", value=str(sel_row.get("وقت_البداية", "") or ""))
                e_et     = st.text_input("🕔 وقت نهاية الشغل",  value=str(sel_row.get("وقت_النهاية", "") or ""))
                e_start  = st.number_input("🔢 بداية العداد", value=float(sel_row["بداية_عداد"]), step=1.0)
                e_end    = st.number_input("🔢 نهاية العداد",  value=float(sel_row["نهاية_عداد"]),  step=1.0)
                e_income = st.number_input("💰 الدخل", value=float(sel_row["دخل"]), step=50.0)
            with c2:
                e_benz   = st.number_input("⛽ بنزين",        value=float(sel_row["بنزين"]),       step=10.0)
                e_oil    = st.number_input("🛢️ زيت",           value=float(sel_row["زيت"]),         step=10.0)
                e_mobile = st.number_input("📱 باقة موبايل",  value=float(sel_row["باقة_موبايل"]), step=10.0)
                e_maint  = st.number_input("🔧 صيانة",        value=float(sel_row["صيانة"]),       step=50.0)
                e_fault  = st.number_input("⚠️ أعطال",        value=float(sel_row["أعطال"]),       step=50.0)

            col_save, col_del = st.columns(2)
            save_btn = col_save.form_submit_button("💾 حفظ التعديلات", use_container_width=True, type="primary")
            del_btn  = col_del.form_submit_button("🗑️ حذف هذا السجل", use_container_width=True)

        if save_btn:
            kms, costs, net, cpk = calc_fields(e_benz, e_oil, e_mobile, e_maint, e_fault, e_start, e_end, e_income)
            update_record(rid, {
                "يوم": DAYS_AR.get(e_date.strftime("%A"), ""),
                "تاريخ": e_date.isoformat(),
                "وقت_البداية": e_st.strip(),
                "وقت_النهاية": e_et.strip(),
                "بداية_عداد": e_start,
                "نهاية_عداد": e_end,
                "كيلومترات": kms,
                "بنزين": e_benz,
                "زيت": e_oil,
                "باقة_موبايل": e_mobile,
                "صيانة": e_maint,
                "أعطال": e_fault,
                "إجمالي_تكاليف": costs,
                "دخل": e_income,
                "صافي_ربح": net,
                "تكلفة_كيلو": cpk,
            })
            st.success("✅ تم التعديل بنجاح")
            st.rerun()

        if del_btn:
            delete_record(rid)
            st.success("🗑️ تم الحذف")
            st.rerun()

# ─── التحليلات ────────────────────────────────────────────────────────────────
def page_analytics(df_all):
    if df_all.empty:
        st.info("لا توجد بيانات كافية للتحليل.")
        return

    st.markdown('<div class="section-title">📊 التحليلات والإحصائيات</div>', unsafe_allow_html=True)

    df_all["شهر_فترة"] = df_all["تاريخ"].dt.to_period("M").astype(str)
    months_raw = sorted(df_all["شهر_فترة"].unique().tolist(), reverse=True)
    months_display = {arabic_month(m): m for m in months_raw}
    options = ["الكل"] + list(months_display.keys())

    sel_display = st.selectbox("🗓️ اختر الفترة", options, key="analysis_month")
    if sel_display == "الكل":
        dff = df_all.copy()
    else:
        dff = df_all[df_all["شهر_فترة"] == months_display[sel_display]]

    if dff.empty:
        st.warning("لا توجد بيانات للفترة المختارة.")
        return

    # ─── كروت ملخص ────────────────────────────────────────────────────────────
    c1, c2, c3, c4, c5 = st.columns(5)
    with c1: metric_card("💰 الدخل الكلي",    fmt_egp(dff["دخل"].sum()), color="#22c55e")
    with c2: metric_card("💸 المصاريف الكلية", fmt_egp(dff["إجمالي_تكاليف"].sum()), color="#f97316")
    with c3:
        n = dff["صافي_ربح"].sum()
        metric_card("📈 صافي الربح", fmt_egp(n), color="#22c55e" if n >= 0 else "#ef4444")
    with c4: metric_card("🛣️ إجمالي الكيلومترات", f"{dff['كيلومترات'].sum():,.0f} كم", color="#a78bfa")
    with c5:
        avg_cpk = dff[dff["تكلفة_كيلو"] > 0]["تكلفة_كيلو"].mean()
        metric_card("📍 متوسط تكلفة الكيلو", f"{avg_cpk:.3f} ج.م" if not pd.isna(avg_cpk) else "—",
                    "إجمالي التكاليف ÷ الكيلومترات", "#fb7185")

    # ─── أبرز الأيام بتواريخ عربية ────────────────────────────────────────────
    st.markdown('<div class="section-title">🔍 أبرز الأيام</div>', unsafe_allow_html=True)

    insights = []
    if len(dff) > 0:
        def day_label(row):
            return f"{arabic_date(row['تاريخ'])} — "

        top_inc = dff.loc[dff["دخل"].idxmax()]
        insights.append(("💰", f"أعلى دخل في يوم واحد: {arabic_date(top_inc['تاريخ'])} — {top_inc['دخل']:,.0f} ج.م"))

        top_benz = dff.loc[dff["بنزين"].idxmax()]
        if top_benz["بنزين"] > 0:
            insights.append(("⛽", f"أعلى إنفاق على البنزين: {arabic_date(top_benz['تاريخ'])} — {top_benz['بنزين']:,.0f} ج.م"))

        top_net = dff.loc[dff["صافي_ربح"].idxmax()]
        insights.append(("📈", f"أفضل يوم ربحاً: {arabic_date(top_net['تاريخ'])} — {top_net['صافي_ربح']:,.0f} ج.م"))

        worst = dff.loc[dff["صافي_ربح"].idxmin()]
        insights.append(("📉", f"أسوأ يوم ربحاً: {arabic_date(worst['تاريخ'])} — {worst['صافي_ربح']:,.0f} ج.م"))

        top_km = dff.loc[dff["كيلومترات"].idxmax()]
        if top_km["كيلومترات"] > 0:
            insights.append(("🛣️", f"أكثر يوم كيلومترات: {arabic_date(top_km['تاريخ'])} — {top_km['كيلومترات']:,.0f} كم"))

        top_maint = dff.loc[dff["صيانة"].idxmax()]
        if top_maint["صيانة"] > 0:
            insights.append(("🔧", f"أعلى صيانة في يوم: {arabic_date(top_maint['تاريخ'])} — {top_maint['صيانة']:,.0f} ج.م"))

        valid_cpk = dff[dff["تكلفة_كيلو"] > 0]
        if not valid_cpk.empty:
            best_cpk = valid_cpk.loc[valid_cpk["تكلفة_كيلو"].idxmin()]
            insights.append(("💡", f"أفضل تكلفة كيلو: {arabic_date(best_cpk['تاريخ'])} — {best_cpk['تكلفة_كيلو']:.3f} ج.م/كم"))

        # نسبة المصاريف من الدخل
        total_inc = dff["دخل"].sum()
        total_costs = dff["إجمالي_تكاليف"].sum()
        if total_inc > 0:
            ratio = (total_costs / total_inc) * 100
            insights.append(("📊", f"نسبة المصاريف من الدخل: {ratio:.1f}% — هامش الربح: {100-ratio:.1f}%"))

    cols_ins = st.columns(2)
    for i, (icon, msg) in enumerate(insights):
        with cols_ins[i % 2]:
            st.markdown(f'<div class="insight-card"><span style="font-size:1.3rem;margin-left:8px">{icon}</span>{msg}</div>', unsafe_allow_html=True)

    # ─── الرسوم البيانية ───────────────────────────────────────────────────────
    st.markdown('<div class="section-title">📉 الرسوم البيانية</div>', unsafe_allow_html=True)

    dark = st.session_state.dark_mode
    template  = "plotly_dark" if dark else "plotly_white"
    paper_bg  = "#1e293b" if dark else "#ffffff"
    plot_bg   = "#0f172a" if dark else "#f8fafc"
    font_col  = "#f1f5f9" if dark else "#1e293b"

    plot_cfg = dict(template=template, paper_bgcolor=paper_bg,
                    plot_bgcolor=plot_bg, font=dict(family="Cairo", color=font_col))

    dff_s = dff.sort_values("تاريخ")
    dff_s["تاريخ_نص"] = dff_s["تاريخ"].apply(arabic_date)

    tab_a, tab_b, tab_c, tab_d, tab_e = st.tabs([
        "📈 الربح اليومي", "📊 الشهري", "🥧 توزيع المصاريف",
        "⚡ الدخل vs المصاريف", "🛣️ الكيلومترات",
    ])

    with tab_a:
        fig = go.Figure()
        fig.add_trace(go.Scatter(
            x=dff_s["تاريخ_نص"], y=dff_s["صافي_ربح"],
            mode="lines+markers", name="صافي الربح",
            line=dict(color="#22c55e", width=2),
            fill="tozeroy", fillcolor="rgba(34,197,94,0.1)",
            hovertemplate="%{x}<br>الربح: %{y:,.0f} ج.م<extra></extra>",
        ))
        fig.add_hline(y=0, line_dash="dash", line_color="#ef4444", opacity=0.5)
        fig.update_layout(**plot_cfg, title="صافي الربح اليومي", height=380,
                          xaxis_title="التاريخ", yaxis_title="الربح (ج.م)")
        st.plotly_chart(fig, use_container_width=True)

    with tab_b:
        monthly = dff.groupby("شهر_فترة").agg(
            إجمالي_دخل=("دخل", "sum"),
            إجمالي_مصاريف=("إجمالي_تكاليف", "sum"),
            صافي_ربح=("صافي_ربح", "sum"),
        ).reset_index()
        monthly["الشهر"] = monthly["شهر_فترة"].apply(arabic_month)
        fig = go.Figure(data=[
            go.Bar(name="الدخل",      x=monthly["الشهر"], y=monthly["إجمالي_دخل"],    marker_color="#22c55e"),
            go.Bar(name="المصاريف",   x=monthly["الشهر"], y=monthly["إجمالي_مصاريف"], marker_color="#f97316"),
            go.Bar(name="صافي الربح", x=monthly["الشهر"], y=monthly["صافي_ربح"],      marker_color="#38bdf8"),
        ])
        fig.update_layout(**plot_cfg, barmode="group", title="الدخل والمصاريف الشهرية",
                          height=380, xaxis_title="الشهر", yaxis_title="المبلغ (ج.م)")
        st.plotly_chart(fig, use_container_width=True)

    with tab_c:
        exp_data = {
            "بنزين": dff["بنزين"].sum(), "زيت": dff["زيت"].sum(),
            "باقة موبايل": dff["باقة_موبايل"].sum(),
            "صيانة": dff["صيانة"].sum(), "أعطال": dff["أعطال"].sum(),
        }
        exp_data = {k: v for k, v in exp_data.items() if v > 0}
        if exp_data:
            fig = px.pie(names=list(exp_data.keys()), values=list(exp_data.values()),
                         title="توزيع المصاريف", color_discrete_sequence=px.colors.qualitative.Set2, hole=0.4)
            fig.update_layout(**plot_cfg, height=380)
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("لا توجد مصاريف لعرضها.")

    with tab_d:
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=dff_s["تاريخ_نص"], y=dff_s["دخل"],
                                 name="الدخل", mode="lines", line=dict(color="#22c55e", width=2),
                                 hovertemplate="%{x}<br>الدخل: %{y:,.0f} ج.م<extra></extra>"))
        fig.add_trace(go.Scatter(x=dff_s["تاريخ_نص"], y=dff_s["إجمالي_تكاليف"],
                                 name="المصاريف", mode="lines", line=dict(color="#f97316", width=2),
                                 hovertemplate="%{x}<br>المصاريف: %{y:,.0f} ج.م<extra></extra>"))
        fig.update_layout(**plot_cfg, title="مقارنة الدخل والمصاريف", height=380,
                          xaxis_title="التاريخ", yaxis_title="المبلغ (ج.م)")
        st.plotly_chart(fig, use_container_width=True)

    with tab_e:
        fig = go.Figure()
        fig.add_trace(go.Bar(x=dff_s["تاريخ_نص"], y=dff_s["كيلومترات"],
                             marker_color="#a78bfa",
                             hovertemplate="%{x}<br>الكيلومترات: %{y:,.0f} كم<extra></extra>"))
        fig.update_layout(**plot_cfg, title="الكيلومترات اليومية", height=380,
                          xaxis_title="التاريخ", yaxis_title="كم")
        st.plotly_chart(fig, use_container_width=True)

    # ─── إحصائيات مفصلة ───────────────────────────────────────────────────────
    st.markdown('<div class="section-title">📋 إحصائيات مفصلة</div>', unsafe_allow_html=True)

    # متوسطات وإجماليات واضحة
    stats_rows = {
        "إجمالي": dff[["دخل","إجمالي_تكاليف","صافي_ربح","كيلومترات","بنزين","تكلفة_كيلو"]].sum(),
        "متوسط يومي": dff[["دخل","إجمالي_تكاليف","صافي_ربح","كيلومترات","بنزين","تكلفة_كيلو"]].mean(),
        "أعلى قيمة": dff[["دخل","إجمالي_تكاليف","صافي_ربح","كيلومترات","بنزين","تكلفة_كيلو"]].max(),
        "أدنى قيمة": dff[["دخل","إجمالي_تكاليف","صافي_ربح","كيلومترات","بنزين","تكلفة_كيلو"]].min(),
    }
    stats_df = pd.DataFrame(stats_rows).T.round(2)
    stats_df.columns = ["الدخل", "التكاليف", "صافي الربح", "الكيلومترات", "البنزين", "تكلفة الكيلو"]
    st.dataframe(stats_df, use_container_width=True)

# ─── استيراد / تصدير ──────────────────────────────────────────────────────────
def page_import_export(df_all):
    # ─── معلومات قاعدة البيانات ────────────────────────────────────────────────
    st.markdown('<div class="section-title">🗄️ معلومات التخزين</div>', unsafe_allow_html=True)
    dark = st.session_state.dark_mode
    db_info_bg = "rgba(56,189,248,0.08)" if dark else "rgba(29,78,216,0.05)"
    db_info_border = "rgba(56,189,248,0.2)" if dark else "rgba(29,78,216,0.15)"

    db_size = f"{os.path.getsize(DB_PATH) / 1024:.1f} KB" if os.path.exists(DB_PATH) else "غير موجود"
    st.markdown(f"""
    <div style="background:{db_info_bg}; border:1px solid {db_info_border}; border-radius:14px; padding:16px 20px; margin-bottom:20px; line-height:2;">
        <b>📍 مكان قاعدة البيانات:</b> <code>{os.path.abspath(DB_PATH)}</code><br>
        <b>📦 حجمها:</b> {db_size}<br>
        <b>📊 إجمالي السجلات:</b> {len(df_all)}<br>
        {"<b>📅 من:</b> " + arabic_date(df_all['تاريخ'].min()) + " &nbsp;&nbsp; <b>إلى:</b> " + arabic_date(df_all['تاريخ'].max()) if not df_all.empty else ""}
        <hr style="margin:10px 0; opacity:0.3">
        <b>⚠️ لما ترفع التطبيق على Streamlit Cloud:</b><br>
        الداتا بتتخزن في ملف <code>car_tracker.db</code> على السيرفر مؤقتاً.<br>
        لو السيرفر اتريستارت، الداتا بتتمسح. <b>الحل:</b> اضغط "تحميل Excel" بانتظام كنسخة احتياطية،
        وارفع الملف تاني لو الداتا اتمسحت.
    </div>
    """, unsafe_allow_html=True)

    # ─── استيراد Excel ─────────────────────────────────────────────────────────
    st.markdown('<div class="section-title">📥 استيراد من Excel</div>', unsafe_allow_html=True)
    st.info("ارفع ملف Excel بنفس بنية ملفك الأصلي. البرنامج هيتجاهل الصفوف الفارغة تلقائياً.")

    uploaded = st.file_uploader("اختر ملف Excel", type=["xlsx", "xls"])
    if uploaded:
        col_mode, _ = st.columns([2, 3])
        import_mode = col_mode.radio("طريقة الاستيراد",
                                     ["إضافة إلى البيانات الموجودة", "استبدال كل البيانات"])

        if st.button("🚀 ابدأ الاستيراد", type="primary"):
            with st.spinner("جاري الاستيراد..."):
                rows = import_excel(uploaded.read())

            if not rows:
                st.error("لم يتم العثور على بيانات صالحة في الملف. تأكد أن الملف فيه صفوف بها دخل أو مصاريف.")
            else:
                if import_mode == "استبدال كل البيانات":
                    with get_conn() as conn:
                        conn.execute("DELETE FROM records")
                        conn.commit()
                imported = 0
                for r in rows:
                    try:
                        save_record(r)
                        imported += 1
                    except Exception:
                        pass
                st.success(f"✅ تم استيراد {imported} سجل بنجاح! (تم تجاهل الصفوف الفارغة)")
                st.rerun()

    # ─── تصدير ─────────────────────────────────────────────────────────────────
    st.markdown('<div class="section-title">📤 تصدير البيانات</div>', unsafe_allow_html=True)

    if df_all.empty:
        st.info("لا توجد بيانات للتصدير.")
        return

    col1, col2 = st.columns(2)

    # تصدير Excel
    with col1:
        export_df = df_all.drop(columns=["id", "شهر_فترة"], errors="ignore").copy()
        export_df["تاريخ"] = export_df["تاريخ"].apply(arabic_date)
        export_df.columns = [
            "اليوم", "المسلسل", "التاريخ", "بداية الشغل", "نهاية الشغل",
            "بداية العداد", "نهاية العداد", "الكيلومترات",
            "بنزين", "زيت", "باقة موبايل", "صيانة", "أعطال",
            "إجمالي التكاليف", "الدخل", "صافي الربح", "تكلفة الكيلو",
        ]
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as wr:
            export_df.to_excel(wr, index=False, sheet_name="السجلات")
            # ملخص شهري
            df_all["شهر_فترة2"] = df_all["تاريخ"].dt.to_period("M").astype(str)
            monthly_s = df_all.groupby("شهر_فترة2").agg(
                أيام=("id","count"),
                إجمالي_دخل=("دخل","sum"),
                إجمالي_مصاريف=("إجمالي_تكاليف","sum"),
                صافي_ربح=("صافي_ربح","sum"),
                إجمالي_كيلومترات=("كيلومترات","sum"),
            ).reset_index()
            monthly_s["الشهر"] = monthly_s["شهر_فترة2"].apply(arabic_month)
            monthly_s.to_excel(wr, index=False, sheet_name="الملخص الشهري")

        st.download_button(
            label=f"📥 تحميل Excel ({len(export_df)} سجل)",
            data=buf.getvalue(),
            file_name=f"تتبع_السيارة_{date.today()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    # تصدير PDF
    with col2:
        if st.button("📄 تصدير PDF", use_container_width=True, type="secondary"):
            with st.spinner("جاري إنشاء ملف PDF..."):
                try:
                    pdf_bytes = export_pdf(df_all)
                    st.download_button(
                        label="⬇️ تحميل PDF",
                        data=pdf_bytes,
                        file_name=f"تتبع_السيارة_{date.today()}.pdf",
                        mime="application/pdf",
                        use_container_width=True,
                    )
                except Exception as e:
                    st.error(f"خطأ في إنشاء PDF: {e}\nتأكد من تثبيت مكتبات reportlab وarabic_reshaper وpython-bidi")

# ─── التطبيق الرئيسي ──────────────────────────────────────────────────────────
def main():
    init_db()

    if "dark_mode" not in st.session_state:
        st.session_state.dark_mode = True
    apply_theme(st.session_state.dark_mode)

    # ─── الشريط الجانبي ──────────────────────────────────────────────────────
    with st.sidebar:
        st.markdown('<div style="font-size:1.6rem;font-weight:800;margin-bottom:4px">🚗 متابعة السيارة</div>', unsafe_allow_html=True)
        st.markdown('<div style="font-size:0.85rem;opacity:0.6;margin-bottom:12px">إحصائيات وتحليل يومي</div>', unsafe_allow_html=True)
        st.markdown("---")

        page = st.radio(
            "التنقل",
            ["🏠 الرئيسية", "➕ إضافة / تعديل", "📊 التحليلات", "📥 استيراد / تصدير"],
            label_visibility="collapsed",
        )

        st.markdown("---")
        dark_label = "☀️ وضع فاتح" if st.session_state.dark_mode else "🌙 وضع داكن"
        if st.button(dark_label, use_container_width=True):
            st.session_state.dark_mode = not st.session_state.dark_mode
            st.rerun()

        st.markdown("---")
        df_all = load_data()
        if not df_all.empty:
            df_all["شهر_فترة"] = df_all["تاريخ"].dt.to_period("M").astype(str)
            total_net = df_all["صافي_ربح"].sum()
            total_km  = df_all["كيلومترات"].sum()
            valid_cpk = df_all[df_all["تكلفة_كيلو"] > 0]["تكلفة_كيلو"]
            avg_cpk   = valid_cpk.mean() if not valid_cpk.empty else 0

            st.markdown(f"**📅 إجمالي الأيام:** {len(df_all)}")
            st.markdown(f"**💰 صافي الربح الكلي:** {fmt_egp(total_net)}")
            st.markdown(f"**🛣️ إجمالي الكيلومترات:** {total_km:,.0f} كم")
            st.markdown(f"**📍 متوسط تكلفة الكيلو:** {avg_cpk:.3f} ج.م/كم")

            # آخر تاريخ تم إدخاله
            last_date = arabic_date(df_all["تاريخ"].max())
            st.markdown(f"**📆 آخر إدخال:** {last_date}")
        else:
            df_all = pd.DataFrame()

    # ─── محتوى الصفحات ───────────────────────────────────────────────────────
    if page == "🏠 الرئيسية":
        page_home(df_all)
    elif page == "➕ إضافة / تعديل":
        page_add_edit()
    elif page == "📊 التحليلات":
        page_analytics(df_all)
    elif page == "📥 استيراد / تصدير":
        page_import_export(df_all)


if __name__ == "__main__":
    main()
