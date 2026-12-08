import streamlit as st
import pandas as pd
import sqlite3
import plotly.express as px
import numpy as np
import streamlit.components.v1 as components
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from fpdf import FPDF
import os
import gzip
import shutil
import io
import time

# ==========================================
# 1. KONFIGURASI HALAMAN & UI/UX
# ==========================================
st.set_page_config(page_title="RevShare 1.0", layout="wide", page_icon="🚀")

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&display=swap');
    html, body, [class*="css"] { font-family: 'Inter', sans-serif; }
    h1, h2, h3 { font-weight: 700; color: #ffffff; }
    .stTabs [data-baseweb="tab-list"] button { font-size: 16px; font-weight: 600; padding: 10px 20px; border-radius: 10px 10px 0 0; }
    .stButton>button { border-radius: 8px; font-weight: 600; transition: all 0.3s ease; }
    .stButton>button:hover { transform: scale(1.02); }
</style>
""", unsafe_allow_html=True)

st.title("🚀 RevShare 1.0")

# ==========================================
# 2. DATABASE AWAL
# ==========================================
DB = 'database_dbh.db'
GZ = 'database_dbh.db.gz'

if os.path.exists(DB) and os.path.getsize(DB) == 0:
    os.remove(DB)

if not os.path.exists(DB):
    if os.path.exists(GZ):
        try:
            with gzip.open(GZ, 'rb') as f_in:
                with open(DB, 'wb') as f_out:
                    shutil.copyfileobj(f_in, f_out)
        except Exception as e:
            st.error(f"❌ Gagal mengekstrak database. Error: {e}")
            st.stop()
    else:
        st.error("❌ File database tidak ditemukan di GitHub.")
        st.stop()

def ensure_columns(df):
    required_cols = ['tahun', 'siklus', 'namaprovinsi', 'pemda', 'level0', 'level1', 'level2', 'level3', 'uraian4', 'keterangan', 'nilai']
    for col in required_cols:
        if col not in df.columns:
            df[col] = "" 
    df['tahun'] = pd.to_numeric(df['tahun'], errors='coerce').fillna(0).astype(int)
    df['nilai'] = pd.to_numeric(df['nilai'], errors='coerce').fillna(0)
    return df

def fetch_data():
    conn = sqlite3.connect(DB)
    try:
        df = pd.read_sql_query("SELECT * FROM database_utama", conn)
    except Exception as e:
        conn.close()
        st.error(f"❌ Tabel 'database_utama' tidak ditemukan.")
        st.stop()
    conn.close()
    return ensure_columns(df)

if 'data_updated' not in st.session_state:
    st.session_state['data_updated'] = fetch_data()

st.session_state['data_updated'] = ensure_columns(st.session_state['data_updated'])
df = st.session_state['data_updated']

# ==========================================
# 3. FUNGSI BANTUAN 
# ==========================================
def parse_currency(x):
    if pd.isna(x): return 0
    if isinstance(x, (int, float)): return float(x)
    x = str(x).replace('Rp', '').replace(' ', '').strip()
    if x in ['', '-', 'N/A', 'nan', 'None']: return 0
    if '.' in x and ',' in x:
        x = x.replace('.', '').replace(',', '.')
    elif '.' in x:
        parts = x.split('.')
        if len(parts[-1]) == 3: x = x.replace('.', '')
    elif ',' in x:
        parts = x.split(',')
        if len(parts[-1]) == 2: x = x.replace(',', '.')
        else: x = x.replace(',', '')
    try: return float(x)
    except: return 0

def find_best_id(df_subset, year, keywords):
    d_year = df_subset[df_subset['tahun'] == year]
    for kw in keywords:
        matches_ket = d_year[d_year['keterangan'].astype(str).str.contains(kw, case=False, na=False) & 
                             d_year['keterangan'].astype(str).str.contains(str(year), na=False)]
        if len(matches_ket) > 0:
            for m in matches_ket['keterangan'].unique():
                if matches_ket[matches_ket['keterangan'] == m]['nilai'].sum() > 0:
                    return m
            return matches_ket['keterangan'].unique()[0]
            
        matches_sik = d_year[d_year['siklus'].astype(str).str.contains(kw, case=False, na=False) & 
                             d_year['siklus'].astype(str).str.contains(str(year), na=False)]
        if len(matches_sik) > 0:
            for m in matches_sik['siklus'].unique():
                if matches_sik[matches_sik['siklus'] == m]['nilai'].sum() > 0:
                    return m
            return matches_sik['siklus'].unique()[0]
    return ""

def generate_pdf_kblb(df_pivot, pemda_name):
    pdf = FPDF(orientation='L', unit='mm', format='A4')
    pdf.add_page()
    pdf.set_font("Helvetica", style="B", size=16)
    pdf.cell(0, 10, f"SISA KB dan SISA LB DBH {pemda_name.upper()}", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.set_font("Helvetica", size=10)
    pdf.cell(0, 5, "(dalam rupiah)", new_x="LMARGIN", new_y="NEXT", align="R")
    pdf.ln(5)
    
    col_widths = [60, 30, 30, 30, 30, 30, 30]
    headers = ["Jenis DBH", "Sisa KB 2023", "KB 2024", "KB Total", "Sisa LB 2023", "LB 2024", "LB Total"]
    pdf.set_font("Helvetica", style="B", size=10)
    pdf.set_fill_color(217, 225, 242)
    for i, h in enumerate(headers):
        pdf.cell(col_widths[i], 10, h, border=1, align="C", fill=True)
    pdf.ln()
    
    pdf.set_font("Helvetica", size=9)
    for _, row in df_pivot.iterrows():
        pdf.cell(col_widths[0], 8, str(row['Jenis DBH']), border=1, align="L")
        pdf.cell(col_widths[1], 8, f"{row['KB 2023']:,.0f}", border=1, align="R")
        pdf.cell(col_widths[2], 8, f"{row['KB 2024']:,.0f}", border=1, align="R")
        pdf.cell(col_widths[3], 8, f"{row['KB Total']:,.0f}", border=1, align="R")
        pdf.cell(col_widths[4], 8, f"{row['LB 2023']:,.0f}", border=1, align="R")
        pdf.cell(col_widths[5], 8, f"{row['LB 2024']:,.0f}", border=1, align="R")
        pdf.cell(col_widths[6], 8, f"{row['LB Total']:,.0f}", border=1, align="R")
        pdf.ln()
    return bytes(pdf.output())

def generate_ppt_kblb_pemda(df_hasil, pemda_name):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    title = slide.shapes.title
    title.text = f"SISA KB dan SISA LB DBH {pemda_name.upper()}"
    title.text_frame.paragraphs[0].font.size = Pt(20)
    title.text_frame.paragraphs[0].font.bold = True
    title.text_frame.paragraphs[0].font.name = 'Arial'
    title.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    rows, cols = len(df_hasil) + 2, 7
    shape = slide.shapes.add_table(rows, cols, Inches(0.5), Inches(1.5), Inches(12.3), Inches(5.5))
    table = shape.table
    table.columns[0].width = Inches(3.3)
    for i in range(1, 7): table.columns[i].width = Inches(1.5)
    
    def style_cell(cell, text, is_header=False, is_parent=False, is_total=False, align=PP_ALIGN.RIGHT):
        cell.text = str(text)
        cell.text_frame.paragraphs[0].font.size = Pt(10)
        cell.text_frame.paragraphs[0].font.name = 'Arial'
        cell.text_frame.paragraphs[0].alignment = align
        cell.vertical_anchor = 3
        cell.fill.solid()
        if is_header:
            cell.fill.fore_color.rgb = RGBColor(217, 225, 242)
            cell.text_frame.paragraphs[0].font.bold = True
        elif is_total:
            cell.fill.fore_color.rgb = RGBColor(217, 217, 217)
            cell.text_frame.paragraphs[0].font.bold = True
        elif is_parent:
            cell.fill.fore_color.rgb = RGBColor(255, 242, 204)
            cell.text_frame.paragraphs[0].font.bold = True
        else:
            cell.fill.fore_color.rgb = RGBColor(255, 255, 255)

    style_cell(table.cell(0, 0), "Jenis DBH", is_header=True, align=PP_ALIGN.CENTER)
    table.cell(0, 0).merge(table.cell(1, 0))
    style_cell(table.cell(0, 1), "Kurang Bayar (KB)", is_header=True, align=PP_ALIGN.CENTER)
    table.cell(0, 1).merge(table.cell(0, 3))
    style_cell(table.cell(0, 4), "Lebih Bayar (LB)", is_header=True, align=PP_ALIGN.CENTER)
    table.cell(0, 4).merge(table.cell(0, 6))
    
    style_cell(table.cell(1, 1), "Sisa KB s.d. TA 2023", is_header=True, align=PP_ALIGN.CENTER)
    style_cell(table.cell(1, 2), "KB TA 2024", is_header=True, align=PP_ALIGN.CENTER)
    style_cell(table.cell(1, 3), "KB s.d. TA 2024", is_header=True, align=PP_ALIGN.CENTER)
    style_cell(table.cell(1, 4), "Sisa LB s.d. TA 2023", is_header=True, align=PP_ALIGN.CENTER)
    style_cell(table.cell(1, 5), "LB TA 2024", is_header=True, align=PP_ALIGN.CENTER)
    style_cell(table.cell(1, 6), "LB s.d. TA 2024", is_header=True, align=PP_ALIGN.CENTER)
    
    for r_idx, row_data in df_hasil.iterrows():
        excel_row = r_idx + 2
        is_parent = row_data.get('is_parent', False)
        is_total = row_data.get('is_total', False)
        style_cell(table.cell(excel_row, 0), row_data['Jenis DBH'], is_parent=is_parent, is_total=is_total, align=PP_ALIGN.LEFT)
        for c_idx, col in enumerate(['KB 2023', 'KB 2024', 'KB Total', 'LB 2023', 'LB 2024', 'LB Total']):
            val = f"{row_data[col]:,.0f}" if row_data[col] != 0 else "-"
            style_cell(table.cell(excel_row, c_idx + 1), val, is_parent=is_parent, is_total=is_total)
            
    ppt_stream = io.BytesIO()
    prs.save(ppt_stream)
    ppt_stream.seek(0)
    return ppt_stream

def generate_ppt_alokasi(df_hasil, prov_name, is_pemda_mode=False, pemda_name=""):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    title = slide.shapes.title
    title.text = f"ALOKASI & REALISASI PENYALURAN DANA BAGI HASIL {pemda_name.upper()}" if is_pemda_mode else f"ALOKASI DAN REALISASI DBH PROVINSI {prov_name.upper()}"
    title.text_frame.paragraphs[0].font.size = Pt(18)
    title.text_frame.paragraphs[0].font.bold = True
    title.text_frame.paragraphs[0].font.name = 'Arial'
    title.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    rows, cols = len(df_hasil) + 3, 8
    shape = slide.shapes.add_table(rows, cols, Inches(0.2), Inches(1.2), Inches(12.9), Inches(5.8))
    table = shape.table
    table.columns[0].width = Inches(2.9)
    for i in range(1, 8): table.columns[i].width = Inches(1.42)
    
    def style_cell_alokasi(cell, text, is_header=False, is_total=False, is_parent=False, align=PP_ALIGN.RIGHT, bg_hex=None):
        cell.text = str(text)
        cell.text_frame.paragraphs[0].font.size = Pt(10)
        cell.text_frame.paragraphs[0].font.name = 'Arial'
        cell.text_frame.paragraphs[0].alignment = align
        cell.vertical_anchor = 3
        cell.fill.solid()
        if is_header:
            cell.fill.fore_color.rgb = bg_hex if bg_hex else RGBColor(255, 204, 153)
        elif is_total:
            cell.fill.fore_color.rgb = RGBColor(217, 217, 217)
            cell.text_frame.paragraphs[0].font.bold = True
        elif is_parent:
            cell.fill.fore_color.rgb = RGBColor(255, 242, 204)
            cell.text_frame.paragraphs[0].font.bold = True
        else:
            cell.fill.fore_color.rgb = RGBColor(255, 255, 255)

    style_cell_alokasi(table.cell(0, 0), "Uraian" if is_pemda_mode else "PEMERINTAH DAERAH", is_header=True, align=PP_ALIGN.CENTER)
    table.cell(0, 0).merge(table.cell(1, 0))
    style_cell_alokasi(table.cell(0, 1), "2025", is_header=True, align=PP_ALIGN.CENTER, bg_hex=RGBColor(255, 204, 153))
    table.cell(0, 1).merge(table.cell(0, 3))
    style_cell_alokasi(table.cell(0, 4), "2026", is_header=True, align=PP_ALIGN.CENTER, bg_hex=RGBColor(153, 204, 255))
    table.cell(0, 4).merge(table.cell(0, 6))
    style_cell_alokasi(table.cell(0, 7), "2027", is_header=True, align=PP_ALIGN.CENTER, bg_hex=RGBColor(255, 204, 153))
    
    style_cell_alokasi(table.cell(1, 1), "Alokasi", is_header=True, align=PP_ALIGN.CENTER, bg_hex=RGBColor(255, 204, 153))
    style_cell_alokasi(table.cell(1, 2), "Penyaluran", is_header=True, align=PP_ALIGN.CENTER, bg_hex=RGBColor(255, 204, 153))
    style_cell_alokasi(table.cell(1, 3), "%", is_header=True, align=PP_ALIGN.CENTER, bg_hex=RGBColor(255, 204, 153))
    style_cell_alokasi(table.cell(1, 4), "Alokasi", is_header=True, align=PP_ALIGN.CENTER, bg_hex=RGBColor(153, 204, 255))
    style_cell_alokasi(table.cell(1, 5), "Penyaluran", is_header=True, align=PP_ALIGN.CENTER, bg_hex=RGBColor(153, 204, 255))
    style_cell_alokasi(table.cell(1, 6), "%", is_header=True, align=PP_ALIGN.CENTER, bg_hex=RGBColor(153, 204, 255))
    style_cell_alokasi(table.cell(1, 7), "Alokasi", is_header=True, align=PP_ALIGN.CENTER, bg_hex=RGBColor(255, 204, 153))
    table.cell(1, 7).merge(table.cell(1, 7))
    
    for r_idx, row_data in df_hasil.iterrows():
        excel_row = r_idx + 2
        is_total = (row_data.get('pemda', '') == 'JUMLAH') or (row_data.get('Uraian', '') == 'Total')
        is_parent = row_data.get('is_parent', False)
        label = row_data.get('pemda', row_data.get('Uraian', ''))
        
        style_cell_alokasi(table.cell(excel_row, 0), label, is_total=is_total, is_parent=is_parent, align=PP_ALIGN.LEFT)
        vals = [
            f"{row_data['A_2025']:,.0f}", f"{row_data['P_2025']:,.0f}", f"{row_data['Pct_2025']:.2f}%",
            f"{row_data['A_2026']:,.0f}", f"{row_data['P_2026']:,.0f}", f"{row_data['Pct_2026']:.2f}%",
            f"{row_data['A_2027']:,.0f}"
        ]
        for c_idx, val in enumerate(vals):
            style_cell_alokasi(table.cell(excel_row, c_idx + 1), val, is_total=is_total, is_parent=is_parent)

    ppt_stream = io.BytesIO()
    prs.save(ppt_stream)
    ppt_stream.seek(0)
    return ppt_stream

def render_html_table(html_content):
    html_scroll = f"""
    <div style="max-height: 600px; overflow-y: auto; overflow-x: auto;">
        {html_content}
    </div>
    """
    st.html(html_scroll)

# ==========================================
# 4. TABS
# ==========================================
tab1, tab2, tab3, tab4 = st.tabs([
    "📈 Visualisasi Chart", 
    "📄 Laporan Tabel (KB/LB)", 
    "🏦 Alokasi & Realisasi",
    "📋 Data Mentah & Update"
])

# ------------------------------------------
# TAB 1: CHART
# ------------------------------------------
with tab1:
    st.subheader("Visualisasi Data DBH")
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("**Total Alokasi Reguler DBH per Tahun**")
        df_alokasi = df[df['keterangan'].astype(str).str.contains('Alokasi DBH', case=False, na=False)]
        if not df_alokasi.empty:
            agg_alokasi = df_alokasi.groupby('tahun')['nilai'].sum().reset_index()
            fig1 = px.bar(agg_alokasi, x='tahun', y='nilai', text_auto='.2s', template='plotly_dark')
            st.plotly_chart(fig1, width='stretch')
        else:
            st.info("Data Alokasi tidak ditemukan.")
    with col2:
        st.markdown("**Total Sisa Kurang Bayar (KB) per Tahun**")
        df_kb = df[df['keterangan'].astype(str).str.contains('Sisa KB', case=False, na=False)]
        if not df_kb.empty:
            agg_kb = df_kb.groupby('tahun')['nilai'].sum().reset_index()
            fig2 = px.bar(agg_kb, x='tahun', y='nilai', text_auto='.2s', template='plotly_dark', color_discrete_sequence=['#ff7f0e'])
            st.plotly_chart(fig2, width='stretch')
        else:
            st.info("Data Sisa KB tidak ditemukan.")

# ------------------------------------------
# TAB 2: LAPORAN KB/LB
# ------------------------------------------
with tab2:
    sub_tab1, sub_tab2 = st.tabs(["Pencarian per Provinsi", "Pencarian per Pemda/Jenis"])
    
    with sub_tab1:
        st.subheader("Laporan Sisa KB & LB per Provinsi")
        semua_prov = sorted(df['namaprovinsi'].dropna().unique())
        idx_jateng = semua_prov.index("Jawa Tengah") if "Jawa Tengah" in semua_prov else 0
        pilih_prov_kblb = st.selectbox("Pilih Provinsi:", semua_prov, index=idx_jateng, key='prov_kblb')
        df_prov = df[(df['namaprovinsi'] == pilih_prov_kblb) & (df['level0'] == 'DBH')].copy()
        
        if df_prov.empty:
            st.warning("Data tidak ditemukan.")
        else:
            with st.expander("⚙️ Pengaturan Teks Transaksi KB/LB"):
                opsi_ket = sorted(df_prov['keterangan'].dropna().unique())
                def_kb23 = find_best_id(df_prov, 2023, ['Sisa KB'])
                def_kb24 = find_best_id(df_prov, 2024, ['KB', 'Penetapan KB'])
                def_lb23 = find_best_id(df_prov, 2023, ['Sisa LB'])
                def_lb24 = find_best_id(df_prov, 2024, ['LB', 'Penetapan LB'])

                c1, c2, c3, c4 = st.columns(4)
                ket_kb23 = c1.selectbox("SiSA KB s.d. TA 2023", opsi_ket, index=opsi_ket.index(def_kb23) if def_kb23 in opsi_ket else 0, key="kblb_prov_kb23")
                ket_kb24 = c2.selectbox("KB TA 2024", opsi_ket, index=opsi_ket.index(def_kb24) if def_kb24 in opsi_ket else 0, key="kblb_prov_kb24")
                ket_lb23 = c3.selectbox("SiSA LB s.d. TA 2023", opsi_ket, index=opsi_ket.index(def_lb23) if def_lb23 in opsi_ket else 0, key="kblb_prov_lb23")
                ket_lb24 = c4.selectbox("LB TA 2024", opsi_ket, index=opsi_ket.index(def_lb24) if def_lb24 in opsi_ket else 0, key="kblb_prov_lb24")

            def get_sum(keterangan_target):
                if not keterangan_target: return pd.Series(dtype=float)
                return df_prov[df_prov['keterangan'] == keterangan_target].groupby('pemda')['nilai'].sum()

            s_kb23, s_kb24 = get_sum(ket_kb23), get_sum(ket_kb24)
            s_lb23, s_lb24 = get_sum(ket_lb23), get_sum(ket_lb24)

            hasil = pd.DataFrame({'KB_2023': s_kb23, 'KB_2024': s_kb24, 'LB_2023': s_lb23, 'LB_2024': s_lb24}).fillna(0)
            prov_name = f"Provinsi {pilih_prov_kblb}" if "Provinsi" not in pilih_prov_kblb else pilih_prov_kblb
            if prov_name not in hasil.index: hasil.loc[prov_name] = hasil.sum()

            hasil = hasil.reset_index().rename(columns={'index': 'pemda'})
            hasil['is_prov'] = hasil['pemda'].str.contains('Provinsi', case=False, na=False)
            hasil = hasil.sort_values(by=['is_prov', 'pemda'], ascending=[False, True]).drop(columns=['is_prov'])
            hasil['KB_Total'] = hasil['KB_2023'] + hasil['KB_2024']
            hasil['LB_Total'] = hasil['LB_2023'] + hasil['LB_2024']
            hasil.insert(0, 'No', range(1, len(hasil) + 1))

            css = "<style>.custom-table { width: 100%; border-collapse: collapse; font-family: 'Inter', sans-serif; font-size: 13px; background-color: white; color: black; } .custom-table th, .custom-table td { border: 1px solid #000; padding: 6px 8px; } .custom-table th { background-color: #d9e1f2; text-align: center; font-weight: 700; vertical-align: middle; } .custom-table td { text-align: right; } .custom-table td.text-left { text-align: left; } .custom-table tr:nth-child(even) { background-color: #f2f2f2; } .total-row { background-color: #d9e1f2 !important; font-weight: 700; }</style>"
            html = css + "<table class='custom-table'><thead><tr><th rowspan='3'>No</th><th rowspan='3'>Pemerintah Daerah</th><th colspan='3'>Kurang Bayar</th><th colspan='3'>Lebih Bayar</th></tr>"
            html += "<tr><th>SiSA KB s.d. TA 2023</th><th>KB TA 2024</th><th>KB s.d. TA 2024</th><th>SiSA LB s.d. TA 2023</th><th>LB TA 2024</th><th>LB s.d. TA 2024</th></tr></thead><tbody>"
            
            for _, row in hasil.iterrows():
                html += f"<tr><td class='text-left'>{row['No']}</td>"
                style_prov = "style='font-weight:bold; background-color:#e6f0ff;'" if "Provinsi" in str(row['pemda']) else ""
                html += f"<td class='text-left' {style_prov}>{row['pemda']}</td>"
                html += f"<td>{row['KB_2023']:,.0f}</td><td>{row['KB_2024']:,.0f}</td><td>{row['KB_Total']:,.0f}</td>"
                html += f"<td>{row['LB_2023']:,.0f}</td><td>{row['LB_2024']:,.0f}</td><td>{row['LB_Total']:,.0f}</td></tr>"
                
            html += f"<tr class='total-row'><td colspan='2' class='text-left' style='text-align: center;'>JUMLAH</td>"
            html += f"<td>{hasil['KB_2023'].sum():,.0f}</td><td>{hasil['KB_2024'].sum():,.0f}</td><td>{hasil['KB_Total'].sum():,.0f}</td>"
            html += f"<td>{hasil['LB_2023'].sum():,.0f}</td><td>{hasil['LB_2024'].sum():,.0f}</td><td>{hasil['LB_Total'].sum():,.0f}</td></tr></tbody></table>"
            render_html_table(html)

    with sub_tab2:
        st.subheader("Laporan Sisa KB & LB per Pemda (KMK 198/2026)")
        semua_pemda = sorted(df['pemda'].dropna().unique())
        idx_pemda = next((i for i, p in enumerate(semua_pemda) if 'Indragiri Hulu' in str(p)), 0)
        pilih_pemda = st.selectbox("Pilih Pemda (Kab/Kota/Provinsi):", semua_pemda, index=idx_pemda, key='pilih_pemda_kblb')
        df_pemda = df[(df['pemda'] == pilih_pemda) & (df['level0'] == 'DBH')].copy()
        
        if df_pemda.empty:
            st.warning("Data tidak ditemukan.")
        else:
            with st.expander("⚙️ Pengaturan Teks Transaksi (Klik untuk menyesuaikan)"):
                opsi_ket = sorted(df_pemda['keterangan'].dropna().unique())
                def_kb23 = find_best_id(df_pemda, 2023, ['Sisa KB'])
                def_kb24 = find_best_id(df_pemda, 2024, ['KB', 'Penetapan KB'])
                def_lb23 = find_best_id(df_pemda, 2023, ['Sisa LB'])
                def_lb24 = find_best_id(df_pemda, 2024, ['LB', 'Penetapan LB'])

                c1, c2, c3, c4 = st.columns(4)
                KET_KB_2023 = c1.selectbox("Sisa KB s.d. TA 2023", opsi_ket, index=opsi_ket.index(def_kb23) if def_kb23 in opsi_ket else 0, key="kblb_pemda_kb23")
                KET_KB_2024 = c2.selectbox("KB TA 2024", opsi_ket, index=opsi_ket.index(def_kb24) if def_kb24 in opsi_ket else 0, key="kblb_pemda_kb24")
                KET_LB_2023 = c3.selectbox("Sisa LB s.d. TA 2023", opsi_ket, index=opsi_ket.index(def_lb23) if def_lb23 in opsi_ket else 0, key="kblb_pemda_lb23")
                KET_LB_2024 = c4.selectbox("LB TA 2024", opsi_ket, index=opsi_ket.index(def_lb24) if def_lb24 in opsi_ket else 0, key="kblb_pemda_lb24")

            def get_val(l1=None, l2=None, ket=None):
                d = df_pemda
                if l1: d = d[d['level1'] == l1]
                if l2: d = d[d['level2'] == l2]
                if ket: d = d[d['keterangan'] == ket]
                val = d['nilai'].sum()
                return 0 if pd.isna(val) else val

            hierarchy = [{'l1': 'Pajak', 'l2s': ['PPh', 'PBB', 'CHT']}, {'l1': 'SDA', 'l2s': ['Migas', 'Minerba', 'Panas Bumi', 'Kehutanan', 'Perikanan']}, {'l1': 'Lainnya', 'l2s': ['Sawit', 'Perkebunan Sawit']}]
            rows = []
            for h in hierarchy:
                kb23 = get_val(l1=h['l1'], ket=KET_KB_2023)
                kb24 = get_val(l1=h['l1'], ket=KET_KB_2024)
                lb23 = get_val(l1=h['l1'], ket=KET_LB_2023)
                lb24 = get_val(l1=h['l1'], ket=KET_LB_2024)
                rows.append({'Jenis DBH': h['l1'], 'KB 2023': kb23, 'KB 2024': kb24, 'KB Total': kb23 + kb24, 'LB 2023': lb23, 'LB 2024': lb24, 'LB Total': lb23 + lb24, 'is_parent': True})

                for l2 in h['l2s']:
                    kb23_c = get_val(l1=h['l1'], l2=l2, ket=KET_KB_2023)
                    kb24_c = get_val(l1=h['l1'], l2=l2, ket=KET_KB_2024)
                    lb23_c = get_val(l1=h['l1'], l2=l2, ket=KET_LB_2023)
                    lb24_c = get_val(l1=h['l1'], l2=l2, ket=KET_LB_2024)
                    display_name = 'Perkebunan Sawit' if l2 in ['Sawit', 'Perkebunan Sawit'] else l2
                    if any(r['Jenis DBH'] == display_name for r in rows): continue
                    rows.append({'Jenis DBH': display_name, 'KB 2023': kb23_c, 'KB 2024': kb24_c, 'KB Total': kb23_c + kb24_c, 'LB 2023': lb23_c, 'LB 2024': lb24_c, 'LB Total': lb23_c + lb24_c, 'is_parent': False})

            tot_kb23 = sum(r['KB 2023'] for r in rows if r['is_parent'])
            tot_kb24 = sum(r['KB 2024'] for r in rows if r['is_parent'])
            tot_lb23 = sum(r['LB 2023'] for r in rows if r['is_parent'])
            tot_lb24 = sum(r['LB 2024'] for r in rows if r['is_parent'])
            rows.append({'Jenis DBH': 'Total', 'KB 2023': tot_kb23, 'KB 2024': tot_kb24, 'KB Total': tot_kb23 + tot_kb24, 'LB 2023': tot_lb23, 'LB 2024': tot_lb24, 'LB Total': tot_lb23 + tot_lb24, 'is_parent': False, 'is_total': True})

            df_hasil_pemda = pd.DataFrame(rows)
            css_kblb = "<style>.tbl-kblb { width: 100%; border-collapse: collapse; font-family: 'Inter', sans-serif; font-size: 13px; background-color: white; color: black; } .tbl-kblb th, .tbl-kblb td { border: 1px solid #000; padding: 8px; } .tbl-kblb th { text-align: center; font-weight: bold; vertical-align: middle; } .tbl-kblb td { text-align: right; } .tbl-kblb td.text-left { text-align: left; } .bg-kb { background-color: #92d050; } .bg-lb { background-color: #9bc2e6; } .bg-title { background-color: #d9d9d9; } .bg-parent { background-color: #fff2cc; font-weight: bold; } .bg-total { background-color: #d9d9d9; font-weight: bold; }</style>"
            html_kblb = css_kblb + "<table class='tbl-kblb'><thead><tr><th rowspan='2' class='bg-title' style='width: 25%;'>Jenis DBH</th><th colspan='3' class='bg-kb'>Kurang Bayar (KB)</th><th colspan='3' class='bg-lb'>Lebih Bayar (LB)</th></tr>"
            html_kblb += "<tr><th class='bg-kb'>Sisa KB s.d. TA 2023</th><th class='bg-kb'>KB TA 2024</th><th class='bg-kb'>KB s.d. TA 2024</th><th class='bg-lb'>Sisa LB s.d. TA 2023</th><th class='bg-lb'>LB TA 2024</th><th class='bg-lb'>LB s.d. TA 2024</th></tr></thead><tbody>"
            
            for _, r in df_hasil_pemda.iterrows():
                is_tot = r.get('is_total', False)
                is_par = r.get('is_parent', False)
                tr_cls = "class='bg-total'" if is_tot else ("class='bg-parent'" if is_par else "")
                html_kblb += f"<tr {tr_cls}><td class='text-left'>{r['Jenis DBH']}</td>"
                for c in ['KB 2023', 'KB 2024', 'KB Total', 'LB 2023', 'LB 2024', 'LB Total']:
                    val = f"{r[c]:,.0f}" if r[c] != 0 else "-"
                    html_kblb += f"<td>{val}</td>"
                html_kblb += "</tr>"
            html_kblb += "</tbody></table>"
            render_html_table(html_kblb)
            
            col_pdf, col_ppt = st.columns(2)
            with col_pdf:
                pdf_bytes = generate_pdf_kblb(df_hasil_pemda, pilih_pemda)
                st.download_button("⬇️ Export Tabel ke PDF", data=pdf_bytes, file_name=f"KB_LB_{pilih_pemda}.pdf", mime="application/pdf", width='stretch')
            with col_ppt:
                if st.button("📊 Buat Slide PowerPoint (.pptx)", key="btn_ppt_kblb_pemda", width='stretch'):
                    with st.spinner("Membuat file PPT..."):
                        ppt_stream = generate_ppt_kblb_pemda(df_hasil_pemda, pilih_pemda)
                        st.success("✅ File PPT berhasil dibuat!")
                        st.download_button("⬇️ Download File PPT", data=ppt_stream, file_name=f"KB_LB_{pilih_pemda}.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", width='stretch')

# ------------------------------------------
# TAB 3: ALOKASI & REALISASI
# ------------------------------------------
with tab3:
    st.subheader("Laporan Alokasi dan Realisasi DBH")
    semua_prov = sorted(df['namaprovinsi'].dropna().unique())
    idx_jateng = semua_prov.index("Jawa Tengah") if "Jawa Tengah" in semua_prov else 0
    pilih_prov_ar = st.selectbox("Pilih Provinsi:", semua_prov, index=idx_jateng, key='prov_ar')
    
    df_prov = df[(df['namaprovinsi'] == pilih_prov_ar) & (df['level0'] == 'DBH')].copy()
    list_tahun = [2025, 2026, 2027]
    
    with st.expander("⚙️ Pengaturan Teks Transaksi (Sistem sudah otomatis mendeteksi)"):
        st.info("💡 Jika ada angka yang 0 padahal seharusnya ada, Anda bisa mengganti pilihan di bawah ini secara manual.")
        opsi_ket = sorted(df_prov['keterangan'].dropna().unique()) + sorted(df_prov['siklus'].dropna().unique())
        opsi_ket = sorted(list(set(opsi_ket)))
        mapping_ket = {}
        cols_ui = st.columns(3)
        
        for i, thn in enumerate(list_tahun):
            with cols_ui[i]:
                st.markdown(f"**Tahun {thn}**")
                def_alokasi = find_best_id(df_prov, thn, ['Alokasi'])
                def_penyaluran = find_best_id(df_prov, thn, ['Penyaluran', 'Salur'])
                
                idx_alokasi = opsi_ket.index(def_alokasi) if def_alokasi in opsi_ket else 0
                idx_penyaluran = opsi_ket.index(def_penyaluran) if def_penyaluran in opsi_ket else 0

                mapping_ket[thn] = {
                    'alokasi': st.selectbox(f"Alokasi {thn}", opsi_ket, index=idx_alokasi, key=f"a{thn}"),
                    'penyaluran': st.selectbox(f"Penyaluran {thn}", opsi_ket, index=idx_penyaluran, key=f"p{thn}"),
                }

    if df_prov.empty:
        st.warning("Data tidak ditemukan.")
    else:
        def get_val(pemda, ket, thn):
            if not ket: return 0
            mask = (df_prov['pemda'] == pemda) & (df_prov['tahun'] == thn) & (
                (df_prov['keterangan'] == ket) | (df_prov['siklus'] == ket)
            )
            val = df_prov[mask]['nilai'].sum()
            return val if not pd.isna(val) else 0

        sub_tab3_1, sub_tab3_2 = st.tabs(["Tabel Per Provinsi", "Tabel Per Pemda (Jenis DBH)"])

        with sub_tab3_1:
            list_pemda = sorted(df_prov['pemda'].dropna().unique())
            prov_name = next((p for p in list_pemda if 'Provinsi' in p), None)
            if prov_name:
                list_pemda.remove(prov_name)
                list_pemda.insert(0, prov_name)

            data_rows = []
            for p in list_pemda:
                row = {'pemda': p}
                for thn in list_tahun:
                    alok = get_val(p, mapping_ket[thn]['alokasi'], thn)
                    penyal = get_val(p, mapping_ket[thn]['penyaluran'], thn)
                    pct = (penyal / alok * 100) if alok > 0 else 0
                    row[f'A_{thn}'], row[f'P_{thn}'], row[f'Pct_{thn}'] = alok, penyal, pct
                data_rows.append(row)
                
            df_hasil = pd.DataFrame(data_rows)
            total_row = {'pemda': 'JUMLAH'}
            for thn in list_tahun:
                total_row[f'A_{thn}'] = df_hasil[f'A_{thn}'].sum()
                total_row[f'P_{thn}'] = df_hasil[f'P_{thn}'].sum()
                total_row[f'Pct_{thn}'] = (total_row[f'P_{thn}'] / total_row[f'A_{thn}'] * 100) if total_row[f'A_{thn}'] > 0 else 0
            df_hasil = pd.concat([df_hasil, pd.DataFrame([total_row])], ignore_index=True)

            css = "<style>.custom-table { width: 100%; border-collapse: collapse; font-family: 'Inter', sans-serif; font-size: 12px; background-color: white; color: black; } .custom-table th, .custom-table td { border: 1px solid #000; padding: 6px 8px; } .custom-table th { background-color: #d9e1f2; text-align: center; font-weight: 700; vertical-align: middle; } .custom-table td { text-align: right; } .custom-table td.text-left { text-align: left; } .custom-table tr:nth-child(even) { background-color: #f2f2f2; } .total-row { background-color: #d9e1f2 !important; font-weight: 700; }</style>"
            html = css + "<table class='custom-table'><thead><tr><th rowspan='3' style='width:200px;'>PEMERINTAH DAERAH</th><th colspan='3'>2025</th><th colspan='3'>2026</th><th colspan='1'>2027</th></tr>"
            html += "<tr><th rowspan='2'>Alokasi</th><th colspan='2'>Penyaluran</th><th rowspan='2'>Alokasi</th><th colspan='2'>Penyaluran</th><th rowspan='2'>Alokasi</th></tr>"
            html += "<tr><th>Reguler</th><th>%</th><th>Reguler</th><th>%</th></tr></thead><tbody>"

            for _, row in df_hasil.iterrows():
                is_total = row['pemda'] == 'JUMLAH'
                tr_class = "class='total-row'" if is_total else ""
                style_prov = "style='font-weight:bold; background-color:#e6f0ff;'" if "Provinsi" in str(row['pemda']) else ""
                html += f"<tr {tr_class}><td class='text-left' {style_prov}>{row['pemda']}</td>"
                html += f"<td>{row['A_2025']:,.0f}</td><td>{row['P_2025']:,.0f}</td><td>{row['Pct_2025']:.2f}%</td>"
                html += f"<td>{row['A_2026']:,.0f}</td><td>{row['P_2026']:,.0f}</td><td>{row['Pct_2026']:.2f}%</td>"
                html += f"<td>{row['A_2027']:,.0f}</td></tr>"
            html += "</tbody></table>"
            render_html_table(html)
            
            if st.button("📊 Buat Slide PowerPoint (Per Provinsi)", key="btn_ppt_alokasi_prov"):
                with st.spinner("Membuat file PPT..."):
                    ppt_stream = generate_ppt_alokasi(df_hasil, pilih_prov_ar, is_pemda_mode=False)
                    st.success("✅ File PPT berhasil dibuat!")
                    st.download_button("⬇️ Download File PPT", data=ppt_stream, file_name=f"Alokasi_Provinsi_{pilih_prov_ar}.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", width='stretch')

        with sub_tab3_2:
            st.markdown("#### Tabel Alokasi & Realisasi Berdasarkan Jenis DBH")
            semua_pemda_ar = sorted(df_prov['pemda'].dropna().unique())
            idx_pemda_ar = next((i for i, p in enumerate(semua_pemda_ar) if 'Bengkalis' in str(p)), 0)
            pilih_pemda_ar = st.selectbox("Pilih Pemda (Kab/Kota):", semua_pemda_ar, index=idx_pemda_ar, key='pemda_ar')

            def get_val_hierarchy(l1, l2, thn, jenis_key):
                ket = mapping_ket[thn][jenis_key]
                if not ket: return 0
                mask = (df_prov['pemda'] == pilih_pemda_ar) & (df_prov['tahun'] == thn) & (
                    (df_prov['keterangan'] == ket) | (df_prov['siklus'] == ket)
                )
                d = df_prov[mask]
                if l1: d = d[d['level1'] == l1]
                if l2: d = d[d['level2'] == l2]
                val = d['nilai'].sum()
                return 0 if pd.isna(val) else val

            hierarchy = [{'l1': 'Pajak', 'l2s': ['PPh', 'PBB', 'CHT']}, {'l1': 'SDA', 'l2s': ['Migas', 'Minerba', 'Panas Bumi', 'Kehutanan', 'Perikanan']}, {'l1': 'Lainnya', 'l2s': ['Sawit', 'Perkebunan Sawit']}]
            rows_pemda = []
            for h in hierarchy:
                row_p = {'Uraian': h['l1'], 'is_parent': True}
                for thn in list_tahun:
                    row_p[f'A_{thn}'] = get_val_hierarchy(h['l1'], None, thn, 'alokasi')
                    row_p[f'P_{thn}'] = get_val_hierarchy(h['l1'], None, thn, 'penyaluran')
                    row_p[f'Pct_{thn}'] = (row_p[f'P_{thn}'] / row_p[f'A_{thn}'] * 100) if row_p[f'A_{thn}'] > 0 else 0
                rows_pemda.append(row_p)

                for l2 in h['l2s']:
                    display_name = 'Perkebunan Sawit' if l2 in ['Sawit', 'Perkebunan Sawit'] else l2
                    if any(r['Uraian'] == display_name for r in rows_pemda): continue
                    row_c = {'Uraian': display_name, 'is_parent': False}
                    for thn in list_tahun:
                        row_c[f'A_{thn}'] = get_val_hierarchy(h['l1'], l2, thn, 'alokasi')
                        row_c[f'P_{thn}'] = get_val_hierarchy(h['l1'], l2, thn, 'penyaluran')
                        row_c[f'Pct_{thn}'] = (row_c[f'P_{thn}'] / row_c[f'A_{thn}'] * 100) if row_c[f'A_{thn}'] > 0 else 0
                    rows_pemda.append(row_c)

            row_t = {'Uraian': 'Total', 'is_total': True}
            for thn in list_tahun:
                row_t[f'A_{thn}'] = sum(r[f'A_{thn}'] for r in rows_pemda if r['is_parent'])
                row_t[f'P_{thn}'] = sum(r[f'P_{thn}'] for r in rows_pemda if r['is_parent'])
                row_t[f'Pct_{thn}'] = (row_t[f'P_{thn}'] / row_t[f'A_{thn}'] * 100) if row_t[f'A_{thn}'] > 0 else 0
            rows_pemda.append(row_t)

            df_hasil_pemda_ar = pd.DataFrame(rows_pemda)
            css_pemda_ar = "<style>.tbl-ar { width: 100%; border-collapse: collapse; font-family: 'Inter', sans-serif; font-size: 12px; background-color: white; color: black; } .tbl-ar th, .tbl-ar td { border: 1px solid #000; padding: 6px 8px; } .tbl-ar th { text-align: center; font-weight: bold; vertical-align: middle; } .tbl-ar td { text-align: right; } .tbl-ar td.text-left { text-align: left; } .bg-h1 { background-color: #ffcc99; } .bg-h2 { background-color: #99ccff; } .bg-h3 { background-color: #ffcc99; } .bg-parent { background-color: #fff2cc; font-weight: bold; } .bg-total { background-color: #d9d9d9; font-weight: bold; }</style>"
            html_ar = css_pemda_ar + "<table class='tbl-ar'><thead><tr><th rowspan='3' class='bg-h1'>Uraian</th><th colspan='3' class='bg-h1'>2025</th><th colspan='3' class='bg-h2'>2026</th><th colspan='1' class='bg-h3'>2027</th></tr>"
            html_ar += "<tr><th rowspan='2' class='bg-h1'>Alokasi</th><th colspan='2' class='bg-h1'>Penyaluran</th><th rowspan='2' class='bg-h2'>Alokasi</th><th colspan='2' class='bg-h2'>Penyaluran</th><th rowspan='2' class='bg-h3'>Alokasi</th></tr>"
            html_ar += "<tr><th class='bg-h1'>Rp</th><th class='bg-h1'>%</th><th class='bg-h2'>Rp</th><th class='bg-h2'>%</th></tr></thead><tbody>"

            for _, r in df_hasil_pemda_ar.iterrows():
                is_tot = r.get('is_total', False)
                is_par = r.get('is_parent', False)
                tr_cls = "class='bg-total'" if is_tot else ("class='bg-parent'" if is_par else "")
                html_ar += f"<tr {tr_cls}><td class='text-left'>{r['Uraian']}</td>"
                for thn in list_tahun:
                    html_ar += f"<td>{r[f'A_{thn}']:,.0f}</td>"
                    if thn != 2027:
                        html_ar += f"<td>{r[f'P_{thn}']:,.0f}</td><td>{r[f'Pct_{thn}']:.2f}%</td>"
                html_ar += "</tr>"
            html_ar += "</tbody></table>"
            render_html_table(html_ar)

            if st.button("📊 Buat Slide PowerPoint (Per Pemda)", key="btn_ppt_alokasi_pemda"):
                with st.spinner("Membuat file PPT..."):
                    ppt_stream = generate_ppt_alokasi(df_hasil_pemda_ar, pilih_prov_ar, is_pemda_mode=True, pemda_name=pilih_pemda_ar)
                    st.success("✅ File PPT berhasil dibuat!")
                    st.download_button("⬇️ Download File PPT", data=ppt_stream, file_name=f"Alokasi_Pemda_{pilih_pemda_ar}.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", width='stretch')

# ------------------------------------------
# TAB 4: DATA MENTAH & UPDATE
# ------------------------------------------
with tab4:
    st.subheader("📋 Data Mentah & Pembaruan Database")
    
    col_upload, col_download = st.columns(2)
    
    with col_upload:
        st.markdown("### 📤 Upload Data Baru")
        st.info("Unggah file CSV/Excel dengan kolom: `siklus, pemda, uraian4, nilai, tanggal, tahun`.")
        
        mode_upload = st.radio(
            "Pilih Mode Upload:",
            ["Tambah/Perbarui Baris (Append/Update)", "Ganti Seluruh Data (Replace)"],
            help="Pilih 'Append' jika Anda hanya menambah tahun baru atau memperbaiki data tertentu.",
            key="mode_upload_radio"
        )
        
        uploaded_file = st.file_uploader("Pilih file CSV atau Excel", type=['csv', 'xlsx'], label_visibility="collapsed")
        
        if uploaded_file is not None:
            if st.button("Proses Upload Data", width='stretch', key="btn_proses_upload"):
                try:
                    with st.spinner("Memproses data ke database (mohon tunggu...)"):
                        if uploaded_file.name.endswith('.csv'):
                            new_data = pd.read_csv(uploaded_file, sep=None, engine='python', encoding='utf-8-sig')
                        else:
                            new_data = pd.read_excel(uploaded_file)
                        
                        new_data.columns = [str(c).strip().lower().replace(' ', '_').replace('\ufeff', '') for c in new_data.columns]
                        
                        required_cols = ['siklus', 'pemda', 'uraian4', 'nilai', 'tanggal', 'tahun']
                        if not all(col in new_data.columns for col in required_cols):
                            st.error(f"Kolom tidak lengkap! Kolom yang terbaca: {list(new_data.columns)}.")
                        else:
                            new_data['nilai'] = new_data['nilai'].apply(parse_currency)
                            new_data['tahun'] = pd.to_numeric(new_data['tahun'], errors='coerce').fillna(0).astype(int)
                            
                            # KONEKSI DATABASE SQL (Anti OOM)
                            conn = sqlite3.connect(DB)
                            cursor = conn.cursor()
                            
                            if "Ganti Seluruh" in mode_upload:
                                new_data_clean = ensure_columns(new_data.copy())
                                new_data_clean.to_sql('database_utama', conn, if_exists='replace', index=False)
                            else:
                                # Buat tabel sementara
                                new_data.to_sql('temp_upload', conn, if_exists='replace', index=False)
                                
                                # 1. Update data yang sudah ada
                                cursor.execute("""
                                    UPDATE database_utama
                                    SET nilai = (SELECT nilai FROM temp_upload WHERE 
                                                 temp_upload.siklus = database_utama.siklus AND
                                                 temp_upload.pemda = database_utama.pemda AND
                                                 temp_upload.uraian4 = database_utama.uraian4 AND
                                                 temp_upload.tahun = database_utama.tahun)
                                    WHERE EXISTS (SELECT 1 FROM temp_upload WHERE 
                                                 temp_upload.siklus = database_utama.siklus AND
                                                 temp_upload.pemda = database_utama.pemda AND
                                                 temp_upload.uraian4 = database_utama.uraian4 AND
                                                 temp_upload.tahun = database_utama.tahun)
                                """)
                                
                                # 2. Insert data yang benar-benar baru
                                cursor.execute("""
                                    INSERT INTO database_utama (siklus, pemda, uraian4, nilai, tanggal, tahun)
                                    SELECT siklus, pemda, uraian4, nilai, tanggal, tahun FROM temp_upload
                                    WHERE NOT EXISTS (
                                        SELECT 1 FROM database_utama WHERE 
                                        database_utama.siklus = temp_upload.siklus AND
                                        database_utama.pemda = temp_upload.pemda AND
                                        database_utama.uraian4 = temp_upload.uraian4 AND
                                        database_utama.tahun = temp_upload.tahun
                                    )
                                """)
                                
                                # Hapus tabel temporary
                                cursor.execute("DROP TABLE temp_upload")
                            
                            conn.commit()
                            conn.close()
                            
                            st.success(f"✅ Berhasil diproses!")
                            st.cache_data.clear()
                            
                            # Segarkan memori tanpa full rerun
                            st.session_state['data_updated'] = fetch_data()
                            time.sleep(1.5)
                            st.rerun()
                except Exception as e:
                    st.error(f"Error: {e}")
                    
    with col_download:
        st.markdown("### 💾 Simpan Perubahan Permanen")
        st.warning("Data yang di-upload hanya tersimpan sementara. Agar permanen, unduh database di bawah ini dan ganti file `.db.gz` di GitHub Anda.")
        if os.path.exists(DB):
            with open(DB, 'rb') as f:
                st.download_button(
                    label="⬇️ Unduh Database Terbaru (.db)",
                    data=f,
                    file_name="database_dbh_terbaru.db",
                    mime="application/x-sqlite3",
                    width='stretch'
                )

    st.divider()
    
    st.markdown("### 🔍 Analisis & Unduh Semua Data")
    st.write(f"Total baris saat ini: **{len(df):,}**")
    st.info("💡 Untuk menghindari *crash* memori karena data sangat besar, file diunduh dalam format terkompresi (.csv.gz).")
    
    if st.button("Siapkan File Download (Compressed CSV)", key="btn_siapkan_file"):
        with st.spinner("Memproses dan mengompres file..."):
            csv_buffer = io.BytesIO()
            df.to_csv(csv_buffer, index=False, compression='gzip')
            st.session_state['csv_gz_data'] = csv_buffer.getvalue()
        st.success("✅ File berhasil dikompres dan siap diunduh!")
        
    if 'csv_gz_data' in st.session_state:
        st.download_button(
            label="⬇️ Download Semua Data (.csv.gz)",
            data=st.session_state['csv_gz_data'],
            file_name="database_dbh_lengkap.csv.gz",
            mime="application/gzip",
            width='stretch'
        )
        st.caption("Cara membuka: Ekstrak file .gz menggunakan WinRAR/7-Zip, lalu buka file CSV-nya di Excel.")

    st.markdown("### 📝 5 Baris Data Terakhir (Sebagai Acuan Update)")
    st.dataframe(df.tail(5), width='stretch')
