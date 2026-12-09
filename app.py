"""
Modul 17: Image-to-Excel Chart Studio
Trilaksana Mining Suite
Converts chart/table images into dynamic, formula-driven .xlsx workbooks
(Dual-Axis Waterfall Resources & Reserves + General Charts).
"""

import io
import os
import pandas as pd
import pymupdf
import streamlit as st
from PIL import Image

from vision_extractor import extract_chart_from_images
from excel_generator import (
    generate_waterfall_xlsx_bytes,
    generate_general_xlsx_bytes,
    generate_multi_sheet_xlsx_bytes,
    render_waterfall_png_bytes,
)
from mpp_processor import parse_mpp_bytes, generate_mpp_xlsx_bytes

st.set_page_config(
    page_title="Modul 17 — Image-to-Excel Chart Studio",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Custom styling
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(90deg, #0B3C6D 0%, #0E7C6B 100%);
        padding: 1.1rem 1.5rem;
        border-radius: 10px;
        color: white;
        margin-bottom: 1.2rem;
    }
    .main-header h2 { margin: 0; font-size: 1.45rem; color: white; }
    .main-header p { margin: 0.25rem 0 0 0; font-size: 0.9rem; opacity: 0.9; }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="main-header">
    <h2>📊 Modul 17 — Image-to-Excel Chart Studio</h2>
    <p>Trilaksana Mining Suite • Ekstrak Gambar Grafik / Slide menjadi File Excel (.xlsx) Dinamis &amp; Presisi</p>
    <p style="font-size: 0.78rem; margin-top: 0.35rem; opacity: 0.85;">© 2026 Created by <b>Dr. Ir. Ahmad Raymond Trilaksana, S.T., M.Ak., IPM, ASEAN Eng.</b> &nbsp;|&nbsp; 📧 ahmad.trilaksana@gmail.com &nbsp;|&nbsp; 🌐 www.trilaksanamining.my.id</p>
</div>
""", unsafe_allow_html=True)


def _get_default_api_key() -> str:
    try:
        if "GEMINI_API_KEY" in st.secrets:
            return str(st.secrets["GEMINI_API_KEY"]).strip()
    except Exception:
        pass
    env_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if env_key:
        return env_key
    copilot_cfg = r"G:\My Drive\1020_Trilaksana_AI_Copilot\config\config.json"
    if os.path.exists(copilot_cfg):
        try:
            import json
            with open(copilot_cfg, encoding="utf-8") as f:
                return str(json.load(f).get("gemini_ai", {}).get("api_key", "") or "")
        except Exception:
            pass
    return ""


def _load_sample_waterfall():
    st.session_state["has_data"] = True
    st.session_state["chart_mode"] = "waterfall_dual_axis"
    st.session_state["meta"] = {
        "title": "WATERFALL DIAGRAM — RESOURCES & RESERVES KOMUT (2025–2026)",
        "subtitle": "Rekonsiliasi Sumberdaya & Cadangan per Kelas • Eksplorasi, Factorial Reserve & Produksi | Satuan: Kg Logam Insitu Au",
        "unit": "Kg",
        "y1_label": "RESOURCES — Logam Insitu Au (Kg)",
        "y1_max": 36000,
        "y1_step": 6000,
        "y2_label": "RESERVES — Logam Insitu Au (Kg)",
        "y2_max": 12000,
        "y2_step": 2000,
        "start_label": "Awal 2025",
        "end_label": "Akhir 2026",
        "addition_res_label": "Eksplorasi 2026",
        "addition_rsv_label": "Factorial Reserve",
        "deduction_label": "Produksi 2026",
        "footnote": "Catatan: Mengikuti kaidah JORC/KCMI, Reserves (Proven & Probable) bersifat inclusive terhadap Resources (Measured & Indicated) sehingga ditampilkan terintegrasi pada Dual Y-Axis tanpa double counting.",
    }
    st.session_state["df_res"] = pd.DataFrame([
        {"kelas": "Measured", "awal": 2352, "penambah": 0, "pengurang": -837, "color": "#2E7D32"},
        {"kelas": "Indicated", "awal": 22650, "penambah": 2500, "pengurang": 0, "color": "#F4B41A"},
        {"kelas": "Inferred", "awal": 5322, "penambah": 0, "pengurang": 0, "color": "#C62828"},
    ])
    st.session_state["df_rsv"] = pd.DataFrame([
        {"kelas": "Proven", "awal": 318, "penambah": 0, "pengurang": -167, "color": "#1565C0"},
        {"kelas": "Probable", "awal": 4880, "penambah": 1000, "pengurang": -670, "color": "#0E7C6B"},
    ])


if "has_data" not in st.session_state:
    st.session_state["has_data"] = False
if "chart_mode" not in st.session_state:
    st.session_state["chart_mode"] = "waterfall_dual_axis"

# --- SIDEBAR ---
api_key = _get_default_api_key()
with st.sidebar:
    st.header("⚙️ Pengaturan Trilaksana Engine")
    model_labels = {
        "Trilaksana Engine v3.5 Lite (Cepat & Stabil)": "gemini-3.5-flash-lite",
        "Trilaksana Engine v3.8 (Pro)": "gemini-3.8-flash",
        "Trilaksana Engine v3.5 (Akurat)": "gemini-3.5-flash",
    }
    selected_label = st.selectbox(
        "Pilih Engine",
        list(model_labels.keys()),
        index=0,
    )
    model_name = model_labels[selected_label]
    if api_key:
        st.success("🟢 Trilaksana Engine Aktif")
    else:
        st.warning("🟡 Konfigurasi `.streamlit/secrets.toml` belum diisi.")
    st.divider()
    if st.button("📥 Muat Contoh Data (RnR Komut)", use_container_width=True):
        _load_sample_waterfall()
        st.rerun()

    mode_options = ["waterfall_dual_axis", "multi_sheet_tables", "mpp_gantt", "general_chart"]
    mode_labels = {
        "waterfall_dual_axis": "Waterfall Dual Y-Axis (RnR)",
        "multi_sheet_tables": "Multi-Tab & Rumus Lintas-Sheet",
        "mpp_gantt": "MS Project (.mpp) → Gantt Excel",
        "general_chart": "Grafik Umum / Tabel Tunggal",
    }
    cur_mode = st.session_state.get("chart_mode", "waterfall_dual_axis")
    mode_choice = st.radio(
        "Mode Output Excel",
        mode_options,
        format_func=lambda x: mode_labels.get(x, x),
        index=mode_options.index(cur_mode) if cur_mode in mode_options else 0,
    )
    st.session_state["chart_mode"] = mode_choice
    st.caption("Versi 1.0 • Terintegrasi Pusat Kontrol Modul 17")
    st.divider()
    st.markdown("""
    <div style="font-size: 0.78rem; line-height: 1.5; opacity: 0.9;">
        <b>Created by:</b><br/>
        Dr. Ir. Ahmad Raymond Trilaksana, S.T., M.Ak., IPM, ASEAN Eng.<br/>
        📧 <a href="mailto:ahmad.trilaksana@gmail.com">ahmad.trilaksana@gmail.com</a><br/>
        🌐 <a href="https://www.trilaksanamining.my.id" target="_blank">www.trilaksanamining.my.id</a>
    </div>
    """, unsafe_allow_html=True)

# --- MAIN LAYOUT ---
col_up, col_edit = st.columns([1.0, 1.35], gap="large")

with col_up:
    st.subheader("1️⃣ Upload Gambar / PDF / MS Project (.mpp)")
    uploaded_file = st.file_uploader(
        "Pilih file Gambar (PNG, JPG, WEBP), Laporan PDF, atau MS Project (.mpp)",
        type=["png", "jpg", "jpeg", "webp", "pdf", "mpp"],
    )
    images_to_extract = []
    if uploaded_file is not None:
        is_mpp = uploaded_file.name.lower().endswith(".mpp")
        if is_mpp:
            st.success(f"📅 File MS Project terdeteksi: **{uploaded_file.name}**")
            if st.button("📅 Ekstrak Jadwal & Gantt Chart (.mpp)", type="primary", use_container_width=True):
                with st.spinner("Membaca struktur jadwal MS Project (.mpp)..."):
                    try:
                        mpp_meta, df_mpp = parse_mpp_bytes(uploaded_file.getvalue(), uploaded_file.name)
                        st.session_state["has_data"] = True
                        st.session_state["chart_mode"] = "mpp_gantt"
                        st.session_state["meta"] = mpp_meta
                        st.session_state["df_mpp"] = df_mpp
                        st.session_state.pop("out_xlsx", None)
                        st.session_state.pop("out_png", None)
                        st.success("Berhasil mengekstrak seluruh kegiatan & tanggal dari .mpp!")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Gagal membaca .mpp: {exc}")
        elif uploaded_file.name.lower().endswith(".pdf"):
            pdf_bytes = uploaded_file.getvalue()
            doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
            total_pages = len(doc)
            st.caption(f"📄 PDF terdeteksi: **{total_pages} halaman**")
            selected_pages = st.multiselect(
                "Pilih halaman PDF yang berisi tabel/grafik (bisa lebih dari 1 halaman):",
                options=list(range(1, total_pages + 1)),
                default=[1],
                help="Hanya halaman yang dipilih yang akan dipindai agar AI tetap fokus dan akurat.",
            )
            for p_num in selected_pages:
                page = doc.load_page(p_num - 1)
                pix = page.get_pixmap(matrix=pymupdf.Matrix(200 / 72, 200 / 72))
                pil_img = Image.open(io.BytesIO(pix.tobytes("png")))
                images_to_extract.append(pil_img)
                st.image(pil_img, caption=f"Halaman {p_num} dari {total_pages}", use_container_width=True)
        else:
            img = Image.open(uploaded_file)
            images_to_extract = [img]
            st.image(img, caption="Gambar yang di-upload", use_container_width=True)

        if not is_mpp and st.button("🔍 Ekstrak Data dengan Trilaksana Engine", type="primary", use_container_width=True):
            if not api_key:
                st.error("Trilaksana Engine belum dikonfigurasi. Isi GEMINI_API_KEY di `.streamlit/secrets.toml`.")
            elif not images_to_extract:
                st.warning("Pilih minimal 1 halaman PDF terlebih dahulu.")
            else:
                with st.spinner("Membaca struktur grafik, tabel & rumus dengan Trilaksana Engine..."):
                    try:
                        extracted = extract_chart_from_images(images_to_extract, api_key=api_key, model_name=model_name)
                        mode = extracted.get("chart_mode", "general_chart")
                        st.session_state["has_data"] = True
                        st.session_state["chart_mode"] = mode
                        st.session_state.pop("out_xlsx", None)
                        st.session_state.pop("out_png", None)
                        wf = extracted.get("waterfall_data", {}) or {}
                        st.session_state["meta"] = {
                            "title": extracted.get("title", "CHART"),
                            "subtitle": extracted.get("subtitle", ""),
                            "unit": extracted.get("unit", "Kg"),
                            "y1_label": extracted.get("y1_label", "Nilai"),
                            "y1_max": extracted.get("y1_max", 36000),
                            "y1_step": extracted.get("y1_step", 6000),
                            "y2_label": extracted.get("y2_label", ""),
                            "y2_max": extracted.get("y2_max", 12000),
                            "y2_step": extracted.get("y2_step", 2000),
                            "chart_type": extracted.get("chart_type", "column"),
                            "start_label": wf.get("start_label", "Awal"),
                            "end_label": wf.get("end_label", "Akhir"),
                            "addition_res_label": wf.get("addition_res_label", "Penambah Res"),
                            "addition_rsv_label": wf.get("addition_rsv_label", "Penambah Rsv"),
                            "deduction_label": wf.get("deduction_label", "Pengurang"),
                            "footnote": extracted.get("footnote", ""),
                            "calculation_explanation": extracted.get("calculation_explanation", ""),
                        }
                        if mode == "waterfall_dual_axis":
                            st.session_state["df_res"] = pd.DataFrame(wf.get("resources", []))
                            st.session_state["df_rsv"] = pd.DataFrame(wf.get("reserves", []))
                        elif mode == "multi_sheet_tables":
                            raw_sheets = extracted.get("sheets", []) or []
                            for s in raw_sheets:
                                s["df"] = pd.DataFrame(s.get("rows", []))
                            st.session_state["sheets_data"] = raw_sheets
                        else:
                            gen_obj = extracted.get("general_data", {}) or {}
                            gen_rows = gen_obj.get("rows", [])
                            st.session_state["meta"]["col_rules"] = gen_obj.get("col_rules", {})
                            st.session_state["meta"]["computed_cols"] = gen_obj.get("computed_cols", [])
                            st.session_state["df_gen"] = pd.DataFrame(gen_rows)
                        st.success("Berhasil mengekstrak data! Silakan periksa & sesuaikan di panel kanan.")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Gagal mengekstrak: {exc}")
    else:
        st.info("Upload gambar grafik/slide atau file PDF di atas untuk dipindai otomatis oleh Trilaksana Engine.")

with col_edit:
    st.subheader("2️⃣ Verifikasi & Edit Data Sebelum Export")
    if not st.session_state.get("has_data", False):
        st.info("Belum ada data. Upload gambar di panel kiri lalu klik **🔍 Ekstrak Data dengan Trilaksana Engine** untuk memindai isi gambar secara otomatis.")
    else:
        meta = st.session_state.get("meta", {})
        if meta.get("calculation_explanation"):
            st.info(f"🧮 **Dasar Perhitungan Terdeteksi:** {meta['calculation_explanation']}")

        with st.expander("📝 Judul, Sumbu & Catatan", expanded=False):
            meta["title"] = st.text_input("Judul Utama", value=meta.get("title", ""))
            meta["subtitle"] = st.text_input("Subjudul", value=meta.get("subtitle", ""))
            c_u, c_y1, c_y2 = st.columns(3)
            meta["unit"] = c_u.text_input("Satuan", value=meta.get("unit", "Kg"))
            meta["y1_label"] = c_y1.text_input("Label Y Kiri", value=meta.get("y1_label", "RESOURCES"))
            meta["y2_label"] = c_y2.text_input("Label Y Kanan", value=meta.get("y2_label", "RESERVES"))
            if st.session_state["chart_mode"] == "waterfall_dual_axis":
                c1, c2, c3, c4 = st.columns(4)
                meta["y1_max"] = c1.number_input("Max Y1", value=int(meta.get("y1_max", 36000) or 36000), step=1000)
                meta["y1_step"] = c2.number_input("Step Y1", value=int(meta.get("y1_step", 6000) or 6000), step=500)
                meta["y2_max"] = c3.number_input("Max Y2", value=int(meta.get("y2_max", 12000) or 12000), step=1000)
                meta["y2_step"] = c4.number_input("Step Y2", value=int(meta.get("y2_step", 2000) or 2000), step=500)
            meta["footnote"] = st.text_input("Catatan Kaki", value=meta.get("footnote", ""))
            st.session_state["meta"] = meta

        if st.session_state["chart_mode"] == "waterfall_dual_axis":
            st.markdown("**Tabel Resources (Sumbu Y Kiri)**")
            df_res_edit = st.data_editor(
                st.session_state.get("df_res", pd.DataFrame()),
                num_rows="dynamic",
                use_container_width=True,
                key="editor_res",
            )
            st.markdown("**Tabel Reserves (Sumbu Y Kanan)**")
            df_rsv_edit = st.data_editor(
                st.session_state.get("df_rsv", pd.DataFrame()),
                num_rows="dynamic",
                use_container_width=True,
                key="editor_rsv",
            )

            # Quick live validation metrics
            res_tot = (df_res_edit["awal"] + df_res_edit["penambah"] + df_res_edit["pengurang"]).sum() if len(df_res_edit) else 0
            rsv_tot = (df_rsv_edit["awal"] + df_rsv_edit["penambah"] + df_rsv_edit["pengurang"]).sum() if len(df_rsv_edit) else 0
            m1, m2 = st.columns(2)
            m1.metric("Total Resources Akhir", f"{int(round(res_tot)):,} {meta.get('unit', '')}")
            m2.metric("Total Reserves Akhir", f"{int(round(rsv_tot)):,} {meta.get('unit', '')}")

            if st.button("⚡ Generate File Excel (.xlsx) & Preview", type="primary", use_container_width=True):
                with st.spinner("Menyusun Dashboard Dinamis (.xlsx) + Grafik Identik..."):
                    xlsx_bytes, png_bytes = generate_waterfall_xlsx_bytes(meta, df_res_edit, df_rsv_edit)
                    st.session_state["out_xlsx"] = xlsx_bytes
                    st.session_state["out_png"] = png_bytes
                    st.session_state["out_name"] = "Waterfall_RnR_Dashboard_Dinamis.xlsx"
        elif st.session_state["chart_mode"] == "multi_sheet_tables":
            sheets_list = st.session_state.get("sheets_data", [])
            if not sheets_list:
                st.warning("Belum ada data multi-tab. Pilih beberapa halaman PDF lalu klik Ekstrak Data.")
            else:
                tabs = st.tabs([s.get("sheet_name", f"Tab {i+1}") for i, s in enumerate(sheets_list)])
                edited_sheets = []
                for idx_s, (tab, s_obj) in enumerate(zip(tabs, sheets_list)):
                    with tab:
                        st.markdown(f"**{s_obj.get('title', s_obj.get('sheet_name', ''))}**")
                        df_ed = st.data_editor(
                            s_obj.get("df", pd.DataFrame(s_obj.get("rows", []))),
                            num_rows="dynamic",
                            use_container_width=True,
                            key=f"editor_sheet_{idx_s}",
                        )
                        f_list = s_obj.get("formulas", []) or []
                        if f_list:
                            st.caption("Rumus otomatis: " + " | ".join(f"`{fm['col_name']}` = `{fm['expr']}`" for fm in f_list))
                        s_copy = dict(s_obj)
                        s_copy["df"] = df_ed
                        edited_sheets.append(s_copy)
                if st.button("⚡ Generate Multi-Tab Excel (.xlsx)", type="primary", use_container_width=True):
                    with st.spinner("Membuat file .xlsx Multi-Tab dengan rumus lintas-sheet..."):
                        xlsx_bytes = generate_multi_sheet_xlsx_bytes(meta, edited_sheets)
                        st.session_state["out_xlsx"] = xlsx_bytes
                        st.session_state["out_png"] = None
                        st.session_state["out_name"] = "Laporan_Multi_Tab_Dinamis.xlsx"
        elif st.session_state["chart_mode"] == "mpp_gantt":
            df_mpp = st.session_state.get("df_mpp", pd.DataFrame())
            if len(df_mpp) == 0:
                st.warning("Belum ada data .mpp. Upload file .mpp lalu klik Ekstrak Jadwal.")
            else:
                k1, k2, k3, k4 = st.columns(4)
                k1.metric("Total Kegiatan", len(df_mpp))
                k2.metric("Selesai (100%)", int((df_mpp["Status"] == "Selesai").sum()))
                k3.metric("Sedang Berjalan", int((df_mpp["Status"] == "Sedang Berjalan").sum()))
                k4.metric("Jalur Kritis", int((df_mpp["Jalur Kritis"] == "CRITICAL").sum()))
                df_mpp_edit = st.data_editor(
                    df_mpp,
                    num_rows="dynamic",
                    use_container_width=True,
                    key="editor_mpp",
                )
                if st.button("⚡ Generate Excel Jadwal & Gantt Chart (.xlsx)", type="primary", use_container_width=True):
                    with st.spinner("Membuat file .xlsx dengan Gantt Chart Tanggal Asli..."):
                        xlsx_bytes = generate_mpp_xlsx_bytes(meta, df_mpp_edit)
                        st.session_state["out_xlsx"] = xlsx_bytes
                        st.session_state["out_png"] = None
                        st.session_state["out_name"] = "Timeline_MSProject_Gantt.xlsx"
        else:
            chart_types = [
                "column", "stacked_column", "bar", "stacked_bar",
                "line", "combo", "area", "stacked_area",
                "pie", "doughnut", "radar", "scatter", "table",
            ]
            cur_ct = meta.get("chart_type", "column")
            meta["chart_type"] = st.selectbox(
                "Jenis Output / Grafik Excel",
                chart_types,
                index=chart_types.index(cur_ct) if cur_ct in chart_types else 0,
            )
            if meta["chart_type"] == "table":
                meta["include_min_max"] = st.checkbox(
                    "Sertakan Rumus Pintar (Weighted Avg / Average, MIN, MAX)",
                    value=meta.get("include_min_max", True),
                )
            df_gen_default = st.session_state.get(
                "df_gen",
                pd.DataFrame([
                    {"Kategori": "Q1", "Target": 1200, "Realisasi": 1150},
                    {"Kategori": "Q2", "Target": 1400, "Realisasi": 1480},
                    {"Kategori": "Q3", "Target": 1500, "Realisasi": 1530},
                ]),
            )
            df_gen_edit = st.data_editor(
                df_gen_default,
                num_rows="dynamic",
                use_container_width=True,
                key="editor_gen",
            )
            if st.button("⚡ Generate File Excel (.xlsx)", type="primary", use_container_width=True):
                with st.spinner("Membuat file .xlsx dengan Native Excel Chart..."):
                    xlsx_bytes = generate_general_xlsx_bytes(meta, df_gen_edit)
                    st.session_state["out_xlsx"] = xlsx_bytes
                    st.session_state["out_png"] = None
                    st.session_state["out_name"] = "Chart_Data_Export.xlsx"

# --- DOWNLOAD & PREVIEW SECTION ---
if st.session_state.get("out_xlsx"):
    st.divider()
    st.subheader("3️⃣ Hasil Export")
    st.download_button(
        label="⬇️ Download File Excel (.xlsx)",
        data=st.session_state["out_xlsx"],
        file_name=st.session_state.get("out_name", "Export_Chart.xlsx"),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
    if st.session_state.get("out_png"):
        st.image(st.session_state["out_png"], caption="Preview Tab 'Grafik Identik' (300 DPI)", use_container_width=True)

st.markdown("""
<hr style="margin-top: 2.5rem; margin-bottom: 0.8rem; opacity: 0.25;">
<div style="text-align: center; font-size: 0.8rem; opacity: 0.75; padding-bottom: 1rem;">
    © 2026 <b>Dr. Ir. Ahmad Raymond Trilaksana, S.T., M.Ak., IPM, ASEAN Eng.</b> &nbsp;•&nbsp;
    <a href="mailto:ahmad.trilaksana@gmail.com">ahmad.trilaksana@gmail.com</a> &nbsp;•&nbsp;
    <a href="https://www.trilaksanamining.my.id" target="_blank">www.trilaksanamining.my.id</a>
</div>
""", unsafe_allow_html=True)
