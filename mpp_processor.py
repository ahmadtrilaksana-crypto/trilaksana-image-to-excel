"""
MS Project (.mpp) Parser & Excel Gantt Generator for Modul 17
Uses mpxj + jpype1 + xlsxwriter to convert .mpp files into executive .xlsx workbooks
with KPI cards, dynamic formulas, and a Native Excel Gantt Chart with real date axes.
"""

import datetime
import io
import os
import tempfile
from typing import Dict, Any, Tuple
import pandas as pd
import xlsxwriter


def _excel_serial(d: datetime.date) -> int:
    """Convert Python date to Excel serial number (1900 date system)."""
    return (d - datetime.date(1899, 12, 30)).days


def _to_date(val) -> datetime.date:
    if val is None:
        return datetime.date.today()
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    return datetime.date.fromisoformat(str(val)[:10])


def parse_mpp_bytes(mpp_bytes: bytes, filename: str = "project.mpp") -> Tuple[Dict[str, Any], pd.DataFrame]:
    """Parse an .mpp file from bytes into (metadata, tasks DataFrame)."""
    import mpxj  # noqa: F401
    import jpype

    if not jpype.isJVMStarted():
        jpype.startJVM()
    from org.mpxj.reader import UniversalProjectReader

    with tempfile.NamedTemporaryFile(suffix=".mpp", delete=False) as tmp:
        tmp.write(mpp_bytes)
        tmp_path = tmp.name

    try:
        proj = UniversalProjectReader().read(tmp_path)
        props = proj.getProjectProperties()
        title = str(props.getProjectTitle() or os.path.splitext(filename)[0]).strip()
        tasks = proj.getTasks()

        rows = []
        for t in tasks:
            tid = int(t.getID())
            is_summary = bool(t.getSummary())
            if tid == 0 or (tid <= 2 and is_summary):
                continue
            name = str(t.getName() or "").strip()
            if not name:
                continue
            start_d = _to_date(t.getStart())
            fin_d = _to_date(t.getFinish())
            dur_obj = t.getDuration()
            dur_days = float(dur_obj.getDuration()) if dur_obj is not None else 0.0
            pct = float(t.getPercentageComplete() or 0.0)
            crit = bool(t.getCritical())
            preds = ", ".join(str(p.getPredecessorTask().getID()) for p in t.getPredecessors())

            # Group by outline or parent summary if available, else by status/phase
            parent = t.getParentTask()
            if parent is not None and int(parent.getID()) > 2 and parent.getName():
                fase = str(parent.getName()).strip()
            elif pct >= 100:
                fase = "1. Persiapan & Selesai"
            elif crit:
                fase = "3. Jalur Kritis & Evaluasi"
            else:
                fase = "2. Pelaksanaan & Dokumen"

            status = "Selesai" if pct >= 100 else ("Sedang Berjalan" if pct > 0 else "Belum Mulai")
            rows.append({
                "ID": tid,
                "Fase / Kelompok": fase,
                "Nama Kegiatan": name,
                "Mulai": start_d,
                "Selesai": fin_d,
                "Durasi (Hari)": dur_days,
                "% Selesai": round(pct, 1),
                "Status": status,
                "Jalur Kritis": "CRITICAL" if crit else "Normal",
                "Predecessor": preds or "-",
            })

        df = pd.DataFrame(rows)
        meta = {
            "title": title,
            "start_date": str(df["Mulai"].min()) if len(df) else "",
            "finish_date": str(df["Selesai"].max()) if len(df) else "",
        }
        return meta, df
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)


def generate_mpp_xlsx_bytes(meta: Dict[str, Any], df_tasks: pd.DataFrame) -> bytes:
    """Generate 2-tab executive .xlsx with real-date Native Excel Gantt Chart & Phase Summary."""
    xlsx_buf = io.BytesIO()
    wb = xlsxwriter.Workbook(xlsx_buf, {"in_memory": True})
    ws = wb.add_worksheet("Jadwal & Gantt Chart")
    ws.hide_gridlines(2)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)

    ws.set_column("A:A", 6)
    ws.set_column("B:B", 28)
    ws.set_column("C:C", 54)
    ws.set_column("D:E", 13)
    ws.set_column("F:F", 12)
    ws.set_column("G:G", 11)
    ws.set_column("H:H", 16)
    ws.set_column("I:I", 12)
    ws.set_column("J:J", 12)
    ws.set_column("K:L", 13)

    f_title = wb.add_format({"bold": True, "font_size": 15, "font_color": "#0B3C6D"})
    f_sub = wb.add_format({"font_size": 9.5, "font_color": "#4A5568"})
    f_kpi_lbl = wb.add_format({"bold": True, "font_size": 8.5, "font_color": "#4A5568", "bg_color": "#F8FAFC", "top": 2, "left": 2, "right": 2, "border_color": "#0B3C6D", "align": "center"})
    f_kpi_val = wb.add_format({"bold": True, "font_size": 14, "font_color": "#0B3C6D", "bg_color": "#F8FAFC", "bottom": 2, "left": 2, "right": 2, "border_color": "#0B3C6D", "align": "center"})

    f_hdr = wb.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": "#0B3C6D", "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
    f_ctr = wb.add_format({"border": 1, "align": "center", "valign": "vcenter"})
    f_txt = wb.add_format({"border": 1, "align": "left", "valign": "vcenter", "text_wrap": True})
    f_date = wb.add_format({"num_format": "dd-mmm-yyyy", "border": 1, "align": "center", "valign": "vcenter"})
    f_num = wb.add_format({"num_format": "#,##0", "border": 1, "align": "right", "valign": "vcenter"})
    f_pct = wb.add_format({"num_format": "0%", "border": 1, "align": "center", "valign": "vcenter"})

    f_st_done = wb.add_format({"bold": True, "font_color": "#1E8449", "bg_color": "#E6FFFA", "border": 1, "align": "center", "valign": "vcenter"})
    f_st_prog = wb.add_format({"bold": True, "font_color": "#B7791F", "bg_color": "#FEFCBF", "border": 1, "align": "center", "valign": "vcenter"})
    f_st_todo = wb.add_format({"font_color": "#4A5568", "bg_color": "#F7FAFC", "border": 1, "align": "center", "valign": "vcenter"})
    f_crit = wb.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": "#C62828", "border": 1, "align": "center", "valign": "vcenter"})
    f_norm = wb.add_format({"font_color": "#4A5568", "border": 1, "align": "center", "valign": "vcenter"})

    title = meta.get("title", "TIMELINE PROJECT (.MPP)")
    ws.write("A1", title.upper(), f_title)
    ws.write("A2", f"Diekstrak dari MS Project (.mpp) • Periode: {meta.get('start_date', '')} s.d. {meta.get('finish_date', '')}", f_sub)

    n_rows = len(df_tasks)
    last_er = 7 + n_rows

    ws.merge_range("B4:C4", "TOTAL KEGIATAN", f_kpi_lbl)
    ws.merge_range("B5:C5", f"=COUNTA(C8:C{last_er})", f_kpi_val)
    ws.merge_range("D4:E4", "SELESAI (100%)", f_kpi_lbl)
    ws.merge_range("D5:E5", f'=COUNTIF(H8:H{last_er},"Selesai")', f_kpi_val)
    ws.merge_range("F4:G4", "SEDANG BERJALAN", f_kpi_lbl)
    ws.merge_range("F5:G5", f'=COUNTIF(H8:H{last_er},"Sedang Berjalan")', f_kpi_val)
    ws.merge_range("H4:I4", "JALUR KRITIS (CRITICAL)", f_kpi_lbl)
    ws.merge_range("H5:I5", f'=COUNTIF(I8:I{last_er},"CRITICAL")', f_kpi_val)

    ws.set_row(6, 26)
    headers = ["ID", "Fase / Kelompok", "Nama Kegiatan", "Mulai", "Selesai", "Durasi (Hari)", "% Selesai", "Status", "Jalur Kritis", "Predecessor", "Tanggal Mulai (Serial)", "Rentang Kalender"]
    for ci, h in enumerate(headers):
        ws.write(6, ci, h, f_hdr)

    start_dates = []
    finish_dates = []
    for idx, row in df_tasks.reset_index(drop=True).iterrows():
        rr = 7 + idx
        er = rr + 1
        name_s = str(row["Nama Kegiatan"])
        sd = _to_date(row["Mulai"])
        fd = _to_date(row["Selesai"])
        start_dates.append(sd)
        finish_dates.append(fd)

        ws.set_row(rr, 28 if len(name_s) > 65 else 20)
        ws.write(rr, 0, int(row["ID"]), f_ctr)
        ws.write(rr, 1, str(row["Fase / Kelompok"]), f_txt)
        ws.write(rr, 2, name_s, f_txt)
        ws.write_datetime(rr, 3, datetime.datetime.combine(sd, datetime.time()), f_date)
        ws.write_datetime(rr, 4, datetime.datetime.combine(fd, datetime.time()), f_date)
        ws.write(rr, 5, float(row["Durasi (Hari)"]), f_num)
        ws.write(rr, 6, float(row["% Selesai"]) / 100.0, f_pct)
        st_s = str(row["Status"])
        st_fmt = f_st_done if st_s == "Selesai" else (f_st_prog if st_s == "Sedang Berjalan" else f_st_todo)
        ws.write(rr, 7, st_s, st_fmt)
        cr_s = str(row["Jalur Kritis"])
        ws.write(rr, 8, cr_s, f_crit if cr_s == "CRITICAL" else f_norm)
        ws.write(rr, 9, str(row["Predecessor"]), f_ctr)
        # Real date serial number for Gantt X-axis
        ws.write_formula(rr, 10, f"=D{er}", f_num)
        ws.write_formula(rr, 11, f"=MAX(1,E{er}-D{er}+1)", f_num)

    if n_rows > 0:
        min_serial = _excel_serial(min(start_dates).replace(day=1))
        max_serial = _excel_serial(max(finish_dates)) + 5

        gantt = wb.add_chart({"type": "bar", "subtype": "stacked"})
        gantt.add_series({
            "name": "Mulai",
            "categories": ["Jadwal & Gantt Chart", 7, 2, 6 + n_rows, 2],
            "values": ["Jadwal & Gantt Chart", 7, 10, 6 + n_rows, 10],
            "fill": {"none": True},
            "border": {"none": True},
        })
        gantt.add_series({
            "name": "Rentang Jadwal Kegiatan",
            "categories": ["Jadwal & Gantt Chart", 7, 2, 6 + n_rows, 2],
            "values": ["Jadwal & Gantt Chart", 7, 11, 6 + n_rows, 11],
            "fill": {"color": "#0B3C6D"},
            "border": {"color": "#FFFFFF"},
        })
        gantt.set_title({"name": f"GANTT CHART — {title.upper()}", "name_font": {"size": 12, "bold": True, "color": "#0B3C6D"}})
        gantt.set_y_axis({"reverse": True, "num_font": {"size": 8}})
        gantt.set_x_axis({
            "name": "Timeline (Bulan – Tahun)",
            "min": min_serial,
            "max": max_serial,
            "major_unit": 30,
            "num_format": "mmm-yy",
            "num_font": {"size": 8.5, "bold": True},
            "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}},
        })
        gantt.set_legend({"delete_series": [0], "position": "top"})
        gantt.set_size({"width": 1280, "height": max(480, min(900, 26 * n_rows))})
        ws.insert_chart(last_er + 1, 0, gantt)

    # Sheet 2: Ringkasan Fase
    ws2 = wb.add_worksheet("Ringkasan Fase")
    ws2.hide_gridlines(2)
    ws2.set_column("A:A", 36)
    ws2.set_column("B:E", 18)
    ws2.write("A1", f"RINGKASAN PROGRESS PER FASE — {title.upper()}", f_title)
    for ci, h in enumerate(["Fase / Kelompok", "Jumlah Kegiatan", "Selesai (100%)", "Rata-rata Progress", "Jalur Kritis"]):
        ws2.write(3, ci, h, f_hdr)

    fases = list(dict.fromkeys(str(x) for x in df_tasks["Fase / Kelompok"].tolist()))
    for idx_f, fname in enumerate(fases):
        rr = 4 + idx_f
        er = rr + 1
        ws2.write(rr, 0, fname, f_txt)
        ws2.write_formula(rr, 1, f"=COUNTIF('Jadwal & Gantt Chart'!$B$8:$B${last_er},A{er})", f_num)
        ws2.write_formula(rr, 2, f"=COUNTIFS('Jadwal & Gantt Chart'!$B$8:$B${last_er},A{er},'Jadwal & Gantt Chart'!$H$8:$H${last_er},\"Selesai\")", f_num)
        ws2.write_formula(rr, 3, f"=AVERAGEIF('Jadwal & Gantt Chart'!$B$8:$B${last_er},A{er},'Jadwal & Gantt Chart'!$G$8:$G${last_er})", f_pct)
        ws2.write_formula(rr, 4, f"=COUNTIFS('Jadwal & Gantt Chart'!$B$8:$B${last_er},A{er},'Jadwal & Gantt Chart'!$I$8:$I${last_er},\"CRITICAL\")", f_num)

    wb.close()
    xlsx_buf.seek(0)
    return xlsx_buf.read()
