"""
Excel & High-Res Chart Generator for Modul 17: Image-to-Excel Chart Studio
Supports:
1. Waterfall Dual Y-Axis (Resources & Reserves) -> 2-tab Executive .xlsx (Dashboard Dinamis + Grafik Identik)
2. General Charts (Column, Stacked Column, Bar, Line, Pie, Table) -> Dynamic .xlsx with Native Excel Chart
"""

import io
import re
import zipfile
from typing import Dict, Any, Tuple
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as patches
import xlsxwriter


def _fmt_id(val: float) -> str:
    """Format number with Indonesian dot thousand separator."""
    return f"{int(round(val)):,}".replace(",", ".")


def render_waterfall_png_bytes(meta: Dict[str, Any], df_res: pd.DataFrame, df_rsv: pd.DataFrame) -> bytes:
    """Render a 300-DPI 16:9 Waterfall Dual Y-Axis image dynamically from the edited DataFrames."""
    title = meta.get("title", "WATERFALL DIAGRAM — RESOURCES & RESERVES")
    subtitle = meta.get("subtitle", "Rekonsiliasi Sumberdaya & Cadangan per Kelas")
    unit = meta.get("unit", "Kg")
    y1_label = meta.get("y1_label", f"RESOURCES ({unit})")
    y2_label = meta.get("y2_label", f"RESERVES ({unit})")
    y1_max = float(meta.get("y1_max", 36000) or 36000)
    y1_step = float(meta.get("y1_step", 6000) or 6000)
    y2_max = float(meta.get("y2_max", 12000) or 12000)
    y2_step = float(meta.get("y2_step", 2000) or 2000)
    footnote = meta.get(
        "footnote",
        "Catatan: Mengikuti kaidah JORC/KCMI, Reserves (Proven & Probable) bersifat inclusive terhadap Resources (Measured & Indicated)."
    )

    start_lbl = meta.get("start_label", "Awal 2025")
    end_lbl = meta.get("end_label", "Akhir 2026")
    add_res_lbl = meta.get("addition_res_label", "Eksplorasi 2026")
    add_rsv_lbl = meta.get("addition_rsv_label", "Factorial Reserve")
    ded_lbl = meta.get("deduction_label", "Produksi 2026")

    # Compute totals
    res_awal = df_res["awal"].sum()
    res_add = df_res["penambah"].sum()
    res_ded = df_res["pengurang"].sum()  # negative
    res_akhir = res_awal + res_add + res_ded
    res_net = res_akhir - res_awal
    res_pct = (res_net / res_awal * 100) if res_awal else 0.0

    rsv_awal = df_rsv["awal"].sum()
    rsv_add = df_rsv["penambah"].sum()
    rsv_ded = df_rsv["pengurang"].sum()  # negative
    rsv_akhir = rsv_awal + rsv_add + rsv_ded
    rsv_net = rsv_akhir - rsv_awal
    rsv_pct = (rsv_net / rsv_awal * 100) if rsv_awal else 0.0

    fig = plt.figure(figsize=(16, 9), dpi=300, facecolor="#FFFFFF")
    ax_bg = fig.add_axes([0, 0, 1, 1], facecolor="#FFFFFF")
    ax_bg.set_xlim(0, 16)
    ax_bg.set_ylim(0, 9)
    ax_bg.axis("off")

    # Header
    ax_bg.add_patch(patches.Rectangle((0.35, 8.15), 0.08, 0.55, facecolor="#0B3C6D", edgecolor="none"))
    ax_bg.text(0.55, 8.53, title, fontsize=15, fontweight="bold", color="#0B3C6D", va="center")
    ax_bg.text(0.55, 8.23, subtitle, fontsize=9.0, color="#4A5568", va="center")

    # KPI Cards
    c1 = patches.FancyBboxPatch((10.55, 8.05), 2.55, 0.72, boxstyle="round,pad=0.04,rounding_size=0.08",
                                facecolor="#F8FAFC", edgecolor="#0B3C6D", linewidth=1.2)
    ax_bg.add_patch(c1)
    ax_bg.text(10.68, 8.60, "TOTAL RESOURCES", fontsize=7.2, fontweight="bold", color="#0B3C6D", va="center")
    ax_bg.text(10.68, 8.37, f"{_fmt_id(res_akhir)} {unit}", fontsize=12.0, fontweight="bold", color="#0B3C6D", va="center")
    sign_r = "+" if res_net >= 0 else ""
    ax_bg.text(10.68, 8.14, f"Net {sign_r}{_fmt_id(res_net)} ({sign_r}{res_pct:.0f}%)",
               fontsize=8.0, fontweight="bold", color="#1E8449" if res_net >= 0 else "#D9531E", va="center")

    c2 = patches.FancyBboxPatch((13.30, 8.05), 2.35, 0.72, boxstyle="round,pad=0.04,rounding_size=0.08",
                                facecolor="#F8FAFC", edgecolor="#0E7C6B", linewidth=1.2)
    ax_bg.add_patch(c2)
    ax_bg.text(13.43, 8.60, "TOTAL RESERVES", fontsize=7.2, fontweight="bold", color="#0E7C6B", va="center")
    ax_bg.text(13.43, 8.37, f"{_fmt_id(rsv_akhir)} {unit}", fontsize=12.0, fontweight="bold", color="#0E7C6B", va="center")
    sign_v = "+" if rsv_net >= 0 else ""
    ax_bg.text(13.43, 8.14, f"Net {sign_v}{_fmt_id(rsv_net)} ({sign_v}{rsv_pct:.0f}%)",
               fontsize=8.0, fontweight="bold", color="#1E8449" if rsv_net >= 0 else "#D9531E", va="center")

    # Legend Strip
    leg_box = patches.FancyBboxPatch((0.35, 7.56), 15.30, 0.34, boxstyle="round,pad=0.02,rounding_size=0.06",
                                     facecolor="#F4F7FA", edgecolor="#D9E2EC", linewidth=0.8)
    ax_bg.add_patch(leg_box)

    lx = 0.50
    ax_bg.text(lx, 7.73, "RESOURCES:", fontsize=7.6, fontweight="bold", color="#4A5568", va="center")
    lx += 1.05
    for _, row in df_res.iterrows():
        col = row.get("color", "#2E7D32")
        ax_bg.add_patch(patches.Rectangle((lx, 7.67), 0.13, 0.13, facecolor=col, edgecolor="none"))
        ax_bg.text(lx + 0.18, 7.73, str(row["kelas"]), fontsize=7.8, fontweight="bold", color="#1A202C", va="center")
        lx += 1.15

    ax_bg.text(lx, 7.73, "RESERVES:", fontsize=7.6, fontweight="bold", color="#4A5568", va="center")
    lx += 0.95
    for _, row in df_rsv.iterrows():
        col = row.get("color", "#0E7C6B")
        ax_bg.add_patch(patches.Rectangle((lx, 7.67), 0.13, 0.13, facecolor=col, edgecolor="none"))
        ax_bg.text(lx + 0.18, 7.73, str(row["kelas"]), fontsize=7.8, fontweight="bold", color="#1A202C", va="center")
        lx += 1.05

    ax_bg.text(lx, 7.73, "PERUBAHAN:", fontsize=7.6, fontweight="bold", color="#4A5568", va="center")
    lx += 1.05
    for col, lbl in [("#0077B6", f"+{_fmt_id(res_add)}"), ("#00A8B5", f"+{_fmt_id(rsv_add)}"), ("#F37021", f"{_fmt_id(res_ded)}")]:
        ax_bg.add_patch(patches.Rectangle((lx, 7.67), 0.13, 0.13, facecolor=col, edgecolor="none"))
        ax_bg.text(lx + 0.18, 7.73, lbl, fontsize=7.8, fontweight="bold", color="#1A202C", va="center")
        lx += 1.10

    # Dual-Axis Plot Area
    ax1 = fig.add_axes([0.075, 0.275, 0.835, 0.535], facecolor="#FFFFFF")
    ax2 = ax1.twinx()

    ax1.set_xlim(-0.65, 4.75)
    ax1.set_ylim(0, y1_max)
    ax2.set_ylim(0, y2_max)

    y1_ticks = [i * y1_step for i in range(int(y1_max // y1_step) + 1)]
    y2_ticks = [i * y2_step for i in range(int(y2_max // y2_step) + 1)]
    ax1.set_yticks(y1_ticks)
    ax1.set_yticklabels([_fmt_id(v) for v in y1_ticks], fontsize=8.5, fontweight="bold", color="#2D3748")
    ax2.set_yticks(y2_ticks)
    ax2.set_yticklabels([_fmt_id(v) for v in y2_ticks], fontsize=8.5, fontweight="bold", color="#0E7C6B")

    ax1.yaxis.grid(True, linestyle="-", linewidth=0.6, color="#E2E8F0", zorder=0)
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax2.spines["left"].set_visible(False)
    ax2.spines["bottom"].set_visible(False)
    ax1.spines["left"].set_color("#4A5568")
    ax1.spines["bottom"].set_color("#4A5568")
    ax2.spines["right"].set_color("#0E7C6B")

    ax1.set_ylabel(y1_label, fontsize=9.5, fontweight="bold", color="#1A202C", labelpad=10)
    ax2.set_ylabel(y2_label, fontsize=9.5, fontweight="bold", color="#0E7C6B", labelpad=10)
    ax1.set_xticks([0, 1, 2, 3, 4])
    ax1.set_xticklabels(["", "", "", "", ""])
    ax1.tick_params(axis="x", length=0)

    x_labels = [
        (0.0, start_lbl, "Resources & Reserves"),
        (1.0, add_res_lbl, "Penambah Resources"),
        (2.0, add_rsv_lbl, "Penambah Reserves"),
        (3.0, ded_lbl, "Pengurang Res & Rsv"),
        (4.0, end_lbl, "Resources & Reserves"),
    ]
    for xpos, main_lbl, sub_lbl in x_labels:
        ax1.text(xpos, -y1_max * 0.033, main_lbl, ha="center", va="top", fontsize=9.5, fontweight="bold", color="#1A202C")
        ax1.text(xpos, -y1_max * 0.072, sub_lbl, ha="center", va="top", fontsize=7.8, color="#4A5568")

    w_pair, offset, w_single = 0.34, 0.19, 0.36

    # Awal Resources stack
    bot = 0.0
    for _, row in df_res.iterrows():
        val = float(row["awal"])
        col = row.get("color", "#2E7D32")
        ax1.bar(-offset, val, width=w_pair, bottom=bot, color=col, edgecolor="white", linewidth=0.8, zorder=3)
        if val > y1_max * 0.03:
            txt_col = "#1A202C" if col.upper() in ("#F4B41A", "#FACC15", "#EAB308") else "white"
            ax1.text(-offset, bot + val / 2, f"{row['kelas'][:3]}: {_fmt_id(val)}", ha="center", va="center",
                     fontsize=7.8, fontweight="bold", color=txt_col, zorder=4)
        bot += val
    ax1.text(-offset, res_awal + y1_max * 0.015, f"Resources\n{_fmt_id(res_awal)}", ha="center", va="bottom",
             fontsize=8.5, fontweight="bold", color="#1A202C", zorder=4)

    # Awal Reserves stack
    bot = 0.0
    for idx_r, row in df_rsv.iterrows():
        val = float(row["awal"])
        col = row.get("color", "#0E7C6B")
        ax2.bar(offset, val, width=w_pair, bottom=bot, color=col, edgecolor="white", linewidth=0.8, zorder=3)
        if val > y2_max * 0.06:
            ax2.text(offset, bot + val / 2, f"{row['kelas'][:3]}: {_fmt_id(val)}", ha="center", va="center",
                     fontsize=7.8, fontweight="bold", color="white", zorder=4)
        elif val > 0:
            ax2.annotate(f"{row['kelas']}: {_fmt_id(val)}", xy=(offset + w_pair / 2, bot + val / 2),
                         xytext=(offset + 0.30, bot + val / 2), ha="left", va="center",
                         fontsize=7.3, fontweight="bold", color=col,
                         bbox=dict(boxstyle="round,pad=0.22", facecolor="#EBF4FF", edgecolor=col, linewidth=0.8),
                         arrowprops=dict(arrowstyle="-", color=col, lw=0.8), zorder=5)
        bot += val
    ax2.text(offset, rsv_awal + y2_max * 0.015, f"Reserves\n{_fmt_id(rsv_awal)}", ha="center", va="bottom",
             fontsize=8.5, fontweight="bold", color="#0E7C6B", zorder=4)

    # Additions & Deductions
    ax1.bar(1.0, res_add, width=w_single, bottom=res_awal, color="#0077B6", edgecolor="white", linewidth=0.8, zorder=3)
    ax1.text(1.0, res_awal + res_add + y1_max * 0.012, f"+{_fmt_id(res_add)}", ha="center", va="bottom",
             fontsize=8.5, fontweight="bold", color="#0077B6", zorder=4)

    ax2.bar(2.0, rsv_add, width=w_single, bottom=rsv_awal, color="#00A8B5", edgecolor="white", linewidth=0.8, zorder=3)
    ax2.text(2.0, rsv_awal + rsv_add + y2_max * 0.012, f"+{_fmt_id(rsv_add)}", ha="center", va="bottom",
             fontsize=8.5, fontweight="bold", color="#00A8B5", zorder=4)

    res_ded_abs = abs(res_ded)
    rsv_ded_abs = abs(rsv_ded)
    ax1.bar(3.0, res_ded_abs, width=w_single, bottom=res_akhir, color="#F37021", edgecolor="white", linewidth=0.8, zorder=3)
    ax1.text(3.0, res_akhir + res_ded_abs + y1_max * 0.012, f"{_fmt_id(res_ded)}", ha="center", va="bottom",
             fontsize=8.5, fontweight="bold", color="#D9531E", zorder=4)

    ax2.bar(3.0, rsv_ded_abs, width=w_single, bottom=rsv_akhir, color="#F37021", edgecolor="white", linewidth=0.8, zorder=3)
    ax2.text(3.0, rsv_akhir + rsv_ded_abs + y2_max * 0.012, f"{_fmt_id(rsv_ded)}", ha="center", va="bottom",
             fontsize=8.5, fontweight="bold", color="#D9531E", zorder=4)

    # Akhir Resources stack
    bot = 0.0
    for _, row in df_res.iterrows():
        val = float(row["awal"]) + float(row["penambah"]) + float(row["pengurang"])
        col = row.get("color", "#2E7D32")
        ax1.bar(4 - offset, val, width=w_pair, bottom=bot, color=col, edgecolor="white", linewidth=0.8, zorder=3)
        if val > y1_max * 0.03:
            txt_col = "#1A202C" if col.upper() in ("#F4B41A", "#FACC15", "#EAB308") else "white"
            ax1.text(4 - offset, bot + val / 2, f"{row['kelas'][:3]}: {_fmt_id(val)}", ha="center", va="center",
                     fontsize=7.8, fontweight="bold", color=txt_col, zorder=4)
        bot += val
    ax1.text(4 - offset, res_akhir + y1_max * 0.015, f"Resources\n{_fmt_id(res_akhir)}", ha="center", va="bottom",
             fontsize=8.5, fontweight="bold", color="#1A202C", zorder=4)

    # Akhir Reserves stack
    bot = 0.0
    for _, row in df_rsv.iterrows():
        val = float(row["awal"]) + float(row["penambah"]) + float(row["pengurang"])
        col = row.get("color", "#0E7C6B")
        ax2.bar(4 + offset, val, width=w_pair, bottom=bot, color=col, edgecolor="white", linewidth=0.8, zorder=3)
        if val > y2_max * 0.06:
            ax2.text(4 + offset, bot + val / 2, f"{row['kelas'][:3]}: {_fmt_id(val)}", ha="center", va="center",
                     fontsize=7.8, fontweight="bold", color="white", zorder=4)
        elif val > 0:
            ax2.annotate(f"{row['kelas']}: {_fmt_id(val)}", xy=(4 + offset + w_pair / 2, bot + val / 2),
                         xytext=(4 + offset + 0.25, bot + val / 2), ha="left", va="center",
                         fontsize=7.3, fontweight="bold", color=col,
                         bbox=dict(boxstyle="round,pad=0.22", facecolor="#EBF4FF", edgecolor=col, linewidth=0.8),
                         arrowprops=dict(arrowstyle="-", color=col, lw=0.8), zorder=5)
        bot += val
    ax2.text(4 + offset, rsv_akhir + y2_max * 0.015, f"Reserves\n{_fmt_id(rsv_akhir)}", ha="center", va="bottom",
             fontsize=8.5, fontweight="bold", color="#0E7C6B", zorder=4)

    # Dashed Connectors
    ax1.plot([-offset + w_pair / 2, 1.0 - w_single / 2], [res_awal, res_awal], linestyle="--", color="#0077B6", linewidth=1.1, zorder=2)
    ax1.plot([1.0 + w_single / 2, 3.0 - w_single / 2], [res_awal + res_add, res_awal + res_add], linestyle="--", color="#0077B6", linewidth=1.1, zorder=2)
    ax1.plot([3.0 + w_single / 2, 4 - offset - w_pair / 2], [res_akhir, res_akhir], linestyle="--", color="#F37021", linewidth=1.1, zorder=2)

    ax2.plot([offset + w_pair / 2, 2.0 - w_single / 2], [rsv_awal, rsv_awal], linestyle="--", color="#00A8B5", linewidth=1.1, zorder=2)
    ax2.plot([2.0 + w_single / 2, 3.0 - w_single / 2], [rsv_awal + rsv_add, rsv_awal + rsv_add], linestyle="--", color="#00A8B5", linewidth=1.1, zorder=2)
    ax2.plot([3.0 + w_single / 2, 4 + offset - w_pair / 2], [rsv_akhir, rsv_akhir], linestyle="--", color="#F37021", linewidth=1.1, zorder=2)

    # Bottom Reconciliation Cards
    for bx, hdr_col, hdr_txt, df_tbl, tot_awal, tot_add, tot_ded, tot_akhir, pct in [
        (0.35, "#0B3C6D", "REKONSILIASI RESOURCES PER KELAS", df_res, res_awal, res_add, res_ded, res_akhir, res_pct),
        (8.15, "#0E7C6B", "REKONSILIASI RESERVES PER KELAS", df_rsv, rsv_awal, rsv_add, rsv_ded, rsv_akhir, rsv_pct),
    ]:
        ax_bg.add_patch(patches.FancyBboxPatch((bx, 0.36), 7.50, 1.48, boxstyle="round,pad=0.02,rounding_size=0.08",
                                               facecolor="#F8FAFC", edgecolor="#CBD5E0", linewidth=0.9))
        ax_bg.add_patch(patches.FancyBboxPatch((bx, 1.54), 7.50, 0.30, boxstyle="round,pad=0.02,rounding_size=0.08",
                                               facecolor=hdr_col, edgecolor=hdr_col, linewidth=0.5))
        ax_bg.text(bx + 0.15, 1.69, hdr_txt, fontsize=8.3, fontweight="bold", color="white", va="center")
        cols = [bx + 0.20, bx + 1.60, bx + 2.95, bx + 4.75, bx + 6.10]
        for cx, h in zip(cols, ["Kelas", "Awal", "Perubahan", "Akhir", "Net"]):
            ax_bg.text(cx, 1.38, h, fontsize=7.6, fontweight="bold", color="#4A5568", va="center")
        ry = 1.16
        for _, row in df_tbl.iterrows():
            awal = float(row["awal"])
            add_v = float(row["penambah"])
            ded_v = float(row["pengurang"])
            akhir = awal + add_v + ded_v
            net = akhir - awal
            ax_bg.add_patch(patches.Rectangle((cols[0], ry - 0.045), 0.10, 0.09, facecolor=row.get("color", "#0B3C6D"), edgecolor="none"))
            ax_bg.text(cols[0] + 0.15, ry, str(row["kelas"]), fontsize=7.8, fontweight="bold", color="#1A202C", va="center")
            ax_bg.text(cols[1], ry, _fmt_id(awal), fontsize=7.8, color="#2D3748", va="center")
            ax_bg.text(cols[2], ry, f"+{_fmt_id(add_v)} / {_fmt_id(ded_v)}", fontsize=7.5, color="#2D3748", va="center")
            ax_bg.text(cols[3], ry, _fmt_id(akhir), fontsize=7.8, fontweight="bold", color="#1A202C", va="center")
            nc = "#1E8449" if net > 0 else ("#D9531E" if net < 0 else "#4A5568")
            ax_bg.text(cols[4], ry, f"{'+' if net > 0 else ''}{_fmt_id(net)}", fontsize=7.8, fontweight="bold", color=nc, va="center")
            ry -= 0.21
        ax_bg.plot([bx + 0.15, bx + 7.35], [0.62, 0.62], color="#CBD5E0", linewidth=0.7)
        ax_bg.text(bx + 0.20, 0.47,
                   f"Total: {_fmt_id(tot_awal)} + {_fmt_id(tot_add)} − {_fmt_id(abs(tot_ded))} = {_fmt_id(tot_akhir)} {unit} ({'+' if pct >= 0 else ''}{pct:.0f}%)",
                   fontsize=7.8, fontweight="bold", color=hdr_col, va="center")

    ax_bg.text(0.35, 0.14, footnote, fontsize=7.3, style="italic", color="#718096", va="center")

    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=300, facecolor="#FFFFFF")
    plt.close(fig)
    buf.seek(0)
    return buf.read()


def generate_waterfall_xlsx_bytes(meta: Dict[str, Any], df_res: pd.DataFrame, df_rsv: pd.DataFrame) -> Tuple[bytes, bytes]:
    """Generate 2-tab executive Waterfall Dual Y-Axis .xlsx in memory + PNG bytes."""
    png_bytes = render_waterfall_png_bytes(meta, df_res, df_rsv)
    xlsx_buf = io.BytesIO()

    title = meta.get("title", "WATERFALL DIAGRAM — RESOURCES & RESERVES")
    subtitle = meta.get("subtitle", "Rekonsiliasi Sumberdaya & Cadangan per Kelas")
    unit = meta.get("unit", "Kg")
    y1_label = meta.get("y1_label", f"RESOURCES ({unit})")
    y2_label = meta.get("y2_label", f"RESERVES ({unit})")
    y1_max = float(meta.get("y1_max", 36000) or 36000)
    y1_step = float(meta.get("y1_step", 6000) or 6000)
    y2_max = float(meta.get("y2_max", 12000) or 12000)
    y2_step = float(meta.get("y2_step", 2000) or 2000)
    scale_ratio = y1_max / y2_max if y2_max else 3.0
    footnote = meta.get("footnote", "Catatan: Reserves bersifat inclusive terhadap Resources (JORC/KCMI).")

    start_lbl = meta.get("start_label", "Awal 2025")
    end_lbl = meta.get("end_label", "Akhir 2026")
    add_res_lbl = meta.get("addition_res_label", "Eksplorasi 2026")
    add_rsv_lbl = meta.get("addition_rsv_label", "Factorial Reserve")
    ded_lbl = meta.get("deduction_label", "Produksi 2026")

    wb = xlsxwriter.Workbook(xlsx_buf, {"in_memory": True})
    ws = wb.add_worksheet("Dashboard Dinamis")
    ws.hide_gridlines(2)
    ws.set_landscape()
    ws.fit_to_pages(1, 1)

    col_widths = {"A": 16, "B": 11, "C": 13, "D": 13, "E": 11, "F": 13, "G": 3, "H": 15, "I": 11, "J": 13, "K": 13, "L": 11, "M": 13}
    for col_l, w in col_widths.items():
        ws.set_column(f"{col_l}:{col_l}", w)

    f_title = wb.add_format({"bold": True, "font_size": 15, "font_color": "#0B3C6D", "valign": "vcenter"})
    f_sub = wb.add_format({"font_size": 9.5, "font_color": "#4A5568", "valign": "vcenter"})
    f_kpi1_lbl = wb.add_format({"bold": True, "font_size": 8.5, "font_color": "#0B3C6D", "bg_color": "#F8FAFC", "top": 2, "left": 2, "right": 2, "top_color": "#0B3C6D", "left_color": "#0B3C6D", "right_color": "#0B3C6D", "valign": "vcenter"})
    f_kpi1_val = wb.add_format({"bold": True, "font_size": 14, "font_color": "#0B3C6D", "bg_color": "#F8FAFC", "left": 2, "right": 2, "left_color": "#0B3C6D", "right_color": "#0B3C6D", "valign": "vcenter"})
    f_kpi1_net = wb.add_format({"bold": True, "font_size": 9, "font_color": "#1E8449", "bg_color": "#F8FAFC", "bottom": 2, "left": 2, "right": 2, "bottom_color": "#0B3C6D", "left_color": "#0B3C6D", "right_color": "#0B3C6D", "valign": "vcenter"})
    f_kpi2_lbl = wb.add_format({"bold": True, "font_size": 8.5, "font_color": "#0E7C6B", "bg_color": "#F8FAFC", "top": 2, "left": 2, "right": 2, "top_color": "#0E7C6B", "left_color": "#0E7C6B", "right_color": "#0E7C6B", "valign": "vcenter"})
    f_kpi2_val = wb.add_format({"bold": True, "font_size": 14, "font_color": "#0E7C6B", "bg_color": "#F8FAFC", "left": 2, "right": 2, "left_color": "#0E7C6B", "right_color": "#0E7C6B", "valign": "vcenter"})
    f_kpi2_net = wb.add_format({"bold": True, "font_size": 9, "font_color": "#1E8449", "bg_color": "#F8FAFC", "bottom": 2, "left": 2, "right": 2, "bottom_color": "#0E7C6B", "left_color": "#0E7C6B", "right_color": "#0E7C6B", "valign": "vcenter"})

    f_hdr_navy = wb.add_format({"bold": True, "font_size": 9.5, "font_color": "#FFFFFF", "bg_color": "#0B3C6D", "border": 1, "border_color": "#0B3C6D", "align": "left", "valign": "vcenter"})
    f_hdr_teal = wb.add_format({"bold": True, "font_size": 9.5, "font_color": "#FFFFFF", "bg_color": "#0E7C6B", "border": 1, "border_color": "#0E7C6B", "align": "left", "valign": "vcenter"})
    f_col_hdr = wb.add_format({"bold": True, "font_size": 8.5, "font_color": "#4A5568", "bg_color": "#F8FAFC", "bottom": 1, "border_color": "#CBD5E0", "align": "center", "valign": "vcenter"})
    f_col_hdr_l = wb.add_format({"bold": True, "font_size": 8.5, "font_color": "#4A5568", "bg_color": "#F8FAFC", "bottom": 1, "border_color": "#CBD5E0", "align": "left", "valign": "vcenter"})
    f_lbl = wb.add_format({"bold": True, "font_size": 9, "font_color": "#1A202C", "bg_color": "#F8FAFC", "bottom": 1, "border_color": "#E2E8F0", "valign": "vcenter"})
    f_num = wb.add_format({"num_format": "#,##0", "font_size": 9, "bg_color": "#F8FAFC", "bottom": 1, "border_color": "#E2E8F0", "align": "right", "valign": "vcenter"})
    f_num_b = wb.add_format({"num_format": "#,##0", "font_size": 9, "bold": True, "bg_color": "#F8FAFC", "bottom": 1, "border_color": "#E2E8F0", "align": "right", "valign": "vcenter"})
    f_net = wb.add_format({"num_format": f'+#,##0" {unit}";-#,##0" {unit}";0" {unit}"', "font_size": 9, "bold": True, "font_color": "#1A202C", "bg_color": "#F8FAFC", "bottom": 1, "border_color": "#E2E8F0", "align": "right", "valign": "vcenter"})
    f_sum_navy = wb.add_format({"bold": True, "font_size": 9, "font_color": "#0B3C6D", "bg_color": "#EDF2F7", "top": 1, "bottom": 1, "border_color": "#CBD5E0", "valign": "vcenter"})
    f_sum_teal = wb.add_format({"bold": True, "font_size": 9, "font_color": "#0E7C6B", "bg_color": "#EDF2F7", "top": 1, "bottom": 1, "border_color": "#CBD5E0", "valign": "vcenter"})
    f_note = wb.add_format({"italic": True, "font_size": 8.5, "font_color": "#718096", "valign": "vcenter"})

    f_hlp_hdr = wb.add_format({"bold": True, "font_size": 8.5, "font_color": "#FFFFFF", "bg_color": "#4A5568", "border": 1, "align": "center"})
    f_hlp_lbl = wb.add_format({"bold": True, "font_size": 8.5, "bg_color": "#F8FAFC", "border": 1})
    f_hlp_num = wb.add_format({"num_format": '#,##0;-#,##0;""', "font_size": 8.5, "border": 1})
    f_hlp_dec = wb.add_format({"num_format": "0.000", "font_size": 8.5, "border": 1})

    # Header
    ws.set_row(0, 20)
    ws.set_row(1, 22)
    ws.set_row(2, 18)
    ws.merge_range("A1:G1", title, f_title)
    ws.merge_range("A2:G2", subtitle, f_sub)

    n_res = len(df_res)
    n_rsv = len(df_rsv)
    res_start_row = 32  # 0-idx (Excel row 33)
    res_tot_row = res_start_row + n_res  # 0-idx
    res_tot_er = res_tot_row + 1
    rsv_start_row = 32
    rsv_tot_row = rsv_start_row + n_rsv
    rsv_tot_er = rsv_tot_row + 1
    sum_row_idx = max(res_tot_row, rsv_tot_row) + 1
    sum_er = sum_row_idx + 1

    # KPI Cards
    ws.merge_range("H1:J1", f"TOTAL RESOURCES ({start_lbl} → {end_lbl})", f_kpi1_lbl)
    ws.merge_range("H2:J2", f'=TEXT(E{res_tot_er},"#,##0")&" {unit}"', f_kpi1_val)
    ws.merge_range("H3:J3", f'="Net "&TEXT(F{res_tot_er},"+#,##0;-#,##0;0")&" {unit} ("&TEXT((E{res_tot_er}-B{res_tot_er})/B{res_tot_er},"+0%;-0%;0%")&")"', f_kpi1_net)

    ws.merge_range("K1:M1", f"TOTAL RESERVES ({start_lbl} → {end_lbl})", f_kpi2_lbl)
    ws.merge_range("K2:M2", f'=TEXT(L{rsv_tot_er},"#,##0")&" {unit}"', f_kpi2_val)
    ws.merge_range("K3:M3", f'="Net "&TEXT(M{rsv_tot_er},"+#,##0;-#,##0;0")&" {unit} ("&TEXT((L{rsv_tot_er}-I{rsv_tot_er})/I{rsv_tot_er},"+0%;-0%;0%")&")"', f_kpi2_net)

    # Bottom Reconciliation Tables
    ws.merge_range("A31:F31", f"  REKONSILIASI RESOURCES PER KELAS ({unit})", f_hdr_navy)
    for ci, htxt in enumerate(["Kelas", start_lbl, "Penambah", "Pengurang", end_lbl, "Net Perubahan"]):
        ws.write(31, ci, htxt, f_col_hdr_l if ci == 0 else f_col_hdr)

    for idx_r, row in df_res.reset_index(drop=True).iterrows():
        r = res_start_row + idx_r
        er = r + 1
        ws.write(r, 0, f"● {row['kelas']}", f_lbl)
        ws.write(r, 1, float(row["awal"]), f_num)
        ws.write(r, 2, float(row["penambah"]), f_num)
        ws.write(r, 3, float(row["pengurang"]), f_num)
        ws.write_formula(r, 4, f"=B{er}+C{er}+D{er}", f_num_b)
        ws.write_formula(r, 5, f"=E{er}-B{er}", f_net)

    ws.write(res_tot_row, 0, "Total Resources", f_sum_navy)
    for ci, cl in enumerate(["B", "C", "D", "E", "F"], start=1):
        ws.write_formula(res_tot_row, ci, f"=SUM({cl}{res_start_row + 1}:{cl}{res_tot_row})", f_sum_navy)

    ws.merge_range(
        f"A{sum_er}:F{sum_er}",
        f'="Total Resources: "&TEXT(B{res_tot_er},"#,##0")&" + "&TEXT(C{res_tot_er},"#,##0")&" − "&TEXT(ABS(D{res_tot_er}),"#,##0")&" = "&TEXT(E{res_tot_er},"#,##0")&" {unit} ("&TEXT((E{res_tot_er}-B{res_tot_er})/B{res_tot_er},"+0%;-0%")&")"',
        f_sum_navy,
    )

    ws.merge_range("H31:M31", f"  REKONSILIASI RESERVES PER KELAS ({unit})", f_hdr_teal)
    for ci, htxt in enumerate(["Kelas", start_lbl, "Penambah", "Pengurang", end_lbl, "Net Perubahan"], start=7):
        ws.write(31, ci, htxt, f_col_hdr_l if ci == 7 else f_col_hdr)

    for idx_r, row in df_rsv.reset_index(drop=True).iterrows():
        r = rsv_start_row + idx_r
        er = r + 1
        ws.write(r, 7, f"● {row['kelas']}", f_lbl)
        ws.write(r, 8, float(row["awal"]), f_num)
        ws.write(r, 9, float(row["penambah"]), f_num)
        ws.write(r, 10, float(row["pengurang"]), f_num)
        ws.write_formula(r, 11, f"=I{er}+J{er}+K{er}", f_num_b)
        ws.write_formula(r, 12, f"=L{er}-I{er}", f_net)

    ws.write(rsv_tot_row, 7, "Total Reserves", f_sum_teal)
    for ci, cl in enumerate(["I", "J", "K", "L", "M"], start=8):
        ws.write_formula(rsv_tot_row, ci, f"=SUM({cl}{rsv_start_row + 1}:{cl}{rsv_tot_row})", f_sum_teal)

    ws.merge_range(
        f"H{sum_er}:M{sum_er}",
        f'="Total Reserves: "&TEXT(I{rsv_tot_er},"#,##0")&" + "&TEXT(J{rsv_tot_er},"#,##0")&" − "&TEXT(ABS(K{rsv_tot_er}),"#,##0")&" = "&TEXT(L{rsv_tot_er},"#,##0")&" {unit} ("&TEXT((L{rsv_tot_er}-I{rsv_tot_er})/I{rsv_tot_er},"+0%;-0%")&")"',
        f_sum_teal,
    )

    ws.merge_range(f"A{sum_er + 1}:M{sum_er + 1}", footnote, f_note)

    # Helper Table starting 3 rows below footnote
    hlp_hdr_row = sum_er + 3
    ws.write(hlp_hdr_row, 0, "TABEL BANTU GRAFIK (OTOMATIS)", f_hlp_hdr)
    cats = [f"{start_lbl} (Res)", f"{start_lbl} (Rsv)", add_res_lbl, add_rsv_lbl, ded_lbl, f"{end_lbl} (Res)", f"{end_lbl} (Rsv)"]
    for i, cat in enumerate(cats, start=1):
        ws.write(hlp_hdr_row, i, cat, f_hlp_hdr)

    # Build series list dynamically
    # Res: Base_Res, <res classes>, Add_Res (+), Ded_Res (-)
    # Rsv: Base_Rsv, <rsv classes>, Add_Rsv (+), Ded_Rsv (-)
    res_series_start = hlp_hdr_row + 1
    ws.write(res_series_start, 0, "Base_Res", f_hlp_lbl)
    for c in range(1, 8):
        ws.write(res_series_start, c, 0, f_hlp_num)
    ws.write_formula(res_series_start, 3, f"=B{res_tot_er}", f_hlp_num)
    ws.write_formula(res_series_start, 5, f"=E{res_tot_er}", f_hlp_num)

    for idx_r, row in df_res.reset_index(drop=True).iterrows():
        rr = res_series_start + 1 + idx_r
        src_er = res_start_row + idx_r + 1
        ws.write(rr, 0, str(row["kelas"]), f_hlp_lbl)
        for c in range(1, 8):
            ws.write(rr, c, 0, f_hlp_num)
        ws.write_formula(rr, 1, f"=B{src_er}", f_hlp_num)
        ws.write_formula(rr, 6, f"=E{src_er}", f_hlp_num)

    add_res_row = res_series_start + 1 + n_res
    ws.write(add_res_row, 0, f"{add_res_lbl} (+)", f_hlp_lbl)
    for c in range(1, 8):
        ws.write(add_res_row, c, 0, f_hlp_num)
    ws.write_formula(add_res_row, 3, f"=C{res_tot_er}", f_hlp_num)

    ded_res_row = add_res_row + 1
    ws.write(ded_res_row, 0, f"{ded_lbl}_Res (-)", f_hlp_lbl)
    for c in range(1, 8):
        ws.write(ded_res_row, c, 0, f_hlp_num)
    ws.write_formula(ded_res_row, 5, f"=-D{res_tot_er}", f_hlp_num)

    rsv_series_start = ded_res_row + 1
    ws.write(rsv_series_start, 0, "Base_Rsv", f_hlp_lbl)
    for c in range(1, 8):
        ws.write(rsv_series_start, c, 0, f_hlp_num)
    ws.write_formula(rsv_series_start, 4, f"=I{rsv_tot_er}", f_hlp_num)
    ws.write_formula(rsv_series_start, 5, f"=L{rsv_tot_er}", f_hlp_num)

    for idx_r, row in df_rsv.reset_index(drop=True).iterrows():
        rr = rsv_series_start + 1 + idx_r
        src_er = rsv_start_row + idx_r + 1
        ws.write(rr, 0, str(row["kelas"]), f_hlp_lbl)
        for c in range(1, 8):
            ws.write(rr, c, 0, f_hlp_num)
        ws.write_formula(rr, 2, f"=I{src_er}", f_hlp_num)
        ws.write_formula(rr, 7, f"=L{src_er}", f_hlp_num)

    add_rsv_row = rsv_series_start + 1 + n_rsv
    ws.write(add_rsv_row, 0, f"{add_rsv_lbl} (+)", f_hlp_lbl)
    for c in range(1, 8):
        ws.write(add_rsv_row, c, 0, f_hlp_num)
    ws.write_formula(add_rsv_row, 4, f"=J{rsv_tot_er}", f_hlp_num)

    ded_rsv_row = add_rsv_row + 1
    ws.write(ded_rsv_row, 0, f"{ded_lbl}_Rsv (-)", f_hlp_lbl)
    for c in range(1, 8):
        ws.write(ded_rsv_row, c, 0, f_hlp_num)
    ws.write_formula(ded_rsv_row, 5, f"=-K{rsv_tot_er}", f_hlp_num)

    # Chart
    chart_res = wb.add_chart({"type": "column", "subtype": "stacked"})
    # Base_Res
    chart_res.add_series({
        "name": ["Dashboard Dinamis", res_series_start, 0],
        "categories": ["Dashboard Dinamis", hlp_hdr_row, 1, hlp_hdr_row, 7],
        "values": ["Dashboard Dinamis", res_series_start, 1, res_series_start, 7],
        "gap": 80, "overlap": 100, "fill": {"none": True}, "border": {"none": True},
    })
    for idx_r, row in df_res.reset_index(drop=True).iterrows():
        rr = res_series_start + 1 + idx_r
        col_hex = str(row.get("color", "#2E7D32"))
        lcol = "#1A202C" if col_hex.upper() in ("#F4B41A", "#FACC15", "#EAB308") else "#FFFFFF"
        chart_res.add_series({
            "name": ["Dashboard Dinamis", rr, 0],
            "categories": ["Dashboard Dinamis", hlp_hdr_row, 1, hlp_hdr_row, 7],
            "values": ["Dashboard Dinamis", rr, 1, rr, 7],
            "gap": 80, "overlap": 100, "fill": {"color": col_hex}, "border": {"color": "#FFFFFF"},
            "data_labels": {"value": True, "num_format": '#,##0;-#,##0;""', "font": {"size": 8.5, "bold": True, "color": lcol}},
        })
    chart_res.add_series({
        "name": ["Dashboard Dinamis", add_res_row, 0],
        "categories": ["Dashboard Dinamis", hlp_hdr_row, 1, hlp_hdr_row, 7],
        "values": ["Dashboard Dinamis", add_res_row, 1, add_res_row, 7],
        "gap": 80, "overlap": 100, "fill": {"color": "#0077B6"}, "border": {"color": "#FFFFFF"},
        "data_labels": {"value": True, "num_format": '"+"#,##0;-#,##0;""', "font": {"size": 8.5, "bold": True, "color": "#FFFFFF"}},
    })
    chart_res.add_series({
        "name": ["Dashboard Dinamis", ded_res_row, 0],
        "categories": ["Dashboard Dinamis", hlp_hdr_row, 1, hlp_hdr_row, 7],
        "values": ["Dashboard Dinamis", ded_res_row, 1, ded_res_row, 7],
        "gap": 80, "overlap": 100, "fill": {"color": "#F37021"}, "border": {"color": "#FFFFFF"},
        "data_labels": {"value": True, "num_format": '"-"#,##0;-#,##0;""', "font": {"size": 8.5, "bold": True, "color": "#FFFFFF"}},
    })

    # Reserves on y2_axis
    rsv_base_idx = 1 + n_res + 2
    chart_res.add_series({
        "name": ["Dashboard Dinamis", rsv_series_start, 0],
        "categories": ["Dashboard Dinamis", hlp_hdr_row, 1, hlp_hdr_row, 7],
        "values": ["Dashboard Dinamis", rsv_series_start, 1, rsv_series_start, 7],
        "y2_axis": True, "gap": 80, "overlap": 100, "fill": {"none": True}, "border": {"none": True},
    })
    for idx_r, row in df_rsv.reset_index(drop=True).iterrows():
        rr = rsv_series_start + 1 + idx_r
        col_hex = str(row.get("color", "#0E7C6B"))
        chart_res.add_series({
            "name": ["Dashboard Dinamis", rr, 0],
            "categories": ["Dashboard Dinamis", hlp_hdr_row, 1, hlp_hdr_row, 7],
            "values": ["Dashboard Dinamis", rr, 1, rr, 7],
            "y2_axis": True, "gap": 80, "overlap": 100, "fill": {"color": col_hex}, "border": {"color": "#FFFFFF"},
            "data_labels": {"value": True, "num_format": '#,##0;-#,##0;""', "font": {"size": 8.5, "bold": True, "color": "#FFFFFF"}},
        })
    chart_res.add_series({
        "name": ["Dashboard Dinamis", add_rsv_row, 0],
        "categories": ["Dashboard Dinamis", hlp_hdr_row, 1, hlp_hdr_row, 7],
        "values": ["Dashboard Dinamis", add_rsv_row, 1, add_rsv_row, 7],
        "y2_axis": True, "gap": 80, "overlap": 100, "fill": {"color": "#00A8B5"}, "border": {"color": "#FFFFFF"},
        "data_labels": {"value": True, "num_format": '"+"#,##0;-#,##0;""', "font": {"size": 8.5, "bold": True, "color": "#FFFFFF"}},
    })
    chart_res.add_series({
        "name": ["Dashboard Dinamis", ded_rsv_row, 0],
        "categories": ["Dashboard Dinamis", hlp_hdr_row, 1, hlp_hdr_row, 7],
        "values": ["Dashboard Dinamis", ded_rsv_row, 1, ded_rsv_row, 7],
        "y2_axis": True, "gap": 80, "overlap": 100, "fill": {"color": "#F37021"}, "border": {"color": "#FFFFFF"},
        "data_labels": {"value": True, "num_format": '"-"#,##0;-#,##0;""', "font": {"size": 8.5, "bold": True, "color": "#FFFFFF"}},
    })

    # Dashed connector scatter series
    ws.write(hlp_hdr_row, 9, "GARIS PUTUS-PUTUS", f_hlp_hdr)
    ws.write(hlp_hdr_row, 10, "X", f_hlp_hdr)
    ws.write(hlp_hdr_row, 11, "Y", f_hlp_hdr)
    connectors = [
        ("Conn_Res_1", 1.278, 2.722, f"=B{res_tot_er}", "#0077B6"),
        ("Conn_Res_2", 3.278, 4.722, f"=B{res_tot_er}+C{res_tot_er}", "#0077B6"),
        ("Conn_Res_3", 5.278, 5.722, f"=E{res_tot_er}", "#F37021"),
        ("Conn_Rsv_1", 2.278, 3.722, f"=I{rsv_tot_er}*{scale_ratio}", "#00A8B5"),
        ("Conn_Rsv_2", 4.278, 4.722, f"=(I{rsv_tot_er}+J{rsv_tot_er})*{scale_ratio}", "#00A8B5"),
        ("Conn_Rsv_3", 5.278, 6.722, f"=L{rsv_tot_er}*{scale_ratio}", "#F37021"),
    ]
    ch_sc = wb.add_chart({"type": "scatter", "subtype": "straight"})
    total_bar_series = rsv_base_idx + 1 + n_rsv + 2
    delete_list = [0, rsv_base_idx]
    row_ptr = hlp_hdr_row + 1
    for idx_c, (cname, x1, x2, y_formula, col_hex) in enumerate(connectors):
        ws.write(row_ptr, 9, cname, f_hlp_lbl)
        ws.write(row_ptr, 10, x1, f_hlp_dec)
        ws.write_formula(row_ptr, 11, y_formula, f_hlp_num)
        ws.write(row_ptr + 1, 9, cname, f_hlp_lbl)
        ws.write(row_ptr + 1, 10, x2, f_hlp_dec)
        ws.write_formula(row_ptr + 1, 11, y_formula, f_hlp_num)
        ch_sc.add_series({
            "name": ["Dashboard Dinamis", row_ptr, 9],
            "categories": ["Dashboard Dinamis", row_ptr, 10, row_ptr + 1, 10],
            "values": ["Dashboard Dinamis", row_ptr, 11, row_ptr + 1, 11],
            "line": {"color": col_hex, "width": 1.5, "dash_type": "dash"},
            "marker": {"type": "none"},
        })
        delete_list.append(total_bar_series + idx_c)
        row_ptr += 2

    chart_res.combine(ch_sc)
    chart_res.set_y_axis({
        "name": y1_label, "name_font": {"size": 9.5, "bold": True, "color": "#1A202C"},
        "min": 0, "max": y1_max, "major_unit": y1_step, "num_format": "#,##0",
        "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}},
    })
    chart_res.set_y2_axis({
        "name": y2_label, "name_font": {"size": 9.5, "bold": True, "color": "#0E7C6B"},
        "min": 0, "max": y2_max, "major_unit": y2_step, "num_format": "#,##0",
    })
    chart_res.set_legend({"position": "top", "delete_series": delete_list, "font": {"size": 8.5, "bold": True}})
    chart_res.set_size({"width": 1150, "height": 485})
    ws.insert_chart("A5", chart_res)

    # Tab 2: Grafik Identik
    ws_img = wb.add_worksheet("Grafik Identik")
    ws_img.hide_gridlines(2)
    ws_img.set_landscape()
    ws_img.fit_to_pages(1, 1)
    ws_img.insert_image("A1", "waterfall.png", {"image_data": io.BytesIO(png_bytes), "x_scale": 0.25, "y_scale": 0.25})

    wb.close()

    # Post-process chart1.xml for secondary axis scale & overlap
    xlsx_buf.seek(0)
    with zipfile.ZipFile(xlsx_buf, "r") as zin:
        items = {name: zin.read(name) for name in zin.namelist()}

    cxml = items["xl/charts/chart1.xml"].decode("utf-8")
    cxml = re.sub(
        r'(<c:barChart>.*?)(<c:axId val="600\d0001"/><c:axId val="600\d0002"/>)(</c:barChart>)',
        r'\1<c:gapWidth val="80"/><c:overlap val="100"/>\2\3',
        cxml,
        flags=re.DOTALL,
    )
    cxml = re.sub(
        r'<c:valAx><c:axId val="(600\d0002)"/><c:scaling><c:orientation val="minMax"/></c:scaling>.*?</c:valAx>',
        lambda m: (
            f'<c:valAx><c:axId val="{m.group(1)}"/><c:scaling><c:orientation val="minMax"/><c:max val="{int(y2_max)}"/><c:min val="0"/></c:scaling>'
            '<c:axPos val="r"/>'
            '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="950" b="1"><a:solidFill><a:srgbClr val="0E7C6B"/></a:solidFill></a:defRPr></a:pPr>'
            f'<a:r><a:rPr lang="en-US" sz="950" b="1"><a:solidFill><a:srgbClr val="0E7C6B"/></a:solidFill></a:rPr><a:t>{y2_label}</a:t></a:r></a:p></c:rich></c:tx><c:layout/></c:title>'
            f'<c:numFmt formatCode="#,##0" sourceLinked="0"/><c:tickLblPos val="nextTo"/><c:crossAx val="{m.group(1)[:-1]}1"/><c:crosses val="max"/><c:crossBetween val="between"/><c:majorUnit val="{int(y2_step)}"/></c:valAx>'
        ),
        cxml,
        count=1,
    )
    items["xl/charts/chart1.xml"] = cxml.encode("utf-8")

    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in items.items():
            zout.writestr(name, content)
    out_buf.seek(0)
    return out_buf.read(), png_bytes


def generate_general_xlsx_bytes(meta: Dict[str, Any], df_gen: pd.DataFrame) -> bytes:
    """Generate a clean dynamic .xlsx with Native Excel Chart for general charts/tables."""
    xlsx_buf = io.BytesIO()
    wb = xlsxwriter.Workbook(xlsx_buf, {"in_memory": True})
    ws = wb.add_worksheet("Data & Grafik")
    ws.hide_gridlines(2)
    ws.set_landscape()
    ws.fit_to_pages(1, 1)

    title = meta.get("title", "CHART & DATA EXTRACTION")
    subtitle = meta.get("subtitle", "")
    chart_type = meta.get("chart_type", "column")
    y1_label = meta.get("y1_label", "Nilai")
    y2_label = meta.get("y2_label", "Nilai Sekunder")

    f_title = wb.add_format({"bold": True, "font_size": 14, "font_color": "#0B3C6D"})
    f_sub = wb.add_format({"font_size": 9.5, "font_color": "#4A5568"})
    f_hdr = wb.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": "#0B3C6D", "border": 1, "align": "center", "valign": "vcenter"})
    f_lbl = wb.add_format({"bold": True, "border": 1, "bg_color": "#F8FAFC", "valign": "vcenter"})
    f_num_int = wb.add_format({"num_format": "#,##0", "border": 1, "valign": "vcenter"})
    f_num_dec = wb.add_format({"num_format": "General", "border": 1, "valign": "vcenter"})
    f_tot_int = wb.add_format({"num_format": "#,##0", "border": 1, "bold": True, "bg_color": "#EDF2F7", "valign": "vcenter"})
    f_tot_dec = wb.add_format({"num_format": "General", "border": 1, "bold": True, "bg_color": "#EDF2F7", "valign": "vcenter"})

    ws.write("A1", title, f_title)
    ws.write("A2", subtitle, f_sub)
    ws.set_row(3, 24)

    # Auto-fit column widths so headers and values never get clipped
    for c_idx, col_name in enumerate(df_gen.columns):
        max_len = len(str(col_name))
        for v in df_gen[col_name].tolist():
            max_len = max(max_len, len(str(v)))
        ws.set_column(c_idx, c_idx, min(max(max_len + 5, 16), 36))

    # Determine per-column number format (integer vs decimal) so no trailing '.' appears
    col_is_int = {}
    for c_idx, col_name in enumerate(df_gen.columns):
        if c_idx == 0 and chart_type != "scatter":
            continue
        is_int = True
        for v in df_gen[col_name].tolist():
            try:
                fv = float(v)
                if fv != int(fv):
                    is_int = False
                    break
            except (ValueError, TypeError):
                is_int = False
                break
        col_is_int[c_idx] = is_int

    # Write table at row 4 (0-idx 3)
    for c_idx, col_name in enumerate(df_gen.columns):
        ws.write(3, c_idx, str(col_name), f_hdr)

    # Check if any column is defined as a computed formula column
    computed_map = {}
    col_name_to_idx = {str(c): idx for idx, c in enumerate(df_gen.columns)}
    for cc in meta.get("computed_cols", []) or []:
        cname = str(cc.get("col_name", ""))
        ca = str(cc.get("col_a", ""))
        cb = str(cc.get("col_b", ""))
        op = str(cc.get("op", ""))
        if cname in col_name_to_idx and ca in col_name_to_idx and cb in col_name_to_idx:
            computed_map[col_name_to_idx[cname]] = (op, col_name_to_idx[ca], col_name_to_idx[cb])

    n_rows = len(df_gen)
    for r_idx, row in df_gen.reset_index(drop=True).iterrows():
        er = 5 + r_idx
        for c_idx, col_name in enumerate(df_gen.columns):
            val = row[col_name]
            if c_idx == 0 and chart_type != "scatter":
                ws.write(4 + r_idx, c_idx, str(val), f_lbl)
            elif c_idx in computed_map:
                op, ia, ib = computed_map[c_idx]
                la = xlsxwriter.utility.xl_col_to_name(ia)
                lb = xlsxwriter.utility.xl_col_to_name(ib)
                num_fmt = f_num_int if col_is_int.get(c_idx, False) else f_num_dec
                if op == "add":
                    ws.write_formula(4 + r_idx, c_idx, f"={la}{er}+{lb}{er}", num_fmt)
                elif op == "sub":
                    ws.write_formula(4 + r_idx, c_idx, f"={la}{er}-{lb}{er}", num_fmt)
                elif op == "mul":
                    ws.write_formula(4 + r_idx, c_idx, f"={la}{er}*{lb}{er}", num_fmt)
                elif op == "div":
                    ws.write_formula(4 + r_idx, c_idx, f"=IF({lb}{er}=0,0,{la}{er}/{lb}{er})", num_fmt)
                elif op == "pct_diff":
                    ws.write_formula(4 + r_idx, c_idx, f"=IF({lb}{er}=0,0,({la}{er}-{lb}{er})/{lb}{er})", num_fmt)
            else:
                num_fmt = f_num_int if col_is_int.get(c_idx, False) else f_num_dec
                try:
                    ws.write(4 + r_idx, c_idx, float(val), num_fmt)
                except (ValueError, TypeError):
                    ws.write(4 + r_idx, c_idx, str(val), f_lbl)

    # Smart Summary Row(s): SUM for volumes/quantities, AVERAGE (or Weighted Avg) for grades/percentages
    col_rules = meta.get("col_rules", {}) or {}
    weight_col_idx = None
    for c_idx, col_name in enumerate(df_gen.columns):
        if c_idx > 0 and any(k in str(col_name).lower() for k in ("wmt", "ton", "ore mined", "volume", "bcm")):
            weight_col_idx = c_idx
            break

    tot_r = 4 + n_rows
    ws.write(tot_r, 0, "Total / Rata-rata", f_tot_int)
    for c_idx in range(1, len(df_gen.columns)):
        col_name = str(df_gen.columns[c_idx])
        col_ltr = xlsxwriter.utility.xl_col_to_name(c_idx)
        tot_fmt = f_tot_int if col_is_int.get(c_idx, False) else f_tot_dec
        rule = col_rules.get(col_name, "")
        if not rule:
            if any(k in col_name.lower() for k in ("%", "grade", "kadar", "moisture", "rasio", "ratio", "harga", "price", "avg", "rata")):
                rule = "average"
            else:
                rule = "sum"
        if rule == "average" and weight_col_idx is not None and weight_col_idx != c_idx and chart_type == "table":
            w_ltr = xlsxwriter.utility.xl_col_to_name(weight_col_idx)
            ws.write_formula(
                tot_r, c_idx,
                f"=IF(SUM({w_ltr}5:{w_ltr}{4 + n_rows})=0,AVERAGE({col_ltr}5:{col_ltr}{4 + n_rows}),SUMPRODUCT({w_ltr}5:{w_ltr}{4 + n_rows},{col_ltr}5:{col_ltr}{4 + n_rows})/SUM({w_ltr}5:{w_ltr}{4 + n_rows}))",
                tot_fmt,
            )
        elif rule == "average":
            ws.write_formula(tot_r, c_idx, f"=AVERAGE({col_ltr}5:{col_ltr}{4 + n_rows})", tot_fmt)
        else:
            ws.write_formula(tot_r, c_idx, f"=SUM({col_ltr}5:{col_ltr}{4 + n_rows})", tot_fmt)

    if chart_type == "table" and meta.get("include_min_max", True) and n_rows > 0:
        min_r = tot_r + 1
        max_r = tot_r + 2
        ws.write(min_r, 0, "Minimum", f_tot_int)
        ws.write(max_r, 0, "Maximum", f_tot_int)
        for c_idx in range(1, len(df_gen.columns)):
            col_ltr = xlsxwriter.utility.xl_col_to_name(c_idx)
            tot_fmt = f_tot_int if col_is_int.get(c_idx, False) else f_tot_dec
            ws.write_formula(min_r, c_idx, f"=MIN({col_ltr}5:{col_ltr}{4 + n_rows})", tot_fmt)
            ws.write_formula(max_r, c_idx, f"=MAX({col_ltr}5:{col_ltr}{4 + n_rows})", tot_fmt)

    if chart_type != "table" and len(df_gen.columns) > 1 and n_rows > 0:
        palette = ["#0B3C6D", "#0E7C6B", "#F4B41A", "#F37021", "#C62828", "#0077B6", "#6B46C1"]

        if chart_type == "combo" and len(df_gen.columns) >= 3:
            # All numeric columns except last -> Column on Primary Y; Last numeric column -> Line on Secondary Y
            ch = wb.add_chart({"type": "column"})
            ch_line = wb.add_chart({"type": "line"})
            last_col = len(df_gen.columns) - 1
            for c_idx in range(1, last_col):
                col_hex = palette[(c_idx - 1) % len(palette)]
                ch.add_series({
                    "name": ["Data & Grafik", 3, c_idx],
                    "categories": ["Data & Grafik", 4, 0, 3 + n_rows, 0],
                    "values": ["Data & Grafik", 4, c_idx, 3 + n_rows, c_idx],
                    "fill": {"color": col_hex},
                    "data_labels": {"value": True, "font": {"size": 8.5, "bold": True}},
                })
            line_col = palette[(last_col - 1) % len(palette)]
            ch_line.add_series({
                "name": ["Data & Grafik", 3, last_col],
                "categories": ["Data & Grafik", 4, 0, 3 + n_rows, 0],
                "values": ["Data & Grafik", 4, last_col, 3 + n_rows, last_col],
                "y2_axis": True,
                "line": {"color": "#F37021", "width": 2.5},
                "marker": {"type": "circle", "size": 7, "fill": {"color": "#F37021"}, "border": {"color": "#FFFFFF"}},
                "data_labels": {"value": True, "font": {"size": 8.5, "bold": True, "color": "#D9531E"}},
            })
            ch.combine(ch_line)
            ch.set_title({"name": title, "name_font": {"size": 12, "bold": True, "color": "#0B3C6D"}})
            ch.set_y_axis({"name": y1_label, "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
            ch.set_y2_axis({"name": y2_label or str(df_gen.columns[last_col])})
            ch.set_legend({"position": "top"})
            ch.set_size({"width": 960, "height": 480})
            ws.insert_chart(tot_r + 2, 0, ch)
        else:
            if chart_type == "stacked_column":
                ch = wb.add_chart({"type": "column", "subtype": "stacked"})
            elif chart_type == "bar":
                ch = wb.add_chart({"type": "bar"})
            elif chart_type == "stacked_bar":
                ch = wb.add_chart({"type": "bar", "subtype": "stacked"})
            elif chart_type == "line":
                ch = wb.add_chart({"type": "line"})
            elif chart_type == "area":
                ch = wb.add_chart({"type": "area"})
            elif chart_type == "stacked_area":
                ch = wb.add_chart({"type": "area", "subtype": "stacked"})
            elif chart_type == "pie":
                ch = wb.add_chart({"type": "pie"})
            elif chart_type == "doughnut":
                ch = wb.add_chart({"type": "doughnut"})
            elif chart_type == "radar":
                ch = wb.add_chart({"type": "radar", "subtype": "filled"})
            elif chart_type == "scatter":
                ch = wb.add_chart({"type": "scatter", "subtype": "straight_with_markers"})
            else:
                ch = wb.add_chart({"type": "column"})

            for c_idx in range(1, len(df_gen.columns)):
                col_hex = palette[(c_idx - 1) % len(palette)]
                s_cfg = {
                    "name": ["Data & Grafik", 3, c_idx],
                    "categories": ["Data & Grafik", 4, 0, 3 + n_rows, 0],
                    "values": ["Data & Grafik", 4, c_idx, 3 + n_rows, c_idx],
                    "data_labels": {"value": True, "font": {"size": 8.5, "bold": True}},
                }
                if chart_type in ("pie", "doughnut"):
                    pass
                elif chart_type in ("line", "scatter"):
                    s_cfg["line"] = {"color": col_hex, "width": 2.2}
                    s_cfg["marker"] = {"type": "circle", "size": 6, "fill": {"color": col_hex}}
                    if chart_type == "scatter":
                        s_cfg.pop("data_labels", None)
                elif chart_type in ("area", "stacked_area"):
                    s_cfg["fill"] = {"color": col_hex, "transparency": 65}
                    s_cfg["border"] = {"color": col_hex, "width": 2.0}
                    s_cfg["data_labels"] = {"value": True, "font": {"size": 8.5, "bold": True, "color": "#0B3C6D"}}
                elif chart_type == "radar":
                    s_cfg["fill"] = {"color": col_hex, "transparency": 65}
                    s_cfg["line"] = {"color": col_hex, "width": 2.0}
                    s_cfg.pop("data_labels", None)
                else:
                    s_cfg["fill"] = {"color": col_hex}
                ch.add_series(s_cfg)

            ch.set_title({"name": title, "name_font": {"size": 12, "bold": True, "color": "#0B3C6D"}})
            if chart_type not in ("pie", "doughnut", "radar"):
                y_ax_opts = {"name": y1_label, "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}}
                if chart_type == "scatter":
                    try:
                        xs = pd.to_numeric(df_gen.iloc[:, 0], errors="coerce").dropna()
                        ys = pd.to_numeric(df_gen.iloc[:, 1], errors="coerce").dropna()
                        if len(xs) > 0:
                            x_span = max(float(xs.max() - xs.min()), 0.1)
                            x_min = round(float(xs.min()) - x_span * 0.12, 2)
                            x_max = round(float(xs.max()) + x_span * 0.12, 2)
                            ch.set_x_axis({"name": str(df_gen.columns[0]), "min": x_min, "max": x_max, "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
                        if len(ys) > 0:
                            y_span = max(float(ys.max() - ys.min()), 0.1)
                            y_ax_opts["min"] = round(float(ys.min()) - y_span * 0.15, 1)
                            y_ax_opts["max"] = round(float(ys.max()) + y_span * 0.15, 1)
                    except Exception:
                        ch.set_x_axis({"name": str(df_gen.columns[0]), "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
                ch.set_y_axis(y_ax_opts)
            ch.set_legend({"position": "top"})
            ch.set_size({"width": 960, "height": 480})
            ws.insert_chart(tot_r + 2, 0, ch)

    wb.close()
    xlsx_buf.seek(0)
    return xlsx_buf.read()


def generate_multi_sheet_xlsx_bytes(meta: Dict[str, Any], sheets: list) -> bytes:
    """
    Generate a multi-tab .xlsx workbook where each page/table gets its own worksheet
    and supports cross-sheet formulas (e.g. ='Halaman_2'!{Pendapatan (USD)}).
    """
    xlsx_buf = io.BytesIO()
    wb = xlsxwriter.Workbook(xlsx_buf, {"in_memory": True})

    f_title = wb.add_format({"bold": True, "font_size": 14, "font_color": "#0B3C6D"})
    f_sub = wb.add_format({"font_size": 9.5, "font_color": "#4A5568"})
    f_hdr = wb.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": "#0B3C6D", "border": 1, "align": "center", "valign": "vcenter"})
    f_lbl = wb.add_format({"bold": True, "border": 1, "bg_color": "#F8FAFC", "valign": "vcenter"})
    f_num_int = wb.add_format({"num_format": "#,##0", "border": 1, "valign": "vcenter"})
    f_num_dec = wb.add_format({"num_format": "General", "border": 1, "valign": "vcenter"})
    f_tot_int = wb.add_format({"num_format": "#,##0", "border": 1, "bold": True, "bg_color": "#EDF2F7", "valign": "vcenter"})
    f_tot_dec = wb.add_format({"num_format": "General", "border": 1, "bold": True, "bg_color": "#EDF2F7", "valign": "vcenter"})
    f_note = wb.add_format({"italic": True, "font_size": 9, "font_color": "#2D3748", "text_wrap": True})

    # Pass 1: Build lookup map: sheet_name -> {col_name: col_letter}
    sheet_col_map = {}
    clean_sheets = []
    for idx_s, s in enumerate(sheets):
        raw_name = str(s.get("sheet_name", f"Sheet_{idx_s + 1}"))
        # Sanitize Excel sheet name (max 31 chars, no []:*?/\ )
        safe_name = re.sub(r'[\[\]:*?/\\]', '_', raw_name)[:31] or f"Sheet_{idx_s + 1}"
        df_s = s.get("df")
        if df_s is None:
            df_s = pd.DataFrame(s.get("rows", []))
        col_map = {str(c): xlsxwriter.utility.xl_col_to_name(ci) for ci, c in enumerate(df_s.columns)}
        sheet_col_map[raw_name] = (safe_name, col_map)
        sheet_col_map[safe_name] = (safe_name, col_map)
        clean_sheets.append((safe_name, s, df_s, col_map))

    def _resolve_formula(expr: str, cur_col_map: dict, excel_row: int) -> str:
        f_str = str(expr).strip()
        if not f_str.startswith("="):
            f_str = "=" + f_str
        # First resolve cross-sheet references: 'OtherSheet'!{ColName}
        def _repl_cross(m):
            ref_sheet = m.group(1)
            ref_col = m.group(2)
            if ref_sheet in sheet_col_map:
                tgt_safe, tgt_cols = sheet_col_map[ref_sheet]
                if ref_col in tgt_cols:
                    return f"'{tgt_safe}'!{tgt_cols[ref_col]}{excel_row}"
            return m.group(0)

        f_str = re.sub(r"'([^']+)'!\{([^}]+)\}", _repl_cross, f_str)

        # Then resolve same-sheet references: {ColName}
        def _repl_local(m):
            ref_col = m.group(1)
            if ref_col in cur_col_map:
                return f"{cur_col_map[ref_col]}{excel_row}"
            return m.group(0)

        f_str = re.sub(r"\{([^}]+)\}", _repl_local, f_str)
        return f_str

    # Pass 2: Write each worksheet
    for idx_s, (safe_name, s, df_s, col_map) in enumerate(clean_sheets):
        ws = wb.add_worksheet(safe_name)
        ws.hide_gridlines(2)
        ws.set_landscape()
        ws.fit_to_pages(1, 1)

        s_title = s.get("title", meta.get("title", safe_name))
        ws.write("A1", s_title, f_title)
        ws.write("A2", meta.get("subtitle", ""), f_sub)
        ws.set_row(3, 24)

        if len(df_s.columns) == 0:
            continue

        # Auto-fit columns
        for ci, cname in enumerate(df_s.columns):
            max_len = len(str(cname))
            for v in df_s[cname].tolist():
                max_len = max(max_len, len(str(v)))
            ws.set_column(ci, ci, min(max(max_len + 5, 16), 36))

        # Integer vs decimal detection
        col_is_int = {}
        for ci, cname in enumerate(df_s.columns):
            if ci == 0:
                continue
            is_int = True
            for v in df_s[cname].tolist():
                try:
                    fv = float(v)
                    if fv != int(fv):
                        is_int = False
                        break
                except (ValueError, TypeError):
                    is_int = False
                    break
            col_is_int[ci] = is_int

        # Header
        for ci, cname in enumerate(df_s.columns):
            ws.write(3, ci, str(cname), f_hdr)

        # Formula map for this sheet
        formula_map = {}
        for fm in s.get("formulas", []) or []:
            fc = str(fm.get("col_name", ""))
            fe = str(fm.get("expr", ""))
            if fc and fe:
                formula_map[fc] = fe

        n_rows = len(df_s)
        for r_idx, row in df_s.reset_index(drop=True).iterrows():
            er = 5 + r_idx
            for ci, cname in enumerate(df_s.columns):
                cname_s = str(cname)
                val = row[cname]
                if ci == 0:
                    ws.write(4 + r_idx, ci, str(val), f_lbl)
                elif cname_s in formula_map:
                    num_fmt = f_num_int if col_is_int.get(ci, False) else f_num_dec
                    resolved = _resolve_formula(formula_map[cname_s], col_map, er)
                    ws.write_formula(4 + r_idx, ci, resolved, num_fmt)
                else:
                    num_fmt = f_num_int if col_is_int.get(ci, False) else f_num_dec
                    try:
                        ws.write(4 + r_idx, ci, float(val), num_fmt)
                    except (ValueError, TypeError):
                        ws.write(4 + r_idx, ci, str(val), f_lbl)

        # Summary rows
        col_rules = s.get("col_rules", {}) or {}
        weight_col_idx = None
        for ci, cname in enumerate(df_s.columns):
            if ci > 0 and any(k in str(cname).lower() for k in ("wmt", "ton", "ore mined", "volume", "bcm")):
                weight_col_idx = ci
                break

        tot_r = 4 + n_rows
        ws.write(tot_r, 0, "Total / Rata-rata", f_tot_int)
        for ci in range(1, len(df_s.columns)):
            cname_s = str(df_s.columns[ci])
            col_ltr = xlsxwriter.utility.xl_col_to_name(ci)
            tot_fmt = f_tot_int if col_is_int.get(ci, False) else f_tot_dec
            rule = col_rules.get(cname_s, "")
            if not rule:
                if any(k in cname_s.lower() for k in ("%", "grade", "kadar", "moisture", "rasio", "ratio", "harga", "price", "avg", "rata")):
                    rule = "average"
                else:
                    rule = "sum"
            if rule == "average" and weight_col_idx is not None and weight_col_idx != ci:
                w_ltr = xlsxwriter.utility.xl_col_to_name(weight_col_idx)
                ws.write_formula(
                    tot_r, ci,
                    f"=IF(SUM({w_ltr}5:{w_ltr}{4 + n_rows})=0,AVERAGE({col_ltr}5:{col_ltr}{4 + n_rows}),SUMPRODUCT({w_ltr}5:{w_ltr}{4 + n_rows},{col_ltr}5:{col_ltr}{4 + n_rows})/SUM({w_ltr}5:{w_ltr}{4 + n_rows}))",
                    tot_fmt,
                )
            elif rule == "average":
                ws.write_formula(tot_r, ci, f"=AVERAGE({col_ltr}5:{col_ltr}{4 + n_rows})", tot_fmt)
            else:
                ws.write_formula(tot_r, ci, f"=SUM({col_ltr}5:{col_ltr}{4 + n_rows})", tot_fmt)

        if n_rows > 0:
            ws.write(tot_r + 1, 0, "Minimum", f_tot_int)
            ws.write(tot_r + 2, 0, "Maximum", f_tot_int)
            for ci in range(1, len(df_s.columns)):
                col_ltr = xlsxwriter.utility.xl_col_to_name(ci)
                tot_fmt = f_tot_int if col_is_int.get(ci, False) else f_tot_dec
                ws.write_formula(tot_r + 1, ci, f"=MIN({col_ltr}5:{col_ltr}{4 + n_rows})", tot_fmt)
                ws.write_formula(tot_r + 2, ci, f"=MAX({col_ltr}5:{col_ltr}{4 + n_rows})", tot_fmt)

        if idx_s == 0 and meta.get("calculation_explanation"):
            ws.merge_range(tot_r + 4, 0, tot_r + 5, max(1, len(df_s.columns) - 1),
                           f"Dasar Perhitungan: {meta['calculation_explanation']}", f_note)

    wb.close()
    xlsx_buf.seek(0)
    return xlsx_buf.read()
