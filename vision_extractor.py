"""
Vision Extractor Engine for Modul 17: Image-to-Excel Chart Studio
Uses Google Gemini Vision (google.genai) to extract structured chart & table data from images.
"""

import json
import re
from typing import Any, Dict, List, Union
from PIL import Image
from google import genai
from google.genai import types


EXTRACTION_PROMPT = """
You are an expert data analyst and mining/financial chart extraction engine.
Analyze the uploaded image carefully and extract ALL numerical data, labels, titles, axis scales, and table values into a strict JSON object.

First, determine `chart_mode`:
- Use `"waterfall_dual_axis"` ONLY if the image is a Dual Y-Axis Waterfall chart comparing Resources (Left Y-axis) and Reserves (Right Y-axis) with starting classes, additions (e.g. Exploration, Factorial), deductions (e.g. Production/Depletion), and ending classes.
- Use `"multi_sheet_tables"` when MULTIPLE images/PDF pages are provided containing separate tables (e.g. Parameter/Assumptions page + Production table + OPEX/Margin table) that should become separate Excel tabs with cross-sheet formulas.
- Use `"general_chart"` for a single chart or single table (e.g., `"column"`, `"stacked_column"`, `"bar"`, `"stacked_bar"`, `"line"`, `"combo"`, `"area"`, `"stacked_area"`, `"pie"`, `"doughnut"`, `"radar"`, `"scatter"`, `"table"`).
  - Use `"combo"` when the chart combines vertical bars/columns AND a line (often with Left & Right Y-axes).
  - Use `"radar"` for spider/polar/radar charts.
  - Use `"scatter"` for X-Y scatter plots with numeric X and Y axes.

Return ONLY valid JSON (no markdown fences) matching this exact schema:
{
  "chart_mode": "waterfall_dual_axis" | "multi_sheet_tables" | "general_chart",
  "chart_type": "waterfall_dual_axis" | "multi_sheet_tables" | "column" | "stacked_column" | "bar" | "stacked_bar" | "line" | "combo" | "area" | "stacked_area" | "pie" | "doughnut" | "radar" | "scatter" | "table",
  "title": "Main chart title",
  "subtitle": "Subtitle or unit description",
  "unit": "e.g. Kg Logam Insitu Au",
  "y1_label": "Left Y-axis label",
  "y1_max": 36000,
  "y1_step": 6000,
  "y2_label": "Right Y-axis label (if dual axis, else empty)",
  "y2_max": 12000,
  "y2_step": 2000,
  "footnote": "Any bottom note/caption in the image",
  "calculation_explanation": "Brief Indonesian explanation of the underlying calculation basis / formulas detected across the table(s) or pages (if applicable)",
  "waterfall_data": {
    "start_label": "Awal 2025",
    "end_label": "Akhir 2026",
    "addition_res_label": "Eksplorasi 2026",
    "addition_rsv_label": "Factorial Reserve",
    "deduction_label": "Produksi 2026",
    "resources": [
      {"kelas": "Measured", "awal": 2352, "penambah": 0, "pengurang": -837, "color": "#2E7D32"},
      {"kelas": "Indicated", "awal": 22650, "penambah": 2500, "pengurang": 0, "color": "#F4B41A"},
      {"kelas": "Inferred", "awal": 5322, "penambah": 0, "pengurang": 0, "color": "#C62828"}
    ],
    "reserves": [
      {"kelas": "Proven", "awal": 318, "penambah": 0, "pengurang": -167, "color": "#1565C0"},
      {"kelas": "Probable", "awal": 4880, "penambah": 1000, "pengurang": -670, "color": "#0E7C6B"}
    ]
  },
  "general_data": {
    "category_col": "Kategori",
    "rows": [
      {"Kategori": "Item A", "Series 1": 100, "Series 2": 200}
    ],
    "col_rules": {
      "Series 1": "sum",
      "Series 2": "average"
    },
    "computed_cols": [
      {"col_name": "Selisih", "op": "sub", "col_a": "Series 2", "col_b": "Series 1"}
    ]
  },
  "sheets": [
    {
      "sheet_name": "Halaman_2",
      "title": "Table title for this tab",
      "rows": [
        {"Kategori": "Item A", "Col1": 100, "Col2": 200}
      ],
      "col_rules": {"Col1": "sum", "Col2": "sum"},
      "formulas": [
        {"col_name": "Col2", "expr": "={Col1} * 2"}
      ]
    }
  ]
}

Rules:
1. Convert Indonesian thousand separators (e.g. "22.650" -> 22650, "2.352" -> 2352) to plain numbers.
2. Keep negative signs for deductions/production (e.g. -837, -167, -670).
3. If `chart_mode` is `"general_chart"`, populate `general_data.rows` with clean numeric values for every visible bar/point/slice/row (exclude any bottom Total/Average summary row from `rows` because Excel will calculate it with formulas).
4. If `chart_mode` is `"multi_sheet_tables"`, populate `sheets` with one object per table/page (e.g. `"Parameter"`, `"Halaman_2"`, `"Halaman_3"`). In `formulas`, write `expr` starting with `=` using `{Column Name}` for same-sheet columns and `'OtherSheetName'!{Column Name}` for cross-sheet references (e.g. `='Halaman_2'!{Pendapatan (USD)}`).
5. For `col_rules`: use `"sum"` for volumes/tonnages/costs/revenues, `"average"` for grades/percentages/ratios/prices.
6. If the image is a single table containing a calculated column, optionally list it in `computed_cols` with `op` in `["add", "sub", "mul", "div", "pct_diff"]`.
7. Ensure all numbers are mathematically consistent with totals shown in the image.
"""


def extract_chart_from_images(images: List[Image.Image], api_key: str, model_name: str = "gemini-3.5-flash") -> Dict[str, Any]:
    """Send one or more images (e.g. selected PDF pages) to Vision AI and parse structured JSON response."""
    client = genai.Client(api_key=api_key)
    candidates = [model_name] + [
        m for m in [
            "gemini-3.5-flash-lite",
            "gemini-3.8-flash",
            "gemini-3.7-flash",
            "gemini-3.6-flash",
            "gemini-flash-latest",
        ] if m != model_name
    ]

    contents: List[Any] = [EXTRACTION_PROMPT] + list(images)
    last_err = None
    response = None
    for candidate in candidates:
        try:
            response = client.models.generate_content(
                model=candidate,
                contents=contents,
                config=types.GenerateContentConfig(
                    temperature=0.1,
                    response_mime_type="application/json",
                ),
            )
            break
        except Exception as err:
            last_err = err
            msg = str(err)
            if "404" in msg or "503" in msg or "UNAVAILABLE" in msg or "NOT_FOUND" in msg:
                continue
            raise

    if response is None:
        raise last_err

    raw_text = (response.text or "").strip()
    raw_text = re.sub(r"^```(?:json)?\s*", "", raw_text)
    raw_text = re.sub(r"\s*```$", "", raw_text)

    data = json.loads(raw_text)
    return data


def extract_chart_from_image(image: Image.Image, api_key: str, model_name: str = "gemini-3.5-flash") -> Dict[str, Any]:
    """Single-image wrapper for backward compatibility."""
    return extract_chart_from_images([image], api_key=api_key, model_name=model_name)
