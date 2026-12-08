# Modul 17 — Image-to-Excel Chart Studio

Aplikasi Streamlit untuk mengekstrak gambar grafik/slide/tabel menggunakan **Google Gemini Vision** dan menghasilkan file **Excel (`.xlsx`) dinamis** (termasuk Dual-Axis Waterfall Resources & Reserves lengkap dengan garis putus-putus, KPI cards, dan tabel rekonsiliasi).

## Menjalankan Secara Lokal
Klik ganda `07_Jalankan_Modul_17_Image_To_Excel.bat` atau jalankan:
```bash
streamlit run app.py --server.port 8517
```

## Deploy Live ke Streamlit Community Cloud
1. Push folder `07_Modul_Image_To_Excel_Chart_Studio` ke repository GitHub.
2. Buka [share.streamlit.io](https://share.streamlit.io) → **New app** → pilih repo & `app.py`.
3. Di menu **Advanced settings → Secrets**, tambahkan:
   ```toml
   GEMINI_API_KEY = "AIzaSy..."
   ```
4. Setelah live, tautkan URL aplikasi ke portal `www.trilaksanamining.my.id`.
