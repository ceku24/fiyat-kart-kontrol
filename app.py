# -*- coding: utf-8 -*-
"""
Fiyat / Bakim Etiketi PDF <-> Siparis Excel Otomatik Karsilastirma - Web Uygulamasi
--------------------------------------------------------------------------------------
Calistirmak icin:
    streamlit run app.py

Ucretsiz yayina almak icin (kod deposu -> share.streamlit.io) asagidaki
sohbet mesajinda adim adim anlatim var.
"""

import io
import tempfile
import os

import streamlit as st
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

from compare_pdf_excel import (
    extract_labels_from_pdf,
    load_excel_rows,
    compare_records,
    FIELDS,
    FIELD_LABELS,
)

st.set_page_config(
    page_title="Etiket - Siparis Karsilastirma",
    page_icon="✅",
    layout="wide",
)

# ---------------------------------------------------------------------------
# OZEL TASARIM: Lacivert baslik seridi + turuncu vurgu + logo alani
# Logo eklemek icin: bu klasore "logo.png" adinda bir dosya koyun (repo'nun
# ana dizinine, app.py ile ayni yere). Dosya yoksa logo alani otomatik
# atlanir, hata vermez.
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
    .custom-header {
        background-color: #0B1F3A;
        padding: 24px 32px;
        border-radius: 8px;
        border-bottom: 5px solid #FF7A1A;
        margin-bottom: 28px;
        display: flex;
        align-items: center;
        gap: 18px;
    }
    .custom-header h1 {
        color: #FFFFFF !important;
        font-size: 28px;
        margin: 0;
    }
    .custom-header p {
        color: #D7DCE5 !important;
        margin: 4px 0 0 0;
        font-size: 15px;
    }
    /* Karsilastir butonu turuncu */
    div.stButton > button[kind="primary"] {
        background-color: #FF7A1A;
        border-color: #FF7A1A;
    }
    div.stButton > button[kind="primary"]:hover {
        background-color: #E3690A;
        border-color: #E3690A;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

import os as _os
_logo_col, _title_col = None, None
if _os.path.exists("logo.png"):
    header_cols = st.columns([2, 5])
    with header_cols[0]:
        st.image("logo.png", width=200)
    with header_cols[1]:
        st.markdown(
            """
            <div style="padding-top:8px;">
                <h1 style="color:#0B1F3A;margin:0;font-size:28px;">
                    📋 Fiyat / Bakım Etiketi ↔ Sipariş Excel Karşılaştırma
                </h1>
                <p style="color:#5A6472;margin:4px 0 0 0;">
                    Tedarikçiden gelen etiket PDF'ini ve sistemden indirdiğiniz sipariş
                    Excel'ini yükleyin; barkod üzerinden otomatik eşleştirip 8 alanı tek
                    tek karşılaştırayım.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
else:
    st.markdown(
        """
        <div class="custom-header">
            <div>
                <h1>📋 Fiyat / Bakım Etiketi ↔ Sipariş Excel Karşılaştırma</h1>
                <p>Tedarikçiden gelen etiket PDF'ini ve sistemden indirdiğiniz sipariş
                Excel'ini yükleyin; barkod üzerinden otomatik eşleştirip 8 alanı tek
                tek karşılaştırayım.</p>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

col1, col2 = st.columns(2)
with col1:
    pdf_file = st.file_uploader("📄 Etiket PDF'i", type=["pdf"])
with col2:
    excel_file = st.file_uploader("📊 Sipariş Excel'i (.xlsx)", type=["xlsx"])

sheet_name = st.text_input(
    "Excel sayfa (sheet) adı",
    value="Takım-Set Barcodes",
    help="Siparis Excel'inizdeki ilgili sekmenin adi. Varsayilan degeri "
         "kendi dosyanizdaki sekme adiyla degistirin.",
)

run = st.button("🔍 Karşılaştır", type="primary", use_container_width=True)


def build_report_bytes(results, missing_in_pdf):
    """Ayni compare_pdf_excel.build_report mantigi, ama diske yazmak yerine
    bellekte (BytesIO) bir Excel dosyasi uretir -> tarayicidan direkt indirilebilir."""
    GREEN = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    RED = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    HEADER_FILL = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
    HEADER_FONT = Font(color="FFFFFF", bold=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Karsilastirma Raporu"

    headers = ["Barkod", "Sonuc"]
    for f in FIELDS:
        headers += [f"{FIELD_LABELS[f]} (PDF)", f"{FIELD_LABELS[f]} (Excel)", "Uyum"]

    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    r = 2
    total_mismatches = 0
    for res in results:
        col = 1
        ws.cell(row=r, column=col, value=res["barcode"]); col += 1

        if not res["found_in_excel"]:
            ws.cell(row=r, column=col, value="EXCEL'DE BULUNAMADI").fill = RED
            total_mismatches += 1
            r += 1
            continue

        row_ok = all(res["fields"][f]["match"] for f in FIELDS)
        result_cell = ws.cell(row=r, column=col, value="UYUMLU" if row_ok else "FARK VAR")
        result_cell.fill = GREEN if row_ok else RED
        col += 1

        for f in FIELDS:
            fdata = res["fields"][f]
            ws.cell(row=r, column=col, value=fdata["pdf"]); col += 1
            ws.cell(row=r, column=col, value=fdata["excel"]); col += 1
            match_cell = ws.cell(row=r, column=col, value="OK" if fdata["match"] else "FARK")
            match_cell.fill = GREEN if fdata["match"] else RED
            if not fdata["match"]:
                total_mismatches += 1
            col += 1
        r += 1

    for barcode in missing_in_pdf:
        ws.cell(row=r, column=1, value=barcode)
        cell = ws.cell(row=r, column=2, value="PDF'DE ETIKET YOK (Excel'de var)")
        cell.fill = RED
        total_mismatches += 1
        r += 1

    for c in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 20

    ws2 = wb.create_sheet("Ozet")
    ws2["A1"] = "Toplam Etiket (PDF)"
    ws2["B1"] = len(results)
    ws2["A2"] = "Excel'de Eslesmeyen Etiket"
    ws2["B2"] = sum(1 for r_ in results if not r_["found_in_excel"])
    ws2["A3"] = "PDF'de Eksik Etiket (Excel'de var)"
    ws2["B3"] = len(missing_in_pdf)
    ws2["A4"] = "Toplam Uyumsuzluk Sayisi"
    ws2["B4"] = total_mismatches
    ws2["A5"] = "SONUC"
    verdict = "ONAYA UYGUN (Hata bulunamadi)" if total_mismatches == 0 else "ONAYLANMASIN - INCELE"
    ws2["B5"] = verdict
    ws2["B5"].fill = GREEN if total_mismatches == 0 else RED
    ws2["B5"].font = Font(bold=True)
    for col_letter in ["A", "B"]:
        ws2.column_dimensions[col_letter].width = 35

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf, total_mismatches


if run:
    if not pdf_file or not excel_file:
        st.warning("Lütfen hem PDF hem Excel dosyasını yükleyin.")
        st.stop()

    with st.spinner("PDF ve Excel okunuyor, karşılaştırılıyor..."):
        # Yuklenen dosyalar gecici olarak diske yazilir (pdfplumber/pandas dosya yolu ister)
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
            tmp_pdf.write(pdf_file.read())
            pdf_path = tmp_pdf.name

        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_xlsx:
            tmp_xlsx.write(excel_file.read())
            excel_path = tmp_xlsx.name

        try:
            pdf_labels = extract_labels_from_pdf(pdf_path)
            excel_rows = load_excel_rows(excel_path, sheet_name=sheet_name)
            results, missing_in_pdf = compare_records(pdf_labels, excel_rows)
            report_buf, mismatches = build_report_bytes(results, missing_in_pdf)
        except Exception as e:
            st.error(f"Bir hata oluştu: {e}")
            st.stop()
        finally:
            os.remove(pdf_path)
            os.remove(excel_path)

    st.success(f"{len(pdf_labels)} etiket PDF'ten, {len(excel_rows)} satır Excel'den okundu.")

    if mismatches == 0:
        st.markdown("### ✅ SONUÇ: Tüm alanlar uyumlu — basıma gönderilebilir.")
    else:
        st.markdown(f"### ❌ SONUÇ: {mismatches} uyumsuzluk bulundu — İNCELE!")

    # Ekranda ozet tablo
    rows_for_table = []
    for res in results:
        row = {"Barkod": res["barcode"]}
        if not res["found_in_excel"]:
            row["Sonuç"] = "EXCEL'DE BULUNAMADI"
        else:
            row["Sonuç"] = "UYUMLU" if all(res["fields"][f]["match"] for f in FIELDS) else "FARK VAR"
            for f in FIELDS:
                fdata = res["fields"][f]
                row[f"{FIELD_LABELS[f]} (PDF)"] = fdata["pdf"]
                row[f"{FIELD_LABELS[f]} (Excel)"] = fdata["excel"]
                row[f"{FIELD_LABELS[f]} Uyum"] = "✅" if fdata["match"] else "❌"
        rows_for_table.append(row)

    df_display = pd.DataFrame(rows_for_table)
    st.dataframe(df_display, use_container_width=True)

    if missing_in_pdf:
        st.warning(f"PDF'de etiketi olmayan {len(missing_in_pdf)} barkod var: {', '.join(missing_in_pdf)}")

    st.download_button(
        label="📥 Excel Raporunu İndir",
        data=report_buf,
        file_name="Karsilastirma_Raporu.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
