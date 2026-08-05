# -*- coding: utf-8 -*-
"""
Fiyat/Bakim Etiketi PDF <-> Siparis Excel Otomatik Karsilastirma Prototipi
----------------------------------------------------------------------------
Bu script, tedarikci tarafindan gonderilen etiket PDF'ini, sirket sisteminden
indirilen siparis Excel dosyasi ile barkod uzerinden esler ve asagidaki
alanlari otomatik karsilastirir:
    - Special Code
    - Name
    - Colour Code
    - Barcode
    - TAKSITLI FIYAT
    - PESIN FIYAT
    - Fit
    - Origin

Cikti: karsilastirma sonuclarini iceren bir Excel raporu
       (uyusan alanlar YESIL, uyusmayan alanlar KIRMIZI isaretlenir)
"""

import re
import sys
import pdfplumber
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

GREEN = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
RED = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
HEADER_FILL = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)


# ----------------------------------------------------------------------------
# 1) PDF'DEN ETIKET VERISI CIKARMA
# ----------------------------------------------------------------------------
def _cluster_1d(values, gap):
    """Birbirine yakin (gap toleransi icinde) sayilari ayni grup olarak kumeler,
    her grubun merkezini dondurur. Ornek: [10,12,90,95] -> [11, 92.5]"""
    values = sorted(values)
    clusters = [[values[0]]]
    for v in values[1:]:
        if v - clusters[-1][-1] <= gap:
            clusters[-1].append(v)
        else:
            clusters.append([v])
    return [sum(c) / len(c) for c in clusters]


def _find_label_boxes(page, anchor_text="TAKSİTLİ", row_gap=15, col_gap=15,
                       pad_left=0, pad_right=25, pad_top=0, pad_bottom=0):
    """
    Etiket sablonunun yan yana tek sira mi, grid (satir x sutun) mi oldugunu
    ONCEDEN BILMEDEN, her etikette bir kere gecen sabit bir kelimeyi ("TAKSİTLİ")
    çapa (anchor) olarak kullanarak etiket kutularinin sinirlarini otomatik bulur.
    Sag kenara pay (`pad_right`) eklenir; cunku sinirlar iki etiketin çapa
    merkezinin ortasindan hesaplanir ve bazen bir etiketin uzun metni (ör.
    urun kodu) bu orta sinirin biraz disina tasabilir. Kirpma islemi "strict"
    (within_bbox) oldugundan komsu etiketin metni asla sizmaz (bkz. extract_labels_from_pdf).
    """
    words = page.extract_words()
    anchors = [w for w in words if w["text"] == anchor_text]
    if not anchors:
        return []

    row_centers = _cluster_1d([w["top"] for w in anchors], row_gap)
    col_centers = _cluster_1d([w["x0"] for w in anchors], col_gap)

    def boundaries(centers, lo, hi):
        b = [lo]
        b += [(centers[i] + centers[i + 1]) / 2 for i in range(len(centers) - 1)]
        b.append(hi)
        return b

    row_b = boundaries(row_centers, 0, page.height)
    col_b = boundaries(col_centers, 0, page.width)

    boxes = []
    for i in range(len(row_centers)):
        for j in range(len(col_centers)):
            x0 = max(0, col_b[j] - pad_left)
            x1 = min(page.width, col_b[j + 1] + pad_right)
            top = max(0, row_b[i] - pad_top)
            bottom = min(page.height, row_b[i + 1] + pad_bottom)
            boxes.append((x0, top, x1, bottom))
    return boxes


def extract_labels_from_pdf(pdf_path, label_area_top=0):
    """
    PDF'teki etiketleri - yerlesim yan yana tek sira ya da grid (2x3, 3x4 vb.)
    olsun farketmez - otomatik tespit edip her biri icin metin blogu olusturur.
    `within_bbox` (strict) kullanilir: bir kelimenin herhangi bir parcasi
    kutunun disinda kalirsa o kelime hic alinmaz / kismen alinir ama komsu
    etiketin metni ASLA bu etikete sizmaz (page.crop'un varsayilan davranisinin
    aksine).
    """
    labels = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            boxes = _find_label_boxes(page)
            if not boxes:
                continue
            for (x0, top, x1, bottom) in boxes:
                top = max(top, label_area_top)
                crop = page.within_bbox((x0, top, x1, bottom))
                text = crop.extract_text() or ""
                text = re.sub(r"\s+", " ", text).strip()
                if text:
                    labels.append(parse_label_text(text))
    return [l for l in labels if l.get("barcode")]


def parse_label_text(text):
    """Tek bir etiketin ham metninden alanlari regex ile cikarir."""
    label = {"raw_text": text}

    # Barkod: 13 haneli, bosluklu yazilmis olabilir (8 685008 583728)
    m = re.search(r"\b(\d{1}\s?\d{6}\s?\d{6})\b", text)
    if m:
        label["barcode"] = re.sub(r"\s", "", m.group(1))

    # Ozel Kod / Urun Adi / Renk Kodu: "KK.TSH,A-PRINTSHIRT-LIMITLESS/W6HF16Z8/M0U"
    m = re.search(r"([A-Z0-9.,\-]+)/([A-Z0-9]+)/([A-Z0-9]+)\s+W\d", text)
    if m:
        label["name"] = m.group(1)
        label["special_code"] = m.group(2)
        label["colour_code"] = m.group(3)

    # TAKSITLI FIYAT (ilk fiyat degeri) ve PESIN FIYAT (ikinci fiyat degeri)
    fiyatlar = re.findall(r"(\d{1,3}(?:\.\d{3})*,\d{2})", text)
    if len(fiyatlar) >= 2:
        label["taksitli_fiyat"] = fiyatlar[0]
        label["pesin_fiyat"] = fiyatlar[1]

    # Fit: etiketin en basinda yer alan kalip/fit bilgisi (ör. "NORMAL KALIP
    # REGULAR FIT", "EN BOL KALIP EXTRA LOOSE FIT" vb.) - sablon tipine gore
    # metin degisebildigi icin sabit "NORMAL KALIP" yerine, metnin basindan
    # ilk "FIT" kelimesine kadar olan kismi (araya karisan BEDEN/SIZE etiketi
    # ve beden kodu temizlenerek) genel gecer sekilde yakalanir.
    fit_source = text.replace("BEDEN/SIZE", " ")
    m = re.match(r"^(.*?FIT)", fit_source)
    if m:
        cleaned = re.sub(r"\b(XXS|XS|S|M|L|XL|2XL|3XL|4XL|XXL|XXXL)\b", " ", m.group(1))
        label["fit"] = normalize_fit(cleaned)

    # Origin / Uretim Yeri (tam eslesme icin "Üretim Yeri:" onekiyle birlikte alinir)
    m = re.search(r"(Üretim Yeri:.*?TURKIYE)", text)
    if m:
        label["origin"] = normalize_origin(m.group(1))

    # Beden / Size (kontrol amacli faydali bir bilgi)
    m = re.search(r"Sip No:\s*\d+\s+(\S+)\s*>>\s*(\S+)", text)
    label["size_range"] = f"{m.group(1)} >> {m.group(2)}" if m else None

    return label


# ----------------------------------------------------------------------------
# 2) EXCEL'DEN SIPARIS VERISI OKUMA
# ----------------------------------------------------------------------------
def load_excel_rows(excel_path, sheet_name="Takım-Set Barcodes"):
    df = pd.read_excel(excel_path, sheet_name=sheet_name)
    df.columns = [str(c).strip() for c in df.columns]
    rows = []
    for _, r in df.iterrows():
        rows.append({
            "barcode": str(r.get("Barcode")).strip(),
            "special_code": str(r.get("Special Code (Package)")).strip(),
            "name": str(r.get("Name")).strip(),
            "colour_code": str(r.get("Colour Code")).strip(),
            "taksitli_fiyat": format_price(r.get("TAKSITLI FIYAT (TL)")),
            "pesin_fiyat": format_price(r.get("PESIN FIYAT (TL)")),
            "fit": normalize_fit(str(r.get("Fit"))),
            "origin": normalize_origin(str(r.get("Origin"))),
        })
    return rows


def format_price(val):
    try:
        return f"{float(val):.2f}".replace(".", ",")
    except (TypeError, ValueError):
        return str(val)


def normalize_fit(text):
    # Excel exportlarinda bazen literal "_x000D_" (carriage-return) artigi kalir
    cleaned = str(text).replace("_x000D_", " ").replace("\r", " ").replace("\n", " ")
    return re.sub(r"\s+", " ", cleaned).strip()


def normalize_origin(text):
    cleaned = re.sub(r"\s+", " ", str(text)).strip()
    # PDF'te "Yeri: Yakasiz", Excel'de "Yeri:Yakasiz" olabiliyor -> ikisini de esitle
    cleaned = re.sub(r":\s+", ":", cleaned)
    return cleaned


# ----------------------------------------------------------------------------
# 3) ESLESTIRME VE KARSILASTIRMA
# ----------------------------------------------------------------------------
FIELDS = ["special_code", "name", "colour_code", "barcode",
          "taksitli_fiyat", "pesin_fiyat", "fit", "origin"]

FIELD_LABELS = {
    "special_code": "Special Code",
    "name": "Name",
    "colour_code": "Colour Code",
    "barcode": "Barcode",
    "taksitli_fiyat": "TAKSITLI FIYAT",
    "pesin_fiyat": "PESIN FIYAT",
    "fit": "Fit",
    "origin": "Origin",
}


def compare_records(pdf_labels, excel_rows):
    excel_by_barcode = {r["barcode"]: r for r in excel_rows}
    results = []
    matched_barcodes = set()

    for label in pdf_labels:
        barcode = label.get("barcode")
        excel_row = excel_by_barcode.get(barcode)
        row_result = {"barcode": barcode, "found_in_excel": excel_row is not None, "fields": {}}
        if excel_row:
            matched_barcodes.add(barcode)
            for f in FIELDS:
                pdf_val = (label.get(f) or "").strip()
                excel_val = (excel_row.get(f) or "").strip()
                row_result["fields"][f] = {
                    "pdf": pdf_val,
                    "excel": excel_val,
                    "match": pdf_val == excel_val,
                }
        results.append(row_result)

    # Excel'de olup PDF'te olmayan barkodlar (eksik etiket!)
    missing_in_pdf = [b for b in excel_by_barcode if b not in matched_barcodes]
    return results, missing_in_pdf


# ----------------------------------------------------------------------------
# 4) RAPOR OLUSTURMA (EXCEL CIKTISI)
# ----------------------------------------------------------------------------
def build_report(results, missing_in_pdf, output_path):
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

    # Sutun genislikleri
    for c in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 20

    # Ozet sayfasi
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

    wb.save(output_path)
    return total_mismatches


# ----------------------------------------------------------------------------
# MAIN
# ----------------------------------------------------------------------------
if __name__ == "__main__":
    pdf_path = sys.argv[1] if len(sys.argv) > 1 else "etiket.pdf"
    excel_path = sys.argv[2] if len(sys.argv) > 2 else "Fiyat_Etiket_Raporu_-_PriceReport2026072309394181.xlsx"
    output_path = sys.argv[3] if len(sys.argv) > 3 else "Karsilastirma_Raporu.xlsx"

    print(f"PDF okunuyor: {pdf_path}")
    pdf_labels = extract_labels_from_pdf(pdf_path)
    print(f"  -> {len(pdf_labels)} etiket bulundu")

    print(f"Excel okunuyor: {excel_path}")
    excel_rows = load_excel_rows(excel_path)
    print(f"  -> {len(excel_rows)} siparis satiri bulundu")

    results, missing_in_pdf = compare_records(pdf_labels, excel_rows)
    mismatches = build_report(results, missing_in_pdf, output_path)

    print(f"\nRapor olusturuldu: {output_path}")
    print(f"Toplam uyumsuzluk: {mismatches}")
    if mismatches == 0:
        print("SONUC: Tum alanlar uyumlu, basima gonderilebilir.")
    else:
        print("SONUC: Uyumsuzluk bulundu, INCELE!")
