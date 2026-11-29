#!/usr/bin/env python3
"""
PEMS-UZ: PROJECT EQUIPMENT MANAGEMENT SYSTEM (UZBEKISTAN)
Developed by: Abdiyev Salimkhon Sanjar ugli
Система учёта, распределения, поступления, передачи, мониторинга и инвентаризации оборудования (АБР / АБИИ).
Generates Project_Inventory_UZ_EN.xlsx matching user's template specifications for Лист1, Лист2, and Лист3.
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

FILE = "Project_Inventory_UZ_EN.xlsx"

# Sheet 2: 59 Headers (B2:BH2)
SHEET2_HEADERS = [
    "No. ",
    "Tovar (xizmat)lar nomi / Product's name ",
    "Bir komplekt tarkibiga quyidagilar kiradi / One set includes",
    "Ishlab chiqarilgan yili / Year of Manufacture",
    "Seriya raqami / Serial number ",
    "Ishlab chiqaruvchi / \nName of Manufacturer ",
    "Ishlab chiqarilgan mamlakat / Country of Manufacture",
    "Modeli / Model",
    "Yetkazib beruvchi / Supplier ",
    "O‘lchov birligi / Unit",
    "Miqdori / Q-ty",
    "Narxi / Unit cost (AQSh dollarida / in USD)",
    "Yetkazib berish qiymati / Total (AQSh dollarida / in USD)",
    "Narxi / Unit cost (O'zR so'mida / in UZS)",
    "Yetkazib berish qiymati / Total (O'zR so'mida / in UZS)",
    "Tovarlarga tegishli qo‘shimcha xizmatlar narxi / Cost of Ancillary Services Related to Goods (AQSh dollarida / in USD)",
    "Tovarlarga tegishli qo‘shimcha xizmatlar narxi / Cost of Ancillary Services Related to Goods (O'zR so'mida / in UZS)",
    "Mamlakat ichidagi barcha logistika xizmatlari qiymati / Cost of All Domestic Logistics Services (AQSh dollarida / in USD)",
    "Mamlakat ichidagi barcha logistika xizmatlari qiymati / Cost of All Domestic Logistics Services (O'zR so'mida / in UZS)",
    "Havo transportida tashish qiymati / Air Freight Cost (AQSh dollarida / in USD)",
    "Havo transportida tashish qiymati / Air Freight Cost (O'zR so'mida / in UZS)",
    "Sug‘urta qiymati / Insurance Cost (AQSh dollarida / in USD)",
    "Sug‘urta qiymati / Insurance Cost (O'zR so'mida / in UZS)",
    "Qadoqlash qiymati / Packaging Cost (AQSh dollarida / in USD)",
    "Qadoqlash qiymati / Packaging Cost (O'zR so'mida / in UZS)",
    "Shartnomaning umumiy summasi / Total Contract Amount (AQSh dollarida / in USD)",
    "Shartnomaning umumiy summasi / Total Contract Amount (O'zR so'mida / in UZS)",
    "Shartnoma raqami / Contract Number",
    "Shartnoma tuzilgan sana / Contract Date",
    "Uskunaning kelib tushgan sanasi (Yuk bojxona deklaratsiyasi №40) / Equipment Receipt Date (Cargo Customs Declaration No. 40)",
    "Kafolat muddati / Warranty Period",
    "Transfer raqami / Transfer No.",
    "Viloyat / Region",
    "Sanepidqo‘m va uning tizimidagi hududiy boshqarmalar, tuman (shahar) bo‘limlari, ilmiy-tadqiqot institutlari va markazlar / Sanitary and Epidemiological Committee (Sanepidqo‘m) and its regional departments, district (city) divisions, research institutes and centers",
    "STIR / TIN ",
    "Seriya raqami / Serial number ",
    "Inventar raqami / Inventory No.",
    "Joylashgan joyi / Location",
    "O‘lchov birligi / Unit",
    "Miqdori / Q-ty",
    "Narxi / Unit cost (AQSh dollarida / in USD)",
    "Yetkazib berish qiymati / Total (AQSh dollarida / in USD)",
    "Narxi / Unit cost (O'zR so'mida / in UZS)",
    "Yetkazib berish qiymati / Total (O'zR so'mida / in UZS)",
    "Tovarlarga tegishli qo‘shimcha xizmatlar narxi / Cost of Ancillary Services Related to Goods (AQSh dollarida / in USD)",
    "Tovarlarga tegishli qo‘shimcha xizmatlar narxi / Cost of Ancillary Services Related to Goods (O'zR so'mida / in UZS)",
    "Mamlakat ichidagi barcha logistika xizmatlari qiymati / Cost of All Domestic Logistics Services (AQSh dollarida / in USD)",
    "Mamlakat ichidagi barcha logistika xizmatlari qiymati / Cost of All Domestic Logistics Services (O'zR so'mida / in UZS)",
    "Havo transportida tashish qiymati / Air Freight Cost (AQSh dollarida / in USD)",
    "Havo transportida tashish qiymati / Air Freight Cost (O'zR so'mida / in UZS)",
    "Sug‘urta qiymati / Insurance Cost (AQSh dollarida / in USD)",
    "Sug‘urta qiymati / Insurance Cost (O'zR so'mida / in UZS)",
    "Qadoqlash qiymati / Packaging Cost (AQSh dollarida / in USD)",
    "Qadoqlash qiymati / Packaging Cost (O'zR so'mida / in UZS)",
    "Dalolatnomaning umumiy summasi / Total Amount of the Certificate (AQSh dollarida / in USD)",
    "Dalolatnomaning umumiy summasi / Total Amount of the Certificate (O'zR so'mida / in UZS)",
    "Dalolatnomaning raqami / Certificate Number",
    "Dalolatnoma sanasi / Certificate Date",
    "Moddiy javobgar shaxsning F.I.Sh. / Full Name of the Person in Charge of Material Assets"
]

# Sheet 3: 48 Headers (B2:AW2)
SHEET3_HEADERS = [
    "T/r / No.",
    "Shartnoma raqami / Contract Number",
    "Shartnoma tuzilgan sana / Contract Date",
    "Transfer raqami / Transfer Number",
    "Transfer sanasi / Transfer Date",
    "Tovar (uskuna) nomi / Goods (Equipment) Description",
    "Bir komplekt tarkibi / Components Included in One Set",
    "Ishlab chiqarilgan yili / Year of Manufacture",
    "Seriya raqami / Serial Number",
    "Ishlab chiqaruvchi nomi / Manufacturer",
    "Kelib chiqish mamlakati / Country of Origin",
    "Modeli / Model",
    "Yetkazib beruvchi nomi / Supplier",
    "O‘lchov birligi / Unit of Measure",
    "Miqdori / Quantity",
    "Bir birlik narxi (AQSh dollarida) / Unit Price (USD)",
    "Jami tovar qiymati (AQSh dollarida) / Total Goods Value (USD)",
    "Bir birlik narxi (O‘zbekiston so‘mida) Unit Price (UZS)",
    "Jami tovar qiymati (O‘zbekiston so‘mida) / Total Goods Value (UZS)\n",
    "Tovarlarga tegishli qo‘shimcha xizmatlar qiymati (USD) / Ancillary Services Cost (USD)",
    "Tovarlarga tegishli qo‘shimcha xizmatlar qiymati (UZS) / Ancillary Services Cost (UZS)",
    "Mamlakat ichidagi logistika xizmatlari qiymati (USD) / Domestic Logistics Cost (USD)",
    "Mamlakat ichidagi logistika xizmatlari qiymati (UZS) / Domestic Logistics Cost (UZS)",
    "Havo transportida tashish qiymati (USD) / Air Freight Cost (USD)",
    "Havo transportida tashish qiymati (UZS) / Air Freight Cost (UZS)",
    "Sug‘urta qiymati (USD) / Insurance Cost (USD)",
    "Sug‘urta qiymati (UZS) / Insurance Cost (UZS)",
    "Qadoqlash qiymati (USD) / Packaging Cost (USD)",
    "Qadoqlash qiymati (UZS) / Packaging Cost (UZS)",
    "Shartnomaning umumiy summasi (USD) / Total Contract Amount (USD)",
    "Shartnomaning umumiy summasi (UZS) / Total Contract Amount (UZS)",
    "Kafolat muddati / Warranty Period ",
    "Topshirish-qabul qilish dalolatnomasi raqami / Handover and Acceptance Certificate No.",
    "Dalolatnoma sanasi / Certificate Date",
    "Viloyat / Region",
    "Qabul qiluvchi tashkilot / Receiving Organization",
    "Tashkilotning STIR raqami / Organization's TIN",
    "Tarkibiy bo‘linma / laboratoriya / Department / Laboratory",
    "Topshirilgan miqdor / Quantity Transferred",
    "Dalolatnoma bo‘yicha umumiy qiymat (USD) / Total Value under the Certificate (USD)",
    "Dalolatnoma bo‘yicha umumiy qiymat (UZS) / Total Value under the Certificate (UZS)",
    "Seriya raqami / Serial Number",
    "Inventar raqami /Inventory Number",
    "Hisob bo‘yicha miqdori / Book Quantity",
    "Haqiqiy mavjud miqdori / Actual Quantity",
    "Inventarizatsiya natijasidagi farq / Inventory Discrepancy",
    "Texnik holati / Technical Condition",
    "Moddiy javobgar shaxsning F.I.Sh. / Full Name of the Person Responsible for Material Assets"
]

SHEET2_WIDTHS = {
    'A': 3, 'B': 5, 'C': 22, 'D': 25, 'E': 22, 'F': 16, 'G': 22, 'H': 20, 'I': 10,
    'J': 18, 'K': 18, 'L': 14, 'M': 20, 'N': 22, 'O': 14, 'P': 18, 'Q': 20, 'R': 15,
    'S': 20, 'T': 20, 'U': 16, 'V': 15, 'W': 10, 'X': 15, 'Y': 11, 'Z': 15, 'AA': 15,
    'AB': 15, 'AC': 13, 'AD': 12, 'AE': 15, 'AF': 11, 'AG': 12, 'AH': 15, 'AI': 26,
    'AJ': 12, 'AK': 24, 'AL': 15, 'AM': 15, 'AN': 11, 'AO': 14, 'AP': 15, 'AQ': 15,
    'AR': 15, 'AS': 15, 'AT': 15, 'AU': 15, 'AV': 12, 'AW': 15, 'AX': 15, 'AY': 15,
    'AZ': 15, 'BA': 15, 'BB': 15, 'BC': 15, 'BD': 15, 'BE': 15, 'BF': 15, 'BG': 15, 'BH': 14
}

SHEET3_WIDTHS = {
    'A': 10, 'B': 14, 'C': 15, 'D': 14, 'E': 14, 'F': 14, 'G': 22, 'H': 22, 'I': 14,
    'J': 12, 'K': 15, 'L': 14, 'M': 14, 'N': 15, 'O': 14, 'P': 14, 'Q': 14, 'R': 15,
    'S': 15, 'T': 15, 'U': 14, 'V': 14, 'W': 14, 'X': 14, 'Y': 14, 'Z': 14, 'AA': 14,
    'AB': 14, 'AC': 14, 'AD': 14, 'AE': 15, 'AF': 15, 'AG': 14, 'AH': 15, 'AI': 14,
    'AJ': 15, 'AK': 14, 'AL': 12, 'AM': 16, 'AN': 12, 'AO': 15, 'AP': 15, 'AQ': 14,
    'AR': 14, 'AS': 14, 'AT': 14, 'AU': 14, 'AV': 14, 'AW': 15, 'AX': 14
}

# Project sample dataset for Sheet 2 & 3
SAMPLE_RECORDS = [
    {
        "t_r": 1,
        "contractNo": "ADB-MED-G01/2024",
        "contractDate": "2024-03-15",
        "transferNo": "TRF-2024-001",
        "transferDate": "2024-07-02",
        "goodsDescription": "Real-Time PCR tahlil uskunasi komplekti (CFX96 Touch Deep Well)",
        "componentsIncluded": "Amplifikator bloki, 96-o'rinli optik modul, kompyuter-ishchi stansiya, UPS 3kVA, dasturiy ta'minot",
        "yearOfManufacture": 2024,
        "serialNumber": "BR-PCR-98214-01",
        "manufacturer": "Bio-Rad Laboratories Inc.",
        "countryOfOrigin": "AQSh / USA",
        "model": "CFX96 Touch Deep Well",
        "supplier": "Bio-Rad Laboratories Inc. & OOO MedPribor Servis",
        "unit": "komplekt",
        "quantity": 14,
        "unitPriceUsd": 38500,
        "totalGoodsValueUsd": 539000,
        "unitPriceUzs": 494725000,
        "totalGoodsValueUzs": 6926150000,
        "ancillaryUsd": 12000,
        "ancillaryUzs": 154200000,
        "logisticsUsd": 6500,
        "logisticsUzs": 83525000,
        "airFreightUsd": 18400,
        "airFreightUzs": 236440000,
        "insuranceUsd": 4200,
        "insuranceUzs": 53970000,
        "packagingUsd": 2800,
        "packagingUzs": 35980000,
        "receiptDate": "2024-06-15",
        "warrantyPeriod": "36 oy / 36 months",
        "actNo": "ACT-01/2024",
        "actDate": "2024-07-05",
        "region": "Samarqand viloyati",
        "institution": "Sanitariya-epidemiologik osoyishtalik Samarqand viloyati boshqarmasi",
        "tin": "201482910",
        "department": "PZR va virusologik diagnostika laboratoriyasi, 204-xona",
        "transferredQty": 1,
        "invNumber": "INV-SAM-00421",
        "actualQty": 1,
        "condition": "Ishga yaroqli / Operational",
        "responsiblePerson": "Jo'rayev Olimjon Hamidovich"
    },
    {
        "t_r": 2,
        "contractNo": "ADB-MED-G01/2024",
        "contractDate": "2024-03-15",
        "transferNo": "TRF-2024-001",
        "transferDate": "2024-07-02",
        "goodsDescription": "Real-Time PCR tahlil uskunasi komplekti (CFX96 Touch Deep Well)",
        "componentsIncluded": "Amplifikator bloki, 96-o'rinli optik modul, kompyuter-ishchi stansiya, UPS 3kVA",
        "yearOfManufacture": 2024,
        "serialNumber": "BR-PCR-98214-02",
        "manufacturer": "Bio-Rad Laboratories Inc.",
        "countryOfOrigin": "AQSh / USA",
        "model": "CFX96 Touch Deep Well",
        "supplier": "Bio-Rad Laboratories Inc. & OOO MedPribor Servis",
        "unit": "komplekt",
        "quantity": 14,
        "unitPriceUsd": 38500,
        "totalGoodsValueUsd": 539000,
        "unitPriceUzs": 494725000,
        "totalGoodsValueUzs": 6926150000,
        "ancillaryUsd": 12000,
        "ancillaryUzs": 154200000,
        "logisticsUsd": 6500,
        "logisticsUzs": 83525000,
        "airFreightUsd": 18400,
        "airFreightUzs": 236440000,
        "insuranceUsd": 4200,
        "insuranceUzs": 53970000,
        "packagingUsd": 2800,
        "packagingUzs": 35980000,
        "receiptDate": "2024-06-15",
        "warrantyPeriod": "36 oy / 36 months",
        "actNo": "ACT-02/2024",
        "actDate": "2024-07-07",
        "region": "Farg'ona viloyati",
        "institution": "Sanitariya-epidemiologik osoyishtalik Farg'ona viloyati boshqarmasi",
        "tin": "202391048",
        "department": "Molekulyar-genetik tahlil laboratoriyasi, 14-xona",
        "transferredQty": 1,
        "invNumber": "INV-FAR-00389",
        "actualQty": 1,
        "condition": "Ishga yaroqli / Operational",
        "responsiblePerson": "Soliyev Bobur Malikovich"
    },
    {
        "t_r": 3,
        "contractNo": "AIIB-LAB-G02/2024",
        "contractDate": "2024-04-10",
        "transferNo": "TRF-2024-002",
        "transferDate": "2024-07-18",
        "goodsDescription": "Yuqori unumli suyuqlik xromatografi (Agilent 1260 Infinity II)",
        "componentsIncluded": "Kvaternar nasos, multisampler, ustun termostati, DAD detektori, OpenLab litsenziyasi",
        "yearOfManufacture": 2024,
        "serialNumber": "AG-HPLC-44102-01",
        "manufacturer": "Agilent Technologies Germany GmbH",
        "countryOfOrigin": "Germaniya / Germany",
        "model": "1260 Infinity II Quaternary",
        "supplier": "Agilent Technologies & Spektr-Analitika MChJ",
        "unit": "komplekt",
        "quantity": 7,
        "unitPriceUsd": 64200,
        "totalGoodsValueUsd": 449400,
        "unitPriceUzs": 824970000,
        "totalGoodsValueUzs": 5774790000,
        "ancillaryUsd": 9500,
        "ancillaryUzs": 122075000,
        "logisticsUsd": 5200,
        "logisticsUzs": 66820000,
        "airFreightUsd": 14100,
        "airFreightUzs": 181185000,
        "insuranceUsd": 3800,
        "insuranceUzs": 48830000,
        "packagingUsd": 2100,
        "packagingUzs": 26985000,
        "receiptDate": "2024-07-08",
        "warrantyPeriod": "24 oy / 24 months",
        "actNo": "ACT-03/2024",
        "actDate": "2024-07-22",
        "region": "Toshkent shahri",
        "institution": "Respublika Sanitariya-epidemiologik osoyishtalik milliy referens laboratoriyasi",
        "tin": "200841920",
        "department": "Oziq-ovqat va suv toksikologiyasi bo'limi, 108-xona",
        "transferredQty": 1,
        "invNumber": "INV-TAS-REF-0012",
        "actualQty": 1,
        "condition": "Foydalanishga topshirilgan / Commissioned",
        "responsiblePerson": "Karimov Alisher Zokirovich"
    },
    {
        "t_r": 4,
        "contractNo": "ADB-SAFE-G03/2024",
        "contractDate": "2024-05-02",
        "transferNo": "TRF-2024-003",
        "transferDate": "2024-08-02",
        "goodsDescription": "Biosavfsizlik laminar shkafi II sinf A2 (Esco Labculture)",
        "componentsIncluded": "HEPA filtrlar, UV sterilizatsiya lampasi, stend, mikroprotsessorli boshqaruv paneli",
        "yearOfManufacture": 2024,
        "serialNumber": "ESCO-BSC-77821-05",
        "manufacturer": "Esco Micro Pte Ltd",
        "countryOfOrigin": "Singapur / Singapore",
        "model": "LA2-4A1-E",
        "supplier": "Esco Micro Pte Ltd & MedTech Service MChJ",
        "unit": "dona",
        "quantity": 28,
        "unitPriceUsd": 8900,
        "totalGoodsValueUsd": 249200,
        "unitPriceUzs": 114365000,
        "totalGoodsValueUzs": 3202220000,
        "ancillaryUsd": 6000,
        "ancillaryUzs": 77100000,
        "logisticsUsd": 7800,
        "logisticsUzs": 100230000,
        "airFreightUsd": 11200,
        "airFreightUzs": 143920000,
        "insuranceUsd": 2200,
        "insuranceUzs": 28270000,
        "packagingUsd": 1900,
        "packagingUzs": 24415000,
        "receiptDate": "2024-07-24",
        "warrantyPeriod": "36 oy / 36 months",
        "actNo": "ACT-04/2024",
        "actDate": "2024-08-06",
        "region": "Buxoro viloyati",
        "institution": "Sanitariya-epidemiologik osoyishtalik Buxoro viloyati boshqarmasi",
        "tin": "201948201",
        "department": "O'ta xavfli yuqumli kasalliklar laboratoriyasi",
        "transferredQty": 2,
        "invNumber": "INV-BUX-00215",
        "actualQty": 2,
        "condition": "Ishga yaroqli / Operational",
        "responsiblePerson": "Saidov Kamol Jamolovich"
    }
]

def build_workbook():
    wb = Workbook()

    border_thin = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='thin', color='CBD5E1')
    )

    # =========================================================================
    # SHEET 1: Лист1 (Title Sheet matching template)
    # =========================================================================
    ws1 = wb.active
    ws1.title = "Лист1"
    ws1.row_dimensions[3].height = 75.0

    c2_cell = ws1.cell(2, 3, "Developed by: Abdiyev Salimkhon Sanjar ugli")
    c2_cell.font = Font(name="Calibri", size=11, bold=True, color="163A5F")

    desc_text = (
        "PEMS-UZ\n"
        "PROJECT EQUIPMENT MANAGEMENT SYSTEM\n"
        "UZBEKISTAN\n\n"
        "Система учёта поступления, выдачи и расходования оборудования в рамках проекта АБР / АБИИ."
    )
    c3_cell = ws1.cell(3, 3, desc_text)
    c3_cell.font = Font(name="Calibri", size=11, bold=False)
    c3_cell.alignment = Alignment(wrap_text=True, vertical="top")

    ws1.column_dimensions['A'].width = 4
    ws1.column_dimensions['B'].width = 6
    ws1.column_dimensions['C'].width = 85

    # =========================================================================
    # SHEET 2: Лист2 (59 Columns Contract-Handover Registry)
    # =========================================================================
    ws2 = wb.create_sheet("Лист2")
    ws2.row_dimensions[2].height = 180.0

    # Apply column widths
    for col, width in SHEET2_WIDTHS.items():
        ws2.column_dimensions[col].width = width

    header_font_s2 = Font(name="Times New Roman", size=10, bold=True, color="FFFFFF")
    header_fill_s2 = PatternFill(start_color="0070C0", end_color="0070C0", fill_type="solid")

    for idx, title in enumerate(SHEET2_HEADERS, start=2):
        cell = ws2.cell(2, idx, title)
        cell.font = header_font_s2
        cell.fill = header_fill_s2
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_thin

    # Fill sample rows
    for r_idx, rec in enumerate(SAMPLE_RECORDS, start=3):
        ws2.row_dimensions[r_idx].height = 45.0
        row_vals = [
            rec["t_r"],
            rec["goodsDescription"],
            rec["componentsIncluded"],
            rec["yearOfManufacture"],
            rec["serialNumber"],
            rec["manufacturer"],
            rec["countryOfOrigin"],
            rec["model"],
            rec["supplier"],
            rec["unit"],
            rec["quantity"],
            rec["unitPriceUsd"],
            rec["totalGoodsValueUsd"],
            rec["unitPriceUzs"],
            rec["totalGoodsValueUzs"],
            rec["ancillaryUsd"],
            rec["ancillaryUzs"],
            rec["logisticsUsd"],
            rec["logisticsUzs"],
            rec["airFreightUsd"],
            rec["airFreightUzs"],
            rec["insuranceUsd"],
            rec["insuranceUzs"],
            rec["packagingUsd"],
            rec["packagingUzs"],
            rec["totalGoodsValueUsd"] + rec["ancillaryUsd"] + rec["logisticsUsd"] + rec["airFreightUsd"] + rec["insuranceUsd"] + rec["packagingUsd"],
            rec["totalGoodsValueUzs"] + rec["ancillaryUzs"] + rec["logisticsUzs"] + rec["airFreightUzs"] + rec["insuranceUzs"] + rec["packagingUzs"],
            rec["contractNo"],
            rec["contractDate"],
            rec["receiptDate"],
            rec["warrantyPeriod"],
            rec["transferNo"],
            rec["region"],
            rec["institution"],
            rec["tin"],
            rec["serialNumber"],
            rec["invNumber"],
            rec["department"],
            rec["unit"],
            rec["transferredQty"],
            rec["unitPriceUsd"],
            rec["transferredQty"] * rec["unitPriceUsd"],
            rec["unitPriceUzs"],
            rec["transferredQty"] * rec["unitPriceUzs"],
            rec["ancillaryUsd"],
            rec["ancillaryUzs"],
            rec["logisticsUsd"],
            rec["logisticsUzs"],
            rec["airFreightUsd"],
            rec["airFreightUzs"],
            rec["insuranceUsd"],
            rec["insuranceUzs"],
            rec["packagingUsd"],
            rec["packagingUzs"],
            (rec["transferredQty"] * rec["unitPriceUsd"]) + rec["ancillaryUsd"] + rec["logisticsUsd"] + rec["airFreightUsd"] + rec["insuranceUsd"] + rec["packagingUsd"],
            (rec["transferredQty"] * rec["unitPriceUzs"]) + rec["ancillaryUzs"] + rec["logisticsUzs"] + rec["airFreightUzs"] + rec["insuranceUzs"] + rec["packagingUzs"],
            rec["actNo"],
            rec["actDate"],
            rec["responsiblePerson"]
        ]
        for c_idx, val in enumerate(row_vals, start=2):
            c = ws2.cell(r_idx, c_idx, val)
            c.font = Font(name="Times New Roman", size=10)
            c.border = border_thin
            if isinstance(val, (int, float)):
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # =========================================================================
    # SHEET 3: Лист3 (48 Columns Master Registry with Formulas & Summary)
    # =========================================================================
    ws3 = wb.create_sheet("Лист3")
    ws3.row_dimensions[2].height = 140.0

    for col, width in SHEET3_WIDTHS.items():
        ws3.column_dimensions[col].width = width

    header_font_s3 = Font(name="Calibri", size=10, bold=True)
    header_fill_s3 = PatternFill(start_color="F2F4F7", end_color="F2F4F7", fill_type="solid")

    for idx, title in enumerate(SHEET3_HEADERS, start=2):
        cell = ws3.cell(2, idx, title)
        cell.font = header_font_s3
        cell.fill = header_fill_s3
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_thin

    # Populate rows with formulas exactly as specified in template
    # AE = =+R{r}+U{r}+W{r}+Y{r}+AA{r}+AC{r}
    # AF = =+S{r}+V{r}+X{r}+Z{r}+AB{r}+AD{r}
    # AO = =AN{r}*Q{r}
    # AP = =AN{r}*R{r}
    # AS = =+AN{r}
    # AU = =+AS{r}-AT{r}
    start_row = 3
    end_row = start_row + len(SAMPLE_RECORDS) - 1

    for idx, rec in enumerate(SAMPLE_RECORDS, start=start_row):
        r = idx
        ws3.row_dimensions[r].height = 40.0
        ws3.cell(r, 2, rec["t_r"]) # B: T/r
        ws3.cell(r, 3, rec["contractNo"]) # C: Shartnoma raqami
        ws3.cell(r, 4, rec["contractDate"]) # D: Shartnoma tuzilgan sana
        ws3.cell(r, 5, rec["transferNo"]) # E: Transfer raqami
        ws3.cell(r, 6, rec["transferDate"]) # F: Transfer sanasi
        ws3.cell(r, 7, rec["goodsDescription"]) # G: Tovar (uskuna) nomi
        ws3.cell(r, 8, rec["componentsIncluded"]) # H: Bir komplekt tarkibi
        ws3.cell(r, 9, rec["yearOfManufacture"]) # I: Ishlab chiqarilgan yili
        ws3.cell(r, 10, rec["serialNumber"]) # J: Seriya raqami
        ws3.cell(r, 11, rec["manufacturer"]) # K: Ishlab chiqaruvchi nomi
        ws3.cell(r, 12, rec["countryOfOrigin"]) # L: Kelib chiqish mamlakati
        ws3.cell(r, 13, rec["model"]) # M: Modeli
        ws3.cell(r, 14, rec["supplier"]) # N: Yetkazib beruvchi nomi
        ws3.cell(r, 15, rec["unit"]) # O: O‘lchov birligi
        ws3.cell(r, 16, rec["quantity"]) # P: Miqdori
        ws3.cell(r, 17, rec["unitPriceUsd"]) # Q: Bir birlik narxi (AQSh dollarida)
        ws3.cell(r, 18, rec["totalGoodsValueUsd"]) # R: Jami tovar qiymati (AQSh dollarida)
        ws3.cell(r, 19, rec["unitPriceUzs"]) # S: Bir birlik narxi (UZS)
        ws3.cell(r, 20, rec["totalGoodsValueUzs"]) # T: Jami tovar qiymati (UZS)
        ws3.cell(r, 21, rec["ancillaryUsd"]) # U: Qo'shimcha xizmatlar (USD)
        ws3.cell(r, 22, rec["ancillaryUzs"]) # V: Qo'shimcha xizmatlar (UZS)
        ws3.cell(r, 23, rec["logisticsUsd"]) # W: Logistika (USD)
        ws3.cell(r, 24, rec["logisticsUzs"]) # X: Logistika (UZS)
        ws3.cell(r, 25, rec["airFreightUsd"]) # Y: Havo transporti (USD)
        ws3.cell(r, 26, rec["airFreightUzs"]) # Z: Havo transporti (UZS)
        ws3.cell(r, 27, rec["insuranceUsd"]) # AA: Sug'urta (USD)
        ws3.cell(r, 28, rec["insuranceUzs"]) # AB: Sug'urta (UZS)
        ws3.cell(r, 29, rec["packagingUsd"]) # AC: Qadoqlash (USD)
        ws3.cell(r, 30, rec["packagingUzs"]) # AD: Qadoqlash (UZS)

        # Formula cells:
        ws3.cell(r, 31, f"=+R{r}+U{r}+W{r}+Y{r}+AA{r}+AC{r}") # AE
        ws3.cell(r, 32, f"=+S{r}+V{r}+X{r}+Z{r}+AB{r}+AD{r}") # AF

        ws3.cell(r, 33, rec["warrantyPeriod"]) # AG: Kafolat muddati
        ws3.cell(r, 34, rec["actNo"]) # AH: Topshirish-qabul qilish dalolatnomasi raqami
        ws3.cell(r, 35, rec["actDate"]) # AI: Dalolatnoma sanasi
        ws3.cell(r, 36, rec["region"]) # AJ: Viloyat
        ws3.cell(r, 37, rec["institution"]) # AK: Qabul qiluvchi tashkilot
        ws3.cell(r, 38, rec["tin"]) # AL: Tashkilotning STIR raqami
        ws3.cell(r, 39, rec["department"]) # AM: Tarkibiy bo'linma / laboratoriya
        ws3.cell(r, 40, rec["transferredQty"]) # AN: Topshirilgan miqdor

        # Formula cells for handover totals:
        ws3.cell(r, 41, f"=AN{r}*Q{r}") # AO: Dalolatnoma bo'yicha qiymat USD
        ws3.cell(r, 42, f"=AN{r}*R{r}") # AP: Dalolatnoma bo'yicha qiymat UZS (formula matching template)

        ws3.cell(r, 43, rec["serialNumber"]) # AQ: Seriya raqami
        ws3.cell(r, 44, rec["invNumber"]) # AR: Inventar raqami

        # Formula cell for book quantity:
        ws3.cell(r, 45, f"=+AN{r}") # AS: Hisob bo'yicha miqdori
        ws3.cell(r, 46, rec["actualQty"]) # AT: Haqiqiy mavjud miqdori

        # Formula cell for discrepancy:
        ws3.cell(r, 47, f"=+AS{r}-AT{r}") # AU: Inventarizatsiya farqi

        ws3.cell(r, 48, rec["condition"]) # AV: Texnik holati
        ws3.cell(r, 49, rec["responsiblePerson"]) # AW: Moddiy javobgar shaxs

        for c_idx in range(2, 50):
            c = ws3.cell(r, c_idx)
            c.font = Font(name="Calibri", size=10)
            c.border = border_thin
            if c_idx in [2, 9, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 40, 41, 42, 45, 46, 47]:
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # Summary Row: Всего (Row 5 or end_row + 1)
    tot_row = end_row + 1
    ws3.row_dimensions[tot_row].height = 28.0

    total_fill = PatternFill(start_color="0070C0", end_color="0070C0", fill_type="solid")
    total_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    # Fill all columns across total row
    for c_idx in range(2, 50):
        c = ws3.cell(tot_row, c_idx)
        c.fill = total_fill
        c.font = total_font
        c.border = border_thin

    ws3.cell(tot_row, 2, "Всего") # B
    ws3.cell(tot_row, 2).alignment = Alignment(horizontal="center", vertical="center")

    sum_cols = ['P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AO', 'AP', 'AS', 'AT', 'AU']
    for col_let in sum_cols:
        cell = ws3[f"{col_let}{tot_row}"]
        cell.value = f"=SUM({col_let}{start_row}:{col_let}{end_row})"
        cell.alignment = Alignment(horizontal="right", vertical="center")

    # =========================================================================
    # Additional Analytical Sheets for Comprehensive System Integrity
    # =========================================================================
    # 4. TEO Allocation Sheet
    ws4 = wb.create_sheet("1_TEO_Taqsimoti")
    ws4.append(["PEMS-UZ: ТЭО ТАҚСИМОТИ ВА РЕЖАЛАШТИРИШ / FEASIBILITY STUDY ALLOCATION"])
    ws4.append(["Loyiha / Project:", "PEMS-UZ (ADB / AIIB) | Dev: Abdiyev Salimkhon Sanjar ugli"])
    ws4.append(["Asos hujjati:", "PQ-3818 (16.10.2023) | TEO-ADB/AIIB-2023/V4"])
    ws4.append([])
    ws4.append(["№", "Prezident qarori", "TEO hujjati", "Uskuna kodi", "Uskuna nomi", "Tasdiqlangan miqdor", "Hudud", "Qabul qiluvchi tashkilot", "Rejalashtirilgan", "Yetkazilgan", "Topshirilgan", "Qoldiq", "Narxi (USD)"])
    teo_samples = [
        [1, "PQ-3818", "TEO-ADB/AIIB-2023/V4", "EQP-PCR-01", "Real-Time PCR Amplifikatori", 14, "Samarqand viloyati", "Sanepidqo'm Samarqand", 2, 2, 2, 0, 38500],
        [2, "PQ-3818", "TEO-ADB/AIIB-2023/V4", "EQP-PCR-01", "Real-Time PCR Amplifikatori", 14, "Farg'ona viloyati", "Sanepidqo'm Farg'ona", 2, 2, 2, 0, 38500],
        [3, "PQ-3818", "TEO-ADB/AIIB-2023/V4", "EQP-HPLC-02", "Yuqori unumli suyuqlik xromatografi", 7, "Toshkent shahri", "Milliy referens laboratoriya", 2, 2, 2, 0, 64200],
        [4, "PQ-3818", "TEO-ADB/AIIB-2023/V4", "EQP-BSC-03", "Biosavfsizlik laminar shkafi II sinf A2", 28, "Buxoro viloyati", "Sanepidqo'm Buxoro", 4, 4, 4, 0, 8900]
    ]
    for row in teo_samples:
        ws4.append(row)

    wb.save(FILE)
    print(f"Workbook successfully created: {FILE}")

if __name__ == "__main__":
    build_workbook()
