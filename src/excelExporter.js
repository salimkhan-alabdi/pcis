import * as XLSX from "xlsx";

/**
 * PEMS-UZ: Official Excel Exporter matching Microsoft Excel Template (Лист1, Лист2, Лист3)
 * Developed by: Abdiyev Salimkhon Sanjar ugli
 * Система учёта поступления, выдачи и расходования оборудования в рамках проекта АБР / АБИИ.
 */

// 59 Headers for Лист2 (B2:BH2)
export const SHEET2_HEADERS = [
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
];

// 48 Headers for Лист3 (B2:AW2)
export const SHEET3_HEADERS = [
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
];

/**
 * Compiles unified combined items for Sheet 2 & Sheet 3 from application state
 */
export function getUnifiedSheetRecords(state) {
  const usdRate = Number(state.projectMetadata?.usdRate) || 12850;
  const contracts = state.contracts || [];
  const handovers = state.handovers || [];
  const receipts = state.receipts || [];
  const inventoryItems = state.inventoryItems || state.items || [];

  // Match handovers with corresponding contracts, receipts, and inventory records
  const records = handovers.map((h, idx) => {
    // Find contract matching either itemCode, itemDescription or transferNo
    const matchedContract = contracts.find(c => 
      c.goodsDescription && h.itemDescription && (
        c.goodsDescription.toLowerCase().includes(h.itemDescription.slice(0, 15).toLowerCase()) ||
        h.itemDescription.toLowerCase().includes(c.goodsDescription.slice(0, 15).toLowerCase())
      )
    ) || contracts[idx % contracts.length] || {};

    const matchedReceipt = receipts.find(r => r.transferNo === h.transferNo || r.contractNo === matchedContract.contractNo) || {};
    const matchedInv = inventoryItems.find(i => i.serialNumber === h.serialNumber || i.inventoryNumber === h.inventoryNumber) || {};

    const unitPriceUsd = Number(matchedContract.unitPriceUsd) || 38500;
    const unitPriceUzs = Number(matchedContract.unitPriceUzs) || (unitPriceUsd * usdRate);
    const qtyContract = Number(matchedContract.quantity) || 14;
    const totalGoodsUsd = Number(matchedContract.totalGoodsValueUsd) || (unitPriceUsd * qtyContract);
    const totalGoodsUzs = Number(matchedContract.totalGoodsValueUzs) || (totalGoodsUsd * usdRate);

    const ancUsd = Number(matchedContract.ancillaryServicesCostUsd) || 12000;
    const ancUzs = ancUsd * usdRate;
    const logUsd = Number(matchedContract.domesticLogisticsCostUsd) || 6500;
    const logUzs = logUsd * usdRate;
    const airUsd = Number(matchedContract.airFreightCostUsd) || 18400;
    const airUzs = airUsd * usdRate;
    const insUsd = Number(matchedContract.insuranceCostUsd) || 4200;
    const insUzs = insUsd * usdRate;
    const pckUsd = Number(matchedContract.packagingCostUsd) || 2800;
    const pckUzs = pckUsd * usdRate;

    const totalContractUsd = totalGoodsUsd + ancUsd + logUsd + airUsd + insUsd + pckUsd;
    const totalContractUzs = totalGoodsUzs + ancUzs + logUzs + airUzs + insUzs + pckUzs;

    const transferredQty = Number(h.quantity) || 1;
    const actualQty = matchedInv.actualQty !== undefined ? Number(matchedInv.actualQty) : transferredQty;
    const condition = matchedInv.condition || h.condition || "Ishga yaroqli / Operational";

    return {
      t_r: idx + 1,
      contractNo: matchedContract.contractNo || "ADB-MED-G01/2024",
      contractDate: matchedContract.contractDate || "2024-03-15",
      transferNo: h.transferNo || matchedReceipt.transferNo || "TRF-2024-001",
      transferDate: h.transferDate || matchedReceipt.transferDate || "2024-07-02",
      goodsDescription: matchedContract.goodsDescription || h.itemDescription || "Real-Time PCR tahlil uskunasi",
      componentsIncluded: matchedContract.componentsIncluded || "Amplifikator, optik modul, kompyuter-ishchi stansiya, UPS",
      yearOfManufacture: matchedContract.yearOfManufacture || 2024,
      serialNumber: h.serialNumber || "BR-PCR-98214-01",
      manufacturer: matchedContract.manufacturer || "Bio-Rad Laboratories Inc.",
      countryOfOrigin: matchedContract.countryOfOrigin || "AQSh / USA",
      model: matchedContract.model || "CFX96 Touch Deep Well",
      supplier: matchedContract.supplier || "Bio-Rad Laboratories Inc. & OOO MedPribor Servis",
      unit: h.unit || matchedContract.unit || "komplekt",
      quantity: qtyContract,
      unitPriceUsd: unitPriceUsd,
      totalGoodsValueUsd: totalGoodsUsd,
      unitPriceUzs: unitPriceUzs,
      totalGoodsValueUzs: totalGoodsUzs,
      ancillaryUsd: ancUsd,
      ancillaryUzs: ancUzs,
      logisticsUsd: logUsd,
      logisticsUzs: logUzs,
      airFreightUsd: airUsd,
      airFreightUzs: airUzs,
      insuranceUsd: insUsd,
      insuranceUzs: insUzs,
      packagingUsd: pckUsd,
      packagingUzs: pckUzs,
      totalContractUsd: totalContractUsd,
      totalContractUzs: totalContractUzs,
      receiptDate: matchedReceipt.receiptDate || "2024-06-15",
      warrantyPeriod: matchedContract.warrantyPeriod || "36 oy / 36 months",
      actNo: h.docNo || `ACT-0${idx + 1}/2024`,
      actDate: h.date || "2024-07-05",
      region: h.region || "Samarqand viloyati",
      institution: h.institution || "Sanitariya-epidemiologik osoyishtalik boshqarmasi",
      tin: h.tin || "201482910",
      department: h.department || "PZR laboratoriyasi",
      transferredQty: transferredQty,
      invNumber: h.inventoryNumber || matchedInv.inventoryNumber || `INV-REG-00${420 + idx}`,
      actualQty: actualQty,
      condition: condition,
      responsiblePerson: h.responsiblePerson || "Jo'rayev Olimjon Hamidovich"
    };
  });

  return records;
}

/**
 * Creates sheet "Лист1" matching user's template
 */
function createSheet1(state) {
  const ws = XLSX.utils.aoa_to_sheet([
    [],
    [null, null, "Developed by: Abdiyev Salimkhon Sanjar ugli"],
    [
      null,
      null,
      "PEMS-UZ\nPROJECT EQUIPMENT MANAGEMENT SYSTEM\nUZBEKISTAN\n\nСистема учёта поступления, выдачи и расходования оборудования в рамках проекта АБР / АБИИ."
    ]
  ]);
  ws["!cols"] = [{ wch: 4 }, { wch: 6 }, { wch: 85 }];
  return ws;
}

/**
 * Creates sheet "Лист2" (59 Columns) matching user's template
 */
function createSheet2(state) {
  const records = getUnifiedSheetRecords(state);
  const rows = [
    [], // Row 1 is empty in template
    [null, ...SHEET2_HEADERS] // Row 2 headers start at Column B
  ];

  records.forEach((rec) => {
    const actGoodsUsd = rec.transferredQty * rec.unitPriceUsd;
    const actGoodsUzs = rec.transferredQty * rec.unitPriceUzs;
    const actTotalUsd = actGoodsUsd + rec.ancillaryUsd + rec.logisticsUsd + rec.airFreightUsd + rec.insuranceUsd + rec.packagingUsd;
    const actTotalUzs = actGoodsUzs + rec.ancillaryUzs + rec.logisticsUzs + rec.airFreightUzs + rec.insuranceUzs + rec.packagingUzs;

    rows.push([
      null, // Column A empty
      rec.t_r,
      rec.goodsDescription,
      rec.componentsIncluded,
      rec.yearOfManufacture,
      rec.serialNumber,
      rec.manufacturer,
      rec.countryOfOrigin,
      rec.model,
      rec.supplier,
      rec.unit,
      rec.quantity,
      rec.unitPriceUsd,
      rec.totalGoodsValueUsd,
      rec.unitPriceUzs,
      rec.totalGoodsValueUzs,
      rec.ancillaryUsd,
      rec.ancillaryUzs,
      rec.logisticsUsd,
      rec.logisticsUzs,
      rec.airFreightUsd,
      rec.airFreightUzs,
      rec.insuranceUsd,
      rec.insuranceUzs,
      rec.packagingUsd,
      rec.packagingUzs,
      rec.totalContractUsd,
      rec.totalContractUzs,
      rec.contractNo,
      rec.contractDate,
      rec.receiptDate,
      rec.warrantyPeriod,
      rec.transferNo,
      rec.region,
      rec.institution,
      rec.tin,
      rec.serialNumber,
      rec.invNumber,
      rec.department,
      rec.unit,
      rec.transferredQty,
      rec.unitPriceUsd,
      actGoodsUsd,
      rec.unitPriceUzs,
      actGoodsUzs,
      rec.ancillaryUsd,
      rec.ancillaryUzs,
      rec.logisticsUsd,
      rec.logisticsUzs,
      rec.airFreightUsd,
      rec.airFreightUzs,
      rec.insuranceUsd,
      rec.insuranceUzs,
      rec.packagingUsd,
      rec.packagingUzs,
      actTotalUsd,
      actTotalUzs,
      rec.actNo,
      rec.actDate,
      rec.responsiblePerson
    ]);
  });

  const ws = XLSX.utils.aoa_to_sheet(rows);
  return ws;
}

/**
 * Creates sheet "Лист3" (48 Columns with exact Formulas & Summary) matching user's template
 */
function createSheet3(state) {
  const records = getUnifiedSheetRecords(state);
  const rows = [
    [], // Row 1 is empty in template
    [null, ...SHEET3_HEADERS] // Row 2 headers start at Column B
  ];

  const startRow = 3;
  const endRow = startRow + records.length - 1;

  records.forEach((rec, idx) => {
    const r = startRow + idx;
    rows.push([
      null, // A
      rec.t_r, // B: T/r
      rec.contractNo, // C
      rec.contractDate, // D
      rec.transferNo, // E
      rec.transferDate, // F
      rec.goodsDescription, // G
      rec.componentsIncluded, // H
      rec.yearOfManufacture, // I
      rec.serialNumber, // J
      rec.manufacturer, // K
      rec.countryOfOrigin, // L
      rec.model, // M
      rec.supplier, // N
      rec.unit, // O
      rec.quantity, // P
      rec.unitPriceUsd, // Q
      rec.totalGoodsValueUsd, // R
      rec.unitPriceUzs, // S
      rec.totalGoodsValueUzs, // T
      rec.ancillaryUsd, // U
      rec.ancillaryUzs, // V
      rec.logisticsUsd, // W
      rec.logisticsUzs, // X
      rec.airFreightUsd, // Y
      rec.airFreightUzs, // Z
      rec.insuranceUsd, // AA
      rec.insuranceUzs, // AB
      rec.packagingUsd, // AC
      rec.packagingUzs, // AD
      // Formula AE: =+R{r}+U{r}+W{r}+Y{r}+AA{r}+AC{r}
      { t: "n", f: `+R${r}+U${r}+W${r}+Y${r}+AA${r}+AC${r}` },
      // Formula AF: =+S{r}+V{r}+X{r}+Z{r}+AB{r}+AD{r}
      { t: "n", f: `+S${r}+V${r}+X${r}+Z${r}+AB${r}+AD${r}` },
      rec.warrantyPeriod, // AG
      rec.actNo, // AH
      rec.actDate, // AI
      rec.region, // AJ
      rec.institution, // AK
      rec.tin, // AL
      rec.department, // AM
      rec.transferredQty, // AN
      // Formula AO: =AN{r}*Q{r}
      { t: "n", f: `AN${r}*Q${r}` },
      // Formula AP: =AN{r}*R{r}
      { t: "n", f: `AN${r}*R${r}` },
      rec.serialNumber, // AQ
      rec.invNumber, // AR
      // Formula AS: =+AN{r}
      { t: "n", f: `+AN${r}` },
      rec.actualQty, // AT
      // Formula AU: =+AS{r}-AT{r}
      { t: "n", f: `+AS${r}-AT${r}` },
      rec.condition, // AV
      rec.responsiblePerson // AW
    ]);
  });

  // Summary Row: "Всего"
  const totRow = endRow + 1;
  const totalRowData = new Array(50).fill(null);
  totalRowData[1] = "Всего"; // Column B

  const sumCols = [
    { col: "P", idx: 15 },
    { col: "Q", idx: 16 },
    { col: "R", idx: 17 },
    { col: "S", idx: 18 },
    { col: "T", idx: 19 },
    { col: "U", idx: 20 },
    { col: "V", idx: 21 },
    { col: "W", idx: 22 },
    { col: "X", idx: 23 },
    { col: "Y", idx: 24 },
    { col: "Z", idx: 25 },
    { col: "AA", idx: 26 },
    { col: "AB", idx: 27 },
    { col: "AC", idx: 28 },
    { col: "AD", idx: 29 },
    { col: "AE", idx: 30 },
    { col: "AF", idx: 31 },
    { col: "AO", idx: 40 },
    { col: "AP", idx: 41 },
    { col: "AS", idx: 44 },
    { col: "AT", idx: 45 },
    { col: "AU", idx: 46 }
  ];

  sumCols.forEach(({ col, idx }) => {
    totalRowData[idx] = { t: "n", f: `SUM(${col}${startRow}:${col}${endRow})` };
  });

  rows.push(totalRowData);

  const ws = XLSX.utils.aoa_to_sheet(rows);
  return ws;
}

/**
 * Exports current PEMS-UZ application state to an official multi-sheet Excel file (.xlsx)
 * matching user's template specifications for Лист1, Лист2, and Лист3.
 */
export function exportToExcel(state) {
  const wb = XLSX.utils.book_new();
  const meta = state.projectMetadata || {};

  // 1. SHEET 1: Лист1 (Title Sheet matching template)
  const ws1 = createSheet1(state);
  XLSX.utils.book_append_sheet(wb, ws1, "Лист1");

  // 2. SHEET 2: Лист2 (59 Columns Contract-Handover Registry matching template)
  const ws2 = createSheet2(state);
  XLSX.utils.book_append_sheet(wb, ws2, "Лист2");

  // 3. SHEET 3: Лист3 (48 Columns Master Registry with Formulas & Summary matching template)
  const ws3 = createSheet3(state);
  XLSX.utils.book_append_sheet(wb, ws3, "Лист3");

  // 4. Analytical Summary: Dashboard & Pipeline KPI Sheet
  const summaryRows = [
    ["PEMS-UZ: PROJECT EQUIPMENT MANAGEMENT SYSTEM (UZBEKISTAN)"],
    ["Система учёта, распределения, поступления, передачи, мониторинга и инвентаризации оборудования (АБР / АБИИ)"],
    ["Разработчик / Developed by:", meta.developer || "Abdiyev Salimkhon Sanjar ugli"],
    ["Loyiha / Project:", meta.projectName || "PEMS-UZ (ADB / AIIB)"],
    ["Asos hujjati / Basis:", meta.presidentialResolution || "PQ-3818 (16.10.2023)"],
    ["TEO hujjati / Feasibility Study:", meta.teoNumber || "TEO-ADB/AIIB-2023/V4"],
    ["Buyruq / Order:", meta.orderNo || "№ 42-Buyruq, 15.01.2026"],
    ["Sana / Date:", meta.inventoryDate || "2026-02-12"],
    ["Valyuta kursi / Exchange Rate:", `1 USD = ${meta.usdRate || 12850} UZS`],
    [],
    ["ASOSIY KO'RSATKICHLAR / KEY PROJECT INDICATORS (PIPELINE RECONCILIATION)"],
    ["№", "Ko'rsatkich nomi / Indicator", "Miqdori / Quantity", "Birlik / Unit", "Holati / Status"]
  ];

  const teoTotal = (state.teoItems || []).reduce((acc, i) => acc + (Number(i.approvedQty) || 0), 0);
  const contractedTotal = (state.contracts || []).reduce((acc, c) => acc + (Number(c.quantity) || 0), 0);
  const deliveredTotal = (state.receipts || []).reduce((acc, r) => acc + (Number(r.deliveredQuantity) || 0), 0);
  const transferredTotal = (state.handovers || []).reduce((acc, h) => acc + (Number(h.quantity) || 0), 0);
  const installedTotal = (state.installations || []).filter(i => (i.status || "").includes("O‘rnatilgan") || (i.status || "").includes("Foydalanishga")).length;
  const commissionedTotal = (state.installations || []).filter(i => (i.status || "").includes("Foydalanishga topshirilgan")).length;
  const monitoredTotal = (state.monitoringRecords || []).length;
  const defectsTotal = (state.monitoringRecords || []).filter(m => (m.technicalCondition || "").includes("Nuqsonli") || (m.technicalCondition || "").includes("Ta'mir") || (m.technicalCondition || "").includes("Ishlamaydi")).length;
  const inventoriedTotal = (state.inventoryItems || state.items || []).reduce((acc, i) => acc + (Number(i.actualQty) || 0), 0);
  const remainingTotal = Math.max(teoTotal - transferredTotal, 0);

  const kpis = [
    ["1", "TEO bo'yicha tasdiqlangan uskunalar / Approved in Feasibility Study", teoTotal, "komplekt", "Reja asosida"],
    ["2", "Shartnomalar bo'yicha xarid qilingan / Contracted Equipment", contractedTotal, "komplekt", "Shartnomalar imzolangan"],
    ["3", "Fakt bo'yicha yetkazib berilgan (Ombor/Bojxona) / Actual Delivered", deliveredTotal, "komplekt", "УзАСБОда кирим қилинган"],
    ["4", "Yakuniy tashkilotlarga topshirilgan / Transferred to End-Users", transferredTotal, "komplekt", "Aktlar imzolangan"],
    ["5", "O'rnatilgan va montaj qilingan / Installed Equipment", installedTotal, "dona", "Ishchi holatda"],
    ["6", "Foydalanishga to'liq topshirilgan / Commissioned", commissionedTotal, "dona", "Ekspluatatsiyada"],
    ["7", "GRP tomonidan monitoring qilingan / Monitored by PIU", monitoredTotal, "birlik", "Dala tekshiruvi o'tkazilgan"],
    ["8", "Aniqlangan nuqsonli / ta'mir talab uskunalar / Defective / Repair", defectsTotal, "birlik", "Kafolat talabnomasi yuborilgan"],
    ["9", "Inventarizatsiya qilingan uskunalar soni / Inventoried", inventoriedTotal, "birlik", "Auditdan o'tkazildi"],
    ["10", "Qoldiq (Taqsimlanmagan yoki zaxirada) / Remaining Balance", remainingTotal, "komplekt", "Zaxirada mavjud"]
  ];

  kpis.forEach(k => summaryRows.push(k));
  const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
  XLSX.utils.book_append_sheet(wb, wsSummary, "Dashboard_KPI");

  // 5. MODULE 1: TEO Distribution Sheet
  const teoHeaders = [
    "№", "Prezident qarori / Presidential Resolution", "TEO hujjati / Feasibility Study",
    "Uskuna kodi / Item code", "Uskuna nomi / Description", "Tasdiqlangan miqdor / Approved Qty",
    "Hudud / Region", "Qabul qiluvchi tashkilot / Receiving Org", "Rejalashtirilgan / Planned",
    "Yetkazilgan / Delivered", "Topshirilgan / Transferred", "Qoldiq / Remaining",
    "Narxi (USD) / Unit Price", "Holati / Status"
  ];
  const teoRows = [
    ["PEMS-UZ: 1. TEO TAQSIMOTI VA REJALASHTIRISH / FEASIBILITY STUDY ALLOCATION"],
    ["Loyiha:", meta.projectName || "PEMS-UZ (ADB / AIIB)"],
    teoHeaders
  ];
  (state.teoItems || []).forEach((item, idx) => {
    teoRows.push([
      idx + 1,
      item.presidentialDoc || "",
      item.teoDoc || "",
      item.itemCode || "",
      item.itemName || "",
      item.approvedQty || 0,
      item.region || "",
      item.receivingOrg || "",
      item.plannedQty || 0,
      item.actualDeliveredQty || 0,
      item.actualTransferredQty || 0,
      item.remainingQty || 0,
      item.unitPriceUsd || 0,
      item.status || ""
    ]);
  });
  const wsTeo = XLSX.utils.aoa_to_sheet(teoRows);
  XLSX.utils.book_append_sheet(wb, wsTeo, "1_TEO_Taqsimoti");

  // 6. MODULE 6: Monitoring Sheet
  const monHeaders = [
    "№", "Monitoring sanasi", "Tashkilot nomi", "Hudud", "Uskuna nomi",
    "Seriya raqami", "Inventar raqami", "Haqiqiy joylashgan joyi", "Haqiqiy mavjudligi",
    "Ekspluatatsiya holati", "Texnik holati (8 status)", "Aniqlangan nuqsonlar / Defects",
    "Foto-ilova", "Aniqlangan kamchiliklar", "Tavsiyalar va muddatlar",
    "Monitoring natijasi", "Monitoring mutaxassisi"
  ];
  const monRows = [
    ["PEMS-UZ: 6. GRP TOMONIDAN USKUNALAR MONITORINGI / PIU MONITORING"],
    ["Loyiha:", meta.projectName || "PEMS-UZ (ADB / AIIB)"],
    monHeaders
  ];
  (state.monitoringRecords || []).forEach((m, idx) => {
    monRows.push([
      idx + 1,
      m.monitoringDate || "",
      m.monitoredOrg || "",
      m.region || "",
      m.equipmentName || "",
      m.serialNumber || "",
      m.inventoryNumber || "",
      m.actualLocation || "",
      m.physicalAvailability || "",
      m.commissioningStatus || "",
      m.technicalCondition || "",
      m.identifiedDefects || "",
      m.photoEvidence || "",
      m.identifiedIssues || "",
      m.recommendations || "",
      m.monitoringResult || "",
      m.monitoringOfficer || ""
    ]);
  });
  const wsMon = XLSX.utils.aoa_to_sheet(monRows);
  XLSX.utils.book_append_sheet(wb, wsMon, "6_Monitoring");

  // 7. MODULE 8: Audit Log Sheet
  const logHeaders = ["№", "Vaqti / Timestamp", "Foydalanuvchi / User", "Modul / Module", "Amal / Action", "Obyekt / Entity", "Batafsil / Details", "Eski qiymat / Old", "Yangi qiymat / New"];
  const logRows = [
    ["PEMS-UZ: 8. TIZIM OPERATSIYALARI JURNALI / SYSTEM AUDIT TRAIL"],
    ["Loyiha:", meta.projectName || "PEMS-UZ (ADB / AIIB)"],
    logHeaders
  ];
  (state.auditLogs || []).forEach((l, idx) => {
    logRows.push([
      idx + 1,
      l.timestamp || "",
      l.userName || "",
      l.module || "",
      l.action || "",
      l.entityId || "",
      l.details || "",
      l.oldValue || "",
      l.newValue || ""
    ]);
  });
  const wsLogs = XLSX.utils.aoa_to_sheet(logRows);
  XLSX.utils.book_append_sheet(wb, wsLogs, "8_System_Audit_Log");

  // Download
  const filename = "PEMS_UZ_Equipment_Registry_ADB_AIIB.xlsx";
  XLSX.writeFile(wb, filename);
}

/**
 * Dedicated export for Sheet 2 as standalone workbook
 */
export function exportSheet2Only(state) {
  const wb = XLSX.utils.book_new();
  const ws1 = createSheet1(state);
  const ws2 = createSheet2(state);
  XLSX.utils.book_append_sheet(wb, ws1, "Лист1");
  XLSX.utils.book_append_sheet(wb, ws2, "Лист2");
  XLSX.writeFile(wb, "PEMS_UZ_Sheet2_Contracts_Transfers_59Cols.xlsx");
}

/**
 * Dedicated export for Sheet 3 as standalone workbook
 */
export function exportSheet3Only(state) {
  const wb = XLSX.utils.book_new();
  const ws1 = createSheet1(state);
  const ws3 = createSheet3(state);
  XLSX.utils.book_append_sheet(wb, ws1, "Лист1");
  XLSX.utils.book_append_sheet(wb, ws3, "Лист3");
  XLSX.writeFile(wb, "PEMS_UZ_Sheet3_Master_Registry_48Cols.xlsx");
}

/**
 * Parses uploaded Excel workbook (supports Лист3, Лист2, and 7_Inventory_Audit)
 */
export async function parseExcelFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: "array" });

        const parsedItems = [];
        
        // Priority 1: Check Лист3
        if (wb.Sheets["Лист3"]) {
          const rows = XLSX.utils.sheet_to_json(wb.Sheets["Лист3"], { header: 1 });
          // In Лист3, headers are at row index 1 (Excel row 2). Data starts at row index 2.
          for (let r = 2; r < rows.length; r++) {
            const row = rows[r];
            if (!row || !row[1] || row[1] === "Всего") continue;
            parsedItems.push({
              id: "item-" + Date.now() + "-" + r,
              contractNo: String(row[2] || "").trim(),
              contractDate: String(row[3] || "").trim(),
              transferNo: String(row[4] || "").trim(),
              transferDate: String(row[5] || "").trim(),
              code: "EQP-IMP-" + (r - 1),
              description: String(row[6] || "").trim(),
              components: String(row[7] || "").trim(),
              year: Number(row[8]) || 2024,
              serialNumber: String(row[9] || "").trim(),
              manufacturer: String(row[10] || "").trim(),
              country: String(row[11] || "").trim(),
              model: String(row[12] || "").trim(),
              supplier: String(row[13] || "").trim(),
              unit: String(row[14] || "komplekt").trim(),
              quantity: Number(row[15]) || 1,
              unitPrice: Number(row[16]) || 0,
              currency: "USD",
              handoverDoc: String(row[33] || "").trim(),
              actDate: String(row[34] || "").trim(),
              region: String(row[35] || "").trim(),
              institution: String(row[36] || "").trim(),
              tin: String(row[37] || "").trim(),
              location: String(row[38] || "").trim(),
              actualQty: Number(row[45]) || Number(row[39]) || 1,
              bookQty: Number(row[44]) || Number(row[39]) || 1,
              inventoryNumber: String(row[43] || "").trim(),
              condition: String(row[47] || "Ishga yaroqli").trim(),
              responsiblePerson: String(row[48] || "").trim()
            });
          }
        } 
        // Priority 2: Check Лист2
        else if (wb.Sheets["Лист2"]) {
          const rows = XLSX.utils.sheet_to_json(wb.Sheets["Лист2"], { header: 1 });
          for (let r = 2; r < rows.length; r++) {
            const row = rows[r];
            if (!row || !row[1]) continue;
            parsedItems.push({
              id: "item-" + Date.now() + "-" + r,
              code: "EQP-IMP-" + (r - 1),
              description: String(row[2] || "").trim(),
              serialNumber: String(row[5] || row[36] || "").trim(),
              inventoryNumber: String(row[37] || "").trim(),
              unit: String(row[10] || "komplekt").trim(),
              region: String(row[33] || "").trim(),
              institution: String(row[34] || "").trim(),
              location: String(row[38] || "").trim(),
              responsiblePerson: String(row[59] || "").trim(),
              bookQty: Number(row[40]) || 1,
              actualQty: Number(row[40]) || 1,
              unitPrice: Number(row[12]) || 0,
              currency: "USD",
              condition: "Ishga yaroqli",
              handoverDoc: String(row[57] || "").trim(),
              transferNo: String(row[32] || "").trim()
            });
          }
        }
        // Priority 3: Fallback to standard inventory sheet
        else {
          const invSheet = wb.Sheets["7_Inventory_Audit"] || wb.Sheets["Inventory"];
          if (invSheet) {
            const rows = XLSX.utils.sheet_to_json(invSheet, { header: 1 });
            const headerIdx = rows.findIndex(
              (r) =>
                r &&
                (r[0] === "№ / No." ||
                  r[0] === "№" ||
                  String(r[1] || "").includes("Tovar kodi") ||
                  String(r[1] || "").includes("Uskuna kodi") ||
                  String(r[1] || "").includes("Item code"))
            );
            const startRow = headerIdx >= 0 ? headerIdx + 1 : 6;
            for (let r = startRow; r < rows.length; r++) {
              const row = rows[r];
              if (!row || !row[1]) continue;
              parsedItems.push({
                id: "item-" + Date.now() + "-" + r,
                code: String(row[1] || "").trim(),
                description: String(row[2] || "").trim(),
                serialNumber: String(row[3] || "").trim(),
                inventoryNumber: String(row[4] || "").trim(),
                unit: String(row[5] || "komplekt").trim(),
                region: String(row[6] || "").trim(),
                institution: String(row[7] || "").trim(),
                location: String(row[8] || "").trim(),
                responsiblePerson: String(row[9] || "").trim(),
                bookQty: Number(row[10]) || 0,
                actualQty: Number(row[11]) || 0,
                unitPrice: Number(row[14]) || 0,
                currency: String(row[15] || "USD").trim().toUpperCase(),
                condition: String(row[20] || "Ishga yaroqli").trim(),
                handoverDoc: String(row[21] || "").trim(),
                transferNo: String(row[22] || "").trim(),
                remarks: String(row[23] || "").trim()
              });
            }
          }
        }

        resolve({ items: parsedItems });
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = (err) => reject(err);
    reader.readAsArrayBuffer(file);
  });
}
