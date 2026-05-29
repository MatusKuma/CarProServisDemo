// CarPro Servis – Google Apps Script CRM backend
// Webový formulár → Google Sheets CRM → email servisu → potvrdenie zákazníkovi

const CONFIG = {
  SPREADSHEET_ID: "SEM_DAJ_ID_TVOJEJ_GOOGLE_SHEET_TABULKY",
  SHEET_NAME: "Dopyty",
  OWNER_EMAIL: "SEM_DAJ_EMAIL_KAM_MAJU_CHODIT_DOPYTY",
  COMPANY_NAME: "CarPro Servis"
};

const HEADERS = [
  "ID dopytu",
  "Dátum",
  "Stav",
  "Priorita",
  "Kategória",
  "Meno",
  "Telefón",
  "Email",
  "Značka auta",
  "Model auta",
  "Rok výroby",
  "Najazdené km",
  "Typ služby",
  "Naliehavosť",
  "Preferovaný termín",
  "Popis problému",
  "Zdroj",
  "Interná poznámka",
  "Priradené komu",
  "Termín v servise",
  "Posledná úprava",
  "Poznámka k vybaveniu"
];

function doGet() {
  return ContentService
    .createTextOutput("CarPro Servis Apps Script funguje.")
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    const data = e.parameter || {};
    const createdAt = new Date();

    const inquiryId = makeInquiryId(createdAt);
    const status = "Nový dopyt";
    const category = data.serviceType || "Nezaradené";
    const priority = getPriority(data.urgency, data.serviceType);

    const row = [
      inquiryId,
      createdAt,
      status,
      priority,
      category,
      data.name || "",
      data.phone || "",
      data.email || "",
      data.carBrand || "",
      data.carModel || "",
      data.carYear || "",
      data.mileage || "",
      data.serviceType || "",
      data.urgency || "",
      data.preferredDate || "",
      data.message || "",
      data.source || "Web",
      "",
      "Nepriradené",
      "",
      createdAt,
      ""
    ];

    const sheet = getOrCreateSheet();
    insertInquiryAtTop(sheet, row);

    sendOwnerEmail(data, inquiryId, category, priority);
    sendCustomerEmail(data, inquiryId);

    return jsonResponse({
      ok: true,
      message: "Dopyt bol prijatý.",
      inquiryId
    });
  } catch (error) {
    return jsonResponse({
      ok: false,
      message: error.toString()
    });
  }
}

function makeInquiryId(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  const hours = String(date.getHours()).padStart(2, "0");
  const minutes = String(date.getMinutes()).padStart(2, "0");
  const seconds = String(date.getSeconds()).padStart(2, "0");
  const random = Math.floor(Math.random() * 900 + 100);

  return `CP-${year}${month}${day}-${hours}${minutes}${seconds}-${random}`;
}

function getOrCreateSheet() {
  const spreadsheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = spreadsheet.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(CONFIG.SHEET_NAME);
  }

  const firstCell = sheet.getRange(1, 1).getValue();

  if (!firstCell) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }

  return sheet;
}

function insertInquiryAtTop(sheet, row) {
  sheet.insertRowBefore(2);

  const rowRange = sheet.getRange(2, 1, 1, row.length);
  rowRange.setValues([row]);

  rowRange
    .setFontColor("#171717")
    .setFontWeight("normal")
    .setHorizontalAlignment("left")
    .setVerticalAlignment("top")
    .setWrap(true);

  sheet.setRowHeight(2, 72);

  applyValidationToRow(sheet, 2);
}

function getPriority(urgency, serviceType) {
  const urgencyText = String(urgency || "").toLowerCase();
  const serviceText = String(serviceType || "").toLowerCase();

  if (urgencyText.includes("čo najskôr")) return "Vysoká";
  if (serviceText.includes("brzdy")) return "Vysoká";
  if (serviceText.includes("diagnostika")) return "Stredná";
  if (urgencyText.includes("tento týždeň")) return "Stredná";
  if (urgencyText.includes("len sa informujem")) return "Nízka";

  return "Stredná";
}

function sendOwnerEmail(data, inquiryId, category, priority) {
  const car = [data.carBrand, data.carModel, data.carYear].filter(Boolean).join(" ");
  const subject = `Nový dopyt ${inquiryId} – ${category}${car ? " – " + car : ""}`;

  const body = `
Prišiel nový dopyt z webu ${CONFIG.COMPANY_NAME}.

ID dopytu: ${inquiryId}
Stav: Nový dopyt
Kategória: ${category}
Priorita: ${priority}

Zákazník:
Meno: ${data.name || ""}
Telefón: ${data.phone || ""}
Email: ${data.email || ""}

Auto:
Značka: ${data.carBrand || ""}
Model: ${data.carModel || ""}
Rok výroby: ${data.carYear || ""}
Najazdené km: ${data.mileage || ""}

Dopyt:
Typ služby: ${data.serviceType || ""}
Naliehavosť: ${data.urgency || ""}
Preferovaný termín: ${data.preferredDate || ""}

Popis problému:
${data.message || ""}

Dopyt bol uložený do CRM tabuľky v Google Sheets.
`;

  MailApp.sendEmail({
    to: CONFIG.OWNER_EMAIL,
    subject,
    body,
    replyTo: data.email || CONFIG.OWNER_EMAIL
  });
}

function sendCustomerEmail(data, inquiryId) {
  if (!data.email) return;

  const subject = `${CONFIG.COMPANY_NAME} – dopyt bol prijatý`;

  const body = `
Dobrý deň,

ďakujeme za vašu správu. Váš dopyt sme prijali a čo najskôr sa vám ozveme s návrhom ďalšieho postupu alebo termínu.

ID dopytu: ${inquiryId}

Zhrnutie dopytu:
Auto: ${[data.carBrand, data.carModel, data.carYear].filter(Boolean).join(" ")}
Typ služby: ${data.serviceType || ""}
Naliehavosť: ${data.urgency || ""}
Preferovaný termín: ${data.preferredDate || ""}

S pozdravom
${CONFIG.COMPANY_NAME}
`;

  MailApp.sendEmail({
    to: data.email,
    subject,
    body
  });
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

// Menu priamo v Google Sheets
function onOpen() {
  const ui = SpreadsheetApp.getUi();

  ui.createMenu("🚗 CarPro CRM")
    .addItem("Archivovať vybavené a zrušené", "archiveCompletedRows")
    .addSeparator()
    .addItem("Obnoviť CRM rozloženie", "setupSheet")
    .addToUi();
}

// Spusti manuálne po vložení kódu
function setupSheet() {
  getOrCreateSheet();
  setupCRMLayout();
}

function setupCRMLayout() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME) || ss.insertSheet(CONFIG.SHEET_NAME);
  const dashboard = ss.getSheetByName("Dashboard") || ss.insertSheet("Dashboard");
  const settings = ss.getSheetByName("Nastavenia") || ss.insertSheet("Nastavenia");
  const archive = ss.getSheetByName("Archív") || ss.insertSheet("Archív");

  sheet.setTabColor("#f97316");
  dashboard.setTabColor("#111827");
  settings.setTabColor("#2563eb");
  archive.setTabColor("#6b7280");

  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(5);

  sheet.getRange(1, 1, 1, HEADERS.length)
    .setBackground("#111827")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");

  sheet.setRowHeight(1, 44);

  const widths = [
    170, 150, 145, 110, 155, 170, 135, 200, 130, 145, 105,
    125, 160, 155, 190, 370, 120, 280, 170, 160, 160, 320
  ];

  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });

  sheet.getRange("B:B").setNumberFormat("dd.mm.yyyy hh:mm");
  sheet.getRange("T:T").setNumberFormat("dd.mm.yyyy hh:mm");
  sheet.getRange("U:U").setNumberFormat("dd.mm.yyyy hh:mm");

  sheet.getRange(2, 1, Math.max(sheet.getMaxRows() - 1, 500), HEADERS.length)
    .setVerticalAlignment("top")
    .setWrap(true);

  setupCRMSettings(settings);
  setupCRMValidations(sheet, settings);
  setupCRMConditionalFormatting(sheet);
  setupCRMFilter(sheet);
  setupCRMDashboard(dashboard);
  setupCRMArchive(archive);
}

function setupCRMSettings(settings) {
  settings.clear();

  settings.getRange("A1").setValue("Stavy");
  settings.getRange("B1").setValue("Priority");
  settings.getRange("C1").setValue("Kategórie");
  settings.getRange("D1").setValue("Priradené komu");

  const statuses = [
    ["Nový dopyt"],
    ["Kontaktovať"],
    ["Kontaktovaný"],
    ["Objednaný"],
    ["Rieši sa"],
    ["Čaká na diely"],
    ["Vybavené"],
    ["Zrušené"]
  ];

  const priorities = [
    ["Vysoká"],
    ["Stredná"],
    ["Nízka"]
  ];

  const categories = [
    ["Diagnostika"],
    ["Brzdy"],
    ["Pneumatiky / prezutie"],
    ["Olej / filtre / servis"],
    ["Klimatizácia"],
    ["STK / EK príprava"],
    ["Iné"]
  ];

  const assignees = [
    ["Nepriradené"],
    ["Recepcia"],
    ["Mechanik 1"],
    ["Mechanik 2"],
    ["Mechanik 3"]
  ];

  settings.getRange(2, 1, statuses.length, 1).setValues(statuses);
  settings.getRange(2, 2, priorities.length, 1).setValues(priorities);
  settings.getRange(2, 3, categories.length, 1).setValues(categories);
  settings.getRange(2, 4, assignees.length, 1).setValues(assignees);

  settings.getRange("A1:D1")
    .setBackground("#111827")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  settings.setColumnWidths(1, 4, 200);
  settings.setFrozenRows(1);
}

function setupCRMValidations(sheet, settings) {
  const maxRows = Math.max(sheet.getMaxRows() - 1, 500);

  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("A2:A9"), true)
    .setAllowInvalid(false)
    .build();

  const priorityRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("B2:B4"), true)
    .setAllowInvalid(false)
    .build();

  const categoryRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("C2:C8"), true)
    .setAllowInvalid(false)
    .build();

  const assigneeRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("D2:D6"), true)
    .setAllowInvalid(false)
    .build();

  sheet.getRange(2, 3, maxRows, 1).setDataValidation(statusRule);
  sheet.getRange(2, 4, maxRows, 1).setDataValidation(priorityRule);
  sheet.getRange(2, 5, maxRows, 1).setDataValidation(categoryRule);
  sheet.getRange(2, 19, maxRows, 1).setDataValidation(assigneeRule);
}

function applyValidationToRow(sheet, rowNumber) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const settings = ss.getSheetByName("Nastavenia");

  if (!settings) return;

  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("A2:A9"), true)
    .setAllowInvalid(false)
    .build();

  const priorityRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("B2:B4"), true)
    .setAllowInvalid(false)
    .build();

  const categoryRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("C2:C8"), true)
    .setAllowInvalid(false)
    .build();

  const assigneeRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("D2:D6"), true)
    .setAllowInvalid(false)
    .build();

  sheet.getRange(rowNumber, 3).setDataValidation(statusRule);
  sheet.getRange(rowNumber, 4).setDataValidation(priorityRule);
  sheet.getRange(rowNumber, 5).setDataValidation(categoryRule);
  sheet.getRange(rowNumber, 19).setDataValidation(assigneeRule);
}

function setupCRMConditionalFormatting(sheet) {
  const maxRows = Math.max(sheet.getMaxRows() - 1, 500);
  const fullRange = sheet.getRange(2, 1, maxRows, HEADERS.length);

  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Nový dopyt"')
      .setBackground("#fff7ed")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Kontaktovať"')
      .setBackground("#fef3c7")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Kontaktovaný"')
      .setBackground("#fef9c3")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Objednaný"')
      .setBackground("#dbeafe")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Rieši sa"')
      .setBackground("#e0f2fe")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Čaká na diely"')
      .setBackground("#ede9fe")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Vybavené"')
      .setBackground("#dcfce7")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Zrušené"')
      .setBackground("#e5e7eb")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$D2="Vysoká"')
      .setFontColor("#991b1b")
      .setBold(true)
      .setRanges([sheet.getRange(2, 4, maxRows, 1)])
      .build()
  ];

  sheet.setConditionalFormatRules(rules);
}

function setupCRMFilter(sheet) {
  const existingFilter = sheet.getFilter();

  if (existingFilter) {
    existingFilter.remove();
  }

  sheet.getRange(1, 1, sheet.getMaxRows(), HEADERS.length).createFilter();
}

function setupCRMDashboard(dashboard) {
  dashboard.getDataRange().breakApart();
  dashboard.clear();

  dashboard.getRange("A1").setValue("CarPro Servis – Dashboard dopytov");
  dashboard.getRange("A1:E1")
    .merge()
    .setBackground("#111827")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setFontSize(16)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");

  dashboard.setRowHeight(1, 48);

  dashboard.getRange("A3").setValue("Metrika");
  dashboard.getRange("B3").setValue("Počet");

  dashboard.getRange("A4").setValue("Všetky dopyty");
  dashboard.getRange("B4").setFormula('=COUNTA(Dopyty!A2:A)');

  dashboard.getRange("A5").setValue("Nové dopyty");
  dashboard.getRange("B5").setFormula('=COUNTIF(Dopyty!C:C,"Nový dopyt")');

  dashboard.getRange("A6").setValue("Vysoká priorita");
  dashboard.getRange("B6").setFormula('=COUNTIF(Dopyty!D:D,"Vysoká")');

  dashboard.getRange("A7").setValue("Objednané");
  dashboard.getRange("B7").setFormula('=COUNTIF(Dopyty!C:C,"Objednaný")');

  dashboard.getRange("A8").setValue("Rieši sa");
  dashboard.getRange("B8").setFormula('=COUNTIF(Dopyty!C:C,"Rieši sa")');

  dashboard.getRange("A9").setValue("Vybavené");
  dashboard.getRange("B9").setFormula('=COUNTIF(Dopyty!C:C,"Vybavené")');

  dashboard.getRange("A10").setValue("Dopyty dnes");
  dashboard.getRange("B10").setFormula('=COUNTIFS(Dopyty!B:B,">="&TODAY(),Dopyty!B:B,"<"&TODAY()+1)');

  dashboard.getRange("A12").setValue("Kategória");
  dashboard.getRange("B12").setValue("Počet");

  const categories = [
    "Diagnostika",
    "Brzdy",
    "Pneumatiky / prezutie",
    "Olej / filtre / servis",
    "Klimatizácia",
    "STK / EK príprava",
    "Iné"
  ];

  categories.forEach((category, index) => {
    const row = 13 + index;
    dashboard.getRange(row, 1).setValue(category);
    dashboard.getRange(row, 2).setFormula(`=COUNTIF(Dopyty!E:E,A${row})`);
  });

  dashboard.getRange("D12").setValue("Stav");
  dashboard.getRange("E12").setValue("Počet");

  const statuses = [
    "Nový dopyt",
    "Kontaktovať",
    "Kontaktovaný",
    "Objednaný",
    "Rieši sa",
    "Čaká na diely",
    "Vybavené",
    "Zrušené"
  ];

  statuses.forEach((status, index) => {
    const row = 13 + index;
    dashboard.getRange(row, 4).setValue(status);
    dashboard.getRange(row, 5).setFormula(`=COUNTIF(Dopyty!C:C,D${row})`);
  });

  dashboard.getRange("A3:B10")
    .setBorder(true, true, true, true, true, true)
    .setVerticalAlignment("middle");

  dashboard.getRange("A3:B3")
    .setBackground("#f97316")
    .setFontColor("#ffffff")
    .setFontWeight("bold");

  dashboard.getRange("A12:B12")
    .setBackground("#f97316")
    .setFontColor("#ffffff")
    .setFontWeight("bold");

  dashboard.getRange("D12:E12")
    .setBackground("#f97316")
    .setFontColor("#ffffff")
    .setFontWeight("bold");

  dashboard.getRange("A12:B20")
    .setBorder(true, true, true, true, true, true);

  dashboard.getRange("D12:E20")
    .setBorder(true, true, true, true, true, true);

  dashboard.setColumnWidth(1, 240);
  dashboard.setColumnWidth(2, 120);
  dashboard.setColumnWidth(4, 220);
  dashboard.setColumnWidth(5, 120);
}

function setupCRMArchive(archive) {
  archive.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);

  archive.setFrozenRows(1);
  archive.setFrozenColumns(5);
  archive.setTabColor("#6b7280");

  archive.getRange(1, 1, 1, HEADERS.length)
    .setBackground("#374151")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");

  archive.setRowHeight(1, 44);

  const widths = [
    170, 150, 145, 110, 155, 170, 135, 200, 130, 145, 105,
    125, 160, 155, 190, 370, 120, 280, 170, 160, 160, 320
  ];

  widths.forEach((width, index) => {
    archive.setColumnWidth(index + 1, width);
  });

  archive.getRange("B:B").setNumberFormat("dd.mm.yyyy hh:mm");
  archive.getRange("T:T").setNumberFormat("dd.mm.yyyy hh:mm");
  archive.getRange("U:U").setNumberFormat("dd.mm.yyyy hh:mm");

  archive.getRange(2, 1, Math.max(archive.getMaxRows() - 1, 500), HEADERS.length)
    .setVerticalAlignment("top")
    .setWrap(true);

  setupArchiveValidations(archive);
  setupArchiveConditionalFormatting(archive);
  setupArchiveFilter(archive);
}

function setupArchiveValidations(archive) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const settings = ss.getSheetByName("Nastavenia");

  if (!settings) return;

  const maxRows = Math.max(archive.getMaxRows() - 1, 500);

  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("A2:A9"), true)
    .setAllowInvalid(false)
    .build();

  const priorityRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("B2:B4"), true)
    .setAllowInvalid(false)
    .build();

  const categoryRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("C2:C8"), true)
    .setAllowInvalid(false)
    .build();

  const assigneeRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("D2:D6"), true)
    .setAllowInvalid(false)
    .build();

  archive.getRange(2, 3, maxRows, 1).setDataValidation(statusRule);
  archive.getRange(2, 4, maxRows, 1).setDataValidation(priorityRule);
  archive.getRange(2, 5, maxRows, 1).setDataValidation(categoryRule);
  archive.getRange(2, 19, maxRows, 1).setDataValidation(assigneeRule);
}

function setupArchiveConditionalFormatting(archive) {
  const maxRows = Math.max(archive.getMaxRows() - 1, 500);
  const fullRange = archive.getRange(2, 1, maxRows, HEADERS.length);

  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Nový dopyt"')
      .setBackground("#fff7ed")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Kontaktovať"')
      .setBackground("#fef3c7")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Kontaktovaný"')
      .setBackground("#fef9c3")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Objednaný"')
      .setBackground("#dbeafe")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Rieši sa"')
      .setBackground("#e0f2fe")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Čaká na diely"')
      .setBackground("#ede9fe")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Vybavené"')
      .setBackground("#dcfce7")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$C2="Zrušené"')
      .setBackground("#e5e7eb")
      .setRanges([fullRange])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$D2="Vysoká"')
      .setFontColor("#991b1b")
      .setBold(true)
      .setRanges([archive.getRange(2, 4, maxRows, 1)])
      .build()
  ];

  archive.setConditionalFormatRules(rules);
}

function setupArchiveFilter(archive) {
  const existingFilter = archive.getFilter();

  if (existingFilter) {
    existingFilter.remove();
  }

  archive.getRange(1, 1, archive.getMaxRows(), HEADERS.length).createFilter();
}

function archiveCompletedRows() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  const archive = ss.getSheetByName("Archív") || ss.insertSheet("Archív");

  if (!sheet) return;

  setupCRMArchive(archive);

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    showAlert("Archivácia dokončená. Nie sú dostupné žiadne dopyty na archiváciu.");
    return;
  }

  const dataRange = sheet.getRange(2, 1, lastRow - 1, HEADERS.length);
  const values = dataRange.getValues();

  let archivedCount = 0;

  for (let i = values.length - 1; i >= 0; i--) {
    const row = values[i];
    const status = row[2];

    if (status === "Vybavené" || status === "Zrušené") {
      archive.insertRowBefore(2);

      const targetRange = archive.getRange(2, 1, 1, HEADERS.length);
      targetRange.setValues([row]);

      targetRange
        .setFontColor("#171717")
        .setFontWeight("normal")
        .setHorizontalAlignment("left")
        .setVerticalAlignment("top")
        .setWrap(true);

      archive.setRowHeight(2, 72);

      sheet.deleteRow(i + 2);
      archivedCount++;
    }
  }

  setupCRMArchive(archive);

  showAlert(`Archivácia dokončená. Presunuté riadky: ${archivedCount}`);
}

function showAlert(message) {
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (error) {
    Logger.log(message);
  }
}

function onEdit(e) {
  try {
    const sheet = e.range.getSheet();

    if (sheet.getName() !== CONFIG.SHEET_NAME) return;

    const row = e.range.getRow();
    const col = e.range.getColumn();

    if (row <= 1) return;
    if (col === 21) return;

    sheet.getRange(row, 21).setValue(new Date());
  } catch (error) {
    Logger.log(error);
  }
}
