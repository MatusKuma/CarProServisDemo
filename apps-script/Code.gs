// AutoFix Servis – Google Apps Script backend
// Skopíruj tento kód do Google Apps Script projektu.
// Pred nasadením nastav SPREADSHEET_ID a OWNER_EMAIL.

const CONFIG = {
  SPREADSHEET_ID: "1E7GQAz68Y1BG5X9AWVJCBYJKOqCfYQ6vPVsSGoQbvJ4",
  SHEET_NAME: "CarPro Servis",
  OWNER_EMAIL: "kuma.matus@gmail.com",
  COMPANY_NAME: "CarPro Servis"
};

function doGet() {
  return ContentService.createTextOutput("AutoFix Servis Apps Script funguje.").setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    const data = e.parameter || {};
    const category = data.serviceType || "Nezaradené";
    const priority = getPriority(data.urgency, data.serviceType);
    const status = "Nový dopyt";
    const createdAt = new Date();

    const row = [createdAt,status,priority,category,data.name||"",data.phone||"",data.email||"",data.carBrand||"",data.carModel||"",data.carYear||"",data.mileage||"",data.serviceType||"",data.urgency||"",data.preferredDate||"",data.message||"",data.source||"Web",""];
    const sheet = getOrCreateSheet();
    sheet.appendRow(row);
    sendOwnerEmail(data, category, priority);
    sendCustomerEmail(data);
    return jsonResponse({ ok: true, message: "Dopyt bol prijatý." });
  } catch (error) {
    return jsonResponse({ ok: false, message: error.toString() });
  }
}

function getOrCreateSheet() {
  const spreadsheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = spreadsheet.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(CONFIG.SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Dátum","Stav","Priorita","Kategória","Meno","Telefón","Email","Značka auta","Model auta","Rok výroby","Najazdené km","Typ služby","Naliehavosť","Preferovaný termín","Popis problému","Zdroj","Interná poznámka"]);
  }
  return sheet;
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

function sendOwnerEmail(data, category, priority) {
  const car = [data.carBrand, data.carModel, data.carYear].filter(Boolean).join(" ");
  const subject = `Nový dopyt z webu – ${category}${car ? " – " + car : ""}`;
  const body = `Prišiel nový dopyt z webu ${CONFIG.COMPANY_NAME}.\n\nStav: Nový dopyt\nKategória: ${category}\nPriorita: ${priority}\n\nZákazník:\nMeno: ${data.name || ""}\nTelefón: ${data.phone || ""}\nEmail: ${data.email || ""}\n\nAuto:\nZnačka: ${data.carBrand || ""}\nModel: ${data.carModel || ""}\nRok výroby: ${data.carYear || ""}\nNajazdené km: ${data.mileage || ""}\n\nDopyt:\nTyp služby: ${data.serviceType || ""}\nNaliehavosť: ${data.urgency || ""}\nPreferovaný termín: ${data.preferredDate || ""}\n\nPopis problému:\n${data.message || ""}\n\nDopyt bol uložený do Google Sheets.`;
  MailApp.sendEmail({ to: CONFIG.OWNER_EMAIL, subject, body, replyTo: data.email || undefined });
}

function sendCustomerEmail(data) {
  if (!data.email) return;
  const subject = `${CONFIG.COMPANY_NAME} – dopyt bol prijatý`;
  const body = `Dobrý deň,\n\nďakujeme za vašu správu. Váš dopyt sme prijali a čo najskôr sa vám ozveme s návrhom ďalšieho postupu alebo termínu.\n\nZhrnutie dopytu:\nAuto: ${[data.carBrand, data.carModel, data.carYear].filter(Boolean).join(" ")}\nTyp služby: ${data.serviceType || ""}\nNaliehavosť: ${data.urgency || ""}\nPreferovaný termín: ${data.preferredDate || ""}\n\nS pozdravom\n${CONFIG.COMPANY_NAME}`;
  MailApp.sendEmail({ to: data.email, subject, body });
}

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}

function setupSheet() {
  getOrCreateSheet();
}
