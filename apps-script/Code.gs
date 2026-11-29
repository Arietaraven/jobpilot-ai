/**
 * JobPilot AI Module 2: Automated Application Packet, PDF Generator & Gmail Tracker
 */
const CONFIG = {
  TEMPLATE_DOC_ID: "YOUR_TEMPLATE_DOC_ID",
  MASTER_FOLDER_ID: "YOUR_MASTER_FOLDER_ID",
  SHEET_NAME: "Sheet1",
  MIN_SCORE_THRESHOLD: 70
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("JobPilot Tools")
    .addItem("Generate Packets for All Analyzed Rows", "processAnalyzedRows")
    .addItem("Force Generate Packet for Selected Row", "processActiveRow")
    .addItem("Sync Gmail Replies & Recover Stuck Rows", "runMaintenanceJobs")
    .addToUi();
}

function onSheetChange(e) {
  if (!e || e.changeType === "INSERT_ROW" || e.changeType === "EDIT" || e.changeType === "OTHER") {
    processAnalyzedRows();
  }
}

function processAnalyzedRows() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return;

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    for (let rowNumber = 2; rowNumber <= lastRow; rowNumber++) {
      const row = sheet.getRange(rowNumber, 1, 1, 16).getValues()[0];
      const status = String(row[8] || "").trim();
      const existingLink = String(row[9] || "").trim();

      if (status === "Analyzed" && !existingLink) {
        sheet.getRange(rowNumber, 9).setValue("Processing");
        SpreadsheetApp.flush();

        generatePacketForRow(sheet, rowNumber, row);
        SpreadsheetApp.flush();
      }
    }
  } finally {
    lock.releaseLock();
  }
}

function processActiveRow() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const rowNumber = sheet.getActiveRange().getRow();
  if (rowNumber < 2) {
    SpreadsheetApp.getUi().alert("Please select a job row (Row 2 or below).");
    return;
  }
  const rowData = sheet.getRange(rowNumber, 1, 1, 16).getValues()[0];
  generatePacketForRow(sheet, rowNumber, rowData, true);
}

function getOrCreateSubFolder(parentFolder, folderName) {
  const folders = parentFolder.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return parentFolder.createFolder(folderName);
}

function generatePacketForRow(sheet, rowNumber, row, bypassThreshold = false) {
  try {
    const [
      dateVal, jobUrl, company, role, matchScore, missingSkills,
      coverLetter, questions, currentStatus, existingLink,
      salaryRange, workMode, location, resumeBullets
    ] = row;

    const score = Number(matchScore) || 0;
    const scoreCell = sheet.getRange(rowNumber, 5);

    if (score >= 80) scoreCell.setBackground("#d1fae5").setFontColor("#065f46");
    else if (score >= 60) scoreCell.setBackground("#fef3c7").setFontColor("#92400e");
    else scoreCell.setBackground("#fee2e2").setFontColor("#991b1b");

    if (!bypassThreshold && String(currentStatus || "").trim() === "Packet Ready" && String(existingLink || "").trim()) {
      return;
    }

    if (!bypassThreshold && score < CONFIG.MIN_SCORE_THRESHOLD) {
      sheet.getRange(rowNumber, 9).setValue("Skipped (Low Score)");
      return;
    }

    const safeCompany = String(company || "Unknown_Company").replace(/[\\\/\?%\*:|"<>]/g, "-");
    const safeRole = String(role || "Role").replace(/[\\\/\?%\*:|"<>]/g, "-");
    const folderName = `${safeCompany} - ${safeRole}`;

    const masterFolder = DriveApp.getFolderById(CONFIG.MASTER_FOLDER_ID);
    const subFolder = getOrCreateSubFolder(masterFolder, folderName);

    const templateFile = DriveApp.getFileById(CONFIG.TEMPLATE_DOC_ID);
    const copiedDocFile = templateFile.makeCopy(`${safeCompany}_Application_Packet`, subFolder);

    const doc = DocumentApp.openById(copiedDocFile.getId());
    const body = doc.getBody();

    const formattedDate = dateVal instanceof Date
      ? Utilities.formatDate(dateVal, Session.getScriptTimeZone(), "yyyy-MM-dd")
      : String(dateVal);

    const replacements = {
      "{{Company}}": String(company || ""),
      "{{Role}}": String(role || ""),
      "{{Date}}": formattedDate,
      "{{MatchScore}}": String(score),
      "{{JobURL}}": String(jobUrl || ""),
      "{{CoverLetter}}": String(coverLetter || ""),
      "{{MissingSkills}}": String(missingSkills || ""),
      "{{ResumeBullets}}": String(resumeBullets || ""),
      "{{InterviewQuestions}}": String(questions || "")
    };

    for (const [tag, value] of Object.entries(replacements)) {
      body.replaceText(escapeRegex(tag), value);
    }
    doc.saveAndClose();

    const pdfBlob = copiedDocFile.getAs(MimeType.PDF);
    const pdfFile = subFolder.createFile(pdfBlob).setName(`${safeCompany}_CoverLetter_Prep.pdf`);

    sheet.getRange(rowNumber, 9).setValue("Packet Ready");
    sheet.getRange(rowNumber, 10).setValue(pdfFile.getUrl());
    if (!String(row[14] || "").trim()) {
      sheet.getRange(rowNumber, 15).setValue("Packet Ready");
    }
  } catch (err) {
    logError(rowNumber, err.message);
    sheet.getRange(rowNumber, 9).setValue("Script Error");
  }
}

/**
 * Hourly/Daily Maintenance: Recovers stuck Processing rows and syncs Gmail interview/rejection replies
 */
function runMaintenanceJobs() {
  recoverStuckRows();
  syncGmailReplies();
}

function recoverStuckRows() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  for (let rowNumber = 2; rowNumber <= lastRow; rowNumber++) {
    const status = String(sheet.getRange(rowNumber, 9).getValue() || "").trim();
    const link = String(sheet.getRange(rowNumber, 10).getValue() || "").trim();
    if (status === "Processing" && !link) {
      sheet.getRange(rowNumber, 9).setValue("Analyzed");
    }
  }
  processAnalyzedRows();
}

function syncGmailReplies() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const data = sheet.getRange(2, 1, lastRow - 1, 16).getValues();
  for (let i = 0; i < data.length; i++) {
    const company = String(data[i][2] || "").trim();
    const currentStage = String(data[i][14] || "").trim();
    if (!company || company.startsWith("Unknown") || currentStage === "Offer" || currentStage === "Rejected") continue;

    const threads = GmailApp.search(`"${company}" (interview OR assessment OR invitation OR "unfortunately" OR "not moving forward") newer_than:14d`, 0, 3);
    if (threads.length > 0) {
      const subjectAndSnippet = (threads[0].getFirstMessageSubject() + " " + threads[0].getMessages().pop().getPlainBody().slice(0, 500)).toLowerCase();
      if (subjectAndSnippet.includes("unfortunately") || subjectAndSnippet.includes("not moving forward")) {
        sheet.getRange(i + 2, 15).setValue("Rejected");
      } else if (subjectAndSnippet.includes("interview") || subjectAndSnippet.includes("assessment") || subjectAndSnippet.includes("schedule")) {
        sheet.getRange(i + 2, 15).setValue("Interview");
      }
    }
  }
}

function escapeRegex(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function logError(rowNumber, message) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logSheet = ss.getSheetByName("Error Logs");
  if (!logSheet) {
    logSheet = ss.insertSheet("Error Logs");
    logSheet.appendRow(["Timestamp", "Row Number", "Error Message"]);
  }
  logSheet.appendRow([new Date(), rowNumber, message]);
}




function buildJobPilotDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let dash = ss.getSheetByName("Dashboard");
  if (!dash) {
    dash = ss.insertSheet("Dashboard");
  }
  dash.clear();
  dash.clearFormats();
  dash.setHiddenGridlines(true);
  dash.setTabColor("#0f172a");

  // Clean column sizing (A & J act as breathing-room margins; D & G separate cards cleanly)
  const widths = { 1: 20, 2: 215, 3: 130, 4: 20, 5: 215, 6: 130, 7: 20, 8: 225, 9: 135, 10: 20 };
  Object.entries(widths).forEach(([col, w]) => dash.setColumnWidth(Number(col), w));

  // Header Banner (Rows 2-3)
  dash.getRange("B2:I2").merge()
    .setValue("JOBPILOT AI  |  EXECUTIVE APPLICATION COMMAND CENTER")
    .setBackground("#090d16").setFontColor("#f8fafc")
    .setFontFamily("Arial").setFontSize(14).setFontWeight("bold").setVerticalAlignment("middle");
  dash.setRowHeight(2, 42);

  dash.getRange("B3:I3").merge()
    .setValue('="Full-Stack & Backend Pipeline  •  Updated: " & TEXT(NOW(), "mmm dd, yyyy  hh:mm AM/PM") & "  •  Packet Cutoff: >=70% Match"')
    .setBackground("#111827").setFontColor("#9ca3af")
    .setFontFamily("Arial").setFontSize(9).setVerticalAlignment("middle");
  dash.setRowHeight(3, 24);
  dash.setRowHeight(4, 12);

  // Primary KPI Row (Rows 5-6)
  const primaryKpis = [
    { start: "B", end: "C", title: "TOTAL JOBS TRACKED", formula: '=COUNTA(Sheet1!B2:B)', fmt: "0", cardBg: "#f0f9ff", accent: "#0369a1", border: "#bae6fd" },
    { start: "E", end: "F", title: "PACKETS READY (>=70%)", formula: '=COUNTIF(Sheet1!I2:I, "Packet Ready")', fmt: "0", cardBg: "#ecfdf5", accent: "#047857", border: "#a7f3d0" },
    { start: "H", end: "I", title: "AVG AI MATCH SCORE", formula: '=IFERROR(AVERAGE(Sheet1!E2:E), 0)', fmt: '0.0"%"', cardBg: "#fffbeb", accent: "#b45309", border: "#fde68a" }
  ];
  dash.setRowHeight(5, 22);
  dash.setRowHeight(6, 38);

  primaryKpis.forEach(k => {
    const titleRange = dash.getRange(`${k.start}5:${k.end}5`);
    const valRange = dash.getRange(`${k.start}6:${k.end}6`);
    titleRange.merge().setValue(k.title)
      .setBackground(k.cardBg).setFontColor("#475569")
      .setFontFamily("Arial").setFontSize(8.5).setFontWeight("bold")
      .setHorizontalAlignment("center").setVerticalAlignment("middle");
    valRange.merge().setFormula(k.formula).setNumberFormat(k.fmt)
      .setBackground(k.cardBg).setFontColor(k.accent)
      .setFontFamily("Arial").setFontSize(19).setFontWeight("bold")
      .setHorizontalAlignment("center").setVerticalAlignment("middle");
    dash.getRange(`${k.start}5:${k.end}6`).setBorder(true, true, true, true, false, false, k.border, SpreadsheetApp.BorderStyle.SOLID);
  });

  dash.setRowHeight(7, 10);

  // Secondary KPI Row (Rows 8-9)
  const secondaryKpis = [
    { start: "B", end: "C", title: "APPLICATIONS SENT", formula: '=COUNTIF(Sheet1!O2:O, "Applied")', fmt: "0", cardBg: "#f8fafc", accent: "#0f172a", border: "#cbd5e1" },
    { start: "E", end: "F", title: "INTERVIEWS / ASSESSMENTS", formula: '=COUNTIF(Sheet1!O2:O, "Interview")', fmt: "0", cardBg: "#f5f3ff", accent: "#6d28d9", border: "#ddd6fe" },
    { start: "H", end: "I", title: "QUALIFIED PACKET RATE", formula: '=IFERROR(COUNTIF(Sheet1!I2:I, "Packet Ready")/COUNTA(Sheet1!B2:B), 0)', fmt: "0.0%", cardBg: "#f0fdf4", accent: "#15803d", border: "#bbf7d0" }
  ];
  dash.setRowHeight(8, 22);
  dash.setRowHeight(9, 34);

  secondaryKpis.forEach(k => {
    const titleRange = dash.getRange(`${k.start}8:${k.end}8`);
    const valRange = dash.getRange(`${k.start}9:${k.end}9`);
    titleRange.merge().setValue(k.title)
      .setBackground(k.cardBg).setFontColor("#64748b")
      .setFontFamily("Arial").setFontSize(8.5).setFontWeight("bold")
      .setHorizontalAlignment("center").setVerticalAlignment("middle");
    valRange.merge().setFormula(k.formula).setNumberFormat(k.fmt)
      .setBackground(k.cardBg).setFontColor(k.accent)
      .setFontFamily("Arial").setFontSize(15).setFontWeight("bold")
      .setHorizontalAlignment("center").setVerticalAlignment("middle");
    dash.getRange(`${k.start}8:${k.end}9`).setBorder(true, true, true, true, false, false, k.border, SpreadsheetApp.BorderStyle.SOLID);
  });

  dash.setRowHeight(10, 14);

  // Middle Row Cards (Rows 11-17): Funnel | Score Tiers | Work Mode
  styleTableHeader(dash, "B11:C11", ["PIPELINE STAGE", "COUNT"]);
  const stages = [
    ["Packet Ready", '=COUNTIF(Sheet1!O2:O, "Packet Ready")'],
    ["New / Unreviewed", '=COUNTIF(Sheet1!O2:O, "New")'],
    ["Applied", '=COUNTIF(Sheet1!O2:O, "Applied")'],
    ["Interview", '=COUNTIF(Sheet1!O2:O, "Interview")'],
    ["Offer", '=COUNTIF(Sheet1!O2:O, "Offer")'],
    ["Rejected", '=COUNTIF(Sheet1!O2:O, "Rejected")']
  ];
  populateTable(dash, 12, 2, stages);

  styleTableHeader(dash, "E11:F11", ["AI SCORE TIER", "JOBS"]);
  const scoreTiers = [
    ["Strong Match (80–100)", '=COUNTIF(Sheet1!E2:E, ">=80")'],
    ["Good Match (70–79)", '=COUNTIFS(Sheet1!E2:E, ">=70", Sheet1!E2:E, "<80")'],
    ["Moderate (60–69)", '=COUNTIFS(Sheet1!E2:E, ">=60", Sheet1!E2:E, "<70")'],
    ["Low Match (<60)", '=COUNTIF(Sheet1!E2:E, "<60")']
  ];
  populateTable(dash, 12, 5, scoreTiers);

  styleTableHeader(dash, "H11:I11", ["WORK MODE", "JOBS"]);
  const workModes = [
    ["Remote", '=COUNTIF(Sheet1!L2:L, "Remote")'],
    ["Hybrid", '=COUNTIF(Sheet1!L2:L, "Hybrid")'],
    ["Onsite", '=COUNTIF(Sheet1!L2:L, "Onsite")'],
    ["Not Specified", '=COUNTIF(Sheet1!L2:L, "Not specified")']
  ];
  populateTable(dash, 12, 8, workModes);

  // Remote vs. Hybrid/Onsite Qualified Match Breakdown (H16:I17)
  dash.getRange("H16").setValue("Avg Score (Remote)").setBackground("#f1f5f9").setFontColor("#334155").setFontSize(9).setFontWeight("bold");
  dash.getRange("I16").setFormula('=IFERROR(AVERAGEIF(Sheet1!L2:L, "Remote", Sheet1!E2:E), 0)').setNumberFormat('0.0"%"').setBackground("#f1f5f9").setFontColor("#0f172a").setFontWeight("bold").setHorizontalAlignment("center");
  dash.getRange("H17").setValue("Avg Score (Hybrid/Onsite)").setBackground("#ffffff").setFontColor("#334155").setFontSize(9).setFontWeight("bold");
  dash.getRange("I17").setFormula('=IFERROR(AVERAGEIFS(Sheet1!E2:E, Sheet1!L2:L, "<>Remote", Sheet1!E2:E, ">0"), 0)').setNumberFormat('0.0"%"').setBackground("#ffffff").setFontColor("#0f172a").setFontWeight("bold").setHorizontalAlignment("center");
  dash.setRowHeight(16, 24);
  dash.setRowHeight(17, 24);

  dash.setRowHeight(18, 14);

  // Top Priority Matches Table with Work Mode & Score (Rows 19-25)
  dash.getRange("B19:I19").merge()
    .setValue("TOP PRIORITY MATCHES (SCORE >= 70)  —  READY TO REVIEW & APPLY")
    .setBackground("#0f172a").setFontColor("#ffffff")
    .setFontFamily("Arial").setFontSize(10).setFontWeight("bold").setVerticalAlignment("middle");
  dash.setRowHeight(19, 28);

  dash.getRange("B20:C20").merge().setValue("COMPANY");
  dash.getRange("E20:F20").merge().setValue("ROLE");
  dash.getRange("H20").setValue("WORK MODE");
  dash.getRange("I20").setValue("SCORE");
  dash.getRange("B20:I20").setBackground("#e2e8f0").setFontColor("#0f172a").setFontWeight("bold").setFontSize(9).setHorizontalAlignment("center");
  dash.getRange("B20:C20").setHorizontalAlignment("left");
  dash.getRange("E20:F20").setHorizontalAlignment("left");
  dash.setRowHeight(20, 24);

  dash.getRange("B21").setFormula('=IFERROR(QUERY(Sheet1!C2:O, "SELECT C, D, L, E WHERE E >= 70 ORDER BY E DESC LIMIT 5", 0), "No matches >= 70 yet")');

  // Skill Gap Radar (Rows 27-32)
  dash.setRowHeight(26, 14);
  dash.getRange("B27:I27").merge()
    .setValue("SKILL GAP RADAR  —  MOST FREQUENTLY MISSING KEYWORDS ACROSS TRACKED JOBS")
    .setBackground("#1e293b").setFontColor("#ffffff")
    .setFontFamily("Arial").setFontSize(10).setFontWeight("bold").setVerticalAlignment("middle");
  dash.setRowHeight(27, 28);

  const skillKeywords = ["React", "Next.js", "Python", "AWS", "Kubernetes", "GraphQL", "TypeScript", "Go"];
  dash.getRange("B28").setValue("KEYWORD / SKILL").setBackground("#e2e8f0").setFontWeight("bold").setFontSize(9);
  dash.getRange("C28").setValue("JOBS MENTIONING").setBackground("#e2e8f0").setFontWeight("bold").setFontSize(9).setHorizontalAlignment("center");
  dash.getRange("E28").setValue("KEYWORD / SKILL").setBackground("#e2e8f0").setFontWeight("bold").setFontSize(9);
  dash.getRange("F28").setValue("JOBS MENTIONING").setBackground("#e2e8f0").setFontWeight("bold").setFontSize(9).setHorizontalAlignment("center");
  dash.setRowHeight(28, 24);

  for (let i = 0; i < 4; i++) {
    const r = 29 + i;
    const leftSkill = skillKeywords[i * 2];
    const rightSkill = skillKeywords[i * 2 + 1];
    const rowBg = i % 2 === 0 ? "#ffffff" : "#f8fafc";

    dash.getRange(r, 2).setValue(leftSkill).setBackground(rowBg).setFontSize(10);
    dash.getRange(r, 3).setFormula(`=COUNTIF(Sheet1!F2:F, "*${leftSkill}*")`).setBackground(rowBg).setFontWeight("bold").setHorizontalAlignment("center").setNumberFormat("0");

    dash.getRange(r, 5).setValue(rightSkill).setBackground(rowBg).setFontSize(10);
    dash.getRange(r, 6).setFormula(`=COUNTIF(Sheet1!F2:F, "*${rightSkill}*")`).setBackground(rowBg).setFontWeight("bold").setHorizontalAlignment("center").setNumberFormat("0");
    dash.setRowHeight(r, 24);
  }

  // Force formula evaluation before creating charts so series bind cleanly
  SpreadsheetApp.flush();

  // Charts Section (Row 34+)
  dash.getCharts().forEach(c => dash.removeChart(c));

  const funnelChart = dash.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(dash.getRange("B11:C17"))
    .setPosition(34, 2, 0, 0)
    .setOption("title", "Application Pipeline Funnel")
    .setOption("legend", { position: "none" })
    .setOption("colors", ["#0284c7"])
    .setOption("width", 420)
    .setOption("height", 260)
    .build();

  const scoreChart = dash.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(dash.getRange("E11:F15"))
    .setPosition(34, 6, 0, 0)
    .setOption("title", "AI Match Score Tiers")
    .setOption("pieHole", 0.45)
    .setOption("colors", ["#059669", "#2563eb", "#d97706", "#dc2626"])
    .setOption("width", 420)
    .setOption("height", 260)
    .build();

  dash.insertChart(funnelChart);
  dash.insertChart(scoreChart);
}

function styleTableHeader(sheet, rangeA1, headers) {
  const r = sheet.getRange(rangeA1);
  r.setValues([headers])
    .setBackground("#1e293b").setFontColor("#ffffff")
    .setFontWeight("bold").setFontSize(9).setVerticalAlignment("middle");
  sheet.setRowHeight(r.getRow(), 26);
}

function populateTable(sheet, startRow, startCol, rows) {
  rows.forEach((row, idx) => {
    const r = startRow + idx;
    const bg = idx % 2 === 0 ? "#ffffff" : "#f8fafc";
    sheet.getRange(r, startCol).setValue(row[0]).setBackground(bg).setFontColor("#1e293b").setFontSize(10);
    sheet.getRange(r, startCol + 1).setFormula(row[1]).setBackground(bg).setFontColor("#0f172a")
      .setFontWeight("bold").setHorizontalAlignment("center").setNumberFormat("0");
    sheet.setRowHeight(r, 24);
  });
}
