// ============================================================
//   ByteToCode — Automated Email System
//   Version: 5.0 — Final Clean Design
// ============================================================


// ============================================================
//  CONFIGURATION
// ============================================================

const CONFIG = {

  SHEET_NAME: "mail",

  BYTETOCODE: {
    name:            "ByteToCode",
    email:           "hr.hml.public@gmail.com",
    bcc:             "hr.hml.public@gmail.com",
    whatsapp:        "+8801560047724",
    course:          "Data Science & Machine Learning with Python",
    instructor:      "Md. Reja E Rabbi Tonmoy",
    instructor_role: "Machine Learning Engineer at Pathao",
    batch:           "Batch 03",
    start_date:      "18th May, 2026",
    class_days:      "Every Friday & Saturday (Evening)",
    duration:        "3 Months &middot; 30+ Live Classes",
    regular_fee:     4500,
    early_bird:      3000,
    scholar_fee:     2500,
    early_deadline:  "8th May, 2026",
    bkash:           "01926968833",
    demo_link:       "https://www.youtube.com/watch?v=qBmRNJJRESQ",
    curriculum_link: "https://drive.google.com/file/d/1xSCpgMjxWoYEWRg6Wv-ogD5V_8wLcEab/view?usp=sharing",
    seats_remaining: 27,  // ← update manually as seats fill up

    wa_enroll_msg:
      "Hello! I want to enroll in the Data Science & Machine Learning with Python course (Batch 03). " +
      "Please guide me with the next steps.\n\nMy Name: ",

    wa_approved_msg:
      "Hello! My scholarship has been approved. I want to complete my enrollment for " +
      "Data Science & Machine Learning with Python (Batch 03). " +
      "Please share the payment details.\n\nMy Name: ",
  },

  COL: {
    DATE:           1,
    ID:             2,
    NAME:           3,
    STATUS:         4,
    EMAIL:          5,
    PHONE:          6,
    PROFESSION:     7,
    SCHOLARSHIP:    8,
    INSTITUTION:    9,
    SUBJECT:        10,
    WORK_FIELD:     11,
    LAST_INSTITUTE: 12,
    INITIAL_MAIL:   13,
    COMM_DATE:      14,
    REMARKS:        15,
    FOLLOW_1:       16,
    FOLLOW_2:       17,
    FOLLOW_3:       18,
    PAY_AMOUNT:     19,
    PAY_SOURCE:     20,
    SEND_CONFIRM:   21,
    CONFIRM_MAIL:   22,
    SEND_CERT:      23,
    CERT_CHECKER:   24,
    REVIEW_MAIL:    25,
    REVIEW_TIME:    26,
    APPROVED_MAIL:  27,
  },

  SKIP_STATUS:       ["Paid", "Partially Paid"],
  FLOW3_DELAY_HOURS: 24,
};


// ============================================================
//  BRAND COLORS
// ============================================================

const BRAND = {
  orange:    "#E8541A",
  black:     "#141414",
  darkGray:  "#1E1E1E",
  white:     "#FFFFFF",
  green:     "#28A745",
  yellow:    "#FFC107",
  yellowBg:  "#FFF8E1",
  yellowText:"#856404",
  red:       "#DC3545",
  gray:      "#6C757D",
  lightGray: "#F8F9FA",
  border:    "#E8EAED",
};


// ============================================================
//  MAIN FUNCTION
// ============================================================

function runEmailAutomation() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet()
                            .getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) { Logger.log("Sheet not found: " + CONFIG.SHEET_NAME); return; }

  ensureNewColumnsExist(sheet);

  var now     = new Date();
  var lastRow = sheet.getLastRow();
  var digest  = { f1: [], f2: [], f3: [], errors: [] };

  Logger.log("Automation started: " + now);
  if (lastRow < 2) { Logger.log("No data found."); return; }

  for (var i = 2; i <= lastRow; i++) {
    var name        = getCellValue(sheet, i, CONFIG.COL.NAME);
    var email       = getCellValue(sheet, i, CONFIG.COL.EMAIL);
    var status      = getCellValue(sheet, i, CONFIG.COL.STATUS);
    var profession  = getCellValue(sheet, i, CONFIG.COL.PROFESSION);
    var scholarship = getCellValue(sheet, i, CONFIG.COL.SCHOLARSHIP);
    var initMail    = getCellValue(sheet, i, CONFIG.COL.INITIAL_MAIL);
    var reviewMail  = getCellValue(sheet, i, CONFIG.COL.REVIEW_MAIL);
    var apprvMail   = getCellValue(sheet, i, CONFIG.COL.APPROVED_MAIL);

    if (!email || !email.includes("@")) continue;
    Logger.log("Row " + i + " | " + name + " | " + email + " | Status: " + status);

    var isScholar = isScholarshipStudent(profession, scholarship);

    // FLOW 1 — Welcome Mail (non-scholarship only)
    if (!isScholar && isNo(initMail) && !isSkipStatus(status)) {
      try {
        sendWelcomeMail(name, email, profession);
        sheet.getRange(i, CONFIG.COL.INITIAL_MAIL).setValue("Yes");
        digest.f1.push({ name: name, email: email });
        Logger.log("Flow 1 sent: " + email);
        Utilities.sleep(2000);
      } catch(e) {
        digest.errors.push("Flow1 | " + name + " | " + email + " | " + e.message);
        Logger.log("Flow 1 Error: " + e.message);
      }
    }

    // FLOW 2 — Scholarship Review Mail (directly, no welcome)
    if (isScholar && isNo(reviewMail) && !isSkipStatus(status)) {
      try {
        sendReviewMail(name, email);
        sheet.getRange(i, CONFIG.COL.REVIEW_MAIL).setValue("Yes");
        sheet.getRange(i, CONFIG.COL.REVIEW_TIME).setValue(now.toISOString());
        digest.f2.push({ name: name, email: email });
        Logger.log("Flow 2 sent: " + email);
        Utilities.sleep(2000);
      } catch(e) {
        digest.errors.push("Flow2 | " + name + " | " + email + " | " + e.message);
        Logger.log("Flow 2 Error: " + e.message);
      }
    }

    // FLOW 3 — Approved Mail (24hr after Flow 2)
    var reviewTimeFresh = sheet.getRange(i, CONFIG.COL.REVIEW_TIME).getValue();
    var reviewTimeStr   = reviewTimeFresh ? reviewTimeFresh.toString() : "";
    var reviewDateObj   = reviewTimeStr ? new Date(reviewTimeStr) : null;
    var reviewMailNow   = getCellValue(sheet, i, CONFIG.COL.REVIEW_MAIL);
    var apprvMailNow    = getCellValue(sheet, i, CONFIG.COL.APPROVED_MAIL);

    Logger.log("  Flow3 | reviewMail:" + reviewMailNow + " | hrs:" +
               (reviewDateObj && !isNaN(reviewDateObj.getTime()) ?
                hoursElapsed(reviewDateObj, now).toFixed(2) : "N/A"));

    if (
      reviewMailNow.toLowerCase() === "yes" &&
      isNo(apprvMailNow) &&
      reviewDateObj && !isNaN(reviewDateObj.getTime()) &&
      hoursElapsed(reviewDateObj, now) >= CONFIG.FLOW3_DELAY_HOURS
    ) {
      try {
        sendApprovedMail(name, email);
        sheet.getRange(i, CONFIG.COL.APPROVED_MAIL).setValue("Yes");
        digest.f3.push({ name: name, email: email });
        Logger.log("Flow 3 sent: " + email);
        Utilities.sleep(2000);
      } catch(e) {
        digest.errors.push("Flow3 | " + name + " | " + email + " | " + e.message);
        Logger.log("Flow 3 Error: " + e.message);
      }
    }
  }

  var total = digest.f1.length + digest.f2.length + digest.f3.length;
  Logger.log("F1:" + digest.f1.length + " F2:" + digest.f2.length + " F3:" + digest.f3.length);
  Logger.log("Done: " + new Date());
  if (total > 0 || digest.errors.length > 0) sendAdminDigest(digest, now);
}


// ============================================================
//  ADMIN DIGEST
// ============================================================

function sendAdminDigest(digest, runTime) {
  var B = CONFIG.BYTETOCODE;
  var total = digest.f1.length + digest.f2.length + digest.f3.length;
  var runTimeStr = Utilities.formatDate(runTime, Session.getScriptTimeZone(), "dd MMM yyyy, hh:mm a");

  function rows(list) {
    if (!list.length) return "<tr><td colspan='3' style='padding:12px;text-align:center;font-size:13px;color:#9AA0A6;font-style:italic;'>No emails sent</td></tr>";
    return list.map(function(r, idx) {
      var bg = idx % 2 === 0 ? "#FFFFFF" : "#F8F9FA";
      return "<tr style='background:" + bg + ";'>" +
        "<td style='padding:9px 12px;font-size:13px;color:#5F6368;border-bottom:1px solid #F1F3F4;'>" + (idx+1) + "</td>" +
        "<td style='padding:9px 12px;font-size:13px;font-weight:600;color:#202124;border-bottom:1px solid #F1F3F4;'>" + r.name + "</td>" +
        "<td style='padding:9px 12px;font-size:13px;color:#1A73E8;border-bottom:1px solid #F1F3F4;'>" + r.email + "</td>" +
        "</tr>";
    }).join("");
  }

  function stat(count, label, color) {
    return "<td style='text-align:center;padding:0 6px;'>" +
      "<div style='background:#FFFFFF;border:1px solid #E8EAED;border-radius:10px;padding:14px 10px;'>" +
      "<div style='font-size:26px;font-weight:900;color:" + color + ";line-height:1;'>" + count + "</div>" +
      "<div style='font-size:10px;color:#9AA0A6;margin-top:4px;font-weight:600;text-transform:uppercase;letter-spacing:.5px;'>" + label + "</div>" +
      "</div></td>";
  }

  function flowTable(title, color, list) {
    return "<div style='font-size:11px;font-weight:800;color:#3C4043;text-transform:uppercase;letter-spacing:1.5px;margin-bottom:10px;padding-left:12px;border-left:4px solid " + color + ";'>" + title + "</div>" +
      "<table width='100%' cellpadding='0' cellspacing='0' style='border:1px solid #E8EAED;border-radius:10px;overflow:hidden;margin-bottom:22px;'>" +
      "<tr style='background:#F8F9FA;'>" +
      "<th style='padding:9px 12px;font-size:11px;color:#9AA0A6;text-align:left;font-weight:700;'>#</th>" +
      "<th style='padding:9px 12px;font-size:11px;color:#9AA0A6;text-align:left;font-weight:700;'>Name</th>" +
      "<th style='padding:9px 12px;font-size:11px;color:#9AA0A6;text-align:left;font-weight:700;'>Email</th>" +
      "</tr>" + rows(list) + "</table>";
  }

  var errorsHtml = "";
  if (digest.errors.length) {
    errorsHtml = "<div style='background:#FFF5F5;border:1px solid #FFCDD2;border-radius:10px;padding:16px;'>" +
      "<div style='font-size:11px;font-weight:800;color:#C62828;text-transform:uppercase;letter-spacing:1px;margin-bottom:10px;'>Errors (" + digest.errors.length + ")</div>" +
      digest.errors.map(function(e){ return "<div style='font-size:12px;color:#B71C1C;padding:3px 0;font-family:monospace;'>" + e + "</div>"; }).join("") +
      "</div>";
  }

  var html =
    "<!DOCTYPE html><html><head><meta charset='UTF-8'></head>" +
    "<body style='margin:0;padding:0;background:#F0F2F5;font-family:Segoe UI,Arial,sans-serif;'>" +
    "<table width='100%' cellpadding='0' cellspacing='0' style='background:#F0F2F5;padding:24px 16px;'>" +
    "<tr><td align='center'><table width='600' cellpadding='0' cellspacing='0' style='max-width:600px;width:100%;'>" +
    // header
    "<tr><td style='background:#141414;border-radius:14px 14px 0 0;padding:20px 28px;'>" +
    "<table width='100%' cellpadding='0' cellspacing='0'><tr>" +
    "<td><span style='font-size:18px;font-weight:900;color:#E8541A;'>Byte</span><span style='font-size:18px;font-weight:900;color:#FFFFFF;'>ToCode</span>" +
    "<span style='display:inline-block;margin-left:10px;background:rgba(232,84,26,.2);color:#E8541A;font-size:10px;font-weight:700;padding:3px 10px;border-radius:20px;border:1px solid rgba(232,84,26,.3);vertical-align:middle;'>ADMIN DIGEST</span></td>" +
    "<td style='text-align:right;font-size:11px;color:#888;'>" + runTimeStr + "</td></tr></table></td></tr>" +
    // body
    "<tr><td style='background:#FFFFFF;padding:28px;border-left:1px solid #E8EAED;border-right:1px solid #E8EAED;'>" +
    "<p style='font-size:15px;font-weight:700;color:#202124;margin:0 0 4px;'>Automation Run Complete</p>" +
    "<p style='font-size:13px;color:#5F6368;margin:0 0 22px;'>Summary of all emails sent in this run.</p>" +
    "<table width='100%' cellpadding='0' cellspacing='0' style='background:#F8F9FA;border-radius:12px;padding:14px;margin-bottom:26px;'><tr>" +
    stat(total,               "Total",    BRAND.orange) +
    stat(digest.f1.length,    "Welcome",  BRAND.orange) +
    stat(digest.f2.length,    "Review",   "#1A73E8") +
    stat(digest.f3.length,    "Approved", BRAND.green) +
    stat(digest.errors.length,"Errors",   digest.errors.length > 0 ? BRAND.red : "#9AA0A6") +
    "</tr></table>" +
    flowTable("Flow 1 — Welcome (" + digest.f1.length + ")",  BRAND.orange, digest.f1) +
    flowTable("Flow 2 — Review (" + digest.f2.length + ")",   "#1A73E8",    digest.f2) +
    flowTable("Flow 3 — Approved (" + digest.f3.length + ")", BRAND.green,  digest.f3) +
    errorsHtml + "</td></tr>" +
    "<tr><td style='background:#141414;border-radius:0 0 14px 14px;padding:18px 28px;text-align:center;'>" +
    "<p style='margin:0;font-size:10px;color:#555;'>ByteToCode Automation &nbsp;&#183;&nbsp; " + runTimeStr + "</p></td></tr>" +
    "</table></td></tr></table></body></html>";

  var subject = "[ByteToCode] Run Summary — " + total + " email(s) sent" +
    (digest.errors.length ? " | " + digest.errors.length + " error(s)" : "") + " | " + runTimeStr;

  GmailApp.sendEmail(B.email, subject, "", { name: "ByteToCode Automation", htmlBody: html });
  Logger.log("Admin digest sent.");
}


// ============================================================
//  HELPERS
// ============================================================

function getCellValue(sheet, row, col) {
  return (sheet.getRange(row, col).getValue() || "").toString().trim();
}
function isNo(val) { var v = val.toLowerCase(); return v === "" || v === "no"; }
function isSkipStatus(status) {
  return CONFIG.SKIP_STATUS.some(function(s){ return status.toLowerCase() === s.toLowerCase(); });
}
function isScholarshipStudent(profession, scholarship) {
  var prof = profession.toLowerCase().replace(/[_\s]/g, "");
  var sc   = scholarship.toLowerCase().replace(/[_\s,।]/g, "");
  var isSt = prof.includes("student") && (prof.includes("university") || prof.includes("college"));
  var want = sc.includes("হ্যাঁ") || sc.includes("yes") || sc.includes("আবেদন");
  Logger.log("  isStudent:" + isSt + " wantsScholar:" + want);
  return isSt && want;
}
function hoursElapsed(from, to) {
  try {
    var f = from instanceof Date ? from : new Date(from.toString());
    var t = to   instanceof Date ? to   : new Date(to.toString());
    if (isNaN(f.getTime()) || isNaN(t.getTime())) return 0;
    return (t - f) / 3600000;
  } catch(e) { Logger.log("hoursElapsed error: " + e.message); return 0; }
}
function getFirstName(n) { return (n || "").trim().split(/\s+/)[0] || "there"; }
function waLink(phone, msg) {
  return "https://wa.me/" + phone.replace(/\+/g,"") + "?text=" + encodeURIComponent(msg);
}


// ============================================================
//  HTML COMPONENTS  (all string concat — zero template literals)
// ============================================================

// ── tc Logo SVG ───────────────────────────────────────────────
function tcLogo(size) {
  size = size || 40;
  return "<svg width='" + size + "' height='" + size + "' viewBox='0 0 100 100' " +
    "xmlns='http://www.w3.org/2000/svg' style='display:inline-block;vertical-align:middle;'>" +
    "<circle cx='50' cy='50' r='50' fill='#141414'/>" +
    "<rect x='22' y='28' width='56' height='11' rx='5.5' fill='#E8541A'/>" +
    "<rect x='44' y='28' width='12' height='52' rx='6' fill='#E8541A'/>" +
    "<path d='M58,42 A20,20 0 1,1 58,62 L68,62 A30,30 0 1,0 68,42 Z' fill='#E8541A'/>" +
    "<path d='M58,54 A10,10 0 0,0 58,58 L70,58 A22,22 0 0,1 70,54 Z' fill='#FFFFFF'/>" +
    "</svg>";
}

// ── buildEmailHtml ────────────────────────────────────────────
// Clean header: tc logo + ByteToCode only (no tagline, no instructor, no price)
function buildEmailHtml(preheader, bodyContent) {
  var B = CONFIG.BYTETOCODE;

  return (
    "<!DOCTYPE html><html lang='en'><head>" +
    "<meta charset='UTF-8'><meta name='viewport' content='width=device-width,initial-scale=1'>" +
    "<title>ByteToCode</title></head>" +
    "<body style='margin:0;padding:0;background:#F0F2F5;font-family:Segoe UI,Helvetica,Arial,sans-serif;'>" +

    // Preheader
    "<div style='display:none;max-height:0;overflow:hidden;color:#F0F2F5;font-size:1px;'>" + preheader + "</div>" +

    "<table width='100%' cellpadding='0' cellspacing='0' style='background:#F0F2F5;padding:20px 16px;'>" +
    "<tr><td align='center'>" +
    "<table width='600' cellpadding='0' cellspacing='0' style='max-width:600px;width:100%;'>" +

    // ══ HEADER — clean: logo + ByteToCode only ══
    "<tr>" +
    "<td style='background:#141414;border-radius:14px 14px 0 0;padding:18px 28px;text-align:center;'>" +
    "<table cellpadding='0' cellspacing='0' style='display:inline-table;'><tr>" +
    "<td style='vertical-align:middle;padding-right:10px;'>" + tcLogo(42) + "</td>" +
    "<td style='vertical-align:middle;'>" +
    "<span style='font-family:Georgia,serif;font-size:26px;font-weight:900;color:#E8541A;letter-spacing:-.5px;'>Byte</span>" +
    "<span style='font-family:Georgia,serif;font-size:26px;font-weight:900;color:#FFFFFF;letter-spacing:-.5px;'>ToCode</span>" +
    "</td>" +
    "</tr></table>" +
    "</td>" +
    "</tr>" +

    // ══ BANNER — LIVE badge + course title ══
    "<tr>" +
    "<td style='background:linear-gradient(160deg,#1a0a00 0%,#1E1E1E 70%,#0a0a14 100%);padding:18px 28px;'>" +
    "<span style='display:inline-block;background:#DC3545;color:#fff;font-size:9px;font-weight:800;letter-spacing:2px;text-transform:uppercase;padding:2px 8px;border-radius:4px;margin-bottom:8px;'>&#9679; LIVE COURSE</span>" +
    "<div style='font-family:Georgia,serif;font-size:22px;font-weight:900;line-height:1.2;'>" +
    "<span style='color:#E8541A;'>DATA SCIENCE &amp;</span><br>" +
    "<span style='color:#FFFFFF;'>MACHINE LEARNING</span>" +
    "<span style='color:#E8541A;font-style:italic;font-size:16px;'> with Python</span>" +
    "</div>" +
    "</td>" +
    "</tr>" +

    // ══ BODY ══
    "<tr>" +
    "<td style='background:#FFFFFF;padding:28px 32px;border-left:1px solid #E8EAED;border-right:1px solid #E8EAED;'>" +
    bodyContent +
    "</td>" +
    "</tr>" +

    // ══ FOOTER ══
    "<tr>" +
    "<td style='background:#141414;border-radius:0 0 14px 14px;padding:18px 24px;text-align:center;'>" +
    "<p style='margin:0 0 6px;font-size:11px;color:#888;'>Questions? We are always here for you.</p>" +
    "<p style='margin:0 0 8px;'>" +
    "<a href='https://wa.me/" + B.whatsapp.replace(/\+/g,"") + "' style='color:#25D366;text-decoration:none;font-weight:700;font-size:11px;'>WhatsApp: " + B.whatsapp + "</a>" +
    "&nbsp;|&nbsp;" +
    "<a href='mailto:" + B.email + "' style='color:#E8541A;text-decoration:none;font-size:11px;'>" + B.email + "</a>" +
    "</p>" +
    "<p style='margin:0;font-size:10px;color:#555;'>&copy; 2026 ByteToCode &nbsp;&#183;&nbsp; Bangladesh's #1 Data Science &amp; Machine Learning Course</p>" +
    "</td>" +
    "</tr>" +

    "</table>" +
    "</td></tr></table>" +
    "</body></html>"
  );
}

// ── Section heading ───────────────────────────────────────────
function sectionHead(title) {
  return (
    "<div style='background:#F8F9FA;border-left:4px solid #E8541A;" +
    "padding:9px 14px;margin:22px 0 14px;border-radius:0 8px 8px 0;'>" +
    "<span style='font-size:11px;font-weight:800;color:#3C4043;" +
    "text-transform:uppercase;letter-spacing:1.5px;'>" + title + "</span>" +
    "</div>"
  );
}

// ── Info row (pic 3 style — square icon + label + value + bottom line) ─
function infoRow(label, value) {
  return (
    "<tr>" +
    "<td style='padding:10px 12px 10px 0;border-bottom:1px solid #F1F3F4;" +
    "font-size:13px;color:#5F6368;width:38%;vertical-align:top;'>" +
    "<span style='display:inline-block;width:8px;height:8px;background:#E8541A;" +
    "margin-right:8px;vertical-align:middle;'></span>" + label +
    "</td>" +
    "<td style='padding:10px 0;border-bottom:1px solid #F1F3F4;" +
    "font-size:13px;color:#202124;font-weight:600;vertical-align:top;'>" +
    value +
    "</td>" +
    "</tr>"
  );
}

// ── Info table wrapper ────────────────────────────────────────
function infoTable(rows) {
  return "<table width='100%' cellpadding='0' cellspacing='0'>" + rows + "</table>";
}

// ── Step row ──────────────────────────────────────────────────
function stepRow(num, text) {
  return (
    "<tr><td style='padding:9px 0;font-size:13px;color:#202124;vertical-align:top;'>" +
    "<span style='display:inline-block;background:#FFF0EB;color:#E8541A;font-weight:800;" +
    "font-size:11px;padding:2px 8px;border-radius:4px;margin-right:10px;" +
    "border:1px solid rgba(232,84,26,.3);'>STEP " + num + "</span>" +
    text + "</td></tr>"
  );
}

// ── CTA Button ────────────────────────────────────────────────
function ctaBtn(text, url, bg, tc) {
  return (
    "<div style='text-align:center;margin:20px 0 6px;'>" +
    "<a href='" + url + "' style='display:inline-block;background:" + (bg||"#E8541A") + ";color:" + (tc||"#FFFFFF") + ";" +
    "text-decoration:none;font-weight:700;font-size:15px;padding:13px 32px;border-radius:10px;letter-spacing:.3px;'>" +
    text + "</a></div>"
  );
}

// ── Urgency box ───────────────────────────────────────────────
function urgencyBox(msg) {
  return (
    "<div style='background:#FFF8E1;border:1px solid #FFC107;border-radius:8px;" +
    "padding:12px 16px;margin:14px 0 0;font-size:13px;color:#856404;'>" +
    msg + "</div>"
  );
}

// ── Curriculum link row ───────────────────────────────────────
function curriculumRow(link) {
  return infoRow(
    "Syllabus",
    "<a href='" + link + "' style='color:#E8541A;text-decoration:none;font-weight:600;'>View Full Curriculum &#8594;</a>"
  );
}

// ── Demo class row ────────────────────────────────────────────
function demoRow(link) {
  return infoRow(
    "Demo Class",
    "<a href='" + link + "' style='color:#E8541A;text-decoration:none;font-weight:600;'>Watch Free Demo on YouTube &#8594;</a>"
  );
}


// ============================================================
//  EMAIL SENDERS
// ============================================================

// ── FLOW 1: Welcome Mail ──────────────────────────────────────
function sendWelcomeMail(name, email, profession) {
  var B         = CONFIG.BYTETOCODE;
  var firstName = getFirstName(name);
  var isStudent = profession.toLowerCase().includes("student");
  var earlyPct  = Math.round(((B.regular_fee - B.early_bird) / B.regular_fee) * 100);
  var subject   = "Welcome to ByteToCode, " + firstName + "!";
  var preheader = "Your journey into Data Science & ML starts here.";

  var body =
    "<p style='font-size:20px;font-weight:800;color:#202124;margin:0 0 6px;'>Hi " + firstName + ",</p>" +
    "<p style='font-size:14px;color:#5F6368;margin:0 0 18px;line-height:1.7;'>" +
    "Welcome to <strong style='color:#E8541A;'>ByteToCode!</strong> " +
    "Thank you for registering your interest. We are excited to have you here. Here is everything you need to know to get started.</p>" +

    sectionHead("COURSE DETAILS") +
    infoTable(
      infoRow("Course",       "<strong>" + B.course + "</strong>") +
      infoRow("Batch",        B.batch) +
      infoRow("Starts",       "<strong style='color:#E8541A;'>" + B.start_date + "</strong>") +
      infoRow("Schedule",     B.class_days) +
      infoRow("Duration",     B.duration) +
      infoRow("Platform",     "Google Meet") +
      infoRow("Instructor",   "<strong>" + B.instructor + "</strong><br><span style='font-size:11px;color:#888;font-weight:400;'>" + B.instructor_role + "</span>") +
      demoRow(B.demo_link) +
      curriculumRow(B.curriculum_link)
    ) +

    sectionHead("PRICING") +
    infoTable(
      infoRow("Regular Fee",    "<s style='color:#9AA0A6;'>&#2547;" + B.regular_fee + " BDT</s>") +
      infoRow("Early Bird Fee",
        "<span style='font-size:20px;font-weight:800;color:#E8541A;'>&#2547;" + B.early_bird + " BDT</span>" +
        "&nbsp;<span style='background:#FFF0EB;color:#E8541A;padding:2px 8px;border-radius:4px;" +
        "font-size:11px;font-weight:700;border:1px solid rgba(232,84,26,.3);'>" + earlyPct + "% OFF</span>"
      ) +
      infoRow("Offer Ends",    "<strong>" + B.early_deadline + "</strong>")
    ) +

    sectionHead("HOW TO ENROLL") +
    "<table width='100%' cellpadding='0' cellspacing='0'>" +
    stepRow(1,
      "Send <strong>&#2547;" + B.early_bird + " BDT</strong> via <strong>bKash / Nagad / Rocket</strong> " +
      "(Send Money) to: <strong style='font-size:15px;color:#E8541A;'>" + B.bkash + "</strong>" +
      "&nbsp;<span style='font-size:11px;color:#888;'>(Personal &mdash; not merchant)</span>"
    ) +
    stepRow(2, "Copy the <strong>Transaction ID</strong> or take a <strong>screenshot</strong> of the payment confirmation") +
    stepRow(3, "Send your <strong>Transaction ID or screenshot</strong> on WhatsApp &mdash; your seat will be confirmed immediately") +
    "</table>" +

    ctaBtn("Open WhatsApp &#8594;", waLink(B.whatsapp, B.wa_enroll_msg), "#E8541A", "#FFFFFF") +

    (isStudent ?
      "<div style='background:#FFF8F5;border:1px solid rgba(232,84,26,.3);border-radius:8px;" +
      "padding:12px 16px;margin:14px 0 0;font-size:13px;color:#8B3A1A;'>" +
      "<strong>You registered as a student!</strong> Our team will review your profile for a potential scholarship. Keep an eye on your inbox." +
      "</div>" : ""
    ) +

    urgencyBox(
      "<strong>Only " + B.seats_remaining + " seats remaining!</strong> Early Bird ends <strong>" +
      B.early_deadline + "</strong>. Secure your seat now!"
    );

  GmailApp.sendEmail(email, subject,
    "Welcome to ByteToCode, " + firstName + "! Course starts " + B.start_date, {
    name:     B.name,
    bcc:      B.bcc,
    htmlBody: buildEmailHtml(preheader, body),
  });
}


// ── FLOW 2: Scholarship Review Mail ──────────────────────────
function sendReviewMail(name, email) {
  var B         = CONFIG.BYTETOCODE;
  var firstName = getFirstName(name);
  var subject   = "ByteToCode — Scholarship Application Received";
  var preheader = "We received your scholarship application. Decision within 24 hours.";

  var body =
    "<p style='font-size:20px;font-weight:800;color:#202124;margin:0 0 6px;'>Hi " + firstName + ",</p>" +
    "<p style='font-size:14px;color:#5F6368;margin:0 0 18px;line-height:1.7;'>" +
    "We have successfully received your scholarship application for <strong>" + B.course + "</strong>. " +
    "Our team has started the review process right away.</p>" +

    sectionHead("APPLICATION STATUS") +

    // Visual status timeline only — no bullet text
    "<div style='padding:18px;background:#F8F9FA;border-radius:12px;margin-bottom:16px;'>" +
    "<table width='100%' cellpadding='0' cellspacing='0'><tr>" +

    // Phase 1 — orange (done)
    "<td style='text-align:center;width:30%;padding:0 4px;'>" +
    "<div style='width:36px;height:36px;border-radius:50%;background:#E8541A;color:#fff;" +
    "font-weight:800;font-size:14px;line-height:36px;margin:0 auto 5px;'>1</div>" +
    "<div style='font-size:11px;font-weight:700;color:#E8541A;'>Application</div>" +
    "<div style='font-size:10px;color:#E8541A;margin-top:2px;font-weight:600;'>Received &#10003;</div>" +
    "</td>" +

    // Connector — orange
    "<td style='width:5%;padding-bottom:22px;'>" +
    "<div style='height:2px;background:#E8541A;margin-top:18px;'></div></td>" +

    // Phase 2 — orange (in progress)
    "<td style='text-align:center;width:30%;padding:0 4px;'>" +
    "<div style='width:36px;height:36px;border-radius:50%;background:#E8541A;color:#fff;" +
    "font-weight:800;font-size:14px;line-height:36px;margin:0 auto 5px;'>2</div>" +
    "<div style='font-size:11px;font-weight:700;color:#E8541A;'>Review</div>" +
    "<div style='font-size:10px;color:#E8541A;margin-top:2px;font-weight:600;'>In Progress &#9654;</div>" +
    "</td>" +

    // Connector — grey
    "<td style='width:5%;padding-bottom:22px;'>" +
    "<div style='height:2px;background:#E8EAED;margin-top:18px;'></div></td>" +

    // Phase 3 — grey (pending)
    "<td style='text-align:center;width:30%;padding:0 4px;'>" +
    "<div style='width:36px;height:36px;border-radius:50%;background:#E8EAED;color:#888;" +
    "font-weight:800;font-size:14px;line-height:36px;margin:0 auto 5px;'>3</div>" +
    "<div style='font-size:11px;font-weight:700;color:#888;'>Decision</div>" +
    "<div style='font-size:10px;color:#888;margin-top:2px;'>Within 24 hrs</div>" +
    "</td>" +

    "</tr></table></div>" +

    "<p style='font-size:13px;color:#5F6368;line-height:1.7;margin:0 0 14px;'>" +
    "We will send you our decision within <strong>24 hours</strong>. " +
    "Feel free to reach out if you have any questions.</p>" +

    ctaBtn("Open WhatsApp",
      waLink(B.whatsapp, "Hello ByteToCode! I have a question about my scholarship application."),
      "#25D366", "#FFFFFF"
    );

  GmailApp.sendEmail(email, subject,
    "Hi " + firstName + ", we received your scholarship application. Decision within 24 hours.", {
    name:     B.name,
    bcc:      B.bcc,
    htmlBody: buildEmailHtml(preheader, body),
  });
}


// ── FLOW 3: Scholarship Approved Mail ────────────────────────
function sendApprovedMail(name, email) {
  var B           = CONFIG.BYTETOCODE;
  var firstName   = getFirstName(name);
  var savings     = B.regular_fee - B.scholar_fee;
  var discountPct = Math.round((savings / B.regular_fee) * 100);
  var subject     = "Congratulations " + firstName + "! Your Scholarship is Approved — ByteToCode";
  var preheader   = "Your scholarship is approved! Enroll now at a special reduced fee.";

  var body =
    // Congrats banner
    "<div style='text-align:center;margin-bottom:18px;padding:18px;" +
    "background:linear-gradient(135deg,#F0FFF4,#FFFFFF);border-radius:12px;border:1px solid rgba(40,167,69,.2);'>" +
    "<p style='font-size:22px;font-weight:800;color:#202124;margin:0 0 6px;'>" +
    "Congratulations, " + firstName + "! &#127881;</p>" +
    "<p style='font-size:14px;color:#5F6368;margin:0;line-height:1.6;'>Your scholarship has been " +
    "<strong style='color:#28A745;'>APPROVED.</strong> We are thrilled to offer you a special reduced fee!</p>" +
    "</div>" +

    sectionHead("SCHOLARSHIP DETAILS") +
    infoTable(
      infoRow("Course",      "<strong>" + B.course + "</strong>") +
      infoRow("Batch",       B.batch) +
      infoRow("Starts",      "<strong style='color:#E8541A;'>" + B.start_date + "</strong>") +
      infoRow("Schedule",    B.class_days) +
      infoRow("Duration",    B.duration) +
      infoRow("Platform",    "Google Meet") +
      infoRow("Instructor",  "<strong>" + B.instructor + "</strong><br><span style='font-size:11px;color:#888;font-weight:400;'>" + B.instructor_role + "</span>") +
      demoRow(B.demo_link) +
      curriculumRow(B.curriculum_link)
    ) +

    // Fee breakdown box
    "<div style='background:#F8F9FA;border:1px solid #E8EAED;border-radius:12px;" +
    "padding:18px;margin:18px 0;text-align:center;'>" +
    "<div style='font-size:12px;color:#9AA0A6;margin-bottom:4px;'>Regular Fee</div>" +
    "<div style='font-size:18px;color:#9AA0A6;text-decoration:line-through;margin-bottom:12px;'>&#2547;" + B.regular_fee + " BDT</div>" +
    "<div style='background:#F0FFF4;border:2px solid #28A745;border-radius:10px;padding:14px;margin-bottom:12px;'>" +
    "<div style='font-size:11px;color:#2E7D32;font-weight:800;text-transform:uppercase;letter-spacing:1px;margin-bottom:4px;'>Your Scholarship Fee</div>" +
    "<div style='font-size:34px;font-weight:900;color:#28A745;line-height:1;'>&#2547;" + B.scholar_fee + " BDT</div>" +
    "</div>" +
    "<span style='display:inline-block;background:#D4EDDA;color:#155724;font-weight:700;font-size:13px;" +
    "padding:5px 16px;border-radius:20px;border:1px solid #C3E6CB;'>" +
    "You save &#2547;" + savings + " BDT &mdash; " + discountPct + "% OFF the regular fee!" +
    "</span></div>" +

    sectionHead("HOW TO SECURE YOUR SEAT") +
    "<table width='100%' cellpadding='0' cellspacing='0'>" +
    stepRow(1,
      "Send <strong style='font-size:15px;color:#28A745;'>&#2547;" + B.scholar_fee + " BDT</strong> " +
      "via <strong>bKash / Nagad / Rocket</strong> (Send Money) to: " +
      "<strong style='font-size:15px;color:#28A745;'>" + B.bkash + "</strong>" +
      "&nbsp;<span style='font-size:11px;color:#888;'>(Personal &mdash; not merchant)</span>"
    ) +
    stepRow(2, "Copy the <strong>Transaction ID</strong> or take a <strong>screenshot</strong> of the payment confirmation") +
    stepRow(3, "Send your <strong>Transaction ID or screenshot</strong> on WhatsApp &mdash; your seat will be confirmed immediately") +
    "</table>" +

    ctaBtn("Open WhatsApp &#8594;", waLink(B.whatsapp, B.wa_approved_msg), "#28A745", "#FFFFFF") +

    urgencyBox(
      "<strong>Only " + B.seats_remaining + " seats remaining!</strong> Your scholarship is approved but " +
      "your seat is <strong>not confirmed</strong> until payment is completed. Please enroll as soon as possible!"
    );

  GmailApp.sendEmail(email, subject,
    "Congratulations " + firstName + "! Your scholarship is approved. Your fee: " + B.scholar_fee + " BDT.", {
    name:     B.name,
    bcc:      B.bcc,
    htmlBody: buildEmailHtml(preheader, body),
  });
}


// ============================================================
//  COLUMN SETUP
// ============================================================

function ensureNewColumnsExist(sheet) {
  var lastCol = Math.max(sheet.getLastColumn(), 27);
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var needed  = [
    { col: CONFIG.COL.REVIEW_MAIL,   name: "Review Application Mail Sent"  },
    { col: CONFIG.COL.REVIEW_TIME,   name: "Review Mail Sent Time"          },
    { col: CONFIG.COL.APPROVED_MAIL, name: "Application Approved Mail Sent" },
  ];
  needed.forEach(function(item) {
    if (!(headers[item.col - 1] || "").toString().trim()) {
      sheet.getRange(1, item.col).setValue(item.name);
      sheet.getRange(1, item.col)
           .setBackground(BRAND.black).setFontColor(BRAND.orange).setFontWeight("bold");
      Logger.log("Column created: " + item.name);
    }
  });
}


// ============================================================
//  TRIGGER
// ============================================================

function setupTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === "runEmailAutomation") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("runEmailAutomation").timeBased().everyMinutes(15).create();
  Logger.log("Trigger set: every 15 minutes");
  SpreadsheetApp.getUi().alert("Trigger set! Automation runs every 15 minutes.");
}

function removeTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === "runEmailAutomation") ScriptApp.deleteTrigger(t);
  });
  Logger.log("Trigger removed.");
}


// ============================================================
//  TEST FUNCTIONS
// ============================================================

function testAllMails() {
  var TEST = "your-test-email@gmail.com"; // ← change this
  Logger.log("=== TEST MODE ===");
  sendWelcomeMail("Rahim Ahmed", TEST, "job_holder");
  Utilities.sleep(3000);
  sendReviewMail("Salam Ahmed", TEST);
  Utilities.sleep(3000);
  sendApprovedMail("Salam Ahmed", TEST);
  Logger.log("=== All 3 mails sent to: " + TEST + " ===");
}

function testApprovedMailOnly() {
  var TEST = "your-test-email@gmail.com"; // ← change this
  sendApprovedMail("Salam Ahmed", TEST);
  Logger.log("Approved mail sent to: " + TEST);
}

function debugRow() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  var ROW   = 2; // ← change row number to debug
  Logger.log("Name:        " + getCellValue(sheet, ROW, CONFIG.COL.NAME));
  Logger.log("Email:       " + getCellValue(sheet, ROW, CONFIG.COL.EMAIL));
  Logger.log("Status:      " + getCellValue(sheet, ROW, CONFIG.COL.STATUS));
  Logger.log("Profession:  " + getCellValue(sheet, ROW, CONFIG.COL.PROFESSION));
  Logger.log("Scholarship: " + getCellValue(sheet, ROW, CONFIG.COL.SCHOLARSHIP));
  Logger.log("InitMail:    " + getCellValue(sheet, ROW, CONFIG.COL.INITIAL_MAIL));
  Logger.log("ReviewMail:  " + getCellValue(sheet, ROW, CONFIG.COL.REVIEW_MAIL));
  Logger.log("ReviewTime:  " + sheet.getRange(ROW, CONFIG.COL.REVIEW_TIME).getValue());
  Logger.log("ApprovedMail:" + getCellValue(sheet, ROW, CONFIG.COL.APPROVED_MAIL));
  Logger.log("isScholar:   " + isScholarshipStudent(
    getCellValue(sheet, ROW, CONFIG.COL.PROFESSION),
    getCellValue(sheet, ROW, CONFIG.COL.SCHOLARSHIP)
  ));
}