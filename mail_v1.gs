// ============================================================
//   ByteToCode — Automated Email System
//   Version: 3.0
//   - Brand colors (Orange #E8541A)
//   - Emoji removed (email-safe symbols)
//   - HTML Course Banner (poster-inspired)
//   - Curriculum link in all 3 mails
//   - Bug fixes from v2
// ============================================================


// ============================================================
//  ⚙️  CONFIGURATION
// ============================================================

const CONFIG = {

  SHEET_NAME: "mail",

  BYTETOCODE: {
    name:           "ByteToCode",
    email:          "hr.hml.public@gmail.com",
    bcc:            "hr.hml.public@gmail.com",
    whatsapp:       "+8801560047724",
    course:         "Data Science & Machine Learning with Python",
    instructor:     "Md. Reja E Rabbi Tonmoy",
    instructor_role:"Machine Learning Engineer at Pathao",
    batch:          "Batch 03",
    start_date:     "18th May, 2026",
    class_days:     "Every Friday & Saturday (Evening)",
    duration:       "3 Months · 30+ Live Classes",
    regular_fee:    4500,
    early_bird:     3000,
    scholar_fee:    2500,
    early_deadline: "8th May, 2026",
    bkash:          "01926968833",
    portal_link:    "https://www.facebook.com/profile.php?id=61572392372355",
    curriculum_link:"https://drive.google.com/file/d/1xSCpgMjxWoYEWRg6Wv-ogD5V_8wLcEab/view?usp=sharing",

    // Pre-filled WhatsApp messages for CTA buttons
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
  orange:     "#E8541A",
  orangeLight:"#FF6B35",
  black:      "#141414",
  darkGray:   "#1E1E1E",
  white:      "#FFFFFF",
  green:      "#28A745",
  greenLight: "#D4EDDA",
  greenDark:  "#155724",
  yellow:     "#FFC107",
  yellowBg:   "#FFF8E1",
  yellowText: "#856404",
  red:        "#DC3545",
  gray:       "#6C757D",
  lightGray:  "#F8F9FA",
  border:     "#E8EAED",
};


// ============================================================
//  MAIN FUNCTION
// ============================================================

function runEmailAutomation() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
                              .getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    Logger.log("Sheet not found: " + CONFIG.SHEET_NAME);
    return;
  }

  ensureNewColumnsExist(sheet);

  const now     = new Date();
  const lastRow = sheet.getLastRow();

  // Digest lists — track every mail sent this run
  const digest = {
    f1: [],   // { name, email }
    f2: [],
    f3: [],
    errors: [],
  };

  Logger.log("Automation started: " + now);
  if (lastRow < 2) { Logger.log("No data found."); return; }

  for (let i = 2; i <= lastRow; i++) {
    const name       = getCellValue(sheet, i, CONFIG.COL.NAME);
    const email      = getCellValue(sheet, i, CONFIG.COL.EMAIL);
    const status     = getCellValue(sheet, i, CONFIG.COL.STATUS);
    const profession = getCellValue(sheet, i, CONFIG.COL.PROFESSION);
    const scholarship= getCellValue(sheet, i, CONFIG.COL.SCHOLARSHIP);
    const initMail   = getCellValue(sheet, i, CONFIG.COL.INITIAL_MAIL);
    const reviewMail = getCellValue(sheet, i, CONFIG.COL.REVIEW_MAIL);
    const reviewTime = sheet.getRange(i, CONFIG.COL.REVIEW_TIME).getValue();
    const apprvMail  = getCellValue(sheet, i, CONFIG.COL.APPROVED_MAIL);

    if (!email || !email.includes("@")) continue;

    Logger.log("Row " + i + " | " + name + " | " + email + " | Status: " + status + " | InitMail: " + initMail);

    const isScholar = isScholarshipStudent(profession, scholarship);

    // ── FLOW 1: Welcome Mail (Regular students only — skip scholarship students)
    if (!isScholar && isNo(initMail) && !isSkipStatus(status)) {
      try {
        sendWelcomeMail(name, email, profession);
        sheet.getRange(i, CONFIG.COL.INITIAL_MAIL).setValue("Yes");
        digest.f1.push({ name: name, email: email });
        Logger.log("Flow 1 (Welcome) sent: " + email);
        Utilities.sleep(2000);
      } catch(e) {
        digest.errors.push("Flow1 | " + name + " | " + email + " | " + e.message);
        Logger.log("Flow 1 Error: " + email + " | " + e.message);
      }
    }

    // ── FLOW 2: Scholarship Review Mail
    // Scholarship students come here directly (skip Flow 1)
    // Trigger: isScholar + reviewMail is blank + not skip status
    if (isScholar && isNo(reviewMail) && !isSkipStatus(status)) {
      try {
        sendReviewMail(name, email);
        sheet.getRange(i, CONFIG.COL.REVIEW_MAIL).setValue("Yes");
        // Store timestamp as ISO string for reliable parsing
        sheet.getRange(i, CONFIG.COL.REVIEW_TIME).setValue(now.toISOString());
        digest.f2.push({ name: name, email: email });
        Logger.log("Flow 2 (Review) sent: " + email);
        Utilities.sleep(2000);
      } catch(e) {
        digest.errors.push("Flow2 | " + name + " | " + email + " | " + e.message);
        Logger.log("Flow 2 Error: " + email + " | " + e.message);
      }
    }

    // ── FLOW 3: Scholarship Approved Mail (24hr after Flow 2)
    // FIX: Read reviewTime fresh from sheet, parse safely
    const reviewTimeFresh = sheet.getRange(i, CONFIG.COL.REVIEW_TIME).getValue();
    const reviewTimeStr   = reviewTimeFresh ? reviewTimeFresh.toString() : "";
    const reviewDateObj   = reviewTimeStr ? new Date(reviewTimeStr) : null;
    const reviewMailNow   = getCellValue(sheet, i, CONFIG.COL.REVIEW_MAIL);
    const apprvMailNow    = getCellValue(sheet, i, CONFIG.COL.APPROVED_MAIL);

    Logger.log("  Flow3 check | reviewMail: " + reviewMailNow +
               " | apprvMail: " + apprvMailNow +
               " | reviewTime: " + reviewTimeStr +
               " | hoursElapsed: " + (reviewDateObj ? hoursElapsed(reviewDateObj, now).toFixed(2) : "N/A"));

    if (
      reviewMailNow.toLowerCase() === "yes" &&
      isNo(apprvMailNow) &&
      reviewDateObj &&
      !isNaN(reviewDateObj.getTime()) &&
      hoursElapsed(reviewDateObj, now) >= CONFIG.FLOW3_DELAY_HOURS
    ) {
      try {
        sendApprovedMail(name, email);
        sheet.getRange(i, CONFIG.COL.APPROVED_MAIL).setValue("Yes");
        digest.f3.push({ name: name, email: email });
        Logger.log("Flow 3 (Approved) sent: " + email);
        Utilities.sleep(2000);
      } catch(e) {
        digest.errors.push("Flow3 | " + name + " | " + email + " | " + e.message);
        Logger.log("Flow 3 Error: " + email + " | " + e.message);
      }
    }
  }

  const total = digest.f1.length + digest.f2.length + digest.f3.length;
  Logger.log("Flow 1 (Welcome):  " + digest.f1.length);
  Logger.log("Flow 2 (Review):   " + digest.f2.length);
  Logger.log("Flow 3 (Approved): " + digest.f3.length);
  Logger.log("Errors: "           + digest.errors.length);
  Logger.log("Done: "             + new Date());

  // Send digest only if at least 1 mail was sent OR there were errors
  if (total > 0 || digest.errors.length > 0) {
    sendAdminDigest(digest, now);
  }
}


// ============================================================
//  ADMIN DIGEST EMAIL
// ============================================================

function sendAdminDigest(digest, runTime) {
  const B     = CONFIG.BYTETOCODE;
  const total = digest.f1.length + digest.f2.length + digest.f3.length;

  const runTimeStr = Utilities.formatDate(
    runTime,
    Session.getScriptTimeZone(),
    "dd MMM yyyy, hh:mm a"
  );

  // ── Build recipient rows ──
  function recipientRows(list) {
    if (list.length === 0) {
      return `<tr><td colspan="3" style="padding:12px;text-align:center;
              font-size:13px;color:#9AA0A6;font-style:italic;">
              No emails sent in this run</td></tr>`;
    }
    return list.map((r, idx) => `
      <tr style="background:${idx % 2 === 0 ? '#FFFFFF' : '#F8F9FA'};">
        <td style="padding:10px 12px;font-size:13px;color:#5F6368;
                   border-bottom:1px solid #F1F3F4;">${idx + 1}</td>
        <td style="padding:10px 12px;font-size:13px;font-weight:600;
                   color:#202124;border-bottom:1px solid #F1F3F4;">${r.name}</td>
        <td style="padding:10px 12px;font-size:13px;color:#1A73E8;
                   border-bottom:1px solid #F1F3F4;">${r.email}</td>
      </tr>`).join("");
  }

  // ── Build error rows ──
  function errorRows() {
    if (digest.errors.length === 0) return "";
    return `
      <div style="background:#FFF5F5;border:1px solid #FFCDD2;border-radius:10px;
                  padding:16px;margin-top:24px;">
        <div style="font-size:11px;font-weight:800;color:#C62828;
                    text-transform:uppercase;letter-spacing:1px;margin-bottom:10px;">
          Errors (${digest.errors.length})
        </div>
        ${digest.errors.map(e => `
          <div style="font-size:12px;color:#B71C1C;padding:4px 0;
                      font-family:monospace;">${e}</div>`).join("")}
      </div>`;
  }

  // ── Summary stat boxes ──
  function statBox(count, label, color) {
    return `
      <td style="text-align:center;padding:0 8px;">
        <div style="background:#FFFFFF;border:1px solid #E8EAED;border-radius:10px;padding:16px 12px;">
          <div style="font-size:28px;font-weight:900;color:${color};line-height:1;">
            ${count}
          </div>
          <div style="font-size:11px;color:#9AA0A6;margin-top:4px;font-weight:600;
                      text-transform:uppercase;letter-spacing:0.5px;">
            ${label}
          </div>
        </div>
      </td>`;
  }

  const htmlBody = `
<!DOCTYPE html>
<html>
<head><meta charset="UTF-8"></head>
<body style="margin:0;padding:0;background:#F0F2F5;
             font-family:'Segoe UI',Helvetica,Arial,sans-serif;">
<table width="100%" cellpadding="0" cellspacing="0"
       style="background:#F0F2F5;padding:24px 16px;">
<tr><td align="center">
<table width="600" cellpadding="0" cellspacing="0"
       style="max-width:600px;width:100%;">

  <!-- HEADER -->
  <tr>
    <td style="background:${BRAND.black};border-radius:16px 16px 0 0;
               padding:24px 32px;">
      <table width="100%" cellpadding="0" cellspacing="0">
        <tr>
          <td>
            <span style="font-size:20px;font-weight:900;
                         color:${BRAND.orange};">Byte</span><span
                  style="font-size:20px;font-weight:900;color:#FFFFFF;">ToCode</span>
            <span style="display:inline-block;margin-left:10px;
                         background:rgba(232,84,26,0.2);color:${BRAND.orange};
                         font-size:10px;font-weight:700;letter-spacing:1px;
                         padding:3px 10px;border-radius:20px;
                         border:1px solid rgba(232,84,26,0.3);
                         vertical-align:middle;">
              ADMIN DIGEST
            </span>
          </td>
          <td style="text-align:right;font-size:11px;color:#888888;">
            ${runTimeStr}
          </td>
        </tr>
      </table>
    </td>
  </tr>

  <!-- BODY -->
  <tr>
    <td style="background:#FFFFFF;padding:32px;
               border-left:1px solid #E8EAED;border-right:1px solid #E8EAED;">

      <p style="font-size:16px;font-weight:700;color:#202124;margin:0 0 4px;">
        Automation Run Complete
      </p>
      <p style="font-size:13px;color:#5F6368;margin:0 0 24px;">
        Here is a summary of all emails sent in this run.
      </p>

      <!-- STAT BOXES -->
      <table width="100%" cellpadding="0" cellspacing="0"
             style="background:#F8F9FA;border-radius:12px;padding:16px;margin-bottom:28px;">
        <tr>
          ${statBox(total,            "Total Sent",  BRAND.orange)}
          ${statBox(digest.f1.length, "Welcome",     BRAND.orange)}
          ${statBox(digest.f2.length, "Review",      "#1A73E8")}
          ${statBox(digest.f3.length, "Approved",    BRAND.green)}
          ${statBox(digest.errors.length, "Errors",  digest.errors.length > 0 ? "#DC3545" : "#9AA0A6")}
        </tr>
      </table>

      <!-- FLOW 1 TABLE -->
      <div style="font-size:12px;font-weight:800;color:#3C4043;
                  text-transform:uppercase;letter-spacing:1.5px;margin-bottom:10px;
                  padding-left:12px;border-left:4px solid ${BRAND.orange};">
        Flow 1 — Welcome Mail &nbsp;(${digest.f1.length})
      </div>
      <table width="100%" cellpadding="0" cellspacing="0"
             style="border:1px solid #E8EAED;border-radius:10px;
                    overflow:hidden;margin-bottom:24px;">
        <tr style="background:#F8F9FA;">
          <th style="padding:10px 12px;font-size:11px;color:#9AA0A6;
                     text-align:left;font-weight:700;">#</th>
          <th style="padding:10px 12px;font-size:11px;color:#9AA0A6;
                     text-align:left;font-weight:700;">Name</th>
          <th style="padding:10px 12px;font-size:11px;color:#9AA0A6;
                     text-align:left;font-weight:700;">Email</th>
        </tr>
        ${recipientRows(digest.f1)}
      </table>

      <!-- FLOW 2 TABLE -->
      <div style="font-size:12px;font-weight:800;color:#3C4043;
                  text-transform:uppercase;letter-spacing:1.5px;margin-bottom:10px;
                  padding-left:12px;border-left:4px solid #1A73E8;">
        Flow 2 — Scholarship Review Mail &nbsp;(${digest.f2.length})
      </div>
      <table width="100%" cellpadding="0" cellspacing="0"
             style="border:1px solid #E8EAED;border-radius:10px;
                    overflow:hidden;margin-bottom:24px;">
        <tr style="background:#F8F9FA;">
          <th style="padding:10px 12px;font-size:11px;color:#9AA0A6;
                     text-align:left;font-weight:700;">#</th>
          <th style="padding:10px 12px;font-size:11px;color:#9AA0A6;
                     text-align:left;font-weight:700;">Name</th>
          <th style="padding:10px 12px;font-size:11px;color:#9AA0A6;
                     text-align:left;font-weight:700;">Email</th>
        </tr>
        ${recipientRows(digest.f2)}
      </table>

      <!-- FLOW 3 TABLE -->
      <div style="font-size:12px;font-weight:800;color:#3C4043;
                  text-transform:uppercase;letter-spacing:1.5px;margin-bottom:10px;
                  padding-left:12px;border-left:4px solid ${BRAND.green};">
        Flow 3 — Scholarship Approved Mail &nbsp;(${digest.f3.length})
      </div>
      <table width="100%" cellpadding="0" cellspacing="0"
             style="border:1px solid #E8EAED;border-radius:10px;
                    overflow:hidden;margin-bottom:24px;">
        <tr style="background:#F8F9FA;">
          <th style="padding:10px 12px;font-size:11px;color:#9AA0A6;
                     text-align:left;font-weight:700;">#</th>
          <th style="padding:10px 12px;font-size:11px;color:#9AA0A6;
                     text-align:left;font-weight:700;">Name</th>
          <th style="padding:10px 12px;font-size:11px;color:#9AA0A6;
                     text-align:left;font-weight:700;">Email</th>
        </tr>
        ${recipientRows(digest.f3)}
      </table>

      ${errorRows()}

    </td>
  </tr>

  <!-- FOOTER -->
  <tr>
    <td style="background:${BRAND.black};border-radius:0 0 16px 16px;
               padding:20px 32px;text-align:center;">
      <p style="margin:0;font-size:11px;color:#555555;">
        ByteToCode Automation &nbsp;&#183;&nbsp; Admin Digest &nbsp;&#183;&nbsp; ${runTimeStr}
      </p>
    </td>
  </tr>

</table>
</td></tr>
</table>
</body>
</html>`;

  const totalStr  = total + " email" + (total !== 1 ? "s" : "");
  const errorStr  = digest.errors.length > 0 ? " | " + digest.errors.length + " error(s)" : "";
  const subject   = "[ByteToCode] Run Summary — " + totalStr + " sent" + errorStr + " | " + runTimeStr;

  GmailApp.sendEmail(B.email, subject, "", {
    name:     "ByteToCode Automation",
    htmlBody: htmlBody,
  });

  Logger.log("Admin digest sent to: " + B.email);
}


// ============================================================
//  CONDITION HELPERS
// ============================================================

function getCellValue(sheet, row, col) {
  return (sheet.getRange(row, col).getValue() || "").toString().trim();
}

function isNo(val) {
  const v = val.toLowerCase();
  return v === "" || v === "no";
}

function isSkipStatus(status) {
  return CONFIG.SKIP_STATUS.some(s =>
    status.toLowerCase() === s.toLowerCase()
  );
}

function isScholarshipStudent(profession, scholarship) {
  const prof  = profession.toLowerCase().replace(/[_\s]/g, "");
  const sc    = scholarship.toLowerCase().replace(/[_\s,।]/g, "");
  const isStud = prof.includes("student") &&
                 (prof.includes("university") || prof.includes("college"));
  const wantSc = sc.includes("হ্যাঁ") || sc.includes("yes") || sc.includes("আবেদন");
  Logger.log("  isStudent: " + isStud + " | wantsScholar: " + wantSc);
  return isStud && wantSc;
}

function hoursElapsed(from, to) {
  try {
    const fromDate = (from instanceof Date) ? from : new Date(from.toString());
    const toDate   = (to   instanceof Date) ? to   : new Date(to.toString());
    if (isNaN(fromDate.getTime()) || isNaN(toDate.getTime())) return 0;
    return (toDate - fromDate) / (1000 * 60 * 60);
  } catch(e) {
    Logger.log("hoursElapsed error: " + e.message);
    return 0;
  }
}

function getFirstName(fullName) {
  if (!fullName) return "there";
  return fullName.trim().split(/\s+/)[0];
}


// ============================================================
//  HTML EMAIL BUILDER
// ============================================================

// ── Master layout wrapper ─────────────────────────────────────
function buildEmailHtml(preheader, bodyContent, showPrice) {
  if (showPrice === undefined) showPrice = true;
  const B = CONFIG.BYTETOCODE;

  // tc logo SVG (matches brand icon)
  const tcSvg = `
    <svg width="36" height="36" viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
      <circle cx="50" cy="50" r="50" fill="${BRAND.black}"/>
      <g fill="${BRAND.orange}">
        <!-- t crossbar -->
        <rect x="22" y="28" width="56" height="11" rx="5.5"/>
        <!-- t stem -->
        <rect x="44" y="28" width="12" height="52" rx="6"/>
        <!-- c arc (approximated) -->
        <path d="M58,42 A20,20 0 1,1 58,62 L68,62 A30,30 0 1,0 68,42 Z" fill="${BRAND.orange}"/>
      </g>
      <path d="M58,54 A10,10 0 0,0 58,58 L70,58 A22,22 0 0,1 70,54 Z" fill="${BRAND.white}"/>
    </svg>`;

  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <meta name="color-scheme" content="light">
  <title>ByteToCode</title>
</head>
<body style="margin:0;padding:0;background:#F0F2F5;font-family:'Segoe UI',Helvetica,Arial,sans-serif;-webkit-font-smoothing:antialiased;">

  <!-- Preheader (hidden preview text) -->
  <div style="display:none;max-height:0;overflow:hidden;color:#F0F2F5;font-size:1px;">
    ${preheader}
  </div>

  <table width="100%" cellpadding="0" cellspacing="0" role="presentation"
         style="background:#F0F2F5;padding:24px 16px;">
    <tr><td align="center">
      <table width="600" cellpadding="0" cellspacing="0" role="presentation"
             style="max-width:600px;width:100%;">

        <!-- ═══ HEADER ═══ -->
        <tr>
          <td style="background:${BRAND.black};border-radius:16px 16px 0 0;
                     padding:28px 40px;text-align:center;">

            <!-- Logo row -->
            <table width="100%" cellpadding="0" cellspacing="0" role="presentation">
              <tr>
                <td align="center">
                  <table cellpadding="0" cellspacing="0" role="presentation">
                    <tr>
                      <td style="vertical-align:middle;padding-right:10px;">
                        ${tcSvg}
                      </td>
                      <td style="vertical-align:middle;">
                        <span style="font-family:Georgia,'Times New Roman',serif;
                                     font-size:28px;font-weight:900;letter-spacing:-0.5px;
                                     color:${BRAND.orange};">Byte</span><span
                              style="font-family:Georgia,'Times New Roman',serif;
                                     font-size:28px;font-weight:900;letter-spacing:-0.5px;
                                     color:${BRAND.white};">ToCode</span>
                      </td>
                    </tr>
                  </table>
                </td>
              </tr>
            </table>

            <!-- Batch tag -->
            <div style="margin-top:10px;">
              <span style="display:inline-block;background:rgba(232,84,26,0.2);
                           color:${BRAND.orange};font-size:11px;font-weight:700;
                           letter-spacing:2px;text-transform:uppercase;
                           padding:4px 14px;border-radius:20px;
                           border:1px solid rgba(232,84,26,0.4);">
                ${B.batch} &nbsp;&#183;&nbsp; Data Science &amp; Machine Learning
              </span>
            </div>
          </td>
        </tr>

        <!-- ═══ COURSE BANNER ═══ -->
        <tr>
          <td style="background:${BRAND.darkGray};padding:0;">
            ${courseBanner(showPrice)}
          </td>
        </tr>

        <!-- ═══ BODY ═══ -->
        <tr>
          <td style="background:#FFFFFF;padding:36px 40px;
                     border-left:1px solid ${BRAND.border};
                     border-right:1px solid ${BRAND.border};">
            ${bodyContent}
          </td>
        </tr>

        <!-- ═══ CURRICULUM BUTTON ═══ -->
        <tr>
          <td style="background:#FFFFFF;padding:0 40px 32px;
                     border-left:1px solid ${BRAND.border};
                     border-right:1px solid ${BRAND.border};">
            <table width="100%" cellpadding="0" cellspacing="0" role="presentation"
                   style="background:${BRAND.lightGray};border:1px solid ${BRAND.border};
                          border-radius:12px;padding:20px;">
              <tr>
                <td style="text-align:center;">
                  <div style="font-size:13px;color:${BRAND.gray};margin-bottom:12px;font-weight:600;">
                    Want to see what you'll learn?
                  </div>
                  <a href="${B.curriculum_link}"
                     style="display:inline-block;background:${BRAND.black};
                            color:${BRAND.orange};text-decoration:none;
                            font-weight:700;font-size:14px;
                            padding:12px 28px;border-radius:8px;
                            border:2px solid ${BRAND.orange};letter-spacing:0.3px;">
                    &#8594; &nbsp; View Full Course Curriculum
                  </a>
                </td>
              </tr>
            </table>
          </td>
        </tr>

        <!-- ═══ FOOTER ═══ -->
        <tr>
          <td style="background:${BRAND.black};border-radius:0 0 16px 16px;
                     padding:24px 40px;text-align:center;">
            <p style="margin:0 0 6px;font-size:13px;color:#888888;">
              Questions? We are always here for you.
            </p>
            <p style="margin:0 0 14px;">
              <a href="https://wa.me/${B.whatsapp.replace(/\+/g,'')}"
                 style="color:#25D366;text-decoration:none;font-weight:700;font-size:13px;">
                WhatsApp: ${B.whatsapp}
              </a>
              &nbsp;&nbsp;|&nbsp;&nbsp;
              <a href="mailto:${B.email}"
                 style="color:${BRAND.orange};text-decoration:none;font-size:13px;">
                ${B.email}
              </a>
            </p>
            <p style="margin:0;font-size:11px;color:#555555;">
              &copy; 2026 ByteToCode &nbsp;&#183;&nbsp; Bangladesh's #1 Data Science &amp; Machine Learning Course
            </p>
          </td>
        </tr>

      </table>
    </td></tr>
  </table>
</body>
</html>`;
}


// ── Course Banner (poster-inspired, pure HTML) ────────────────
function courseBanner(showPrice) {
  if (showPrice === undefined) showPrice = true;
  const B = CONFIG.BYTETOCODE;
  const earlyPct = Math.round(((B.regular_fee - B.early_bird) / B.regular_fee) * 100);

  return `
<table width="100%" cellpadding="0" cellspacing="0" role="presentation"
       style="background:linear-gradient(160deg,#1a0a00 0%,${BRAND.darkGray} 60%,#0a0a14 100%);">
  <tr>
    <td style="padding:28px 32px;">

      <!-- LIVE badge -->
      <div style="margin-bottom:14px;">
        <span style="display:inline-block;background:${BRAND.red};color:#fff;
                     font-size:10px;font-weight:800;letter-spacing:2px;
                     text-transform:uppercase;padding:3px 10px;border-radius:4px;">
          &#9679; LIVE COURSE
        </span>
      </div>

      <!-- Course title -->
      <div style="font-family:Georgia,serif;font-size:26px;font-weight:900;
                  line-height:1.2;margin-bottom:6px;">
        <span style="color:${BRAND.orange};">DATA SCIENCE &amp;</span><br>
        <span style="color:#FFFFFF;">MACHINE LEARNING</span><br>
        <span style="color:${BRAND.orange};font-style:italic;font-size:20px;">
          with Python
        </span>
      </div>

      <!-- Divider -->
      <div style="height:2px;background:${BRAND.orange};
                  width:60px;margin:14px 0;opacity:0.7;"></div>

      <!-- Instructor -->
      <div style="margin-bottom:16px;">
        <div style="font-size:14px;font-weight:700;color:#FFFFFF;">
          ${B.instructor}
        </div>
        <div style="font-size:12px;color:${BRAND.orange};margin-top:2px;">
          ${B.instructor_role}
        </div>
      </div>

      <!-- Info pills row -->
      <table cellpadding="0" cellspacing="0" role="presentation">
        <tr>
          <td style="padding-right:8px;padding-bottom:8px;">
            <span style="display:inline-block;background:rgba(232,84,26,0.15);
                         color:${BRAND.orange};font-size:11px;font-weight:600;
                         padding:4px 10px;border-radius:20px;
                         border:1px solid rgba(232,84,26,0.3);">
              ${B.start_date}
            </span>
          </td>
          <td style="padding-right:8px;padding-bottom:8px;">
            <span style="display:inline-block;background:rgba(255,255,255,0.08);
                         color:#CCCCCC;font-size:11px;font-weight:600;
                         padding:4px 10px;border-radius:20px;
                         border:1px solid rgba(255,255,255,0.15);">
              ${B.duration}
            </span>
          </td>
          <td style="padding-bottom:8px;">
            <span style="display:inline-block;background:rgba(255,255,255,0.08);
                         color:#CCCCCC;font-size:11px;font-weight:600;
                         padding:4px 10px;border-radius:20px;
                         border:1px solid rgba(255,255,255,0.15);">
              Google Meet
            </span>
          </td>
        </tr>
      </table>

      <!-- Fee badge (Welcome Mail only) -->
      ${showPrice ? `
      <div style="margin-top:8px;display:inline-block;">
        <table cellpadding="0" cellspacing="0" role="presentation">
          <tr>
            <td style="background:${BRAND.orange};border-radius:8px;padding:10px 18px;text-align:center;">
              <div style="font-size:11px;color:rgba(255,255,255,0.8);
                          text-decoration:line-through;line-height:1;">
                &#2547;${B.regular_fee}
              </div>
              <div style="font-size:20px;font-weight:900;color:#FFFFFF;line-height:1.2;">
                &#2547;${B.early_bird}
              </div>
              <div style="font-size:10px;color:rgba(255,255,255,0.85);font-weight:600;">
                Early Bird &nbsp;(${earlyPct}% OFF)
              </div>
            </td>
            <td style="padding-left:12px;vertical-align:middle;">
              <div style="font-size:11px;color:#AAAAAA;">Offer ends</div>
              <div style="font-size:12px;font-weight:700;color:#FFFFFF;">${B.early_deadline}</div>
            </td>
          </tr>
        </table>
      </div>` : ""}

    </td>
  </tr>
</table>`;
}


// ── Section heading (no emoji — uses orange left border) ──────
function sectionHead(title) {
  return `
<div style="background:#F8F9FA;border-left:4px solid ${BRAND.orange};
            padding:10px 16px;margin:28px 0 16px;border-radius:0 8px 8px 0;">
  <span style="font-size:11px;font-weight:800;color:#3C4043;
               text-transform:uppercase;letter-spacing:1.5px;">${title}</span>
</div>`;
}

// ── Info table row ─────────────────────────────────────────────
function infoRow(icon, label, value) {
  return `
<tr>
  <td style="padding:10px 12px 10px 0;border-bottom:1px solid #F1F3F4;
             font-size:13px;color:#5F6368;width:38%;vertical-align:top;">
    ${icon}&nbsp; ${label}
  </td>
  <td style="padding:10px 0 10px 0;border-bottom:1px solid #F1F3F4;
             font-size:13px;color:#202124;font-weight:600;vertical-align:top;">
    ${value}
  </td>
</tr>`;
}

// ── Primary CTA button ─────────────────────────────────────────
function ctaBtn(text, url, bg, tc) {
  bg = bg || BRAND.orange;
  tc = tc || "#FFFFFF";
  return `
<div style="text-align:center;margin:28px 0 8px;">
  <a href="${url}"
     style="display:inline-block;background:${bg};color:${tc};
            text-decoration:none;font-weight:700;font-size:15px;
            padding:14px 36px;border-radius:10px;letter-spacing:0.3px;">
    ${text}
  </a>
</div>`;
}

// ── Step row ───────────────────────────────────────────────────
function stepRow(num, text) {
  return `
<tr>
  <td style="padding:10px 0;font-size:13px;color:#202124;vertical-align:top;">
    <span style="display:inline-block;background:#FFF0EB;color:${BRAND.orange};
                 font-weight:800;font-size:11px;padding:2px 8px;
                 border-radius:4px;margin-right:10px;border:1px solid rgba(232,84,26,0.3);">
      STEP ${num}
    </span>
    ${text}
  </td>
</tr>`;
}



// ── WhatsApp Click-to-Chat link builder ───────────────────────
// Opens WhatsApp with a pre-filled message ready to send
function waLink(phoneWithPlus, message) {
  const phone   = phoneWithPlus.replace(/\+/g, "");
  const encoded = encodeURIComponent(message);
  return "https://wa.me/" + phone + "?text=" + encoded;
}

// ============================================================
//  EMAIL SENDERS
// ============================================================

// ── FLOW 1: Welcome Mail ──────────────────────────────────────
function sendWelcomeMail(name, email, profession) {
  const B         = CONFIG.BYTETOCODE;
  const firstName = getFirstName(name);
  const isStudent = profession.toLowerCase().includes("student");
  const earlyPct  = Math.round(((B.regular_fee - B.early_bird) / B.regular_fee) * 100);

  const subject = "Welcome to ByteToCode, " + firstName + "!";
  const preheader = "Your journey into Data Science & ML starts here.";

  const body = `
<p style="font-size:22px;font-weight:800;color:#202124;margin:0 0 6px;">
  Hi ${firstName},
</p>
<p style="font-size:15px;color:#5F6368;margin:0 0 24px;line-height:1.7;">
  Welcome to <strong style="color:${BRAND.orange};">ByteToCode!</strong>
  Thank you for registering your interest. We are excited to have you here.
  Here is everything you need to know to get started.
</p>

${sectionHead("COURSE DETAILS")}
<table width="100%" cellpadding="0" cellspacing="0" role="presentation">
  ${infoRow("&#9632;", "Course", "<strong>" + B.course + "</strong>")}
  ${infoRow("&#9632;", "Batch", B.batch)}
  ${infoRow("&#9632;", "Starts", "<strong style='color:" + BRAND.orange + ";'>" + B.start_date + "</strong>")}
  ${infoRow("&#9632;", "Schedule", B.class_days)}
  ${infoRow("&#9632;", "Duration", B.duration)}
  ${infoRow("&#9632;", "Platform", "Google Meet")}
  ${infoRow("&#9632;", "Instructor", "<strong>" + B.instructor + "</strong><br><span style='font-size:11px;color:#888;'>" + B.instructor_role + "</span>")}
</table>

${sectionHead("PRICING")}
<table width="100%" cellpadding="0" cellspacing="0" role="presentation">
  ${infoRow("&#9632;", "Regular Fee", "<s style='color:#9AA0A6;'>&#2547;" + B.regular_fee + " BDT</s>")}
  ${infoRow("&#9632;", "Early Bird Fee",
    "<span style='font-size:20px;font-weight:800;color:" + BRAND.orange + ";'>&#2547;" + B.early_bird + " BDT</span>" +
    "&nbsp;<span style='background:#FFF0EB;color:" + BRAND.orange + ";padding:2px 8px;" +
    "border-radius:4px;font-size:11px;font-weight:700;border:1px solid rgba(232,84,26,0.3);'>" +
    earlyPct + "% OFF</span>"
  )}
  ${infoRow("&#9632;", "Offer Ends", "<strong>" + B.early_deadline + "</strong>")}
</table>

${sectionHead("HOW TO ENROLL")}
<table width="100%" cellpadding="0" cellspacing="0" role="presentation">
  ${stepRow(1, "Send <strong>&#2547;" + B.early_bird + " BDT</strong> via <strong>bKash / Nagad / Rocket</strong> (Send Money) to: <strong style='font-size:15px;color:" + BRAND.orange + ";'>" + B.bkash + "</strong> &nbsp;<span style='font-size:11px;color:#888;'>(Personal &mdash; not merchant)</span>")}
  ${stepRow(2, "Collect the <strong>Transaction ID</strong> or take a <strong>screenshot</strong> of the payment confirmation")}
  ${stepRow(3, "Send your <strong>Transaction ID or screenshot</strong> on WhatsApp &mdash; your seat will be confirmed immediately")}
</table>

${isStudent ? `
<div style="background:#FFF8F5;border:1px solid rgba(232,84,26,0.3);border-radius:8px;
            padding:14px 16px;margin:20px 0;font-size:13px;color:#8B3A1A;">
  <strong>You registered as a student!</strong><br>
  Our team will review your profile for a potential scholarship.
  Keep an eye on your inbox — we will be in touch soon.
</div>` : ""}

<div style="background:${BRAND.yellowBg};border:1px solid ${BRAND.yellow};
            border-radius:8px;padding:14px 16px;margin:20px 0;
            font-size:13px;color:${BRAND.yellowText};">
  <strong>Only 40 seats available!</strong> Early Bird pricing ends on
  <strong>${B.early_deadline}</strong>. Secure your seat before it is gone.
</div>

${ctaBtn("Enroll Now &#8594;", waLink(B.whatsapp, B.wa_enroll_msg), BRAND.orange, "#FFFFFF")}
`;

  GmailApp.sendEmail(email, subject, getPlainText(firstName, "welcome"), {
    name:     B.name,
    bcc:      B.bcc,
    htmlBody: buildEmailHtml(preheader, body, true),
  });
}


// ── FLOW 2: Scholarship Review Mail ──────────────────────────
function sendReviewMail(name, email) {
  const B         = CONFIG.BYTETOCODE;
  const firstName = getFirstName(name);
  const subject   = "ByteToCode — Scholarship Application Received";
  const preheader = "We have received your scholarship application. Decision within 24 hours.";

  const body = `
<p style="font-size:22px;font-weight:800;color:#202124;margin:0 0 6px;">
  Hi ${firstName},
</p>
<p style="font-size:15px;color:#5F6368;margin:0 0 24px;line-height:1.7;">
  Good news! We have successfully received your scholarship application for
  <strong>${B.course}</strong>. Our team has started the review process right away.
</p>

${sectionHead("APPLICATION STATUS")}
<table width="100%" cellpadding="0" cellspacing="0" role="presentation">
  ${infoRow("&#9632;", "Course", "<strong>" + B.course + "</strong>")}
  ${infoRow("&#9632;", "Batch", B.batch)}
  ${infoRow("&#9632;", "Status",
    "<span style='display:inline-block;background:#FFF3CD;color:#856404;" +
    "padding:4px 12px;border-radius:20px;font-weight:700;font-size:12px;" +
    "border:1px solid #FFE082;'>Under Review</span>"
  )}
  ${infoRow("&#9632;", "Decision By", "<strong style='color:" + BRAND.orange + ";'>Within 24 hours</strong>")}
</table>

<!-- Status timeline -->
<div style="margin:24px 0;padding:20px;background:#F8F9FA;border-radius:12px;">
  <table width="100%" cellpadding="0" cellspacing="0" role="presentation">
    <tr>
      <td style="text-align:center;width:33%;padding:0 8px;">
        <div style="width:32px;height:32px;border-radius:50%;
                    background:${BRAND.orange};color:#fff;
                    font-weight:800;font-size:14px;line-height:32px;
                    margin:0 auto 6px;">1</div>
        <div style="font-size:11px;font-weight:700;color:${BRAND.orange};">Application</div>
        <div style="font-size:10px;color:#888;margin-top:2px;">Received</div>
      </td>
      <td style="text-align:center;width:4%;padding-bottom:18px;">
        <div style="height:2px;background:#E8EAED;margin-top:16px;"></div>
      </td>
      <td style="text-align:center;width:33%;padding:0 8px;">
        <div style="width:32px;height:32px;border-radius:50%;
                    background:#E8EAED;color:#888;
                    font-weight:800;font-size:14px;line-height:32px;
                    margin:0 auto 6px;">2</div>
        <div style="font-size:11px;font-weight:700;color:#888;">Review</div>
        <div style="font-size:10px;color:#888;margin-top:2px;">In Progress</div>
      </td>
      <td style="text-align:center;width:4%;padding-bottom:18px;">
        <div style="height:2px;background:#E8EAED;margin-top:16px;"></div>
      </td>
      <td style="text-align:center;width:33%;padding:0 8px;">
        <div style="width:32px;height:32px;border-radius:50%;
                    background:#E8EAED;color:#888;
                    font-weight:800;font-size:14px;line-height:32px;
                    margin:0 auto 6px;">3</div>
        <div style="font-size:11px;font-weight:700;color:#888;">Decision</div>
        <div style="font-size:10px;color:#888;margin-top:2px;">Pending</div>
      </td>
    </tr>
  </table>
</div>

<p style="font-size:13px;color:#5F6368;line-height:1.7;margin:16px 0;">
  We will send you our decision within <strong>24 hours</strong>.
  Please keep an eye on your inbox. Feel free to reach out if you have any questions.
</p>

${ctaBtn("Message Us on WhatsApp", "https://wa.me/" + B.whatsapp.replace(/\+/g,''), "#25D366", "#FFFFFF")}
`;

  GmailApp.sendEmail(email, subject, getPlainText(firstName, "review"), {
    name:     B.name,
    bcc:      B.bcc,
    htmlBody: buildEmailHtml(preheader, body, false),  // no price in banner
  });
}


// ── FLOW 3: Scholarship Approved Mail ────────────────────────
function sendApprovedMail(name, email) {
  const B           = CONFIG.BYTETOCODE;
  const firstName   = getFirstName(name);
  const savings     = B.regular_fee - B.scholar_fee;
  const discountPct = Math.round((savings / B.regular_fee) * 100);
  const subject     = "Congratulations " + firstName + "! Your Scholarship is Approved — ByteToCode";
  const preheader   = "Your scholarship has been approved! Enroll now at a special reduced fee.";

  const body = `
<!-- Congrats header -->
<div style="text-align:center;margin-bottom:28px;padding:24px;
            background:linear-gradient(135deg,#FFF8F5,#FFFFFF);
            border-radius:12px;border:1px solid rgba(232,84,26,0.15);">
  <div style="font-size:40px;margin-bottom:8px;line-height:1;">&#127881;</div>
  <p style="font-size:24px;font-weight:800;color:#202124;margin:0 0 8px;">
    Congratulations, ${firstName}!
  </p>
  <p style="font-size:15px;color:#5F6368;margin:0;line-height:1.6;">
    Your scholarship application has been
    <strong style="color:${BRAND.green};">APPROVED.</strong><br>
    We are thrilled to offer you a special reduced fee!
  </p>
</div>

${sectionHead("SCHOLARSHIP DETAILS")}
<table width="100%" cellpadding="0" cellspacing="0" role="presentation">
  ${infoRow("&#9632;", "Course", "<strong>" + B.course + "</strong>")}
  ${infoRow("&#9632;", "Batch", B.batch)}
  ${infoRow("&#9632;", "Starts", "<strong style='color:" + BRAND.orange + ";'>" + B.start_date + "</strong>")}
  ${infoRow("&#9632;", "Schedule", B.class_days)}
</table>

<!-- Fee breakdown box -->
<div style="background:#F8F9FA;border:1px solid #E8EAED;border-radius:12px;
            padding:24px;margin:24px 0;text-align:center;">
  <div style="font-size:13px;color:#9AA0A6;margin-bottom:4px;">Regular Fee</div>
  <div style="font-size:20px;color:#9AA0A6;text-decoration:line-through;margin-bottom:16px;">
    &#2547;${B.regular_fee} BDT
  </div>
  <div style="background:#F0FFF4;border:2px solid #28A745;border-radius:10px;
              padding:18px;margin-bottom:14px;">
    <div style="font-size:11px;color:#2E7D32;font-weight:800;
                text-transform:uppercase;letter-spacing:1px;margin-bottom:4px;">
      Your Scholarship Fee
    </div>
    <div style="font-size:40px;font-weight:900;color:#28A745;line-height:1;">
      &#2547;${B.scholar_fee} BDT
    </div>
  </div>
  <span style="display:inline-block;background:#D4EDDA;color:#155724;
               font-weight:700;font-size:13px;padding:6px 18px;
               border-radius:20px;border:1px solid #C3E6CB;">
    You save &#2547;${savings} BDT &mdash; that is ${discountPct}% OFF the regular fee!
  </span>
</div>

${sectionHead("HOW TO SECURE YOUR SEAT")}
<table width="100%" cellpadding="0" cellspacing="0" role="presentation">
  ${stepRow(1, "Send <strong style='font-size:15px;color:" + BRAND.green + ";'>&#2547;" + B.scholar_fee + " BDT</strong> via <strong>bKash / Nagad / Rocket</strong> (Send Money) to: <strong style='font-size:15px;color:" + BRAND.green + ";'>" + B.bkash + "</strong> &nbsp;<span style='font-size:11px;color:#888;'>(Personal &mdash; not merchant)</span>")}
  ${stepRow(2, "Collect the <strong>Transaction ID</strong> or take a <strong>screenshot</strong> of the payment confirmation")}
  ${stepRow(3, "Send your <strong>Transaction ID or screenshot</strong> on WhatsApp &mdash; your seat will be confirmed immediately")}
</table>

<div style="background:#FFF3CD;border:1px solid ${BRAND.yellow};border-radius:8px;
            padding:14px 16px;margin:20px 0;font-size:13px;color:${BRAND.yellowText};">
  <strong>Important:</strong> Only <strong>40 seats</strong> are available in total.
  Your scholarship is approved, but your seat is <strong>not confirmed</strong>
  until payment is completed. Please enroll as soon as possible!
</div>

${ctaBtn("Complete Enrollment Now &#8594;", waLink(B.whatsapp, B.wa_approved_msg), BRAND.green, "#FFFFFF")}

<p style="text-align:center;font-size:13px;color:#5F6368;margin-top:16px;">
  We cannot wait to see you in class!
</p>
`;

  GmailApp.sendEmail(email, subject, getPlainText(firstName, "approved"), {
    name:     B.name,
    bcc:      B.bcc,
    htmlBody: buildEmailHtml(preheader, body, false),  // no price in banner
  });
}


// ── Plain text fallback (for email clients that block HTML) ───
function getPlainText(firstName, type) {
  const B = CONFIG.BYTETOCODE;
  if (type === "welcome") {
    return "Hi " + firstName + ",\n\nWelcome to ByteToCode!\n\nCourse: " + B.course +
      "\nBatch: " + B.batch + "\nStarts: " + B.start_date +
      "\nEarly Bird Fee: " + B.early_bird + " BDT (till " + B.early_deadline + ")" +
      "\nbKash/Nagad: " + B.bkash +
      "\nCurriculum: " + B.curriculum_link +
      "\n\nWhatsApp: " + B.whatsapp + "\n\nTeam ByteToCode";
  } else if (type === "review") {
    return "Hi " + firstName + ",\n\nWe have received your scholarship application.\nDecision within 24 hours.\n\nCurriculum: " + B.curriculum_link + "\n\nTeam ByteToCode";
  } else {
    return "Hi " + firstName + ",\n\nCongratulations! Your scholarship is approved.\nYour fee: " + B.scholar_fee + " BDT\nbKash/Nagad: " + B.bkash + "\nCurriculum: " + B.curriculum_link + "\n\nTeam ByteToCode";
  }
}


// ============================================================
//  HELPERS
// ============================================================

function ensureNewColumnsExist(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 27);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const needed  = [
    { col: CONFIG.COL.REVIEW_MAIL,   name: "Review Application Mail Sent"  },
    { col: CONFIG.COL.REVIEW_TIME,   name: "Review Mail Sent Time"          },
    { col: CONFIG.COL.APPROVED_MAIL, name: "Application Approved Mail Sent" },
  ];
  needed.forEach(item => {
    if (!(headers[item.col - 1] || "").toString().trim()) {
      sheet.getRange(1, item.col).setValue(item.name);
      sheet.getRange(1, item.col)
           .setBackground(BRAND.black)
           .setFontColor(BRAND.orange)
           .setFontWeight("bold");
    }
  });
}


// ============================================================
//  TRIGGER SETUP
// ============================================================

function setupTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "runEmailAutomation")
      ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("runEmailAutomation")
    .timeBased().everyMinutes(15).create();
  Logger.log("Trigger set: every 15 minutes");
  SpreadsheetApp.getUi().alert("Trigger set! Email automation runs every 15 minutes.");
}

function removeTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "runEmailAutomation")
      ScriptApp.deleteTrigger(t);
  });
  Logger.log("Trigger removed.");
}

function testAllMails() {
  const TEST = "your-test-email@gmail.com"; // ← change this to your email

  Logger.log("=== TEST MODE: Sending all 3 mails ===");

  // Test Flow 1 — Welcome Mail (regular student)
  sendWelcomeMail("Rahim Ahmed", TEST, "job_holder");
  Logger.log("Test Flow 1 sent");
  Utilities.sleep(3000);

  // Test Flow 2 — Scholarship Review Mail
  sendReviewMail("Salam Ahmed", TEST);
  Logger.log("Test Flow 2 sent");
  Utilities.sleep(3000);

  // Test Flow 3 — Scholarship Approved Mail
  sendApprovedMail("Salam Ahmed", TEST);
  Logger.log("Test Flow 3 sent");

  Logger.log("=== All 3 test mails sent to: " + TEST + " ===");
}

// Test ONLY Flow 3 (Approved mail) — useful for isolated testing
function testApprovedMailOnly() {
  const TEST = "your-test-email@gmail.com"; // ← change this
  sendApprovedMail("Salam Ahmed", TEST);
  Logger.log("Test Approved mail sent to: " + TEST);
}

function debugRow() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
                              .getSheetByName(CONFIG.SHEET_NAME);
  const ROW = 2;
  Logger.log("Name:        " + getCellValue(sheet, ROW, CONFIG.COL.NAME));
  Logger.log("Email:       " + getCellValue(sheet, ROW, CONFIG.COL.EMAIL));
  Logger.log("Status:      " + getCellValue(sheet, ROW, CONFIG.COL.STATUS));
  Logger.log("Profession:  " + getCellValue(sheet, ROW, CONFIG.COL.PROFESSION));
  Logger.log("Scholarship: " + getCellValue(sheet, ROW, CONFIG.COL.SCHOLARSHIP));
  Logger.log("InitMail:    " + getCellValue(sheet, ROW, CONFIG.COL.INITIAL_MAIL));
  Logger.log("ReviewMail:  " + getCellValue(sheet, ROW, CONFIG.COL.REVIEW_MAIL));
  Logger.log("isScholar:   " + isScholarshipStudent(
    getCellValue(sheet, ROW, CONFIG.COL.PROFESSION),
    getCellValue(sheet, ROW, CONFIG.COL.SCHOLARSHIP)
  ));
}