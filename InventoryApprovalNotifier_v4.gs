// ============================================================
// INVENTORY APPROVAL NOTIFIER v4 — Google Apps Script
// Any group member can raise → full group gets the email
// ============================================================

// ─── CONFIGURATION ──────────────────────────────────────────
var CONFIG = {
  SHEET_NAME:   "Form Responses 1",
  WAIT_MINUTES: 3,
  FROM_NAME:    "Printo Inventory",
};

// ─── COLUMN MAP (1-indexed) ──────────────────────────────────
var COL = {
  REQUEST_NO:  1,   // A
  TIMESTAMP:   2,   // B
  EMAIL:       3,   // C  ← requester
  REASON:      4,   // D
  BY_WHEN:     5,   // E
  STOCK_AT:    7,   // G
  EXPRESS_DEL: 8,   // H
  APPROVAL:    9,   // I
  REMARKS:     10,  // J
};

// ─── GROUP DEFINITIONS ───────────────────────────────────────
// "members" = anyone who can raise a request (matched against col C)
// "to"      = full recipient list for that group's emails
// If a requester is NOT in any group, email goes only to them.
// ─────────────────────────────────────────────────────────────
var GROUP_DEFINITIONS = [
  {
    label:   "Team Gifting",
    members: [
      "mukul.s@printo.in",
      "praveen.ga@printo.in",
      "chethan.kn@printo.in",
      "pabitra.m@printo.in",
    ],
    to: [
      "mukul.s@printo.in",
      "praveen.ga@printo.in",
      "chethan.kn@printo.in",
      "pabitra.m@printo.in",
    ],
  },
  {
    label:   "Printing",
    members: [
      "shabana.b@printo.in",
      "bhavna.s@printo.in",
    ],
    to: [
      "shabana.b@printo.in",
      "bhavna.s@printo.in",
    ],
  },
  // ── Add more groups below ──────────────────────────────────
  // {
  //   label:   "Ops Team",
  //   members: ["ops1@printo.in", "ops2@printo.in"],
  //   to:      ["ops1@printo.in", "ops2@printo.in", "ops.manager@printo.in"],
  // },
];

// Build flat lookup: requester email → their group  (auto-built, don't edit)
var GROUP_LOOKUP = {};
GROUP_DEFINITIONS.forEach(function(grp) {
  grp.members.forEach(function(email) {
    GROUP_LOOKUP[email.toLowerCase().trim()] = grp;
  });
});

// ─── ALWAYS CC'D (commercial team) ───────────────────────────
var COMMERCIAL_CC = [
  "hamsa.v@printo.in",
  "gayathri.b@printo.in",
  "jessu.u@printo.in",
  "shivaraj.p@printo.in",
];

// ─── STEP 1: onEdit — queue the row ──────────────────────────
function onEditTrigger(e) {
  try {
    if (!e) return;
    var sheet = e.range.getSheet();
    if (sheet.getName() !== CONFIG.SHEET_NAME) return;

    var col = e.range.getColumn();
    var row = e.range.getRow();
    if (row <= 1 || col !== COL.APPROVAL) return;

    var approvalValue = (e.value || "").toString().trim();
    if (!approvalValue) return;

    var props = PropertiesService.getScriptProperties();
    var key   = "PENDING_ROW_" + row;
    props.setProperty(key, JSON.stringify({
      row:      row,
      approval: approvalValue,
      queuedAt: new Date().getTime(),
    }));

    var delayMs = CONFIG.WAIT_MINUTES * 60 * 1000;
    ScriptApp.newTrigger("sendPendingEmails")
      .timeBased()
      .after(delayMs)
      .create();

    Logger.log("Queued row " + row + " | " + approvalValue + " | fires in " + CONFIG.WAIT_MINUTES + " min");

  } catch (err) {
    Logger.log("onEditTrigger ERROR: " + err.toString());
  }
}

// ─── STEP 2: sendPendingEmails — fires after delay ───────────
function sendPendingEmails() {
  var props = PropertiesService.getScriptProperties();
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    Logger.log("ERROR: Sheet '" + CONFIG.SHEET_NAME + "' not found.");
    return;
  }

  var keys = props.getKeys().filter(function(k) {
    return k.indexOf("PENDING_ROW_") === 0;
  });

  Logger.log("Pending rows to send: " + keys.length);

  keys.forEach(function(key) {
    try {
      var data    = JSON.parse(props.getProperty(key));
      var rowVals = sheet.getRange(data.row, 1, 1, 10).getValues()[0];

      var record = {
        requestNo:  rowVals[COL.REQUEST_NO  - 1] || "—",
        timestamp:  rowVals[COL.TIMESTAMP   - 1],
        email:      (rowVals[COL.EMAIL      - 1] || "").toLowerCase().trim(),
        reason:     rowVals[COL.REASON      - 1] || "—",
        byWhen:     rowVals[COL.BY_WHEN     - 1],
        stockAt:    rowVals[COL.STOCK_AT    - 1] || "—",
        expressDel: rowVals[COL.EXPRESS_DEL - 1] || "—",
        approval:   (rowVals[COL.APPROVAL   - 1] || data.approval || "").toString().trim(),
        remarks:    (rowVals[COL.REMARKS    - 1] || "").toString().trim(),
      };

      if (!record.email) {
        Logger.log("Row " + data.row + ": no email in col C, skipping");
        props.deleteProperty(key);
        return;
      }

      // ── Resolve group via GROUP_LOOKUP ──
      var group  = GROUP_LOOKUP[record.email];   // works for ANY member
      var toList = group ? group.to : [record.email];
      var toStr  = toList.join(",");
      var ccStr  = COMMERCIAL_CC.filter(Boolean).join(",");

      var subject = "[" + record.approval + "] Inventory Request " +
                    record.requestNo + " — " + record.reason;
      var html = buildEmailHTML(record, group ? group.label : "");

      var mailOpts = { htmlBody: html, name: CONFIG.FROM_NAME };
      if (ccStr) mailOpts.cc = ccStr;

      GmailApp.sendEmail(toStr, subject, "", mailOpts);
      Logger.log("✅ Sent " + record.requestNo +
                 " | Group: " + (group ? group.label : "no group") +
                 " | TO: " + toStr);
      props.deleteProperty(key);

    } catch (err) {
      Logger.log("❌ Error on " + key + ": " + err.toString());
    }
  });

  cleanTimeTriggers("sendPendingEmails");
}

// ─── INSTALL TRIGGER (run ONCE manually) ─────────────────────
function installTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(function(t) { return t.getHandlerFunction() === "onEditTrigger"; })
    .forEach(function(t) { ScriptApp.deleteTrigger(t); });

  ScriptApp.newTrigger("onEditTrigger")
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();

  Logger.log("✅ onEditTrigger installed");
}

// ─── FORCE SEND NOW (manual fallback) ────────────────────────
function sendNow() { sendPendingEmails(); }

// ─── CLEAN STALE CLOCK TRIGGERS ──────────────────────────────
function cleanTimeTriggers(fnName) {
  ScriptApp.getProjectTriggers()
    .filter(function(t) {
      return t.getHandlerFunction() === fnName &&
             t.getEventType() === ScriptApp.EventType.CLOCK;
    })
    .forEach(function(t) { ScriptApp.deleteTrigger(t); });
}

// ─── DEBUG HELPERS ────────────────────────────────────────────
function debugPendingRows() {
  var props = PropertiesService.getScriptProperties();
  var keys  = props.getKeys().filter(function(k) { return k.indexOf("PENDING_ROW_") === 0; });
  Logger.log("Pending: " + keys.length);
  keys.forEach(function(k) { Logger.log(k + " → " + props.getProperty(k)); });
}

function debugTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  Logger.log("Total triggers: " + triggers.length);
  triggers.forEach(function(t) {
    Logger.log(t.getHandlerFunction() + " | " + t.getEventType());
  });
}

// Verify GROUP_LOOKUP is built correctly
function debugGroupLookup() {
  var keys = Object.keys(GROUP_LOOKUP);
  Logger.log("GROUP_LOOKUP has " + keys.length + " entries:");
  keys.forEach(function(k) {
    Logger.log("  " + k + " → " + GROUP_LOOKUP[k].label);
  });
}

// ─── TEST: reads real sheet row, sends exactly like production ──
// Set TEST_ROW to the row number you want to preview.
var TEST_ROW = 47;

function testEmailPreview() {
  var sheet   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  var rowVals = sheet.getRange(TEST_ROW, 1, 1, 10).getValues()[0];

  var record = {
    requestNo:  rowVals[COL.REQUEST_NO  - 1] || "—",
    timestamp:  rowVals[COL.TIMESTAMP   - 1],
    email:      (rowVals[COL.EMAIL      - 1] || "").toLowerCase().trim(),  // col C
    reason:     rowVals[COL.REASON      - 1] || "—",
    byWhen:     rowVals[COL.BY_WHEN     - 1],
    stockAt:    rowVals[COL.STOCK_AT    - 1] || "—",
    expressDel: rowVals[COL.EXPRESS_DEL - 1] || "—",
    approval:   (rowVals[COL.APPROVAL   - 1] || "—").toString(),
    remarks:    (rowVals[COL.REMARKS    - 1] || "").toString(),
  };

  if (!record.email) {
    Logger.log("ERROR: No email found in col C for row " + TEST_ROW);
    return;
  }

  // Same logic as live trigger — group TO list or just the requester
  var group   = GROUP_LOOKUP[record.email];
  var toList  = group ? group.to : [record.email];   // col C drives this
  var toStr   = toList.join(",");
  var ccStr   = COMMERCIAL_CC.filter(Boolean).join(",");
  var subject = "[" + record.approval + "] Inventory Request " +
                record.requestNo + " — " + record.reason;
  var html    = buildEmailHTML(record, group ? group.label : "");

  var mailOpts = { htmlBody: html, name: CONFIG.FROM_NAME };
  if (ccStr) mailOpts.cc = ccStr;

  GmailApp.sendEmail(toStr, subject, "", mailOpts);
  Logger.log("✅ Test sent TO: " + toStr + " | CC: " + ccStr);
  Logger.log("Requester (col C): " + record.email + " | Group: " + (group ? group.label : "no group — sent to requester only"));
}

// ─── EMAIL HTML BUILDER ──────────────────────────────────────
function buildEmailHTML(r, teamLabel) {
  var isApproved = /^approved$/i.test(r.approval.trim());
  var isRejected = /not.?approv/i.test(r.approval);

  var S = isApproved
    ? { color:"#065f46", bg:"#f0fdf4", border:"#bbf7d0", badge:"#059669", icon:"&#10003;" }
    : isRejected
    ? { color:"#991b1b", bg:"#fef2f2", border:"#fecaca", badge:"#dc2626", icon:"&#10005;" }
    : { color:"#92400e", bg:"#fffbeb", border:"#fde68a", badge:"#d97706", icon:"&#8230;" };

  function fmt(v) {
    if (!v) return "&#8212;";
    try { return new Date(v).toLocaleDateString("en-IN", { day:"2-digit", month:"short", year:"numeric" }); }
    catch(_) { return String(v); }
  }

  function tr(label, value) {
    return '<tr>' +
      '<td style="padding:9px 20px;width:38%;border-bottom:1px solid #e2e8f0;vertical-align:top;">' +
        '<span style="font-size:11px;color:#94a3b8;text-transform:uppercase;letter-spacing:0.7px;">' + label + '</span>' +
      '</td>' +
      '<td style="padding:9px 20px;border-bottom:1px solid #e2e8f0;vertical-align:top;">' +
        '<span style="font-size:13px;color:#1e293b;font-weight:500;">' + (value || "&#8212;") + '</span>' +
      '</td>' +
    '</tr>';
  }

  var remarksBlock = r.remarks
    ? '<tr><td colspan="2" style="padding:10px 20px 6px;background:#f8fafc;border-bottom:1px solid #e2e8f0;">' +
        '<span style="font-size:9px;color:#d97706;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;">Commercial Remarks</span>' +
      '</td></tr>' +
      '<tr><td colspan="2" style="padding:10px 20px 14px;">' +
        '<div style="background:#fffbeb;border:1px solid #fde68a;border-left:4px solid #f59e0b;' +
             'border-radius:6px;padding:10px 14px;font-size:13px;color:#78350f;line-height:1.6;font-style:italic;">' +
          '&#8220;' + r.remarks + '&#8221;' +
        '</div>' +
      '</td></tr>'
    : '<tr><td colspan="2" style="padding-bottom:6px;"></td></tr>';

  var teamBadge = teamLabel
    ? '<div style="margin-top:5px;">' +
        '<span style="background:rgba(255,255,255,.15);border:1px solid rgba(255,255,255,.25);' +
             'color:#bfdbfe;padding:2px 11px;border-radius:20px;font-size:11px;letter-spacing:0.8px;">' +
          teamLabel +
        '</span>' +
      '</div>'
    : "";

  return '<!DOCTYPE html><html><head><meta charset="UTF-8">' +
    '<meta name="viewport" content="width=device-width,initial-scale=1"></head>' +
    '<body style="margin:0;padding:0;background:#f1f5f9;">' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="background:#f1f5f9;">' +
    '<tr><td align="center" style="padding:28px 16px;">' +
    '<table width="560" cellpadding="0" cellspacing="0" style="max-width:560px;width:100%;' +
         'background:#ffffff;border-radius:10px;overflow:hidden;border:1px solid #e2e8f0;' +
         'box-shadow:0 2px 16px rgba(0,0,0,.07);">' +

    // top colour bar
    '<tr><td style="height:4px;background:linear-gradient(90deg,#1d4ed8,#4f46e5,#7c3aed);"></td></tr>' +

    // header
    '<tr><td style="padding:20px 24px 18px;background:linear-gradient(135deg,#1e3a8a,#1e40af 55%,#2563eb);border-bottom:1px solid #1d3976;">' +
      '<table width="100%" cellpadding="0" cellspacing="0"><tr>' +
        '<td>' +
          '<div style="font-size:10px;color:#93c5fd;letter-spacing:1.5px;text-transform:uppercase;margin-bottom:3px;">Printo &middot; Inventory Management</div>' +
          '<div style="font-size:18px;font-weight:700;color:#fff;">Approval Notification</div>' +
          teamBadge +
        '</td>' +
        '<td align="right" style="vertical-align:middle;">' +
          '<div style="background:rgba(255,255,255,.13);border:1px solid rgba(255,255,255,.22);padding:8px 14px;border-radius:8px;text-align:center;">' +
            '<div style="font-size:9px;color:#93c5fd;letter-spacing:1px;margin-bottom:1px;">REQUEST</div>' +
            '<div style="font-size:15px;font-weight:700;color:#fff;letter-spacing:1px;">' + r.requestNo + '</div>' +
          '</div>' +
        '</td>' +
      '</tr></table>' +
    '</td></tr>' +

    // status
    '<tr><td style="padding:14px 24px;background:' + S.bg + ';border-bottom:2px solid ' + S.border + ';">' +
      '<table cellpadding="0" cellspacing="0"><tr>' +
        '<td><div style="width:34px;height:34px;border-radius:50%;background:' + S.badge + ';' +
             'text-align:center;line-height:34px;font-size:16px;font-weight:700;color:#fff;">' + S.icon + '</div></td>' +
        '<td style="padding-left:12px;">' +
          '<div style="font-size:17px;font-weight:700;color:' + S.color + ';">' + r.approval + '</div>' +
          '<div style="font-size:10px;color:#94a3b8;letter-spacing:0.8px;text-transform:uppercase;">Commercial Decision</div>' +
        '</td>' +
      '</tr></table>' +
    '</td></tr>' +

    // details
    '<tr><td style="padding:0;"><table width="100%" cellpadding="0" cellspacing="0">' +
      '<tr><td colspan="2" style="padding:9px 20px 5px;background:#f8fafc;border-bottom:1px solid #e2e8f0;">' +
        '<span style="font-size:9px;color:#6366f1;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;">Request Details</span>' +
      '</td></tr>' +
      tr("Request No.", r.requestNo) +
      tr("Submitted On", fmt(r.timestamp)) +
      tr("Requested By", r.email) +
      tr("Reason", r.reason) +
      tr("Target Date", fmt(r.byWhen)) +
      '<tr><td colspan="2" style="padding:9px 20px 5px;background:#f8fafc;border-bottom:1px solid #e2e8f0;">' +
        '<span style="font-size:9px;color:#7c3aed;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;">Inventory Details</span>' +
      '</td></tr>' +
      tr("Stock Location", r.stockAt) +
      tr("Express Delivery", r.expressDel) +
      remarksBlock +
    '</table></td></tr>' +

    // footer
    '<tr><td style="padding:11px 24px;background:#f8fafc;border-top:1px solid #e2e8f0;text-align:center;">' +
      '<span style="font-size:11px;color:#94a3b8;">' +
        '<strong style="color:#475569;">Printo Commercial Team</strong> &middot; Automated Notification &middot; Do not reply' +
      '</span>' +
    '</td></tr>' +

    '</table></td></tr></table></body></html>';
}
