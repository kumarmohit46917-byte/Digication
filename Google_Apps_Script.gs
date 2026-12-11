// DIGICATION — Multi-App Master Backend (Google Sheets + Apps Script)
// v5.21: 6-Digit Email OTP + Strict Phone+Email Match + 1-Device Lock + Monthly/Yearly Expiry
// Paste in Apps Script -> Deploy -> Manage deployments -> Edit -> New version -> Deploy.

function getOrMakeSheet(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  }
  return sh;
}

function ensureSubHeaders(sub) {
  if (!sub) return;
  if (!sub.getRange(1, 11).getValue()) sub.getRange(1, 11).setValue("DeviceId");
  if (!sub.getRange(1, 12).getValue()) sub.getRange(1, 12).setValue("ExpiryDate");
}

function normPhone(p) {
  var d = String(p || "").replace(/\D/g, "");
  return d.length > 10 ? d.slice(-10) : d;
}

function normEmail(e) {
  return String(e || "").trim().toLowerCase();
}

function inferDaysFromPlan(plan, customDays) {
  var d = Number(customDays || 0);
  if (d > 0) return d;
  var p = String(plan || "").toLowerCase();
  if (p.indexOf("lifetime") !== -1) return 3650;
  if (p.indexOf("year") !== -1 || p.indexOf("annual") !== -1 || p.indexOf("board") !== -1 || p.indexOf("365") !== -1) return 365;
  if (p.indexOf("6 month") !== -1 || p.indexOf("half") !== -1 || p.indexOf("180") !== -1) return 180;
  if (p.indexOf("3 month") !== -1 || p.indexOf("quarter") !== -1 || p.indexOf("90") !== -1) return 90;
  if (p.indexOf("7 day") !== -1 || p.indexOf("trial") !== -1) return 7;
  return 30;
}

function calcExpiryIso(plan, customDays) {
  var days = inferDaysFromPlan(plan, customDays);
  var dt = new Date(Date.now() + days * 86400000);
  return dt.toISOString();
}

function isRowExpired(expiryVal) {
  var s = String(expiryVal || "").trim();
  if (!s) return false;
  var t = new Date(s).getTime();
  if (isNaN(t)) return false;
  return Date.now() > t;
}

function maskEmail(em) {
  var parts = String(em || "").split("@");
  if (parts.length !== 2) return em;
  var u = parts[0];
  var show = u.length <= 2 ? u[0] + "*" : u.slice(0, 2) + "***";
  return show + "@" + parts[1];
}

function findMatchingSub(ss, appId, phone, email, allowPendingOtp) {
  var sub = ss.getSheetByName("Subscriptions");
  if (!sub) return { sub: null, foundRejected: false, foundPending: false, rowIdx: -1, row: null };
  var pIn = normPhone(phone);
  var eIn = normEmail(email);
  var rows = sub.getDataRange().getValues();
  var foundRejected = false;
  var foundPending = false;
  var expiredRow = null;

  for (var i = rows.length - 1; i >= 1; i--) {
    var rPhone = normPhone(rows[i][2]);
    var rEmail = normEmail(rows[i][3]);
    var rStatus = String(rows[i][8] || "").trim().toUpperCase();
    var rApp = String(rows[i][9] || "DIGICATION-12").trim();
    var appMatch = (rApp === "ALL" || rApp === appId || (!rows[i][9] && appId === "DIGICATION-12"));
    if (!appMatch) continue;

    // STRICT MATCH: if row has both phone & email, BOTH must match!
    var userMatch = false;
    if (rPhone && rEmail) {
      userMatch = (pIn === rPhone && eIn === rEmail);
    } else if (rPhone) {
      userMatch = (pIn && pIn === rPhone);
    } else if (rEmail) {
      userMatch = (eIn && eIn === rEmail);
    }
    if (!userMatch) continue;

    if (rStatus === "REJECTED") { foundRejected = true; continue; }
    if (rStatus === "PENDING") { foundPending = true; continue; }
    if (rStatus === "PENDING_OTP") {
      if (allowPendingOtp) {
        return { sub: sub, rowIdx: i + 1, row: rows[i], pendingOtp: true, foundRejected: false, foundPending: false, expiredRow: null };
      }
      foundPending = true; continue;
    }
    if (rStatus === "APPROVED") {
      if (isRowExpired(rows[i][11])) {
        expiredRow = { rowIdx: i + 1, row: rows[i] };
        continue;
      }
      return { sub: sub, rowIdx: i + 1, row: rows[i], foundRejected: false, foundPending: false, expiredRow: null };
    }
  }
  return { sub: sub, rowIdx: -1, row: null, foundRejected: foundRejected, foundPending: foundPending, expiredRow: expiredRow };
}

function getSettingJson(ss, key) {
  var setSh = ss.getSheetByName("Settings");
  if (setSh) {
    var rows = setSh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === key) {
        try { return JSON.parse(String(rows[i][1] || "{}")); } catch (err) {}
      }
    }
  }
  return null;
}

function saveSettingJson(ss, key, obj, now) {
  var setSh = getOrMakeSheet(ss, "Settings", ["Key", "Value", "UpdatedAt"]);
  var rows = setSh.getDataRange().getValues();
  var found = -1;
  for (var si = 1; si < rows.length; si++) {
    if (String(rows[si][0]) === key) { found = si + 1; break; }
  }
  var valStr = JSON.stringify(obj || {});
  if (found > 0) {
    setSh.getRange(found, 2).setValue(valStr);
    setSh.getRange(found, 3).setValue(now);
  } else {
    setSh.appendRow([key, valStr, now]);
  }
}

function getLocksCfg(ss, appId) {
  var id = appId || "DIGICATION-12";
  var v = getSettingJson(ss, "locks_cfg:" + id);
  if (!v && id === "DIGICATION-12") v = getSettingJson(ss, "locks_cfg");
  return v;
}

function getPricingCfg(ss, appId) {
  var id = appId || "DIGICATION-12";
  var v = getSettingJson(ss, "pricing_cfg:" + id);
  if (!v && id === "DIGICATION-12") v = getSettingJson(ss, "pricing_cfg");
  return v;
}

function getAppsList(ss) {
  var arr = getSettingJson(ss, "apps_registry");
  if (Array.isArray(arr) && arr.length) return arr;
  return [{id: "DIGICATION-12", name: "DIGICATION Class 12", url: "https://kumarmohit46917-byte.github.io/Digication/"}];
}

function getCmsList(ss, appId) {
  var csh = ss.getSheetByName("CMS");
  var out = [];
  if (csh) {
    var rows = csh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      var rApp = String(rows[i][5] || "DIGICATION-12");
      if (appId && appId !== "ALL" && rApp !== appId) continue;
      var p = {};
      try { p = JSON.parse(String(rows[i][4] || "{}")); } catch (err) {}
      out.push({
        row: i + 1,
        id: String(rows[i][0] || ""),
        type: String(rows[i][2] || ""),
        targetKey: String(rows[i][3] || ""),
        payload: p,
        app: rApp
      });
    }
  }
  return out;
}

function doPost(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = JSON.parse(e.postData.contents);
  var now = new Date();
  var act = data.action || "";
  var appId = data.app || "DIGICATION-12";

  if (act === "save_profile") {
    var sh = getOrMakeSheet(ss, "Students", ["Timestamp", "Name", "Mobile", "Email", "School", "Stream", "Target", "Platform", "App"]);
    sh.appendRow([now, data.name || "", data.phone || "", data.email || "", data.school || "", data.stream || "", data.target || "", data.platform || "", appId]);
  }
  else if (act === "log_install") {
    var ins = getOrMakeSheet(ss, "Installs", ["Timestamp", "App", "Platform", "DeviceInfo"]);
    ins.appendRow([now, appId, data.platform || "", data.ua || ""]);
  }
  else if (act === "submit_utr") {
    var sub = getOrMakeSheet(ss, "Subscriptions", ["Timestamp", "Name", "Mobile", "Email", "School", "Plan", "Amount", "UTR", "Status", "App", "DeviceId", "ExpiryDate"]);
    ensureSubHeaders(sub);
    sub.appendRow([now, data.name || "", data.phone || "", data.email || "", data.school || "", data.plan || "", data.amount || "", data.utr || "", "PENDING", appId, data.deviceId || "", ""]);
  }
  else if (act === "grant_free_pro") {
    var subF = getOrMakeSheet(ss, "Subscriptions", ["Timestamp", "Name", "Mobile", "Email", "School", "Plan", "Amount", "UTR", "Status", "App", "DeviceId", "ExpiryDate"]);
    ensureSubHeaders(subF);
    var expF = calcExpiryIso(data.plan || "Friend Free PRO", data.days || 30);
    var vipOtp = String(Math.floor(100000 + Math.random() * 900000));
    subF.appendRow([now, data.name || "Friend VIP", data.phone || "", data.email || "", "Owner VIP", data.plan || "Friend Free PRO", 0, "VIP-OTP:" + vipOtp, "PENDING_OTP", appId, "", expF]);
    var vipRowIdx = subF.getLastRow();
    CacheService.getScriptCache().put("dig_vip_otp_" + vipRowIdx, vipOtp, 86400);
    try {
      var ownerEmail = "kumarmohit46917@gmail.com";
      if (!ownerEmail) { try { ownerEmail = Session.getEffectiveUser().getEmail(); } catch(e1) {} }
      if (!ownerEmail) { try { ownerEmail = Session.getActiveUser().getEmail(); } catch(e2) {} }
      if (ownerEmail && ownerEmail.indexOf("@") !== -1) {
        MailApp.sendEmail({
          to: ownerEmail,
          subject: "DIGICATION Friend PRO OTP: " + vipOtp + " (" + (data.name || "Friend") + ")",
          body: "DIGICATION Friend Free PRO Activation OTP:\n\n"
            + "Friend Name: " + (data.name || "Friend VIP") + "\n"
            + "Mobile: " + (data.phone || "-") + "\n"
            + "Email: " + (data.email || "-") + "\n"
            + "Validity: " + (data.days || 30) + " days\n\n"
            + "6-Digit Activation OTP: " + vipOtp + "\n\n"
            + "Apne dost ko ye 6-digit OTP batayein. Student App me 'Have Owner / Friend OTP? Enter 6-Digit OTP' par daalte hi turant uska PRO chalu ho jayega."
        });
      }
    } catch(mailErr) {}
  }
  else if (act === "set_sub_status") {
    var sub2 = ss.getSheetByName("Subscriptions");
    var rowIdx = Number(data.row || 0);
    if (sub2 && rowIdx >= 2 && rowIdx <= sub2.getLastRow()) {
      ensureSubHeaders(sub2);
      var stVal = data.status || "APPROVED";
      sub2.getRange(rowIdx, 9).setValue(stVal);
      if (stVal === "APPROVED") {
        var planStr = String(sub2.getRange(rowIdx, 6).getValue() || "");
        var expVal = calcExpiryIso(planStr, data.days || 0);
        sub2.getRange(rowIdx, 12).setValue(expVal);
      }
    }
  }
  else if (act === "extend_sub_expiry") {
    var subE = ss.getSheetByName("Subscriptions");
    var rowE = Number(data.row || 0);
    if (subE && rowE >= 2 && rowE <= subE.getLastRow()) {
      ensureSubHeaders(subE);
      var newExp = calcExpiryIso("", Number(data.days || 30));
      subE.getRange(rowE, 12).setValue(newExp);
    }
  }
  else if (act === "delete_sub") {
    var subD = ss.getSheetByName("Subscriptions");
    var rowD = Number(data.row || 0);
    if (subD && rowD >= 2 && rowD <= subD.getLastRow()) {
      subD.deleteRow(rowD);
    }
  }
  else if (act === "clear_all_subs") {
    var subAll = ss.getSheetByName("Subscriptions");
    if (subAll && subAll.getLastRow() >= 2) {
      var sRows = subAll.getDataRange().getValues();
      for (var r = sRows.length; r >= 2; r--) {
        var rApp = String(sRows[r - 1][9] || "DIGICATION-12");
        if (appId === "ALL" || rApp === appId || (!sRows[r - 1][9] && appId === "DIGICATION-12")) {
          subAll.deleteRow(r);
        }
      }
    }
    if (data.clearStudents === true) {
      var stuAll = ss.getSheetByName("Students");
      if (stuAll && stuAll.getLastRow() >= 2) {
        var stRows = stuAll.getDataRange().getValues();
        for (var sr = stRows.length; sr >= 2; sr--) {
          var stApp = String(stRows[sr - 1][8] || "DIGICATION-12");
          if (appId === "ALL" || stApp === appId || (!stRows[sr - 1][8] && appId === "DIGICATION-12")) {
            stuAll.deleteRow(sr);
          }
        }
      }
      var insAll = ss.getSheetByName("Installs");
      if (insAll && insAll.getLastRow() >= 2) {
        var inRows = insAll.getDataRange().getValues();
        for (var ir = inRows.length; ir >= 2; ir--) {
          var inApp = String(inRows[ir - 1][1] || "DIGICATION-12");
          if (appId === "ALL" || inApp === appId || (!inRows[ir - 1][1] && appId === "DIGICATION-12")) {
            insAll.deleteRow(ir);
          }
        }
      }
    }
  }
  else if (act === "reset_sub_device") {
    var subR = ss.getSheetByName("Subscriptions");
    var rowR = Number(data.row || 0);
    if (subR && rowR >= 2 && rowR <= subR.getLastRow()) {
      subR.getRange(rowR, 11).setValue("");
    }
  }
  else if (act === "add_question") {
    var qsh = getOrMakeSheet(ss, "Questions", ["ID", "Timestamp", "Subject", "Section", "ChapterTag", "Question", "OptionA", "OptionB", "OptionC", "OptionD", "Answer", "Explanation", "ChapterId", "App"]);
    var qid = "live_" + now.getTime();
    qsh.appendRow([qid, now, data.subj || "en", data.sec || "en_prose", data.tag || "Live Update", data.q || "", data.a || "", data.b || "", data.c || "", data.d || "", data.ans || "", data.exp || "", data.chId || "", appId]);
  }
  else if (act === "update_question") {
    var qshU = ss.getSheetByName("Questions");
    var rU = Number(data.row || 0);
    if (qshU && rU >= 2 && rU <= qshU.getLastRow()) {
      qshU.getRange(rU, 3, 1, 12).setValues([[
        data.subj || "en", data.sec || "en_prose", data.tag || "Live Update",
        data.q || "", data.a || "", data.b || "", data.c || "", data.d || "",
        data.ans || "", data.exp || "", data.chId || "", appId
      ]]);
    }
  }
  else if (act === "delete_question") {
    var qsh2 = ss.getSheetByName("Questions");
    var r2 = Number(data.row || 0);
    if (qsh2 && r2 >= 2 && r2 <= qsh2.getLastRow()) {
      qsh2.deleteRow(r2);
    }
  }
  else if (act === "add_cms") {
    var csh = getOrMakeSheet(ss, "CMS", ["ID", "Timestamp", "Type", "TargetKey", "PayloadJSON", "App"]);
    var cid = "cms_" + now.getTime();
    csh.appendRow([cid, now, data.type || "", data.targetKey || "", JSON.stringify(data.payload || {}), appId]);
  }
  else if (act === "update_cms") {
    var cshU = ss.getSheetByName("CMS");
    var rcU = Number(data.row || 0);
    if (cshU && rcU >= 2 && rcU <= cshU.getLastRow()) {
      cshU.getRange(rcU, 3, 1, 4).setValues([[data.type || "", data.targetKey || "", JSON.stringify(data.payload || {}), appId]]);
    }
  }
  else if (act === "delete_cms") {
    var cshD = ss.getSheetByName("CMS");
    var rcD = Number(data.row || 0);
    if (cshD && rcD >= 2 && rcD <= cshD.getLastRow()) {
      cshD.deleteRow(rcD);
    }
  }
  else if (act === "save_locks") {
    saveSettingJson(ss, "locks_cfg:" + appId, data.locks || {}, now);
  }
  else if (act === "save_pricing") {
    saveSettingJson(ss, "pricing_cfg:" + appId, data.pricing || {}, now);
  }
  else if (act === "save_apps") {
    saveSettingJson(ss, "apps_registry", data.apps || [], now);
  }

  return ContentService.createTextOutput(JSON.stringify({ok: true})).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var action = e.parameter.action || "";
  var appId = e.parameter.app || "DIGICATION-12";

  if (action === "grant_free_pro") {
    var subG = getOrMakeSheet(ss, "Subscriptions", ["Timestamp", "Name", "Mobile", "Email", "School", "Plan", "Amount", "UTR", "Status", "App", "DeviceId", "ExpiryDate"]);
    ensureSubHeaders(subG);
    var gName = (e.parameter.name || "Friend VIP").trim();
    var gPhone = (e.parameter.phone || "").trim();
    var gEmail = (e.parameter.email || "").trim();
    var gPlan = (e.parameter.plan || "Friend Free PRO").trim();
    var gDays = Number(e.parameter.days || 30);
    var expG = calcExpiryIso(gPlan, gDays);
    var vipOtpG = String(Math.floor(100000 + Math.random() * 900000));
    subG.appendRow([new Date(), gName, gPhone, gEmail, "Owner VIP", gPlan, 0, "VIP-OTP:" + vipOtpG, "PENDING_OTP", appId, "", expG]);
    var vipRowG = subG.getLastRow();
    CacheService.getScriptCache().put("dig_vip_otp_" + vipRowG, vipOtpG, 86400);
    var ownerEmailG = "kumarmohit46917@gmail.com";
    var mailOk = false, mailErr = "";
    try {
      MailApp.sendEmail({
        to: ownerEmailG,
        subject: "DIGICATION Friend PRO OTP: " + vipOtpG + " (" + gName + ")",
        body: "DIGICATION Friend Free PRO Activation OTP:\n\n"
          + "Friend Name: " + gName + "\n"
          + "Mobile: " + (gPhone || "-") + "\n"
          + "Email: " + (gEmail || "-") + "\n"
          + "Validity: " + gDays + " days\n\n"
          + "6-Digit Activation OTP: " + vipOtpG + "\n\n"
          + "Apne dost ko ye 6-digit OTP batayein. Student App me 'Have Owner / Friend OTP? Enter 6-Digit OTP' par daalte hi turant uska PRO chalu ho jayega."
      });
      mailOk = true;
    } catch(me) { mailErr = String(me); }
    return ContentService.createTextOutput(JSON.stringify({
      ok: true, vipOtp: vipOtpG, emailSent: mailOk, ownerEmail: ownerEmailG, mailErr: mailErr
    })).setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "send_pro_otp") {
    var phone = (e.parameter.phone || "").trim();
    var email = (e.parameter.email || "").trim().toLowerCase();
    var devId = (e.parameter.deviceId || "").trim();
    var res = findMatchingSub(ss, appId, phone, email, true);
    if (res.pendingOtp) {
      return ContentService.createTextOutput(JSON.stringify({ok: false, friend_otp_required: true})).setMimeType(ContentService.MimeType.JSON);
    }
    if (res.expiredRow) {
      return ContentService.createTextOutput(JSON.stringify({ok: false, expired: true, expiry: res.expiredRow.row[11]})).setMimeType(ContentService.MimeType.JSON);
    }
    if (!res.row) {
      return ContentService.createTextOutput(JSON.stringify({ok: false, revoked: res.foundRejected, pending: res.foundPending})).setMimeType(ContentService.MimeType.JSON);
    }
    var boundDev = String(res.row[10] || "").trim();
    if (boundDev && devId && boundDev !== devId) {
      return ContentService.createTextOutput(JSON.stringify({ok: false, blocked: true, reason: "device_mismatch"})).setMimeType(ContentService.MimeType.JSON);
    }
    var targetEmail = normEmail(res.row[3]) || email;
    if (!targetEmail || targetEmail.indexOf("@") === -1) {
      return ContentService.createTextOutput(JSON.stringify({ok: false, no_email: true})).setMimeType(ContentService.MimeType.JSON);
    }
    var otp = String(Math.floor(100000 + Math.random() * 900000));
    var cacheKey = "dig_otp_" + res.rowIdx + "_" + (devId || "nodev");
    CacheService.getScriptCache().put(cacheKey, otp, 600);
    try {
      MailApp.sendEmail({
        to: targetEmail,
        subject: "DIGICATION PRO Verification OTP: " + otp,
        body: "Namaste " + (res.row[1] || "Student") + ",\n\nAapka DIGICATION PRO 6-digit OTP hai: " + otp + "\n\nYe OTP 10 minute tak valid hai. Kripya kisi ke saath share na karein — ek subscription sirf 1 device par chalta hai.\n\nTeam DIGICATION"
      });
    } catch (mailErr) {
      return ContentService.createTextOutput(JSON.stringify({ok: false, mail_error: String(mailErr)})).setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ok: true, otpSent: true, maskedEmail: maskEmail(targetEmail)})).setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "verify_pro_otp") {
    var phoneV = (e.parameter.phone || "").trim();
    var emailV = (e.parameter.email || "").trim().toLowerCase();
    var devIdV = (e.parameter.deviceId || "").trim();
    var otpIn = (e.parameter.otp || "").trim();
    var resV = findMatchingSub(ss, appId, phoneV, emailV, true);
    if (resV.expiredRow) {
      return ContentService.createTextOutput(JSON.stringify({pro: false, expired: true})).setMimeType(ContentService.MimeType.JSON);
    }
    if (!resV.row) {
      return ContentService.createTextOutput(JSON.stringify({pro: false, revoked: resV.foundRejected})).setMimeType(ContentService.MimeType.JSON);
    }
    var boundDevV = String(resV.row[10] || "").trim();
    if (boundDevV && devIdV && boundDevV !== devIdV) {
      return ContentService.createTextOutput(JSON.stringify({pro: false, blocked: true, reason: "device_mismatch"})).setMimeType(ContentService.MimeType.JSON);
    }
    if (resV.pendingOtp) {
      var vipKey = "dig_vip_otp_" + resV.rowIdx;
      var savedVipOtp = CacheService.getScriptCache().get(vipKey);
      var utrCol = String(resV.row[7] || "").trim();
      var otpMatch = (savedVipOtp && otpIn === savedVipOtp) || (utrCol === "VIP-OTP:" + otpIn);
      if (!otpMatch) {
        return ContentService.createTextOutput(JSON.stringify({pro: false, wrong_otp: true})).setMimeType(ContentService.MimeType.JSON);
      }
      CacheService.getScriptCache().remove(vipKey);
      ensureSubHeaders(resV.sub);
      resV.sub.getRange(resV.rowIdx, 8).setValue("VIP-UNLOCKED");
      resV.sub.getRange(resV.rowIdx, 9).setValue("APPROVED");
    } else {
      var cacheKeyV = "dig_otp_" + resV.rowIdx + "_" + (devIdV || "nodev");
      var savedOtp = CacheService.getScriptCache().get(cacheKeyV);
      if (!savedOtp || otpIn !== savedOtp) {
        return ContentService.createTextOutput(JSON.stringify({pro: false, wrong_otp: true})).setMimeType(ContentService.MimeType.JSON);
      }
      CacheService.getScriptCache().remove(cacheKeyV);
    }
    if (!boundDevV && devIdV) {
      ensureSubHeaders(resV.sub);
      resV.sub.getRange(resV.rowIdx, 11).setValue(devIdV);
    }
    return ContentService.createTextOutput(JSON.stringify({
      pro: true,
      plan: resV.row[5] || "PRO",
      expiry: resV.row[11] ? String(resV.row[11]) : "",
      bound: true
    })).setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "check_pro") {
    var phoneC = (e.parameter.phone || "").trim();
    var emailC = (e.parameter.email || "").trim().toLowerCase();
    var devIdC = (e.parameter.deviceId || "").trim();
    var resC = findMatchingSub(ss, appId, phoneC, emailC);
    if (resC.expiredRow) {
      return ContentService.createTextOutput(JSON.stringify({pro: false, expired: true})).setMimeType(ContentService.MimeType.JSON);
    }
    if (!resC.row) {
      return ContentService.createTextOutput(JSON.stringify({pro: false, revoked: resC.foundRejected})).setMimeType(ContentService.MimeType.JSON);
    }
    var boundDevC = String(resC.row[10] || "").trim();
    if (!boundDevC) {
      return ContentService.createTextOutput(JSON.stringify({pro: false, need_otp: true})).setMimeType(ContentService.MimeType.JSON);
    }
    if (devIdC && boundDevC !== devIdC) {
      return ContentService.createTextOutput(JSON.stringify({pro: false, blocked: true, reason: "device_mismatch"})).setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({
      pro: true,
      plan: resC.row[5] || "PRO",
      expiry: resC.row[11] ? String(resC.row[11]) : ""
    })).setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "get_locks") {
    return ContentService.createTextOutput(JSON.stringify({
      locks: getLocksCfg(ss, appId),
      pricing: getPricingCfg(ss, appId)
    })).setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "get_cms") {
    return ContentService.createTextOutput(JSON.stringify({cms: getCmsList(ss, appId)})).setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "get_questions") {
    var qsh = ss.getSheetByName("Questions");
    var out = [];
    if (qsh) {
      var qrows = qsh.getDataRange().getValues();
      for (var j = 1; j < qrows.length; j++) {
        var rApp = String(qrows[j][13] || "DIGICATION-12");
        if (appId && appId !== "ALL" && rApp !== appId) continue;
        out.push({
          row: j + 1,
          id: String(qrows[j][0]),
          subj: String(qrows[j][2] || "en"),
          sec: String(qrows[j][3] || "en_prose"),
          tag: String(qrows[j][4] || "Live Update"),
          q: String(qrows[j][5] || ""),
          opts: [String(qrows[j][6]), String(qrows[j][7]), String(qrows[j][8]), String(qrows[j][9])],
          ans: String(qrows[j][10] || ""),
          exp: String(qrows[j][11] || ""),
          chId: String(qrows[j][12] || ""),
          app: rApp
        });
      }
    }
    return ContentService.createTextOutput(JSON.stringify({questions: out})).setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "admin_dashboard") {
    var sSh = ss.getSheetByName("Students");
    var iSh = ss.getSheetByName("Installs");
    var subSh = ss.getSheetByName("Subscriptions");
    var qSh = ss.getSheetByName("Questions");

    var studentsAll = sSh ? sSh.getDataRange().getValues().slice(1).reverse() : [];
    var students = [];
    for (var si = 0; si < studentsAll.length; si++) {
      var sApp = String(studentsAll[si][8] || "DIGICATION-12");
      if (appId === "ALL" || sApp === appId || (!studentsAll[si][8] && appId === "DIGICATION-12")) students.push(studentsAll[si]);
    }

    var installsRows = iSh ? iSh.getDataRange().getValues().slice(1) : [];
    var installsCount = 0;
    for (var ii = 0; ii < installsRows.length; ii++) {
      var iApp = String(installsRows[ii][1] || "DIGICATION-12");
      if (appId === "ALL" || iApp === appId || (!installsRows[ii][1] && appId === "DIGICATION-12")) installsCount++;
    }

    var subsRaw = subSh ? subSh.getDataRange().getValues() : [];
    var subs = [];
    for (var k = subsRaw.length - 1; k >= 1; k--) {
      var subApp = String(subsRaw[k][9] || "DIGICATION-12");
      if (appId !== "ALL" && subApp !== appId && !( !subsRaw[k][9] && appId === "DIGICATION-12")) continue;
      subs.push({
        row: k + 1,
        time: subsRaw[k][0], name: subsRaw[k][1], phone: subsRaw[k][2], email: subsRaw[k][3],
        school: subsRaw[k][4], plan: subsRaw[k][5], amount: subsRaw[k][6], utr: subsRaw[k][7],
        status: subsRaw[k][8], app: subApp, deviceId: String(subsRaw[k][10] || ""),
        expiry: subsRaw[k][11] ? String(subsRaw[k][11]) : ""
      });
    }

    var qsRaw = qSh ? qSh.getDataRange().getValues() : [];
    var qs = [];
    for (var m = qsRaw.length - 1; m >= 1; m--) {
      var qApp = String(qsRaw[m][13] || "DIGICATION-12");
      if (appId !== "ALL" && qApp !== appId) continue;
      qs.push({
        row: m + 1, id: qsRaw[m][0], subj: qsRaw[m][2], sec: qsRaw[m][3], tag: qsRaw[m][4],
        q: qsRaw[m][5], a: qsRaw[m][6], b: qsRaw[m][7], c: qsRaw[m][8], d: qsRaw[m][9],
        ans: qsRaw[m][10], exp: qsRaw[m][11], chId: qsRaw[m][12] || "", app: qApp
      });
    }

    return ContentService.createTextOutput(JSON.stringify({
      app: appId,
      apps: getAppsList(ss),
      installs: installsCount,
      students: students.slice(0, 200),
      subscriptions: subs.slice(0, 200),
      questions: qs,
      cms: getCmsList(ss, appId).reverse(),
      locks: getLocksCfg(ss, appId),
      pricing: getPricingCfg(ss, appId)
    })).setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService.createTextOutput(JSON.stringify({status: "DIGICATION Multi-App Backend Active"})).setMimeType(ContentService.MimeType.JSON);
}
