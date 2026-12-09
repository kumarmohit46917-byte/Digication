// DIGICATION — Multi-App Master Backend (Google Sheets + Apps Script)
// Paste in Apps Script -> Deploy -> Manage deployments -> Edit -> New version -> Deploy.

function getOrMakeSheet(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  }
  return sh;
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
    var sub = getOrMakeSheet(ss, "Subscriptions", ["Timestamp", "Name", "Mobile", "Email", "School", "Plan", "Amount", "UTR", "Status", "App", "DeviceId"]);
    if (!sub.getRange(1, 11).getValue()) sub.getRange(1, 11).setValue("DeviceId");
    sub.appendRow([now, data.name || "", data.phone || "", data.email || "", data.school || "", data.plan || "", data.amount || "", data.utr || "", "PENDING", appId, data.deviceId || ""]);
  }
  else if (act === "grant_free_pro") {
    var subF = getOrMakeSheet(ss, "Subscriptions", ["Timestamp", "Name", "Mobile", "Email", "School", "Plan", "Amount", "UTR", "Status", "App", "DeviceId"]);
    if (!subF.getRange(1, 11).getValue()) subF.getRange(1, 11).setValue("DeviceId");
    subF.appendRow([now, data.name || "Friend VIP", data.phone || "", data.email || "", "Owner VIP", data.plan || "Friend Free PRO", 0, "FREE-OWNER", "APPROVED", appId, ""]);
  }
  else if (act === "set_sub_status") {
    var sub2 = ss.getSheetByName("Subscriptions");
    var rowIdx = Number(data.row || 0);
    if (sub2 && rowIdx >= 2 && rowIdx <= sub2.getLastRow()) {
      sub2.getRange(rowIdx, 9).setValue(data.status || "APPROVED");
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

  if (action === "check_pro") {
    var phone = (e.parameter.phone || "").trim();
    var email = (e.parameter.email || "").trim().toLowerCase();
    var devId = (e.parameter.deviceId || "").trim();
    var sub = ss.getSheetByName("Subscriptions");
    var foundRejected = false;
    if (sub) {
      var rows = sub.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        var rPhone = String(rows[i][2] || "").trim();
        var rEmail = String(rows[i][3] || "").trim().toLowerCase();
        var rStatus = String(rows[i][8] || "").trim().toUpperCase();
        var rApp = String(rows[i][9] || "DIGICATION-12").trim();
        var appMatch = (rApp === "ALL" || rApp === appId || (!rows[i][9] && appId === "DIGICATION-12"));
        var userMatch = ((phone && rPhone === phone) || (email && rEmail === email));
        if (!appMatch || !userMatch) continue;
        if (rStatus === "REJECTED") { foundRejected = true; continue; }
        if (rStatus === "APPROVED") {
          var boundDev = String(rows[i][10] || "").trim();
          if (!boundDev && devId) {
            if (!sub.getRange(1, 11).getValue()) sub.getRange(1, 11).setValue("DeviceId");
            sub.getRange(i + 1, 11).setValue(devId);
            return ContentService.createTextOutput(JSON.stringify({pro: true, plan: rows[i][5] || "PRO", bound: true})).setMimeType(ContentService.MimeType.JSON);
          }
          if (boundDev && devId && boundDev !== devId) {
            return ContentService.createTextOutput(JSON.stringify({pro: false, blocked: true, reason: "device_mismatch"})).setMimeType(ContentService.MimeType.JSON);
          }
          return ContentService.createTextOutput(JSON.stringify({pro: true, plan: rows[i][5] || "PRO"})).setMimeType(ContentService.MimeType.JSON);
        }
      }
    }
    return ContentService.createTextOutput(JSON.stringify({pro: false, revoked: foundRejected})).setMimeType(ContentService.MimeType.JSON);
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
        school: subsRaw[k][4], plan: subsRaw[k][5], amount: subsRaw[k][6], utr: subsRaw[k][7], status: subsRaw[k][8], app: subApp, deviceId: String(subsRaw[k][10] || "")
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
