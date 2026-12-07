// DIGICATION — Complete Free Backend (Google Sheets + Apps Script)
// 1. Google Sheets me nayi Sheet banayein -> Extensions -> Apps Script
// 2. Ye poora code paste karein -> Deploy -> New deployment -> Web app
//    Execute as: Me | Who has access: Anyone -> Deploy -> Web App URL copy karein.

function getOrMakeSheet(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  }
  return sh;
}

function doPost(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = JSON.parse(e.postData.contents);
  var now = new Date();
  var act = data.action || "";

  if (act === "save_profile") {
    var sh = getOrMakeSheet(ss, "Students", ["Timestamp", "Name", "Mobile", "Email", "School", "Stream", "Target", "Platform", "App"]);
    sh.appendRow([now, data.name || "", data.phone || "", data.email || "", data.school || "", data.stream || "", data.target || "", data.platform || "", data.app || "DIGICATION"]);
  }
  else if (act === "log_install") {
    var ins = getOrMakeSheet(ss, "Installs", ["Timestamp", "App", "Platform", "DeviceInfo"]);
    ins.appendRow([now, data.app || "DIGICATION", data.platform || "", data.ua || ""]);
  }
  else if (act === "submit_utr") {
    var sub = getOrMakeSheet(ss, "Subscriptions", ["Timestamp", "Name", "Mobile", "Email", "School", "Plan", "Amount", "UTR", "Status"]);
    sub.appendRow([now, data.name || "", data.phone || "", data.email || "", data.school || "", data.plan || "", data.amount || "", data.utr || "", "PENDING"]);
  }
  else if (act === "set_sub_status") {
    var sub2 = ss.getSheetByName("Subscriptions");
    var rowIdx = Number(data.row || 0);
    if (sub2 && rowIdx >= 2 && rowIdx <= sub2.getLastRow()) {
      sub2.getRange(rowIdx, 9).setValue(data.status || "APPROVED");
    }
  }
  else if (act === "add_question") {
    var qsh = getOrMakeSheet(ss, "Questions", ["ID", "Timestamp", "Subject", "Section", "ChapterTag", "Question", "OptionA", "OptionB", "OptionC", "OptionD", "Answer", "Explanation"]);
    var qid = "live_" + now.getTime();
    qsh.appendRow([qid, now, data.subj || "en", data.sec || "en_prose", data.tag || "Live Update", data.q || "", data.a || "", data.b || "", data.c || "", data.d || "", data.ans || "", data.exp || ""]);
  }
  else if (act === "delete_question") {
    var qsh2 = ss.getSheetByName("Questions");
    var r2 = Number(data.row || 0);
    if (qsh2 && r2 >= 2 && r2 <= qsh2.getLastRow()) {
      qsh2.deleteRow(r2);
    }
  }

  return ContentService.createTextOutput(JSON.stringify({ok: true})).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var action = e.parameter.action || "";

  if (action === "check_pro") {
    var phone = (e.parameter.phone || "").trim();
    var email = (e.parameter.email || "").trim().toLowerCase();
    var sub = ss.getSheetByName("Subscriptions");
    if (sub) {
      var rows = sub.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        var rPhone = String(rows[i][2] || "").trim();
        var rEmail = String(rows[i][3] || "").trim().toLowerCase();
        var rStatus = String(rows[i][8] || "").trim().toUpperCase();
        if (rStatus === "APPROVED" && ((phone && rPhone === phone) || (email && rEmail === email))) {
          return ContentService.createTextOutput(JSON.stringify({pro: true, plan: rows[i][5] || "PRO"})).setMimeType(ContentService.MimeType.JSON);
        }
      }
    }
    return ContentService.createTextOutput(JSON.stringify({pro: false})).setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "get_questions") {
    var qsh = ss.getSheetByName("Questions");
    var out = [];
    if (qsh) {
      var qrows = qsh.getDataRange().getValues();
      for (var j = 1; j < qrows.length; j++) {
        out.push({
          row: j + 1,
          id: String(qrows[j][0]),
          subj: String(qrows[j][2] || "en"),
          sec: String(qrows[j][3] || "en_prose"),
          tag: String(qrows[j][4] || "Live Update"),
          q: String(qrows[j][5] || ""),
          opts: [String(qrows[j][6]), String(qrows[j][7]), String(qrows[j][8]), String(qrows[j][9])],
          ans: String(qrows[j][10] || ""),
          exp: String(qrows[j][11] || "")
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
    var students = sSh ? sSh.getDataRange().getValues().slice(1).reverse() : [];
    var installsCount = iSh ? Math.max(0, iSh.getLastRow() - 1) : 0;
    var subsRaw = subSh ? subSh.getDataRange().getValues() : [];
    var subs = [];
    for (var k = subsRaw.length - 1; k >= 1; k--) {
      subs.push({
        row: k + 1,
        time: subsRaw[k][0], name: subsRaw[k][1], phone: subsRaw[k][2], email: subsRaw[k][3],
        school: subsRaw[k][4], plan: subsRaw[k][5], amount: subsRaw[k][6], utr: subsRaw[k][7], status: subsRaw[k][8]
      });
    }
    var qsRaw = qSh ? qSh.getDataRange().getValues() : [];
    var qs = [];
    for (var m = qsRaw.length - 1; m >= 1; m--) {
      qs.push({row: m + 1, id: qsRaw[m][0], subj: qsRaw[m][2], sec: qsRaw[m][3], tag: qsRaw[m][4], q: qsRaw[m][5], ans: qsRaw[m][10]});
    }
    return ContentService.createTextOutput(JSON.stringify({
      installs: installsCount,
      students: students.slice(0, 200),
      subscriptions: subs.slice(0, 200),
      questions: qs
    })).setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService.createTextOutput(JSON.stringify({status: "DIGICATION Backend Active"})).setMimeType(ContentService.MimeType.JSON);
}
