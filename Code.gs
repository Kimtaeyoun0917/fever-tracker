/**
 * 해열제 교차복용 부부 공유 백엔드 (Google Sheets + Apps Script)
 * 시트 이름: Records, Children (자동 생성됨)
 */

const TELE_BOT_TOKEN = ""; // (선택) 텔레그램 봇 토큰
const TELE_CHAT_ID = "";   // (선택) 부부 공동 텔레그램 그룹/채널 ID

function getSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  }
  return sh;
}

function doGet(e) {
  const recSheet = getSheet_("Records", ["id", "childId", "drug", "timestamp", "intervalHours", "temp", "dose", "memo", "updatedAt"]);
  const childSheet = getSheet_("Children", ["id", "name", "weight"]);

  const recRows = recSheet.getDataRange().getValues();
  const records = [];
  for (let i = 1; i < recRows.length; i++) {
    const [id, childId, drug, timestamp, intervalHours, temp, dose, memo, updatedAt] = recRows[i];
    if (!id) continue;
    records.push({ id, childId, drug, timestamp, intervalHours, temp, dose, memo, updatedAt });
  }

  const childRows = childSheet.getDataRange().getValues();
  const children = [];
  for (let i = 1; i < childRows.length; i++) {
    const [id, name, weight] = childRows[i];
    if (!id) continue;
    children.push({ id, name, weight: Number(weight) });
  }

  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, records, children }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;

    const recSheet = getSheet_("Records", ["id", "childId", "drug", "timestamp", "intervalHours", "temp", "dose", "memo", "updatedAt"]);
    const childSheet = getSheet_("Children", ["id", "name", "weight"]);

    if (action === "upsert" && body.payload) {
      const r = body.payload;
      const rows = recSheet.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] === r.id) {
          foundRow = i + 1;
          break;
        }
      }
      const rowData = [r.id, r.childId, r.drug, r.timestamp, r.intervalHours, r.temp, r.dose, r.memo, r.updatedAt];
      if (foundRow > 0) {
        recSheet.getRange(foundRow, 1, 1, 9).setValues([rowData]);
      } else {
        recSheet.appendRow(rowData);
        notifyTelegramOnAdd_(r, body.children || []);
      }
    } else if (action === "delete" && body.payload) {
      const rows = recSheet.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        if (rows[i][0] === body.payload.id) {
          recSheet.deleteRow(i + 1);
        }
      }
    } else if (action === "save_children" && Array.isArray(body.payload)) {
      childSheet.clearContents();
      childSheet.appendRow(["id", "name", "weight"]);
      body.payload.forEach(c => childSheet.appendRow([c.id, c.name, c.weight]));
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function notifyTelegramOnAdd_(r, children) {
  if (!TELE_BOT_TOKEN || !TELE_CHAT_ID) return;
  const child = children.find(c => c.id === r.childId) || { name: r.childId };
  const drugName = r.drug === "red" ? "🔴 빨간약(아세트아미노펜)" : "🔵 파란약(이부/덱시부프로펜)";
  const nextDrug = r.drug === "red" ? "🔵 파란약" : "🔴 빨간약";
  const nextDate = new Date(Number(r.timestamp) + Number(r.intervalHours || 2) * 3600000);
  const nextStr = Utilities.formatDate(nextDate, "Asia/Seoul", "HH:mm");
  const msg = `[복용 기록] ${child.name}\n• 약: ${drugName}\n• 체온: ${r.temp || "-"}°C / ${r.dose || "-"}mL\n• 다음 교차복용: ${nextDrug} (${nextStr})`;
  sendTelegram_(msg);
}

function checkNextDoseReminders() {
  if (!TELE_BOT_TOKEN || !TELE_CHAT_ID) return;
  const props = PropertiesService.getScriptProperties();
  const recSheet = getSheet_("Records", ["id", "childId", "drug", "timestamp", "intervalHours", "temp", "dose", "memo", "updatedAt"]);
  const rows = recSheet.getDataRange().getValues();
  if (rows.length <= 1) return;

  const latestByChild = {};
  for (let i = 1; i < rows.length; i++) {
    const [id, childId, drug, ts, iv] = rows[i];
    if (!latestByChild[childId] || Number(ts) > Number(latestByChild[childId].ts)) {
      latestByChild[childId] = { id, childId, drug, ts: Number(ts), iv: Number(iv || 2) };
    }
  }

  const now = Date.now();
  Object.values(latestByChild).forEach(r => {
    const nextTs = r.ts + r.iv * 3600000;
    const sentKey = "sent_" + r.id;
    if (now >= nextTs && now - nextTs < 15 * 60000 && !props.getProperty(sentKey)) {
      const nextDrug = r.drug === "red" ? "🔵 파란약" : "🔴 빨간약";
      sendTelegram_(`⏰ [복용 시간 알림] ${nextDrug} 교차 복용할 시간입니다!`);
      props.setProperty(sentKey, "1");
    }
  });
}

function sendTelegram_(text) {
  UrlFetchApp.fetch(`https://api.telegram.org/bot${TELE_BOT_TOKEN}/sendMessage`, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({ chat_id: TELE_CHAT_ID, text })
  });
}
