/**
 * 2027 ExpenseCalculator × iPhone Apple Pay Bridge (Google Apps Script)
 * ---------------------------------------------------------------------
 * 1. 기존 '2027 재정 트래커' 구글 시트 열기 → 상단 [확장 프로그램] → [Apps Script]
 * 2. 아래 코드를 전체 복사·붙여넣기 후, SECRET_TOKEN을 본인만 아는 비밀키로 변경
 * 3. [배포] → [새 배포] → 유형: [웹 앱]
 *    - 다음 사용자 권한으로 실행: 나(본인)
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 * 4. 발급된 웹 앱 URL(.../exec)과 SECRET_TOKEN을
 *    아이폰 단축어 + ExpenseCalculator 앱 [설정 → 애플페이 자동 연동]에 입력
 */

const SECRET_TOKEN = '여기에_본인만_아는_비밀키_입력'; // 예: 'my-2027-finance-secret'
const SHEET_NAME   = '애플페이 지출';
const TIME_ZONE    = 'America/Toronto'; // 윈저(온타리오) 현지 시간 기준

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    const headers = ['id', 'timestamp', 'date', 'month', 'day', 'amount', 'merchant', 'card', 'source'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#F2F2F7');
    sheet.setColumnWidths(1, headers.length, 130);
  }
  return sheet;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function parseAmount_(raw) {
  const cleaned = String(raw || '').replace(/[^0-9.\-]/g, '');
  const n = parseFloat(cleaned);
  return isNaN(n) ? 0 : Math.abs(Number(n.toFixed(2)));
}

function doGet(e) {
  try {
    const token = (e && e.parameter && e.parameter.token) ? String(e.parameter.token).trim() : '';
    if (!token || token !== SECRET_TOKEN) {
      return jsonOut_({ ok: false, error: 'Unauthorized (시크릿 키 불일치)' });
    }

    const sheet = getOrCreateSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return jsonOut_({ ok: true, items: [] });

    const rows = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
    const items = [];
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const amt = parseAmount_(r[5]);
      if (amt <= 0) continue;

      let dateStr = r[2];
      if (dateStr instanceof Date) {
        dateStr = Utilities.formatDate(dateStr, TIME_ZONE, 'yyyy-MM-dd');
      } else {
        dateStr = String(dateStr || '');
      }

      let tsStr = r[1];
      if (tsStr instanceof Date) tsStr = tsStr.toISOString();

      items.push({
        id:        String(r[0] || ('row_' + (i + 2))),
        timestamp: String(tsStr || new Date().toISOString()),
        date:      dateStr,
        month:     Number(r[3]) || 1,
        day:       Number(r[4]) || 1,
        amount:    amt,
        merchant:  String(r[6] || '애플페이 결제').trim(),
        card:      String(r[7] || '기타').trim(),
        source:    String(r[8] || 'applepay').trim()
      });
    }

    return jsonOut_({ ok: true, items: items });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);
    const token = String(body.token || '').trim();
    if (!token || token !== SECRET_TOKEN) {
      return jsonOut_({ ok: false, error: 'Unauthorized (시크릿 키 불일치)' });
    }

    const sheet = getOrCreateSheet_();
    const action = String(body.action || 'add').toLowerCase();

    // 1) Delete transaction (환불/취소 양방향 동기화)
    if (action === 'delete') {
      const targetId = String(body.id || '').trim();
      if (!targetId) return jsonOut_({ ok: false, error: 'Missing id' });
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = ids.length - 1; i >= 0; i--) {
          if (String(ids[i][0]).trim() === targetId) {
            sheet.deleteRow(i + 2);
            return jsonOut_({ ok: true, deleted: targetId });
          }
        }
      }
      return jsonOut_({ ok: true, deleted: null });
    }

    // 2) Add transaction (아이폰 애플페이 자동화 OR 앱 수동 추가)
    const amount = parseAmount_(body.amount);
    if (amount <= 0) {
      return jsonOut_({ ok: false, error: 'Invalid amount' });
    }

    const now = new Date();
    const id = String(body.id || ('ap_' + now.getTime() + '_' + Math.floor(Math.random() * 1000)));
    const timestamp = String(body.timestamp || now.toISOString());

    let dateStr = String(body.date || '').trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
      dateStr = Utilities.formatDate(now, TIME_ZONE, 'yyyy-MM-dd');
    }
    const parts = dateStr.split('-');
    const month = Number(body.month) || Number(parts[1]);
    const day   = Number(body.day)   || Number(parts[2]);

    const merchant = String(body.merchant || body.name || '애플페이 결제').trim();
    const card     = String(body.card || '기타').trim();
    const source   = String(body.source || 'applepay').trim();

    sheet.appendRow([id, timestamp, dateStr, month, day, amount, merchant, card, source]);
    return jsonOut_({ ok: true, id: id, date: dateStr, amount: amount });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}
