/**
 * ระบบแจ้งเตือนการเช็ค Torque ผ่าน LINE (Google Apps Script)
 *
 * หลักการทำงาน
 *  1) อ่านตารางในชีท (แถว = รายการ, คอลัมน์วันที่ = วันที่ต้องเช็ค, ใส่ "O" ในวันที่ต้องเช็ค)
 *  2) ทุกเช้า (NOTIFY_HOUR) ส่งรายการเช็คของ "วันนี้" เข้ากลุ่ม LINE
 *  3) ผู้ตรวจเช็คเสร็จ -> พิมพ์ ✓ ทับตัว O ในช่องของวันนั้น (ไม่มีลิงก์)
 *  4) ถึงเวลา ALARM_HOURS ถ้ารายการของวันนั้นยังเป็น O อยู่ -> ส่ง ALARM ตัวอักษรสีแดงเข้ากลุ่ม
 *     (และรายการที่ค้างจากวันก่อนจะถูกรวมไว้ในข้อความด้วย)
 *
 * ค่าลับ (ไม่ต้องใส่ในโค้ด) ตั้งที่ Project Settings > Script properties
 *   LINE_TOKEN = Channel access token (long-lived) ของ LINE Messaging API
 *   LINE_TO    = groupId ของกลุ่ม (ถ้าไม่ใส่ ระบบจะจับให้เองเมื่อพิมพ์ "id" ในกลุ่ม ดู doPost)
 */

const CONFIG = {
  SHEET_NAME: 'Sheet1',          // ชื่อชีทตาราง
  TZ: 'Asia/Bangkok',
  LOG_SHEET: 'Log',              // ชีทบันทึกประวัติการแจ้งเตือน (สร้างให้อัตโนมัติ)

  HEADER_ROW: 3,                 // แถวที่เป็นวันที่ (C3, D3, ...)
  FIRST_DATA_ROW: 5,             // แถวรายการแรก
  FIRST_DATE_COL: 3,             // คอลัมน์วันที่แรก (C = 3)
  COL_NAME: 2,                   // คอลัมน์ชื่อรายการ (B = 2)
  MARK_CHAR: 'O',                // ตัวอักษรที่ใช้ระบุวันเช็ค

  NOTIFY_HOUR: 8,                // ส่งรายการประจำวันตอน 08:00
  ALARM_HOURS: [16],             // ส่ง ALARM ตอน 16:00 ถ้ายังไม่ยืนยัน (ใส่หลายเวลาได้ เช่น [12, 16])
  ALARM_START_DATE: '2026-12-15',// ไม่แจ้ง "ค้างย้อนหลัง" ก่อนวันนี้ (กันข้อความท่วมตอนเริ่มใช้งาน)
  DONE_MARKS: ['✓', '✔', 'OK', 'DONE', '/'], // ผู้ตรวจพิมพ์ตัวใดตัวหนึ่งนี้ทับ "O" เมื่อเช็คเสร็จ
  NOTIFY_WHEN_EMPTY: false       // true = วันที่ไม่มีรายการก็ส่งข้อความบอกด้วย
};

/* ===================== ตัวช่วยทั่วไป ===================== */

function props_() { return PropertiesService.getScriptProperties(); }

function fmtDate_(d) { return Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd'); }

function todayStr_() { return fmtDate_(new Date()); }

function thaiDate_(s) {
  const m = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
  const w = ['อา.', 'จ.', 'อ.', 'พ.', 'พฤ.', 'ศ.', 'ส.'];
  const p = s.split('-').map(Number);
  const d = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  return w[d.getUTCDay()] + ' ' + p[2] + ' ' + m[p[1] - 1];
}

/* ===================== อ่านตาราง ===================== */

function readSchedule_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) throw new Error('ไม่พบชีทชื่อ ' + CONFIG.SHEET_NAME);
  const data = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const hdr = data[CONFIG.HEADER_ROW - 1];

  // คอลัมน์วันที่ = ช่องต่อเนื่องที่เป็น Date เริ่มจากคอลัมน์ C
  const dateCols = [];
  for (let c = CONFIG.FIRST_DATE_COL - 1; c < hdr.length; c++) {
    if (hdr[c] instanceof Date) dateCols.push(c); else if (dateCols.length) break;
  }
  const findCol = function (re) {
    return hdr.findIndex(function (h) { return typeof h === 'string' && re.test(h); });
  };
  const cDeadline = findCol(/วันที่สามารถใช้ได้/);
  const cQty = findCol(/จำนวน/);
  const cWho = findCol(/ผู้ตรวจ/);

  const items = [];
  for (let r = CONFIG.FIRST_DATA_ROW - 1; r < data.length; r++) {
    const row = data[r];
    const name = String(row[CONFIG.COL_NAME - 1] || '').trim();
    if (!name) continue;
    const dl = cDeadline >= 0 && row[cDeadline] instanceof Date ? fmtDate_(row[cDeadline]) : '';
    dateCols.forEach(function (c) {
      const v = String(row[c]).trim().toUpperCase();
      const isDone = CONFIG.DONE_MARKS.some(function (m) { return v === m.toUpperCase(); });
      if (v === CONFIG.MARK_CHAR.toUpperCase() || isDone) {
        const date = fmtDate_(hdr[c]);
        items.push({
          done: isDone,
          date: date,
          name: name,
          qty: cQty >= 0 ? row[cQty] : '',
          deadline: dl,
          who: cWho >= 0 ? String(row[cWho] || '').trim() : '',
          row: r + 1,
          col: c + 1
        });
      }
    });
  }
  return items;
}

/* ===================== สถานะของวันนี้ ===================== */

function getStatus_() {
  const today = todayStr_();
  const items = readSchedule_();
  return {
    today: today,
    pendingToday: items.filter(function (i) { return i.date === today && !i.done; }),
    doneToday: items.filter(function (i) { return i.date === today && i.done; }),
    overdue: items.filter(function (i) { return i.date < today && i.date >= CONFIG.ALARM_START_DATE && !i.done; })
      .sort(function (a, b) { return a.date < b.date ? -1 : 1; })
  };
}

/* ===================== บันทึกประวัติ (ชีท Log) ===================== */

function logItems_(type, items) {
  if (!items.length) return;
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CONFIG.LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.LOG_SHEET);
    sh.appendRow(['เวลาบันทึก', 'ประเภท', 'วันที่เช็ค', 'รายการ', 'ผู้ตรวจ', 'จำนวน', 'สถานะ']);
    sh.setFrozenRows(1);
  }
  const now = new Date();
  const rows = items.map(function (i) {
    return [now, type, i.date, i.name, i.who, i.qty, i.done ? 'เช็คแล้ว' : (type === 'ALARM' ? 'ยังไม่เช็ค' : 'รอเช็ค')];
  });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

/* ===================== LINE ===================== */

function linePost_(path, body) {
  const token = props_().getProperty('LINE_TOKEN');
  if (!token) throw new Error('ยังไม่ได้ตั้งค่า LINE_TOKEN ใน Script properties');
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/' + path, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('LINE error ' + res.getResponseCode() + ': ' + res.getContentText());
  }
}

function pushText_(text) {
  const to = props_().getProperty('LINE_TO');
  if (!to) throw new Error('ยังไม่มี LINE_TO (groupId) ให้พิมพ์ "id" ในกลุ่มที่เชิญบอทไว้ หรือใส่ใน Script properties');
  // LINE จำกัด 5,000 ตัวอักษรต่อข้อความ -> ตัดเป็นหลายข้อความถ้ายาวเกิน
  const parts = [];
  let rest = text;
  while (rest.length > 4800) {
    let cut = rest.lastIndexOf('\n', 4800);
    if (cut < 1000) cut = 4800;
    parts.push(rest.slice(0, cut));
    rest = rest.slice(cut);
  }
  parts.push(rest);
  for (let i = 0; i < parts.length; i += 5) {
    linePost_('push', { to: to, messages: parts.slice(i, i + 5).map(function (t) { return { type: 'text', text: t }; }) });
  }
}

function pushFlex_(altText, bubble) {
  const to = props_().getProperty('LINE_TO');
  if (!to) throw new Error('ยังไม่มี LINE_TO (groupId)');
  linePost_('push', { to: to, messages: [{ type: 'flex', altText: altText, contents: bubble }] });
}

function lines_(items, showDate) {
  return items.map(function (i, n) {
    const extra = [];
    if (i.who) extra.push('👤 ' + i.who);
    if (i.qty !== '' && i.qty != null) extra.push(i.qty + ' pcs');
    if (i.deadline) extra.push('ใช้ได้ถึง ' + thaiDate_(i.deadline));
    return (n + 1) + '. ' + (showDate ? '[' + thaiDate_(i.date) + '] ' : '') + i.name +
      (extra.length ? '\n    ' + extra.join(' | ') : '');
  }).join('\n');
}

/* ===================== งานที่ trigger เรียก ===================== */

/** ส่งรายการเช็คประจำวัน (เช้า) */
function dailyNotice() {
  const s = getStatus_();
  const todayAll = s.pendingToday.concat(s.doneToday);
  if (!todayAll.length && !s.overdue.length) {
    if (CONFIG.NOTIFY_WHEN_EMPTY) pushText_('📋 Torque Check\nวันที่ ' + thaiDate_(s.today) + ' ไม่มีรายการเช็ค');
    return;
  }
  let t = '📋 แจ้งเตือนเช็ค Torque\nวันที่ ' + thaiDate_(s.today) + '\n';
  if (s.pendingToday.length) t += '\n▶ ต้องเช็ควันนี้ (' + s.pendingToday.length + ' รายการ)\n' + lines_(s.pendingToday) + '\n';
  if (s.doneToday.length) t += '\n✅ เช็คแล้ว (' + s.doneToday.length + ')\n' + lines_(s.doneToday) + '\n';
  if (s.overdue.length) t += '\n⚠️ ค้างจากวันก่อน (' + s.overdue.length + ')\n' + lines_(s.overdue, true) + '\n';
  t += '\nเช็คเสร็จแล้วให้พิมพ์ ✓ ทับ O ในตาราง';
  pushText_(t);
  logItems_('แจ้งเตือน', todayAll.concat(s.overdue));
}

/** ตรวจว่าวันนี้ยังมีรายการที่ยังเป็น O (ไม่มี ✓) หรือไม่ ถ้ามีส่ง ALARM ตัวอักษรสีแดง */
function alarmCheck() {
  const s = getStatus_();
  logItems_('ALARM', s.doneToday.concat(s.pendingToday, s.overdue)); // บันทึกผลรอบตรวจ (ทั้งเช็คแล้วและค้าง)
  if (!s.pendingToday.length && !s.overdue.length) return;
  const hhmm = Utilities.formatDate(new Date(), CONFIG.TZ, 'HH:mm');
  const RED = '#D00000';
  const txt = function (text, o) {
    return Object.assign({ type: 'text', text: text, wrap: true, color: RED }, o || {});
  };
  const block = function (title, items, showDate) {
    const out = [txt(title, { weight: 'bold', size: 'md', margin: 'lg' })];
    items.forEach(function (i, n) {
      const extra = [];
      if (i.who) extra.push(i.who);
      if (i.qty !== '' && i.qty != null) extra.push(i.qty + ' pcs');
      out.push(txt((n + 1) + '. ' + (showDate ? '[' + thaiDate_(i.date) + '] ' : '') + i.name +
        (extra.length ? '  (' + extra.join(' | ') + ')' : ''), { size: 'sm', margin: 'sm' }));
    });
    return out;
  };
  let body = [txt('ยังไม่มีการแจ้งผลเช็ค Torque', { weight: 'bold', size: 'lg' }),
              txt('วันที่ ' + thaiDate_(s.today) + ' เวลา ' + hhmm, { size: 'sm' })];
  if (s.pendingToday.length) body = body.concat(block('❌ วันนี้ยังไม่เช็ค (' + s.pendingToday.length + ')', s.pendingToday, false));
  if (s.overdue.length) body = body.concat(block('⚠️ ค้างจากวันก่อน (' + s.overdue.length + ')', s.overdue, true));
  body.push(txt('เช็คเสร็จแล้วพิมพ์ ✓ ทับ O ในตาราง', { size: 'sm', margin: 'lg', weight: 'bold' }));

  pushFlex_('🚨 ALARM! ยังไม่มีการแจ้งผลเช็ค Torque วันที่ ' + thaiDate_(s.today), {
    type: 'bubble',
    header: { type: 'box', layout: 'vertical', backgroundColor: '#FFE5E5',
      contents: [txt('🚨 ALARM', { weight: 'bold', size: 'xl' })] },
    body: { type: 'box', layout: 'vertical', contents: body }
  });

  // ลงสีแดงในตารางให้เห็นว่ารายการไหนค้าง
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET_NAME);
  s.pendingToday.concat(s.overdue).forEach(function (i) { sh.getRange(i.row, i.col).setBackground('#f4c7c3'); });
}

/* ===================== LINE Webhook (ใช้ตอนตั้งค่า: หา groupId) ===================== */

function doPost(e) {
  try {
    const events = JSON.parse(e.postData.contents).events || [];
    events.forEach(function (ev) {
      const gid = ev.source && (ev.source.groupId || ev.source.roomId);
      if (!gid) return;
      const isJoin = ev.type === 'join';
      const isId = ev.type === 'message' && ev.message && ev.message.type === 'text' &&
        /^\s*id\s*$/i.test(ev.message.text);
      if (!isJoin && !isId) return;
      props_().setProperty('LINE_TO', gid);
      linePost_('reply', {
        replyToken: ev.replyToken,
        messages: [{ type: 'text', text: '✅ บันทึกกลุ่มนี้สำหรับแจ้งเตือน Torque แล้ว' }]
      });
    });
  } catch (err) {
    console.error(err);
  }
  return ContentService.createTextOutput('OK');
}

/* ===================== ติดตั้ง / ทดสอบ ===================== */

/** รันครั้งเดียว: สร้าง trigger ส่งแจ้งเตือนเช้า + ALARM */
function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    const f = t.getHandlerFunction();
    if (f === 'dailyNotice' || f === 'alarmCheck') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyNotice').timeBased().atHour(CONFIG.NOTIFY_HOUR).nearMinute(0)
    .everyDays(1).inTimezone(CONFIG.TZ).create();
  CONFIG.ALARM_HOURS.forEach(function (h) {
    ScriptApp.newTrigger('alarmCheck').timeBased().atHour(h).nearMinute(0)
      .everyDays(1).inTimezone(CONFIG.TZ).create();
  });
}

function testNotice() { dailyNotice(); }
function testAlarm() { alarmCheck(); }
