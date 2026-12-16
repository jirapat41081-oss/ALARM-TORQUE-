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

  WORKING_DAYS: [1, 2, 3, 4, 5], // วันทำงาน: 0=อาทิตย์ 1=จันทร์ ... 6=เสาร์ (ตอนนี้ จันทร์-ศุกร์)
  HOLIDAYS: [],                  // วันหยุดพิเศษ ไม่แจ้งเตือน เช่น ['2026-12-31', '2027-01-01']
  NOTIFY_HOUR: 8,                // ส่งรายการประจำวันตอน 08:00
  SUMMARY_HOUR: 17,              // ส่งสรุปผลประจำวันตอน 17:00
  SUMMARY_SHEET: 'Summary',      // ชีทสรุปผลรายวัน (สร้างให้อัตโนมัติ)
  ALARM_HOURS: [16],             // ส่ง ALARM ตอน 16:00 ถ้ายังไม่ยืนยัน (ใส่หลายเวลาได้ เช่น [12, 16])
  ALARM_START_DATE: '2026-12-15',// ไม่แจ้ง "ค้างย้อนหลัง" ก่อนวันนี้ (กันข้อความท่วมตอนเริ่มใช้งาน)
  DONE_MARKS: ['✓', '✔', 'OK', 'DONE', '/'], // ผู้ตรวจพิมพ์ตัวใดตัวหนึ่งนี้ทับ "O" เมื่อเช็คเสร็จ
  NOTIFY_WHEN_EMPTY: false       // true = วันที่ไม่มีรายการก็ส่งข้อความบอกด้วย
};

/* ===================== ตัวช่วยทั่วไป ===================== */

function props_() { return PropertiesService.getScriptProperties(); }

function fmtDate_(d) { return Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd'); }

/** วันทำงานหรือไม่ (ตาม WORKING_DAYS และ HOLIDAYS) */
function isWorkday_(dateStr) {
  if (CONFIG.HOLIDAYS.indexOf(dateStr) >= 0) return false;
  const p = dateStr.split('-').map(Number);
  const dow = new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay();
  return CONFIG.WORKING_DAYS.indexOf(dow) >= 0;
}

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

function getLogSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CONFIG.LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.LOG_SHEET);
    sh.appendRow(['เวลาบันทึก', 'ประเภท', 'วันที่เช็ค', 'รายการ', 'ผู้ตรวจ', 'จำนวน', 'สถานะ']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function logItems_(type, items) {
  if (!items.length) return;
  const sh = getLogSheet_();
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
function dailyNotice(force) {
  if (force !== true && !isWorkday_(todayStr_())) return;   // วันหยุดไม่แจ้งเตือน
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
  pushText_(t);
  logItems_('แจ้งเตือน', todayAll.concat(s.overdue));
}

/** ตรวจว่าวันนี้ยังมีรายการที่ยังเป็น O (ไม่มี ✓) หรือไม่ ถ้ามีส่ง ALARM ตัวอักษรสีแดง */
function alarmCheck(force) {
  if (force !== true && !isWorkday_(todayStr_())) return;   // วันหยุดไม่แจ้งเตือน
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

/** สรุปผลเช็ค Torque ประจำวัน: เช็คแล้ว / ยังไม่เช็ค / ค้างสะสม เพื่อให้รู้ว่าไม่มีรายการลืมส่งผล */
function dailySummary(force) {
  if (force !== true && !isWorkday_(todayStr_())) return;   // วันหยุดไม่แจ้งเตือน
  const s = getStatus_();
  const today = s.today;
  const all = readSchedule_().filter(function (i) { return i.date <= today && i.date >= CONFIG.ALARM_START_DATE; });
  updateSummarySheet_(all);

  const todayAll = s.doneToday.concat(s.pendingToday);
  if (!todayAll.length && !s.overdue.length) {
    if (CONFIG.NOTIFY_WHEN_EMPTY) pushText_('📊 สรุปผลเช็ค Torque\nวันที่ ' + thaiDate_(today) + ' ไม่มีรายการเช็ค');
    return;
  }
  const doneAll = all.filter(function (i) { return i.done; }).length;
  const missed = s.pendingToday.length + s.overdue.length;

  let t = '📊 สรุปผลเช็ค Torque\nวันที่ ' + thaiDate_(today) + '\n';
  t += '\nวันนี้: เช็คแล้ว ' + s.doneToday.length + '/' + todayAll.length + ' รายการ' +
    (s.pendingToday.length ? '' : ' ✅ ครบ') + '\n';
  if (s.doneToday.length) t += '\n✅ เช็คแล้ว (' + s.doneToday.length + ')\n' + lines_(s.doneToday) + '\n';
  if (s.pendingToday.length) t += '\n❌ ยังไม่ส่งผลเช็ค (' + s.pendingToday.length + ')\n' + lines_(s.pendingToday) + '\n';
  if (s.overdue.length) t += '\n⚠️ ค้างจากวันก่อน (' + s.overdue.length + ')\n' + lines_(s.overdue, true) + '\n';
  t += '\nสะสมตั้งแต่ ' + thaiDate_(CONFIG.ALARM_START_DATE) + ': ตามแผน ' + all.length +
    ' | เช็คแล้ว ' + doneAll + ' | ค้าง ' + (all.length - doneAll);
  t += missed ? '\n❗ ยังมีรายการที่ไม่ได้ส่งผลเช็ค ' + missed + ' รายการ' : '\n🎉 ไม่มีรายการลืมส่งผลเช็ค';
  pushText_(t);
  logItems_('สรุปวัน', todayAll);
}

/** อัปเดตชีท Summary (แถวละวัน) โดยไม่ลบประวัติของเดือนก่อน */
function updateSummarySheet_(items) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CONFIG.SUMMARY_SHEET);
  if (!sh) sh = ss.insertSheet(CONFIG.SUMMARY_SHEET);
  const merged = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
      if (r[0] !== '') merged[String(r[0])] = [Number(r[1]), Number(r[2])];
    });
  }
  const by = {};
  items.forEach(function (i) {
    const d = by[i.date] || (by[i.date] = [0, 0]);
    d[0]++; if (i.done) d[1]++;
  });
  Object.keys(by).forEach(function (k) { merged[k] = by[k]; });   // วันที่อยู่ในตารางปัจจุบันใช้ค่าล่าสุด
  const rows = Object.keys(merged).sort().map(function (k) {
    const p = merged[k][0], d = merged[k][1];
    return [k, p, d, p - d, p ? d / p : 0];
  });
  sh.clearContents();
  sh.getRange(1, 1, 1, 5).setValues([['วันที่', 'ตามแผน', 'เช็คแล้ว', 'ยังไม่เช็ค', '% เสร็จ']]);
  if (rows.length) {
    sh.getRange(2, 1, rows.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, rows.length, 5).setValues(rows);
    sh.getRange(2, 5, rows.length, 1).setNumberFormat('0%');
  }
  drawSummaryCharts_(sh, rows.length);
}

/** วาดกราฟในชีท Summary: (1) จำนวนเช็คแล้ว/ยังไม่เช็ครายวัน (2) % เสร็จรายวัน */
function drawSummaryCharts_(sh, n) {
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  if (!n) return;
  const stacked = sh.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(sh.getRange(1, 1, n + 1, 1))      // วันที่
    .addRange(sh.getRange(1, 3, n + 1, 2))      // เช็คแล้ว, ยังไม่เช็ค
    .setNumHeaders(1)
    .setOption('title', 'ผลการเช็ค Torque รายวัน (จำนวนรายการ)')
    .setOption('isStacked', true)
    .setOption('colors', ['#1f8f5f', '#d00000'])
    .setOption('legend', { position: 'bottom' })
    .setOption('vAxis', { title: 'รายการ', minValue: 0, format: '0' })
    .setOption('width', 640).setOption('height', 320)
    .setPosition(2, 7, 0, 0)
    .build();
  sh.insertChart(stacked);

  const pct = sh.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(sh.getRange(1, 1, n + 1, 1))      // วันที่
    .addRange(sh.getRange(1, 5, n + 1, 1))      // % เสร็จ
    .setNumHeaders(1)
    .setOption('title', 'อัตราการเช็คเสร็จรายวัน (%)')
    .setOption('colors', ['#2b3a8f'])
    .setOption('legend', { position: 'none' })
    .setOption('pointSize', 5)
    .setOption('vAxis', { minValue: 0, maxValue: 1, format: '0%' })
    .setOption('width', 640).setOption('height', 280)
    .setPosition(20, 7, 0, 0)
    .build();
  sh.insertChart(pct);
}

/* ===================== LINE Webhook ===================== */
/*
 * ผู้ตรวจรายงานในกลุ่มด้วยข้อความ (ส่งรูปก่อน แล้วพิมพ์ข้อความตามหลัง):
 *   Check torque Belt con A3 = 18 pcs
 * ระบบจะหารายการที่ตรงกับตาราง (วันนี้/ค้าง) แล้วใส่ ✓ ทับ O + เขียน Log + ตอบยืนยันในกลุ่ม
 * พิมพ์ "id" ในกลุ่ม = บันทึกกลุ่มนี้เป็นกลุ่มรับแจ้งเตือน
 */

function doPost(e) {
  try {
    const events = JSON.parse(e.postData.contents).events || [];
    events.forEach(function (ev) {
      try { handleEvent_(ev); } catch (err) { console.error(err); }
    });
  } catch (err) {
    console.error(err);
  }
  return ContentService.createTextOutput('OK');
}

function replyText_(token, text) {
  if (!token) return;
  linePost_('reply', { replyToken: token, messages: [{ type: 'text', text: text }] });
}

function handleEvent_(ev) {
  const src = ev.source || {};
  const gid = src.groupId || src.roomId;
  if (!gid) return;

  if (ev.type === 'join') {
    props_().setProperty('LINE_TO', gid);
    replyText_(ev.replyToken, '✅ บันทึกกลุ่มนี้สำหรับแจ้งเตือน Torque แล้ว');
    return;
  }
  if (ev.type !== 'message' || !ev.message) return;
  const msg = ev.message;

  // จำว่าผู้ส่งเพิ่งส่งรูป (15 นาที) ไว้ใช้ยืนยันว่ารายงานมีรูปประกอบ
  if (msg.type === 'image') {
    if (src.userId) CacheService.getScriptCache().put('img_' + gid + '_' + src.userId, '1', 900);
    return;
  }
  if (msg.type !== 'text') return;

  if (/^\s*id\s*$/i.test(msg.text)) {
    props_().setProperty('LINE_TO', gid);
    replyText_(ev.replyToken, '✅ บันทึกกลุ่มนี้สำหรับแจ้งเตือน Torque แล้ว');
    return;
  }

  if (gid !== props_().getProperty('LINE_TO')) return;   // รับรายงานเฉพาะกลุ่มแจ้งเตือน
  const reports = parseReports_(msg.text);
  if (!reports.length) return;

  const hasPhoto = !!(src.userId && CacheService.getScriptCache().get('img_' + gid + '_' + src.userId));
  const who = getDisplayName_(src, gid);
  const out = reports.map(function (p) { return recordCheck_(p, who, hasPhoto); });
  replyText_(ev.replyToken, out.join('\n'));
}

function getDisplayName_(src, gid) {
  if (!src.userId) return '';
  try {
    const kind = src.type === 'room' ? 'room' : 'group';
    const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/' + kind + '/' + gid + '/member/' + src.userId, {
      headers: { Authorization: 'Bearer ' + props_().getProperty('LINE_TOKEN') },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() === 200) return JSON.parse(res.getContentText()).displayName || '';
  } catch (err) { console.error(err); }
  return '';
}

/**
 * แยกข้อความรายงาน รองรับ 2 แบบ
 *   แบบที่ 1 (บรรทัดเดียว):  Check torque Belt con A3 = 18 pcs
 *   แบบที่ 2 (ขึ้นบรรทัดใหม่): Check torque
 *                              Belt con A3 = 18 pcs      (หลายรายการ = หลายบรรทัดได้)
 */
function parseReports_(text) {
  const out = [];
  let afterHeader = false;
  String(text).split(/\r?\n/).forEach(function (raw) {
    const line = raw.trim();
    if (!line) return;
    if (/^check\s*torque\s*[:\-]?$/i.test(line)) { afterHeader = true; return; }
    const m = /^check\s*torque\s*[:\-]?\s*(.+)$/i.exec(line);
    const body = m ? m[1] : (afterHeader ? line : null);
    if (body == null) return;
    const q = /^(.+?)\s*[=:]\s*(\d+)\s*(?:pcs?|ชิ้น)?\s*$/i.exec(body);
    const name = q ? q[1].trim() : body.trim();
    if (name) out.push({ text: name, qty: q ? Number(q[2]) : null });
  });
  return out;
}

function tokens_(s) {
  return String(s).toLowerCase().replace(/[^a-z0-9\u0E00-\u0E7F]+/g, ' ').trim().split(/\s+/).filter(Boolean);
}

function tokenEq_(a, b) {
  return a === b || (a.length >= 3 && b.indexOf(a) === 0) || (b.length >= 3 && a.indexOf(b) === 0);
}

function matchScore_(msgTokens, itemName) {
  const it = tokens_(itemName);
  let hit = 0;
  msgTokens.forEach(function (t) { if (it.some(function (x) { return tokenEq_(t, x); })) hit++; });
  return msgTokens.length ? hit / msgTokens.length : 0;
}

/** จับคู่รายงานกับรายการในตาราง แล้วบันทึก; คืนข้อความตอบกลับ */
function recordCheck_(p, who, hasPhoto) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = getStatus_();
    const cands = s.pendingToday.concat(s.overdue, s.doneToday);
    const mt = tokens_(p.text);
    const scored = cands.map(function (i) {
      return { i: i, sc: matchScore_(mt, i.name), q: (p.qty != null && Number(i.qty) === p.qty) ? 1 : 0 };
    }).filter(function (x) { return x.sc >= 0.75; })
      .sort(function (a, b) { return (b.sc - a.sc) || (b.q - a.q); });

    if (!scored.length) {
      return '❓ ไม่พบรายการ "' + p.text + '" ในรายการเช็ควันนี้ กรุณาพิมพ์ชื่อให้ใกล้เคียงชื่อในตาราง';
    }
    if (scored.length > 1 && scored[0].sc === scored[1].sc && scored[0].q === scored[1].q) {
      return '❓ "' + p.text + '" ตรงกับหลายรายการ: ' +
        scored.slice(0, 3).map(function (x) { return x.i.name; }).join(' / ') + ' กรุณาพิมพ์ชื่อให้ชัดเจนขึ้น';
    }
    const i = scored[0].i;
    if (i.done) return 'ℹ️ "' + i.name + '" ถูกบันทึกว่าเช็คแล้ว';

    const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET_NAME);
    sh.getRange(i.row, i.col).setValue('✓').setBackground('#b7e1cd');

    const mismatch = p.qty != null && i.qty !== '' && Number(i.qty) !== p.qty;
    const note = (hasPhoto ? 'มีรูป' : 'ไม่มีรูป') + (mismatch ? ' | จำนวนไม่ตรงตาราง (' + i.qty + ')' : '');
    const sheet = getLogSheet_();
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, 7).setValues([[
      new Date(), 'รายงานผ่านกลุ่ม', i.date, i.name, who || i.who, p.qty != null ? p.qty : i.qty, 'เช็คแล้ว (' + note + ')'
    ]]);

    return '✅ บันทึกแล้ว: ' + i.name + '\n👤 ' + (who || i.who) + ' | ' + (p.qty != null ? p.qty : i.qty) + ' pcs' +
      (hasPhoto ? '' : '\n⚠️ ไม่พบรูปประกอบก่อนข้อความนี้') +
      (mismatch ? '\n⚠️ จำนวนที่แจ้งไม่ตรงกับตาราง (' + i.qty + ' pcs)' : '');
  } finally {
    lock.releaseLock();
  }
}

/* ===================== ติดตั้ง / ทดสอบ ===================== */

/** รันครั้งเดียว: สร้าง trigger ส่งแจ้งเตือนเช้า + ALARM */
function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    const f = t.getHandlerFunction();
    if (f === 'dailyNotice' || f === 'alarmCheck' || f === 'dailySummary') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyNotice').timeBased().atHour(CONFIG.NOTIFY_HOUR).nearMinute(0)
    .everyDays(1).inTimezone(CONFIG.TZ).create();
  ScriptApp.newTrigger('dailySummary').timeBased().atHour(CONFIG.SUMMARY_HOUR).nearMinute(0)
    .everyDays(1).inTimezone(CONFIG.TZ).create();
  CONFIG.ALARM_HOURS.forEach(function (h) {
    ScriptApp.newTrigger('alarmCheck').timeBased().atHour(h).nearMinute(0)
      .everyDays(1).inTimezone(CONFIG.TZ).create();
  });
}

function testNotice() { dailyNotice(true); }
function testAlarm() { alarmCheck(true); }
function testSummary() { dailySummary(true); }

/* ===================== เริ่มเดือนใหม่ (เมนูในชีท) ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Torque Alarm')
    .addItem('เริ่มเดือนใหม่', 'startNewMonth')
    .addToUi();
}

/**
 * 1) สำรองตารางเดิมเป็นแท็บ "Archive yyyy-MM"
 * 2) ตั้งวันแรกของเดือนใหม่ที่ C3 และปรับจำนวนคอลัมน์วันที่ให้ตรงกับจำนวนวันของเดือน (28-31)
 * 3) ล้าง O / ✓ / สีพื้น ในช่องวันที่ และล้างคอลัมน์ "วันที่สามารถใช้ได้"
 * (ชื่อรายการ จำนวน ผู้ตรวจ ยังอยู่เหมือนเดิม ให้แก้ตามแผนเดือนใหม่)
 */
function startNewMonth() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) { ui.alert('ไม่พบชีทชื่อ ' + CONFIG.SHEET_NAME); return; }

  const r = ui.prompt('เริ่มเดือนใหม่', 'ใส่วันแรกของเดือนใหม่ รูปแบบ ปปปป-ดด-วว เช่น 2027-01-01 (ใช้ปี ค.ศ.)', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(r.getResponseText().trim());
  if (!m) { ui.alert('รูปแบบวันที่ไม่ถูกต้อง ต้องเป็น ปปปป-ดด-วว เช่น 2027-01-01'); return; }
  const y = +m[1], mo = +m[2], d = +m[3];
  if (mo < 1 || mo > 12 || d < 1 || d > 31) { ui.alert('วันที่ไม่ถูกต้อง'); return; }
  const days = new Date(y, mo, 0).getDate();

  const first = CONFIG.FIRST_DATE_COL;
  const readHdr = function () {
    return sh.getRange(CONFIG.HEADER_ROW, 1, 1, sh.getLastColumn()).getValues()[0];
  };
  let hdr = readHdr();
  let count = 0;
  for (let c = first - 1; c < hdr.length; c++) { if (hdr[c] instanceof Date) count++; else break; }
  if (!count) { ui.alert('ไม่พบวันที่ในแถวที่ ' + CONFIG.HEADER_ROW + ' เริ่มจากคอลัมน์ C'); return; }

  const oldStart = hdr[first - 1];
  const ok = ui.alert('ยืนยัน',
    'ระบบจะ\n1) สำรองตารางเดิมเป็นแท็บ Archive ' + fmtDate_(oldStart).slice(0, 7) +
    '\n2) ตั้งวันแรก ' + r.getResponseText().trim() + ' (เดือนนี้มี ' + days + ' วัน)' +
    '\n3) ล้าง O, ✓, สีพื้น และคอลัมน์ "วันที่สามารถใช้ได้"\n\nดำเนินการต่อ?', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;

  // 1) สำรอง
  let name = 'Archive ' + fmtDate_(oldStart).slice(0, 7);
  if (ss.getSheetByName(name)) name += ' ' + Utilities.formatDate(new Date(), CONFIG.TZ, 'HHmm');
  sh.copyTo(ss).setName(name);

  // 2) ปรับจำนวนคอลัมน์วันที่
  const lastRow = sh.getLastRow();
  const lastDateCol = first + count - 1;
  if (count < days) {
    sh.insertColumnsAfter(lastDateCol, days - count);
    for (let i = 1; i <= days - count; i++) {
      sh.getRange(1, lastDateCol, lastRow, 1).copyTo(sh.getRange(1, lastDateCol + i));
    }
  } else if (count > days) {
    sh.deleteColumns(first + days, count - days);
  }
  sh.getRange(CONFIG.HEADER_ROW, first).setValue(new Date(y, mo - 1, d));

  // 3) ล้างข้อมูลเดือนเก่า
  const n = lastRow - CONFIG.FIRST_DATA_ROW + 1;
  if (n > 0) {
    sh.getRange(CONFIG.FIRST_DATA_ROW, first, n, days).clearContent().setBackground(null);
    hdr = readHdr();
    const cDl = hdr.findIndex(function (h) { return typeof h === 'string' && /วันที่สามารถใช้ได้/.test(h); });
    if (cDl >= 0) sh.getRange(CONFIG.FIRST_DATA_ROW, cDl + 1, n, 1).clearContent().setBackground(null);
  }

  ui.alert('เสร็จแล้ว',
    'ตั้งต้นเดือนใหม่เรียบร้อย\nตารางเดิมสำรองไว้ที่แท็บ ' + name +
    '\n\nขั้นต่อไป: ใส่ O ตามแผนเดือนนี้ และอัปเดต จำนวน / ผู้ตรวจ / วันที่สามารถใช้ได้', ui.ButtonSet.OK);
}
