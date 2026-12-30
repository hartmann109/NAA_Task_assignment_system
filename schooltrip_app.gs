// ===== 2026.12.16 V1.0：到館一小時方案專屬邏輯 =====
// 不新增試算表欄位；O=方案、Q=預約時段、AB=行程 JSON、AD=年齡層。
const SCHOOLTRIP_CONTACT_ = Object.freeze({
  primary: '930987@archives.gov.tw',
  secondary: 'nddeng@ms2.archives.gov.tw',
  test: 'htm109@gmail.com',
  supervisors: ['hcsun@archives.gov.tw', 'yhwei@archives.gov.tw', 'sihung@archives.gov.tw', 'ychung@archives.gov.tw']
});

function isOneHourPlan_(plan) {
  const value = String(plan == null ? '' : plan).normalize('NFKC').replace(/\s+/g, '');
  // 排除 11小時、21小時等不同方案；支援原欄位及附加說明文字。
  return /(?:^|[^\d])(?:1|一)小時方案/.test(value);
}

// V1.0.4：AB 行程保持陣列；只在使用者確認／儲存時附加年齡層標記。
function normalizeSchooltripAge_(value) {
  return ['中高年級', '中、高年級'].includes(String(value || '').trim()) ? '中高年級' : '低年級';
}

function inspectSchooltripSchedule_(raw, configuredAge) {
  const age = normalizeSchooltripAge_(configuredAge);
  if (raw == null || String(raw).trim() === '') return {hasSaved:false, status:'default', age, savedAge:null, rows:null};
  let rows;
  try { rows = JSON.parse(String(raw)); } catch (e) { return {hasSaved:true, status:'invalid', age, savedAge:null, rows:null}; }
  if (!Array.isArray(rows) || rows.some(r => !r || typeof r !== 'object' || Array.isArray(r))) return {hasSaved:true, status:'invalid', age, savedAge:null, rows:null};
  if (!rows.length) return {hasSaved:false, status:'default', age, savedAge:null, rows:null};
  const marked = rows[0].schooltripAgeLevel;
  let savedAge = ['低年級','中高年級','中、高年級'].includes(marked) ? normalizeSchooltripAge_(marked) : null;
  if (!savedAge) {
    // 只根據具有辨識性的流程判斷舊版；客製化內容不明時不猜測。
    const contents = rows.map(r => String(r.content || ''));
    const lower = contents.some(c => c.includes('阿凱將小屋'));
    const upper = contents.some(c => c.includes('元宇宙') || (c.includes('展廳介紹') && c.includes('常設展廳')));
    if (lower !== upper) savedAge = lower ? '低年級' : '中高年級';
  }
  return {hasSaved:true, status:savedAge === null ? 'unknown' : savedAge === age ? 'match' : 'mismatch', age, savedAge, rows};
}

function schooltripScheduleState_(state) {
  return {hasSaved:state.hasSaved, status:state.status, age:state.age, savedAge:state.savedAge};
}

function schooltripNeedsReview_(state) {
  return ['unknown','mismatch','invalid'].includes(state.status);
}

function markSchooltripScheduleAge_(rows, age) {
  return rows.map((row, i) => {
    const copy = Object.assign({}, row);
    delete copy.schooltripAgeLevel;
    if (i === 0) copy.schooltripAgeLevel = normalizeSchooltripAge_(age);
    return copy;
  });
}

function schooltripAgeLabel_(ageLevelConfig) {
  return normalizeSchooltripAge_(ageLevelConfig) === '中高年級'
    ? '中、高年級：適合國小五年級至國中三年級（11-18歲）'
    : '低年級：適合國小一年級至國小四年級（7-10歲）';
}

function schooltripNote_(ageLevelConfig) {
  return normalizeSchooltripAge_(ageLevelConfig) === '中高年級'
    ? '*不含學習單闖關約60分鐘' : '*含學習單闖關約60分鐘';
}

function schooltripStart_(time) {
  const value = String(time || '').normalize('NFKC').trim();
  const m = value.match(/^(\d{1,2}):([0-5]\d)\s*[-–—~～至]\s*(\d{1,2}):([0-5]\d)$/);
  if (m && Number(m[1]) < 24 && Number(m[3]) < 24 && Number(m[1])*60+Number(m[2]) < Number(m[3])*60+Number(m[4])) return Number(m[1]) < 12 ? '09:50' : '13:50';
  if (/^(上午|早上)/.test(value)) return '09:50';
  if (/^下午/.test(value)) return '13:50';
  throw new Error('一小時方案預約時段無法辨識，請確認「工作安排」Q欄：' + value);
}

function generateSchooltripSchedule_(info, staff, ageLevelConfig) {
  const upper = normalizeSchooltripAge_(ageLevelConfig) === '中高年級';
  const cleanNames = names => [...new Set((names || []).filter(n => n && n !== '未定（無）'))].join('、') || '未定';
  const facilitator = cleanNames(staff.facilitators);
  const guide = cleanNames(staff.guides);
  const rows = [
    [10, '1樓檔案教室集合、影片欣賞', facilitator, '1樓檔案教室'],
    [30, upper ? '展廳介紹（檔案大廳、常設展廳、檔案FUN體驗）' : '展廳介紹（檔案大廳、檔案FUN體驗、阿凱將小屋）', guide, '2樓展廳']
  ];
  if (upper) rows.push([30, '元宇宙沉浸式體驗、發放學習單', '展服人員 /' + facilitator, '2樓展廳']);
  rows.push([upper ? 20 : 10, '學習單闖關', facilitator, '2樓展廳']);
  rows.push([10, '回檔案教室完成學習單、合影', facilitator, '1樓檔案教室']);
  let time = schooltripStart_(info.time);
  return rows.map(r => {
    const item = {startTime: time, duration:r[0], content:r[1], staff:r[2], location:r[3]};
    time = addMinutesToTime(time, r[0]);
    return item;
  });
}

function sendSchooltripAcceptance_(sourceRow, isTestMode) {
  const test = isTestMode === true;
  const recipient = test ? SCHOOLTRIP_CONTACT_.test : String(sourceRow[24] || '').trim();
  if (!recipient) throw new Error('找不到申請人電子郵件');
  const subject = (test ? '（測試信，請勿理會）' : '') + '檔案素養教育 開箱檔案館–（1小時方案） 系統已受理（待審核，尚未完成報名），請靜候承辦人通知說明';
  const body = `您好！您的「開箱檔案館–到館學習（1小時方案）」申請案已受理。案件仍在處理中，本局將依申請提出順序及各時段受理情形，安排並告知申請結果，感謝您的耐心等候。

承辦人　鄧念敦敬上 E-mail：930987@archives.gov.tw、nddeng@ms2.archives.gov.tw

國家發展委員會檔案管理局
研究助理 鄧念敦
TEL：(02)8995-5324
https://www.archives.gov.tw
244013 新北市林口區檔案館路1號`;
  GmailApp.sendEmail(recipient, subject, body, schooltripMailOptions_());
  return test ? '✅ [測試模式] 受理通知已寄送給：' + recipient : '✅ 受理通知已寄送給：' + recipient;
}

function schooltripMailOptions_() {
  const options = {replyTo: SCHOOLTRIP_CONTACT_.primary};
  // 僅在部署帳號確實有核准別名時使用該 From，不假冒寄件者。
  try {
    const aliases = GmailApp.getAliases();
    const from = [SCHOOLTRIP_CONTACT_.primary, SCHOOLTRIP_CONTACT_.secondary].find(a => aliases.includes(a));
    if (from) { options.from = from; options.name = '國家發展委員會檔案管理局-鄧念敦'; }
  } catch (e) { console.warn('一小時方案郵件別名無法讀取：' + e.message); }
  return options;
}

function sendSchooltripWorkEmail_(orderId, isTestMode, visitDateStr, visitTimeVal, schBlob) {
  const test = isTestMode === true;
  const recipient = test ? SCHOOLTRIP_CONTACT_.test : SCHOOLTRIP_CONTACT_.primary;
  const subject = (test ? '（測試信，請勿理會）' : '') + `檔案素養教育－到館學習（1小時方案）：參訪程序提醒（${visitDateStr}，${visitTimeVal}）`;
  let body = (test ? '【這是測試信】\n\n' : '') + '大家好，工作排程請參附件，如有問題，請詢問念敦 #5324。活動已同步登錄至行事曆，如尚未訂閱，請點選：https://reurl.cc/WO73VZ';
  const options = schooltripMailOptions_();
  options.attachments = [schBlob]; // 只附程序表，不產生或寄送工作配置單
  if (!test) {
    body += '\n\n(本郵件副本已自動發送給相關工作人員)';
    const staff = getWorkArrangementData(orderId);
    if (!staff) throw new Error('無法讀取工作人員配置');
    const names = new Set(staff.slice(3, 9).filter(n => n && n !== '未定（無）'));
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.emailSheetName);
    if (!sheet) throw new Error('找不到電子郵件寄送清單');
    const last = sheet.getLastRow();
    const matched = last >= 2 ? sheet.getRange(2, 1, last - 1, 2).getValues().filter(r => r[0] && names.has(r[1])).map(r => String(r[0]).trim()) : [];
    const cc = [...new Set([SCHOOLTRIP_CONTACT_.secondary, ...SCHOOLTRIP_CONTACT_.supervisors, ...matched])].filter(a => a && a.toLowerCase() !== recipient.toLowerCase());
    if (cc.length) options.cc = cc.join(',');
  }
  GmailApp.sendEmail(recipient, subject, body, options);
  return test ? '✅ [測試模式] 參訪程序表 PDF 已寄出！\n只寄送給：' + recipient : '✅ 參訪程序表 PDF 已寄出，副本已發送給相關工作人員。';
}

function exportAndSendSchooltripPDF_(orderId, sourceRow, isTestMode, expectedAge) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let blob, visitDateStr, visitTimeVal;
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const data = getScheduleEditorDataAPI(orderId);
    if (!data.success) throw new Error(data.error || '無法讀取程序表');
    if (expectedAge !== undefined && normalizeSchooltripAge_(expectedAge) !== normalizeSchooltripAge_(data.info.ageLevelConfig)) throw new Error('年齡層已變更，請重新載入案件後再寄送。');
    if (schooltripNeedsReview_(data.info.scheduleAgeState)) throw new Error('既有程序表與年齡層配置不一致或尚未確認，請先開啟行程編輯器，還原預設值或確認並儲存客製化行程，再寄送工作通知。');
    if (!Array.isArray(data.schedule) || !data.schedule.length) throw new Error('程序表為空，請先編輯行程');
    const ageConfig = data.info.ageLevelConfig || '低年級';
    visitDateStr = sourceRow[15] instanceof Date ? Utilities.formatDate(sourceRow[15], Session.getScriptTimeZone(), 'yyyy/MM/dd') : String(sourceRow[15] || '');
    visitTimeVal = String(sourceRow[16] || '');
    if (!visitDateStr || !visitTimeVal) throw new Error('預約日期或時段缺漏');
    const first = data.schedule[0], last = data.schedule[data.schedule.length-1];
    const dateText = visitDateStr + ' ' + first.startTime + ' 至 ' + addMinutesToTime(last.startTime, last.duration);
    const info = {
      unit: data.info.unit + (data.info.applicantName ? '／' + data.info.applicantName : ''),
      timeStr: dateText, count: String(data.info.count || '0').includes('人') ? String(data.info.count) : String(data.info.count || '0') + '人',
      plan: '1小時方案／' + schooltripAgeLabel_(ageConfig)
    };
    // 使用專屬暫存頁，與一般到館 PDF 工作表分離，並以 ScriptLock 避免同時匯出。
    const name = '系統生成一小時程序表';
    const sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
    sheet.getDataRange().breakApart();
    writeToGeneratedSheet(sheet, info, data.schedule);
    sheet.getRange('A1:D1').setValue('開箱檔案館–到館學習\n檔案素養教育 1 小時方案 / 適合國小至高中\n程序表');
    // 避免既有行程的內文已含註腳時重複印出；不改寫 AB 原始資料。
    if (data.info.scheduleNote) {
      const footerRow = 9 + data.schedule.length + 1;
      sheet.getRange(footerRow, 1, 1, 4).merge().setValue(data.info.scheduleNote).setFontSize(12).setWrap(true);
      sheet.setRowHeight(footerRow, 32);
    }
    sheet.getRange('B4:D4').setWrap(true); sheet.setRowHeight(4, 40);
    SpreadsheetApp.flush();
    const token = ScriptApp.getOAuthToken();
    const pdfParams = '&size=A4&portrait=true&scale=2&top_margin=0.5&bottom_margin=0.5&left_margin=0.5&right_margin=0.5&gridlines=false&fitw=true';
    const url = `https://docs.google.com/spreadsheets/d/${spreadsheet.getId()}/export?format=pdf&gid=${sheet.getSheetId()}${pdfParams}&range=A1:D${sheet.getLastRow()+1}`;
    blob = fetchPDFWithRetry(url, token).getBlob().setName(`${orderId}_參訪程序表.pdf`);
  } finally { lock.releaseLock(); }
  return sendSchooltripWorkEmail_(orderId, isTestMode, visitDateStr, visitTimeVal, blob);
}
