const STATION_SEED_ROWS = [
  ['ลำน้ำพะเนียง-01', 'ลำน้ำพะเนียง', 1, 'วังปลาป้อม', 'บ้านโคกเจริญ', 2, 'วังปลาป้อม', 'นาวัง', 17.42065, 101.99304, 290, 290, 289.5, 'น้อยกว่า 289', 22.6, 'ระยะทาง 22.6 ก.ม.'],
  ['ลำน้ำพะเนียง-02', 'ลำน้ำพะเนียง', 2, 'โคกกระทอ', 'บ้านโคกกระทอ', 3, 'นาเหล่า', 'นาวัง', 17.34314, 102.07167, 266, 266, 265.5, 'น้อยกว่า 265', 12.18, 'ระยะทาง 12.18 ก.ม.'],
  ['ลำน้ำพะเนียง-03', 'ลำน้ำพะเนียง', 3, 'วังสามหาบ', 'บ้านวังสามหาบ', 8, 'เทพคีรี', 'นาวัง', 17.3099, 102.10789, 258, 258, 257.5, 'น้อยกว่า 257', 14, 'ระยะทาง 14 ก.ม.'],
  ['ลำน้ำพะเนียง-04', 'ลำน้ำพะเนียง', 4, 'บ้านหนองด่าน', 'บ้านหนองด่าน', 14, 'ด่านช้าง', 'นากลาง', 17.27936, 102.16552, 249, 249, 248.5, 'น้อยกว่า 248', 15.7, 'ระยะทาง 15.7 ก.ม.'],
  ['ลำน้ำพะเนียง-05', 'ลำน้ำพะเนียง', 5, 'บ้านฝั่งแดง', 'บ้านฝั่งแดง', 14, 'ฝั่งแดง', 'นากลาง', 17.2673, 102.22728, 237, 237, 236.5, 'น้อยกว่า 236', 34.8, 'ระยะทาง 34.8 ก.ม.'],
  ['ลำน้ำพะเนียง-06', 'ลำน้ำพะเนียง', 6, 'ประตูระบายน้ำหนองหว้าใหญ่', 'บ้านหนองหว้าใหญ่', 1, 'หนองหว้า', 'เมืองฯ', 17.17981, 102.38617, 216, 216, 215.5, 'น้อยกว่า 215', 10, 'ระยะทาง 10 ก.ม.'],
  ['ลำน้ำพะเนียง-07', 'ลำน้ำพะเนียง', 7, 'วังหมื่น', 'บ้านวังหมื่น', 4, 'หนองบัว', 'เมืองฯ', 17.18317, 102.43244, 210, 210, 209.5, 'น้อยกว่า 209', 18.8, 'ระยะทาง 18.8 ก.ม.'],
  ['ลำน้ำพะเนียง-08', 'ลำน้ำพะเนียง', 8, 'ประตูระบายน้ำปู่หลอด', 'บ้านโนนคูณ', 3, 'บ้านขาม', 'เมืองฯ', 17.11487, 102.45435, 203, 203, 202.5, 'น้อยกว่า 202.5', 8.07, 'ระยะ 8.07 ก.ม.'],
  ['ลำน้ำพะเนียง-09', 'ลำน้ำพะเนียง', 9, 'บ้านข้องโป้', 'บ้านข้องโป้', 7, 'บ้านขาม', 'เมืองฯ', 17.08217, 102.45068, 201, 201, 200.5, 'น้อยกว่า 200', 20.7, 'ระยะทาง 20.7 ก.ม.'],
  ['ลำน้ำพะเนียง-10', 'ลำน้ำพะเนียง', 10, 'ประตูระบายน้ำหัวนา', 'บ้านดอนหัน', 10, 'หัวนา', 'เมืองฯ', 17.00067, 102.424, 191, 191, 190.5, 'น้อยกว่า 190', '', ''],
  ['ลำน้ำโมง-01', 'ลำน้ำโมง', 1, 'คลองบุญทัน', 'บ้านบุญทัน', 1, 'บุญทัน', 'สุวรรณคูหา', 17.54512, 102.16832, 231, 231, 230.5, 'น้อยกว่า 230', 6, 'ระยะทาง 6 ก.ม.'],
  ['ลำน้ำโมง-02', 'ลำน้ำโมง', 2, 'บ้านโคก', 'บ้านโคก', 1, 'บ้านโคก', 'สุวรรณคูหา', 17.54952, 102.20425, 218, 218, 217.5, 'น้อยกว่า 217', 13.6, 'ระยะทาง 13.6 ก.ม.'],
];

function setupWaterDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const stationSheet = ensureSheet_(ss, APP_CONFIG.sheetNames.stations, APP_CONFIG.stationHeaders);
  const logSheet = ensureSheet_(ss, APP_CONFIG.sheetNames.logs, APP_CONFIG.logHeaders);
  const eventSheet = ensureSheet_(ss, APP_CONFIG.sheetNames.events, APP_CONFIG.eventHeaders);

  if (stationSheet.getLastRow() === 1) {
    stationSheet.getRange(2, 1, STATION_SEED_ROWS.length, STATION_SEED_ROWS[0].length).setValues(STATION_SEED_ROWS);
  }

  formatMasterSheet_(stationSheet);
  formatLogSheet_(logSheet);
  formatEventSheet_(eventSheet);

  SpreadsheetApp.getUi().alert(
    'ตั้งค่าเรียบร้อย',
    'สร้างชีต station_master, water_logs และ rain_events ให้แล้ว พร้อมข้อมูลสถานีวัดระดับน้ำ 12 จุดของจังหวัดหนองบัวลำภู',
    SpreadsheetApp.getUi().ButtonSet.OK,
  );
}

function loadDemoWaterLogs() {
  const logSheet = getSheetOrThrow_(APP_CONFIG.sheetNames.logs);
  const eventSheet = getSheetOrThrow_(APP_CONFIG.sheetNames.events);
  const existingRows = Math.max(0, logSheet.getLastRow() - 1);

  if (existingRows > 0) {
    SpreadsheetApp.getUi().alert(
      'มีข้อมูลอยู่แล้ว',
      'ชีต water_logs มีข้อมูลบันทึกอยู่แล้ว จึงไม่เติมข้อมูลตัวอย่างซ้ำ',
      SpreadsheetApp.getUi().ButtonSet.OK,
    );
    return;
  }

  const now = new Date();
  const today = formatDate_(now);
  const yesterday = formatDate_(new Date(now.getTime() - 24 * 60 * 60 * 1000));
  const eventId = generateId_('EVT');

  const eventRows = [[
    eventId,
    'ฝนตกหนักต่อเนื่องต้นฤดู',
    yesterday,
    today,
    'เฝ้าระวังสูง',
    'นาวัง, นากลาง, เมืองฯ',
    92,
    'ใช้สำหรับทดลองหน้าจอกรณีเกิดฝนตกหนักหลายพื้นที่ในวันเดียว',
    'Codex Demo',
    formatDateTime_(now),
  ]];

  const logRows = [
    buildDemoLogRow_(today, '07:30', 'ลำน้ำพะเนียง-01', 289.8, 74, 'เพิ่มขึ้น', eventId, 'บ้านโคกเจริญ ม.2', 'น้ำเริ่มล้นตลิ่งบางจุด', 'เจ้าหน้าที่อำเภอนาวัง', 'ศูนย์ ปภ.', '', 'ติดตามทุก 2 ชั่วโมง'),
    buildDemoLogRow_(today, '07:45', 'ลำน้ำพะเนียง-04', 248.7, 65, 'เพิ่มขึ้น', eventId, 'บ้านหนองด่าน', 'เริ่มเตือนพื้นที่เกษตรริมน้ำ', 'เจ้าหน้าที่อำเภอนากลาง', 'ศูนย์ ปภ.', '', ''),
    buildDemoLogRow_(today, '08:00', 'ลำน้ำพะเนียง-07', 209.3, 48, 'ทรงตัว', '', '', 'ระดับน้ำยังต่ำกว่าจุดเตือน', 'เทศบาลเมือง', 'สำนักชลประทาน', '', ''),
    buildDemoLogRow_(today, '08:10', 'ลำน้ำโมง-01', 230.6, 82, 'เพิ่มขึ้น', eventId, 'บ้านบุญทัน', 'อยู่ในระดับเตือนและมีฝนสะสมสูง', 'อำเภอสุวรรณคูหา', 'ศูนย์ ปภ.', '', ''),
    buildDemoLogRow_(yesterday, '18:10', 'ลำน้ำพะเนียง-01', 289.2, 58, 'เพิ่มขึ้น', eventId, 'บ้านโคกเจริญ ม.2', 'เริ่มเฝ้าระวัง', 'เจ้าหน้าที่อำเภอนาวัง', 'ศูนย์ ปภ.', '', ''),
    buildDemoLogRow_(yesterday, '18:20', 'ลำน้ำพะเนียง-04', 248.1, 52, 'เพิ่มขึ้น', eventId, 'บ้านหนองด่าน', 'น้ำใกล้ระดับเตือน', 'เจ้าหน้าที่อำเภอนากลาง', 'ศูนย์ ปภ.', '', ''),
    buildDemoLogRow_(yesterday, '18:25', 'ลำน้ำโมง-02', 217.4, 41, 'เพิ่มขึ้น', eventId, 'บ้านโคก', 'ติดตามจุดต่ำริมลำน้ำโมง', 'อำเภอสุวรรณคูหา', 'ศูนย์ ปภ.', '', ''),
  ];

  eventSheet.getRange(eventSheet.getLastRow() + 1, 1, eventRows.length, eventRows[0].length).setValues(eventRows);
  logSheet.getRange(logSheet.getLastRow() + 1, 1, logRows.length, logRows[0].length).setValues(logRows);

  SpreadsheetApp.getUi().alert(
    'เติมข้อมูลตัวอย่างแล้ว',
    'เพิ่มเหตุการณ์ฝนตกหนัก 1 เหตุการณ์ และข้อมูลระดับน้ำตัวอย่าง 7 รายการ เพื่อใช้ทดลองแดชบอร์ด',
    SpreadsheetApp.getUi().ButtonSet.OK,
  );
}

function buildDemoLogRow_(
  observationDate,
  observationTime,
  stationId,
  waterLevel,
  rainfall24h,
  waterTrend,
  eventId,
  affectedArea,
  impactSummary,
  reporterName,
  reporterUnit,
  photoUrl,
  note,
) {
  const station = getStationById_(stationId);
  const status = evaluateAlert_(Number(waterLevel), station);
  return [
    generateId_('LOG'),
    formatDateTime_(new Date()),
    observationDate,
    observationTime,
    `${observationDate} ${observationTime}`,
    station.station_id,
    station.station_name,
    station.river_name,
    station.district,
    station.subdistrict,
    Number(waterLevel),
    Number(rainfall24h),
    waterTrend,
    status.code,
    status.diffToRed,
    status.diffToYellow,
    eventId || '',
    eventId ? 'ฝนตกหนักต่อเนื่องต้นฤดู' : '',
    affectedArea || '',
    impactSummary || '',
    reporterName || '',
    reporterUnit || '',
    photoUrl || '',
    note || '',
  ];
}

function ensureSheet_(ss, sheetName, headers) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    const existingHeaders = sheet.getRange(1, 1, 1, headers.length).getDisplayValues()[0];
    const sameHeaders = headers.every((header, index) => existingHeaders[index] === header);
    if (!sameHeaders) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
  }

  return sheet;
}

function formatMasterSheet_(sheet) {
  styleHeader_(sheet, APP_CONFIG.stationHeaders.length, '#0f766e');
  sheet.setFrozenRows(1);
  const widths = [130, 120, 80, 220, 180, 60, 120, 110, 100, 100, 120, 120, 120, 140, 100, 160];
  widths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
}

function formatLogSheet_(sheet) {
  styleHeader_(sheet, APP_CONFIG.logHeaders.length, '#14532d');
  sheet.setFrozenRows(1);
  const widths = [110, 130, 110, 90, 150, 130, 220, 120, 100, 120, 120, 120, 100, 100, 120, 140, 110, 180, 180, 240, 150, 140, 180, 200];
  widths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
}

function formatEventSheet_(sheet) {
  styleHeader_(sheet, APP_CONFIG.eventHeaders.length, '#9a3412');
  sheet.setFrozenRows(1);
  const widths = [110, 220, 100, 100, 120, 160, 120, 260, 140, 130];
  widths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
}

function styleHeader_(sheet, totalColumns, hexColor) {
  sheet
    .getRange(1, 1, 1, totalColumns)
    .setBackground(hexColor)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setWrap(true);
}
