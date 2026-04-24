const APP_CONFIG = {
  title: 'แดชบอร์ดสถานการณ์น้ำจังหวัดหนองบัวลำภู',
  provinceName: 'จังหวัดหนองบัวลำภู',
  sheetNames: {
    stations: 'station_master',
    logs: 'water_logs',
    events: 'rain_events',
  },
  stationHeaders: [
    'station_id',
    'river_name',
    'station_no',
    'station_name',
    'village',
    'moo',
    'subdistrict',
    'district',
    'latitude',
    'longitude',
    'elevation_msl_m',
    'red_level_msl_m',
    'yellow_level_msl_m',
    'green_rule',
    'distance_km',
    'distance_note',
  ],
  logHeaders: [
    'log_id',
    'recorded_at',
    'observation_date',
    'observation_time',
    'observation_datetime',
    'station_id',
    'station_name',
    'river_name',
    'district',
    'subdistrict',
    'water_level_msl_m',
    'rainfall_24h_mm',
    'water_trend',
    'alert_status',
    'difference_to_red_m',
    'difference_to_yellow_m',
    'event_id',
    'event_name',
    'affected_area',
    'impact_summary',
    'reporter_name',
    'reporter_unit',
    'photo_url',
    'note',
  ],
  eventHeaders: [
    'event_id',
    'event_name',
    'start_date',
    'end_date',
    'severity_level',
    'district_scope',
    'rainfall_total_mm',
    'summary',
    'created_by',
    'created_at',
  ],
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle(APP_CONFIG.title)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('แดชบอร์ดน้ำ')
    .addItem('1) ตั้งค่าโครงสร้างข้อมูล', 'setupWaterDashboard')
    .addItem('2) เติมข้อมูลตัวอย่าง', 'loadDemoWaterLogs')
    .addSeparator()
    .addItem('เปิดแดชบอร์ดใน Sidebar', 'showDashboardSidebar')
    .addToUi();
}

function showDashboardSidebar() {
  const html = HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle(APP_CONFIG.title);
  SpreadsheetApp.getUi().showSidebar(html);
}
