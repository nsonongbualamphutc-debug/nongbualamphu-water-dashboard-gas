function getAppBootstrap(filters) {
  const safeFilters = sanitizeFilters_(filters || {});
  return {
    appTitle: APP_CONFIG.title,
    provinceName: APP_CONFIG.provinceName,
    filterOptions: buildFilterOptions_(),
    dashboard: buildDashboardPayload_(safeFilters),
  };
}

function getDashboardData(filters) {
  return buildDashboardPayload_(sanitizeFilters_(filters || {}));
}

function saveRainEvent(payload) {
  const eventName = String(payload.eventName || '').trim();
  const startDate = String(payload.startDate || '').trim();

  if (!eventName) {
    throw new Error('กรุณาระบุชื่อเหตุการณ์ฝนตกหนัก');
  }
  if (!startDate) {
    throw new Error('กรุณาระบุวันที่เริ่มเหตุการณ์');
  }

  const severityLevel = String(payload.severityLevel || 'เฝ้าระวัง').trim();
  const districtScope = String(payload.districtScope || '').trim();
  const rainfallTotal = coerceNumber_(payload.rainfallTotalMm);
  const summary = String(payload.summary || '').trim();
  const createdBy = String(payload.createdBy || '').trim();
  const endDate = String(payload.endDate || '').trim();

  const eventId = generateId_('EVT');
  const eventSheet = getSheetOrThrow_(APP_CONFIG.sheetNames.events);
  const row = [
    eventId,
    eventName,
    startDate,
    endDate,
    severityLevel,
    districtScope,
    rainfallTotal,
    summary,
    createdBy,
    formatDateTime_(new Date()),
  ];

  eventSheet.appendRow(row);

  return {
    ok: true,
    eventId: eventId,
    eventName: eventName,
    message: 'บันทึกเหตุการณ์ฝนตกหนักเรียบร้อย',
  };
}

function saveWaterLog(payload) {
  const stationId = String(payload.stationId || '').trim();
  const observationDate = String(payload.observationDate || '').trim();
  const observationTime = String(payload.observationTime || '').trim() || '00:00';
  const waterLevel = coerceNumber_(payload.waterLevelMslM);

  if (!stationId) {
    throw new Error('กรุณาเลือกสถานี');
  }
  if (!observationDate) {
    throw new Error('กรุณาระบุวันที่สังเกตการณ์');
  }
  if (waterLevel === '' || waterLevel === null || waterLevel === undefined) {
    throw new Error('กรุณาระบุระดับน้ำ');
  }

  const station = getStationById_(stationId);
  const eventId = String(payload.eventId || '').trim();
  const event = eventId ? getEventById_(eventId) : null;
  const rainfall24h = coerceNumber_(payload.rainfall24hMm);
  const waterTrend = String(payload.waterTrend || 'ทรงตัว').trim();
  const affectedArea = String(payload.affectedArea || '').trim();
  const impactSummary = String(payload.impactSummary || '').trim();
  const reporterName = String(payload.reporterName || '').trim();
  const reporterUnit = String(payload.reporterUnit || '').trim();
  const photoUrl = String(payload.photoUrl || '').trim();
  const note = String(payload.note || '').trim();

  const status = evaluateAlert_(Number(waterLevel), station);
  const row = [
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
    rainfall24h,
    waterTrend,
    status.code,
    status.diffToRed,
    status.diffToYellow,
    event ? event.event_id : '',
    event ? event.event_name : '',
    affectedArea,
    impactSummary,
    reporterName,
    reporterUnit,
    photoUrl,
    note,
  ];

  const logSheet = getSheetOrThrow_(APP_CONFIG.sheetNames.logs);
  logSheet.appendRow(row);

  return {
    ok: true,
    stationName: station.station_name,
    alertStatus: status.code,
    alertLabel: status.label,
    message: 'บันทึกข้อมูลระดับน้ำเรียบร้อย',
  };
}

function buildDashboardPayload_(filters) {
  const stations = getStationRows_();
  const logs = getLogRows_();
  const events = getEventRows_();

  const filteredStations = stations.filter(function (station) {
    return matchesStationFilter_(station, filters);
  });
  const stationIds = filteredStations.map(function (station) {
    return station.station_id;
  });

  const selectedLogs = selectLogsForView_(logs, stationIds, filters);
  const selectedLogByStation = {};
  selectedLogs.forEach(function (log) {
    selectedLogByStation[log.station_id] = log;
  });

  const stationStatuses = filteredStations.map(function (station) {
    const log = selectedLogByStation[station.station_id] || null;
    const waterLevel = log ? coerceNumber_(log.water_level_msl_m) : '';
    const rainfall24h = log ? coerceNumber_(log.rainfall_24h_mm) : '';
    const diffToRed = log ? roundNumber_(coerceNumber_(station.red_level_msl_m) - Number(waterLevel), 2) : '';
    const diffToYellow = log ? roundNumber_(coerceNumber_(station.yellow_level_msl_m) - Number(waterLevel), 2) : '';
    const statusCode = log ? String(log.alert_status || evaluateAlert_(Number(waterLevel), station).code) : 'no_data';

    return {
      station_id: station.station_id,
      station_name: station.station_name,
      river_name: station.river_name,
      district: station.district,
      subdistrict: station.subdistrict,
      village: station.village,
      station_no: station.station_no,
      latitude: station.latitude,
      longitude: station.longitude,
      red_level_msl_m: coerceNumber_(station.red_level_msl_m),
      yellow_level_msl_m: coerceNumber_(station.yellow_level_msl_m),
      water_level_msl_m: waterLevel,
      rainfall_24h_mm: rainfall24h,
      water_trend: log ? log.water_trend : '',
      alert_status: statusCode,
      alert_label: getStatusLabel_(statusCode),
      difference_to_red_m: diffToRed,
      difference_to_yellow_m: diffToYellow,
      observation_datetime: log ? log.observation_datetime : '',
      event_name: log ? log.event_name : '',
      impact_summary: log ? log.impact_summary : '',
      reporter_name: log ? log.reporter_name : '',
      note: log ? log.note : '',
      severity_rank: getStatusRank_(statusCode),
    };
  });

  const summary = buildSummary_(stationStatuses, selectedLogs, events, filters);
  const districtSummary = buildDistrictSummary_(stationStatuses);
  const riverSummary = buildRiverSummary_(stationStatuses);
  const history = buildHistorySeries_(filteredStations, logs, filters);
  const recentEvents = buildRecentEvents_(events, logs);
  const tableRows = stationStatuses.slice().sort(compareStationRows_);

  return {
    filters: filters,
    summary: summary,
    charts: {
      statusCounts: {
        labels: ['วิกฤติ', 'แจ้งเตือน', 'ปกติ', 'ยังไม่มีข้อมูล'],
        values: [
          summary.criticalCount,
          summary.warningCount,
          summary.normalCount,
          summary.noDataCount,
        ],
      },
      districtSummary: districtSummary,
      history: history,
    },
    riverSummary: riverSummary,
    recentEvents: recentEvents,
    stations: tableRows,
  };
}

function buildSummary_(stationStatuses, selectedLogs, events, filters) {
  const criticalCount = stationStatuses.filter(function (item) { return item.alert_status === 'critical'; }).length;
  const warningCount = stationStatuses.filter(function (item) { return item.alert_status === 'warning'; }).length;
  const normalCount = stationStatuses.filter(function (item) { return item.alert_status === 'normal'; }).length;
  const noDataCount = stationStatuses.filter(function (item) { return item.alert_status === 'no_data'; }).length;
  const updatedCount = stationStatuses.length - noDataCount;

  const waterLogs = selectedLogs.filter(function (item) {
    return item.station_id;
  });
  const sortedLogs = waterLogs.slice().sort(function (a, b) {
    return String(b.observation_datetime || '').localeCompare(String(a.observation_datetime || ''));
  });
  const latestLog = sortedLogs[0] || null;

  const maxRainfallLog = waterLogs.reduce(function (highest, current) {
    if (!highest) {
      return current;
    }
    return coerceNumber_(current.rainfall_24h_mm) > coerceNumber_(highest.rainfall_24h_mm) ? current : highest;
  }, null);

  const closestCritical = stationStatuses
    .filter(function (item) { return item.alert_status !== 'no_data'; })
    .slice()
    .sort(function (a, b) {
      return Math.abs(Number(a.difference_to_red_m || 9999)) - Math.abs(Number(b.difference_to_red_m || 9999));
    })[0] || null;

  return {
    totalStations: stationStatuses.length,
    updatedStations: updatedCount,
    criticalCount: criticalCount,
    warningCount: warningCount,
    normalCount: normalCount,
    noDataCount: noDataCount,
    lastUpdatedAt: latestLog ? latestLog.observation_datetime : '',
    maxRainfall24h: maxRainfallLog ? coerceNumber_(maxRainfallLog.rainfall_24h_mm) : 0,
    maxRainfallStation: maxRainfallLog ? maxRainfallLog.station_name : '',
    activeEvents: events.length,
    viewModeLabel: getViewModeLabel_(filters.viewMode),
    closestCriticalStation: closestCritical ? closestCritical.station_name : '',
    closestCriticalGap: closestCritical ? closestCritical.difference_to_red_m : '',
  };
}

function buildDistrictSummary_(stationStatuses) {
  const bucket = {};
  stationStatuses.forEach(function (item) {
    if (!bucket[item.district]) {
      bucket[item.district] = {
        district: item.district,
        critical: 0,
        warning: 0,
        normal: 0,
        no_data: 0,
      };
    }
    bucket[item.district][item.alert_status] += 1;
  });

  return Object.keys(bucket)
    .sort()
    .map(function (district) {
      return bucket[district];
    });
}

function buildRiverSummary_(stationStatuses) {
  const bucket = {};
  stationStatuses.forEach(function (item) {
    if (!bucket[item.river_name]) {
      bucket[item.river_name] = {
        river_name: item.river_name,
        total: 0,
        critical: 0,
        warning: 0,
        normal: 0,
        no_data: 0,
      };
    }
    bucket[item.river_name].total += 1;
    bucket[item.river_name][item.alert_status] += 1;
  });

  return Object.keys(bucket)
    .sort()
    .map(function (riverName) {
      return bucket[riverName];
    });
}

function buildHistorySeries_(stations, logs, filters) {
  const anchorDate = filters.viewMode === 'date' && filters.selectedDate
    ? new Date(filters.selectedDate + 'T00:00:00')
    : getLatestObservationDate_(logs);
  const days = [];

  for (let index = 6; index >= 0; index -= 1) {
    const date = new Date(anchorDate.getTime() - index * 24 * 60 * 60 * 1000);
    days.push(formatDate_(date));
  }

  return days.map(function (dateKey) {
    const dayFilters = {
      viewMode: 'date',
      selectedDate: dateKey,
      district: filters.district,
      riverName: filters.riverName,
      eventId: filters.eventId,
    };
    const stationIds = stations
      .filter(function (station) { return matchesStationFilter_(station, dayFilters); })
      .map(function (station) { return station.station_id; });
    const dayLogs = selectLogsForView_(logs, stationIds, dayFilters);
    const counts = { critical: 0, warning: 0, normal: 0, updated: 0 };

    dayLogs.forEach(function (log) {
      const status = String(log.alert_status || 'no_data');
      if (status === 'critical' || status === 'warning' || status === 'normal') {
        counts[status] += 1;
        counts.updated += 1;
      }
    });

    return {
      date: dateKey,
      label: formatDateLabel_(dateKey),
      critical: counts.critical,
      warning: counts.warning,
      normal: counts.normal,
      updated: counts.updated,
    };
  });
}

function buildRecentEvents_(events, logs) {
  return events
    .slice()
    .sort(function (a, b) {
      return String(b.start_date || '').localeCompare(String(a.start_date || ''));
    })
    .slice(0, 5)
    .map(function (event) {
      const linkedLogs = logs.filter(function (log) {
        return log.event_id === event.event_id;
      });
      const stationCount = uniqueValues_(linkedLogs.map(function (log) { return log.station_id; })).length;
      const maxRainfall = linkedLogs.reduce(function (highest, log) {
        return Math.max(highest, Number(coerceNumber_(log.rainfall_24h_mm) || 0));
      }, 0);
      return {
        event_id: event.event_id,
        event_name: event.event_name,
        start_date: event.start_date,
        end_date: event.end_date,
        severity_level: event.severity_level,
        district_scope: event.district_scope,
        rainfall_total_mm: coerceNumber_(event.rainfall_total_mm),
        summary: event.summary,
        linked_station_count: stationCount,
        max_rainfall_24h_mm: maxRainfall,
      };
    });
}

function selectLogsForView_(logs, stationIds, filters) {
  const stationIdLookup = {};
  stationIds.forEach(function (stationId) {
    stationIdLookup[stationId] = true;
  });

  const grouped = {};
  logs.forEach(function (log) {
    if (!stationIdLookup[log.station_id]) {
      return;
    }

    if (filters.eventId !== 'all' && String(log.event_id || '') !== filters.eventId) {
      return;
    }

    if (filters.viewMode === 'date' && filters.selectedDate && String(log.observation_date || '') !== filters.selectedDate) {
      return;
    }

    if (filters.viewMode === 'event') {
      if (filters.eventId === 'all') {
        return;
      }
      if (String(log.event_id || '') !== filters.eventId) {
        return;
      }
    }

    const current = grouped[log.station_id];
    if (!current || String(log.observation_datetime || '') > String(current.observation_datetime || '')) {
      grouped[log.station_id] = log;
    }
  });

  return Object.keys(grouped).map(function (stationId) {
    return grouped[stationId];
  });
}

function buildFilterOptions_() {
  const stations = getStationRows_();
  const events = getEventRows_();

  return {
    districts: uniqueValues_(stations.map(function (item) { return item.district; })).sort(),
    rivers: uniqueValues_(stations.map(function (item) { return item.river_name; })).sort(),
    stations: stations
      .slice()
      .sort(function (a, b) {
        return String(a.station_name).localeCompare(String(b.station_name));
      })
      .map(function (station) {
        return {
          station_id: station.station_id,
          station_name: station.station_name,
          river_name: station.river_name,
          district: station.district,
        };
      }),
    events: events
      .slice()
      .sort(function (a, b) {
        return String(b.start_date || '').localeCompare(String(a.start_date || ''));
      })
      .map(function (event) {
        return {
          event_id: event.event_id,
          event_name: event.event_name,
          start_date: event.start_date,
          end_date: event.end_date,
          severity_level: event.severity_level,
        };
      }),
  };
}

function sanitizeFilters_(filters) {
  return {
    viewMode: ['latest', 'date', 'event'].indexOf(String(filters.viewMode || 'latest')) > -1
      ? String(filters.viewMode || 'latest')
      : 'latest',
    selectedDate: String(filters.selectedDate || formatDate_(new Date())),
    district: String(filters.district || 'all'),
    riverName: String(filters.riverName || 'all'),
    eventId: String(filters.eventId || 'all'),
  };
}

function matchesStationFilter_(station, filters) {
  if (filters.district !== 'all' && station.district !== filters.district) {
    return false;
  }
  if (filters.riverName !== 'all' && station.river_name !== filters.riverName) {
    return false;
  }
  return true;
}

function getStationRows_() {
  return getRowsAsObjects_(APP_CONFIG.sheetNames.stations).map(function (row) {
    row.station_no = coerceNumber_(row.station_no);
    row.latitude = coerceNumber_(row.latitude);
    row.longitude = coerceNumber_(row.longitude);
    row.red_level_msl_m = coerceNumber_(row.red_level_msl_m);
    row.yellow_level_msl_m = coerceNumber_(row.yellow_level_msl_m);
    row.distance_km = coerceNumber_(row.distance_km);
    return row;
  });
}

function getLogRows_() {
  return getRowsAsObjects_(APP_CONFIG.sheetNames.logs).map(function (row) {
    row.water_level_msl_m = coerceNumber_(row.water_level_msl_m);
    row.rainfall_24h_mm = coerceNumber_(row.rainfall_24h_mm);
    row.difference_to_red_m = coerceNumber_(row.difference_to_red_m);
    row.difference_to_yellow_m = coerceNumber_(row.difference_to_yellow_m);
    return row;
  });
}

function getEventRows_() {
  return getRowsAsObjects_(APP_CONFIG.sheetNames.events).map(function (row) {
    row.rainfall_total_mm = coerceNumber_(row.rainfall_total_mm);
    return row;
  });
}

function getRowsAsObjects_(sheetName) {
  const sheet = getSheetOrThrow_(sheetName);
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();

  if (lastRow <= 1 || lastColumn === 0) {
    return [];
  }

  const headers = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0];
  const values = sheet.getRange(2, 1, lastRow - 1, lastColumn).getValues();

  return values
    .filter(function (row) {
      return row.some(function (cell) { return cell !== ''; });
    })
    .map(function (row) {
      const item = {};
      headers.forEach(function (header, index) {
        item[header] = row[index];
      });
      return item;
    });
}

function getSheetOrThrow_(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('ไม่พบชีต ' + sheetName + ' กรุณารันเมนู "ตั้งค่าโครงสร้างข้อมูล" ก่อน');
  }
  return sheet;
}

function getStationById_(stationId) {
  const station = getStationRows_().filter(function (item) {
    return item.station_id === stationId;
  })[0];

  if (!station) {
    throw new Error('ไม่พบสถานี ' + stationId);
  }
  return station;
}

function getEventById_(eventId) {
  const event = getEventRows_().filter(function (item) {
    return item.event_id === eventId;
  })[0];

  if (!event) {
    throw new Error('ไม่พบเหตุการณ์ ' + eventId);
  }
  return event;
}

function evaluateAlert_(waterLevel, station) {
  const redLevel = Number(coerceNumber_(station.red_level_msl_m));
  const yellowLevel = Number(coerceNumber_(station.yellow_level_msl_m));
  const numericWaterLevel = Number(coerceNumber_(waterLevel));

  if (numericWaterLevel >= redLevel) {
    return {
      code: 'critical',
      label: 'วิกฤติ',
      diffToRed: roundNumber_(redLevel - numericWaterLevel, 2),
      diffToYellow: roundNumber_(yellowLevel - numericWaterLevel, 2),
    };
  }

  if (numericWaterLevel >= yellowLevel) {
    return {
      code: 'warning',
      label: 'แจ้งเตือน',
      diffToRed: roundNumber_(redLevel - numericWaterLevel, 2),
      diffToYellow: roundNumber_(yellowLevel - numericWaterLevel, 2),
    };
  }

  return {
    code: 'normal',
    label: 'ปกติ',
    diffToRed: roundNumber_(redLevel - numericWaterLevel, 2),
    diffToYellow: roundNumber_(yellowLevel - numericWaterLevel, 2),
  };
}

function generateId_(prefix) {
  return prefix + '-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss-SSS');
}

function getStatusLabel_(statusCode) {
  const map = {
    critical: 'วิกฤติ',
    warning: 'แจ้งเตือน',
    normal: 'ปกติ',
    no_data: 'ยังไม่มีข้อมูล',
  };
  return map[statusCode] || 'ยังไม่มีข้อมูล';
}

function getStatusRank_(statusCode) {
  const map = {
    critical: 0,
    warning: 1,
    normal: 2,
    no_data: 3,
  };
  return map[statusCode] !== undefined ? map[statusCode] : 4;
}

function compareStationRows_(a, b) {
  if (a.severity_rank !== b.severity_rank) {
    return a.severity_rank - b.severity_rank;
  }

  const aGap = a.difference_to_red_m === '' ? 9999 : Number(a.difference_to_red_m);
  const bGap = b.difference_to_red_m === '' ? 9999 : Number(b.difference_to_red_m);
  if (aGap !== bGap) {
    return aGap - bGap;
  }

  return String(a.station_name).localeCompare(String(b.station_name));
}

function getLatestObservationDate_(logs) {
  const latest = logs
    .slice()
    .sort(function (a, b) {
      return String(b.observation_date || '').localeCompare(String(a.observation_date || ''));
    })[0];

  return latest && latest.observation_date
    ? new Date(String(latest.observation_date) + 'T00:00:00')
    : new Date();
}

function getViewModeLabel_(viewMode) {
  const map = {
    latest: 'ข้อมูลล่าสุดต่อสถานี',
    date: 'สถานการณ์ตามวันที่เลือก',
    event: 'สถานการณ์ตามเหตุการณ์ฝนตกหนัก',
  };
  return map[viewMode] || 'ข้อมูลล่าสุดต่อสถานี';
}

function formatDate_(dateValue) {
  return Utilities.formatDate(new Date(dateValue), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function formatDateTime_(dateValue) {
  return Utilities.formatDate(new Date(dateValue), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
}

function formatDateLabel_(dateText) {
  const dateValue = new Date(dateText + 'T00:00:00');
  return Utilities.formatDate(dateValue, Session.getScriptTimeZone(), 'dd MMM');
}

function roundNumber_(value, digits) {
  const factor = Math.pow(10, digits || 0);
  return Math.round(Number(value) * factor) / factor;
}

function coerceNumber_(value) {
  if (value === '' || value === null || value === undefined) {
    return '';
  }
  const numericValue = Number(value);
  return Number.isFinite(numericValue) ? numericValue : '';
}

function uniqueValues_(values) {
  const bucket = {};
  values.forEach(function (value) {
    const text = String(value || '').trim();
    if (text) {
      bucket[text] = true;
    }
  });
  return Object.keys(bucket);
}
