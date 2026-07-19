var EVENTS_SHEET_NAME = 'Events';
var SETTINGS_SHEET_NAME = 'Settings';
var DEFAULT_SETTINGS = {
  babyName: 'Tucker',
  bottleUnit: 'oz'
};

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index.html')
    .setTitle('Tucker · Daily Care')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function getSpreadsheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (err) {
      // stored id is no longer valid; fall through and create a new one
    }
  }
  var ss = SpreadsheetApp.create('Tucker Care Log');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

function getEventsSheet_() {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(EVENTS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(EVENTS_SHEET_NAME);
    sheet.appendRow(['Timestamp', 'Type', 'Amount', 'Unit', 'Notes']);
    sheet.setFrozenRows(1);
    cleanUpDefaultSheet_(ss);
  }
  return sheet;
}

function getSettingsSheet_() {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(SETTINGS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SETTINGS_SHEET_NAME);
    sheet.appendRow(['Key', 'Value']);
    sheet.appendRow(['babyName', DEFAULT_SETTINGS.babyName]);
    sheet.appendRow(['bottleUnit', DEFAULT_SETTINGS.bottleUnit]);
    cleanUpDefaultSheet_(ss);
  }
  return sheet;
}

function cleanUpDefaultSheet_(ss) {
  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }
}

function getSettings_() {
  var sheet = getSettingsSheet_();
  var values = sheet.getDataRange().getValues();
  var settings = {
    babyName: DEFAULT_SETTINGS.babyName,
    bottleUnit: DEFAULT_SETTINGS.bottleUnit
  };
  for (var i = 1; i < values.length; i++) {
    var key = values[i][0];
    var value = values[i][1];
    if (key) {
      settings[key] = value;
    }
  }
  return settings;
}

function readAllEvents_() {
  var sheet = getEventsSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }
  var values = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  var events = [];
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (!row[0]) {
      continue;
    }
    events.push({
      timestamp: new Date(row[0]),
      type: row[1],
      amount: row[2] === '' ? '' : row[2],
      unit: row[3] || '',
      notes: row[4] || ''
    });
  }
  return events;
}

function isSameDay_(a, b, timeZone) {
  return (
    Utilities.formatDate(a, timeZone, 'yyyy-MM-dd') ===
    Utilities.formatDate(b, timeZone, 'yyyy-MM-dd')
  );
}

function formatEventForClient_(event, timeZone) {
  return {
    timestamp: event.timestamp.toISOString(),
    displayTime: Utilities.formatDate(event.timestamp, timeZone, 'h:mm a'),
    displayDate: Utilities.formatDate(event.timestamp, timeZone, 'MMM d'),
    type: event.type,
    amount: event.amount === '' ? '' : event.amount,
    unit: event.unit,
    notes: event.notes
  };
}

function formatRelativeTime_(date, now) {
  var minutes = Math.max(0, Math.round((now.getTime() - date.getTime()) / 60000));
  if (minutes < 1) {
    return 'just now';
  }
  if (minutes < 60) {
    return minutes + (minutes === 1 ? ' min ago' : ' mins ago');
  }
  var hours = Math.floor(minutes / 60);
  return hours + (hours === 1 ? ' hour ago' : ' hours ago');
}

function diaperLabel_(type) {
  return type.replace(' Diaper', '');
}

function buildSummaryAndRecent_(events, timeZone) {
  var now = new Date();
  var sorted = events.slice().sort(function(a, b) {
    return a.timestamp.getTime() - b.timestamp.getTime();
  });

  var summary = {
    wet: 0,
    dirty: 0,
    mixed: 0,
    diaperTotal: 0,
    bottles: 0,
    ounces: 0,
    sleepMinutes: 0,
    sleeping: false,
    sleepStartedAt: '',
    lastBottleAt: '',
    lastBottleText: 'No bottle logged yet',
    lastDiaperText: ''
  };

  for (var i = 0; i < sorted.length; i++) {
    var event = sorted[i];
    var isToday = isSameDay_(event.timestamp, now, timeZone);

    if (event.type === 'Bottle') {
      if (isToday) {
        summary.bottles += 1;
        summary.ounces = Math.round((summary.ounces + Number(event.amount || 0)) * 100) / 100;
      }
      summary.lastBottleAt = event.timestamp;
      summary.lastBottleText = Number(event.amount || 0) + ' ' + event.unit + ' · ' + formatRelativeTime_(event.timestamp, now);
    }
    if (event.type === 'Wet Diaper' || event.type === 'Dirty Diaper' || event.type === 'Mixed Diaper') {
      if (isToday) {
        if (event.type === 'Wet Diaper') summary.wet += 1;
        if (event.type === 'Dirty Diaper') summary.dirty += 1;
        if (event.type === 'Mixed Diaper') summary.mixed += 1;
        summary.diaperTotal += 1;
      }
      summary.lastDiaperText = diaperLabel_(event.type) + ' · ' + formatRelativeTime_(event.timestamp, now);
    }
    if (event.type === 'Sleep Start') {
      summary.sleeping = true;
      summary.sleepStartedAt = event.timestamp;
    }
    if (event.type === 'Wake Up') {
      if (summary.sleepStartedAt) {
        var elapsed = Math.max(0, Math.round((event.timestamp.getTime() - summary.sleepStartedAt.getTime()) / 60000));
        if (isToday) {
          summary.sleepMinutes += elapsed;
        }
      }
      summary.sleeping = false;
      summary.sleepStartedAt = '';
    }
  }

  summary.lastBottleAt = summary.lastBottleAt ? summary.lastBottleAt.toISOString() : '';
  summary.sleepStartedAt = summary.sleepStartedAt ? summary.sleepStartedAt.toISOString() : '';

  var recent = events
    .filter(function(event) {
      return isSameDay_(event.timestamp, now, timeZone);
    })
    .sort(function(a, b) {
      return b.timestamp.getTime() - a.timestamp.getTime();
    })
    .slice(0, 30)
    .map(function(event) {
      return formatEventForClient_(event, timeZone);
    });

  return { summary: summary, recent: recent };
}

function getAppData() {
  var timeZone = getSpreadsheet_().getSpreadsheetTimeZone();
  var events = readAllEvents_();
  var summaryAndRecent = buildSummaryAndRecent_(events, timeZone);
  return {
    settings: getSettings_(),
    summary: summaryAndRecent.summary,
    recent: summaryAndRecent.recent
  };
}

function logEvent(payload) {
  if (!payload || !payload.type) {
    throw new Error('An event type is required.');
  }
  var sheet = getEventsSheet_();
  var timestamp = new Date();
  sheet.appendRow([
    timestamp,
    payload.type,
    payload.amount === '' || payload.amount === undefined || payload.amount === null ? '' : Number(payload.amount),
    payload.unit || '',
    payload.notes || ''
  ]);
  var timeZone = getSpreadsheet_().getSpreadsheetTimeZone();
  return {
    event: formatEventForClient_({
      timestamp: timestamp,
      type: payload.type,
      amount: payload.amount === '' || payload.amount === undefined || payload.amount === null ? '' : Number(payload.amount),
      unit: payload.unit || '',
      notes: payload.notes || ''
    }, timeZone)
  };
}

function undoLastEvent() {
  var sheet = getEventsSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.deleteRow(lastRow);
  }
  var timeZone = getSpreadsheet_().getSpreadsheetTimeZone();
  var events = readAllEvents_();
  return buildSummaryAndRecent_(events, timeZone);
}
