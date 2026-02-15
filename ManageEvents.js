// File: ManageEvents.js
// Purpose: Manages calendar events (create/update/delete) based on spreadsheet data.
// Author: Toni Tassani

function manageEvents() {
  var sheet = SpreadsheetApp.getActive().getSheetByName(AppConfig.tabNameEvents);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Sheet not found: ' + AppConfig.tabNameEvents);
    return;
  }

  var calendarId = sheet.getRange('K1').getValue();
  if (!calendarId) {
    SpreadsheetApp.getUi().alert('Cell K1 must contain the Calendar ID.');
    return;
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    console.log('No rows to process.');
    return;
  }

  var values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  var errors = [];
  var totalRows = values.length;

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var rowIndex = i + 2;

    var dateValue = row[0];
    if (!dateValue) {
      break;
    }

    var startValue = row[1];
    var endValue = row[2];
    var title = row[3];
    var description = row[4];
    var actionRaw = row[5];
    var eventId = row[6];
    var existingHash = row[7];

    var timezone = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    var formattedDate = Utilities.formatDate(dateValue, timezone, 'yyyy-MM-dd');
    var safeTitle = title ? String(title) : '(no title)';
    var status = 'Row ' + rowIndex + ' of ' + (totalRows + 1) + ' | ' + formattedDate + ' | ' + safeTitle;
    sheet.getRange('K10').setValue(status);

    if (i === 0 || i % 10 === 0) {
      SpreadsheetApp.getActive().toast('Processing row ' + rowIndex + ' of ' + (totalRows + 1), 'Manage Events');
    }

    SpreadsheetApp.flush();

    var action = _normalizeAction(actionRaw);
    if (!action) {
      errors.push('Row ' + rowIndex + ': Invalid Action value.');
      continue;
    }

    if (!(dateValue instanceof Date)) {
      errors.push('Row ' + rowIndex + ': Date is not valid.');
      continue;
    }

    var startTimeParts = _parseTime(startValue);
    var endTimeParts = _parseTime(endValue);
    if (!startTimeParts || !endTimeParts) {
      errors.push('Row ' + rowIndex + ': Start Time or End Time is not valid.');
      continue;
    }

    var startDateTime = _combineDateAndTime(dateValue, startTimeParts);
    var endDateTime = _combineDateAndTime(dateValue, endTimeParts);
    var newHash = _computeEventHash(startDateTime, endDateTime, title, description, timezone);

    if (!eventId && (action === 'UPDATE' || action === 'DELETE')) {
      errors.push('Row ' + rowIndex + ': Action ' + action + ' requires an Id.');
      continue;
    }

    if (eventId && (action === 'NEW' || action === 'INSERT')) {
      errors.push('Row ' + rowIndex + ': Action ' + action + ' requires an empty Id.');
      continue;
    }

    try {
      if ((action === 'UPSERT' || action === 'NEW' || action === 'INSERT') && !eventId) {
        var created = _createEvent(calendarId, title, description, startDateTime, endDateTime);
        sheet.getRange(rowIndex, 7).setValue(created.id);
        sheet.getRange(rowIndex, 8).setValue(newHash);
        continue;
      }

      if ((action === 'UPSERT' || action === 'UPDATE') && eventId) {
        if (existingHash && existingHash === newHash) {
          continue;
        }
        var updated = _updateEvent(calendarId, eventId, title, description, startDateTime, endDateTime, action === 'UPSERT');
        if (updated && updated.id && updated.id !== eventId) {
          sheet.getRange(rowIndex, 7).setValue(updated.id);
        }
        sheet.getRange(rowIndex, 8).setValue(newHash);
        continue;
      }

      if (action === 'DELETE' && eventId) {
        _deleteEvent(calendarId, eventId);
        continue;
      }
    } catch (err) {
      errors.push('Row ' + rowIndex + ': ' + err.message);
    }
  }

  SpreadsheetApp.getActive().toast('Manage Events complete.', 'Manage Events');
  sheet.getRange('K10').setValue('Manage Events complete.');
  if (errors.length > 0) {
    SpreadsheetApp.getUi().alert(errors.join('\n'));
  }
}

function _createEvent(calendarId, title, description, startDateTime, endDateTime) {
  var eventResource = {
    summary: title || '',
    description: description || '',
    start: { dateTime: startDateTime.toISOString() },
    end: { dateTime: endDateTime.toISOString() }
  };

  return Calendar.Events.insert(eventResource, calendarId);
}

function _updateEvent(calendarId, eventId, title, description, startDateTime, endDateTime, allowCreateOnMissing) {
  var apiEventId = _normalizeApiEventId(eventId);
  var existing;

  try {
    existing = Calendar.Events.get(calendarId, apiEventId);
  } catch (err) {
    if (allowCreateOnMissing) {
      return _createEvent(calendarId, title, description, startDateTime, endDateTime);
    }
    throw err;
  }

  var changes = {};
  var existingSummary = existing.summary || '';
  var existingDescription = existing.description || '';

  var existingStart = existing.start && (existing.start.dateTime || existing.start.date);
  var existingEnd = existing.end && (existing.end.dateTime || existing.end.date);

  if (title !== undefined && title !== existingSummary) {
    changes.summary = title || '';
  }

  if (description !== undefined && description !== existingDescription) {
    changes.description = description || '';
  }

  if (existingStart) {
    var existingStartDate = new Date(existingStart);
    if (existingStartDate.getTime() !== startDateTime.getTime()) {
      changes.start = { dateTime: startDateTime.toISOString() };
    }
  } else {
    changes.start = { dateTime: startDateTime.toISOString() };
  }

  if (existingEnd) {
    var existingEndDate = new Date(existingEnd);
    if (existingEndDate.getTime() !== endDateTime.getTime()) {
      changes.end = { dateTime: endDateTime.toISOString() };
    }
  } else {
    changes.end = { dateTime: endDateTime.toISOString() };
  }

  if (Object.keys(changes).length === 0) {
    return existing;
  }

  return Calendar.Events.patch(changes, calendarId, apiEventId);
}

function _deleteEvent(calendarId, eventId) {
  var apiEventId = _normalizeApiEventId(eventId);
  Calendar.Events.remove(calendarId, apiEventId);
}

function _normalizeAction(value) {
  if (!value) return null;
  var action = String(value).trim().toUpperCase();
  if (action === 'UPSERT' || action === 'NEW' || action === 'INSERT' || action === 'UPDATE' || action === 'DELETE') {
    return action;
  }
  return null;
}

function _parseTime(value) {
  if (value instanceof Date) {
    return { hours: value.getHours(), minutes: value.getMinutes() };
  }

  if (typeof value === 'string') {
    var trimmed = value.trim();
    if (!trimmed) return null;
    var timeArray = trimmed.split(':');
    if (timeArray.length < 2) return null;
    var hours = parseInt(timeArray[0], 10);
    var minutes = parseInt(timeArray[1], 10);
    if (isNaN(hours) || isNaN(minutes)) return null;
    return { hours: hours, minutes: minutes };
  }

  return null;
}

function _combineDateAndTime(dateValue, timeParts) {
  var result = new Date(dateValue);
  result.setHours(timeParts.hours, timeParts.minutes, 0, 0);
  return result;
}

function _normalizeApiEventId(eventId) {
  if (!eventId) return eventId;
  var value = String(eventId).trim();
  if (!value) return value;
  var atIndex = value.indexOf('@');
  if (atIndex === -1) return value;
  return value.slice(0, atIndex);
}

function _computeEventHash(startDateTime, endDateTime, title, description, timezone) {
  var datePart = Utilities.formatDate(startDateTime, timezone, 'yyyy-MM-dd');
  var startPart = Utilities.formatDate(startDateTime, timezone, 'HH:mm');
  var endPart = Utilities.formatDate(endDateTime, timezone, 'HH:mm');
  var titlePart = title ? String(title) : '';
  var descriptionPart = description ? String(description) : '';
  var payload = [datePart, startPart, endPart, titlePart, descriptionPart].join('|');
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, payload);
  var output = [];
  for (var i = 0; i < raw.length; i++) {
    var value = raw[i];
    if (value < 0) {
      value = 256 + value;
    }
    var hex = value.toString(16);
    if (hex.length === 1) hex = '0' + hex;
    output.push(hex);
  }
  return output.join('');
}
