// File: AddPrivateEvents.js
// Purpose: Adds private events to the Google Calendar based on spreadsheet data.
// Author: Toni Tassani

function addPrivateEvents() {
  var sheet = SpreadsheetApp.getActive().getSheetByName(AppConfig.tabNamePrivateEvents);
  console.log("Adding events to calendar: " + AppConfig.calendarId);
  console.log("Using sheet: " + AppConfig.tabNamePrivateEvents);
  console.log("Sheet URL: " + SpreadsheetApp.getActive().getUrl());
  console.log("Sheet: " + sheet.getName());
  var timeStart = sheet.getRange('C1').getValue(); 
  var daysFromToday = sheet.getRange('E1').getValue(); 
  var colour = sheet.getRange('G1').getValue(); 
  var duration = sheet.getRange('I1').getValue(); 
  var valuesIncludingEmpty = sheet.getRange('A2:A').getValues();
  // Only non empty values
  var values = valuesIncludingEmpty.reduce(function(array, e) {
    if (e[0]) array.push(e[0])
    return array;
  }, []);
  for(i in values) {
    _addEventToCalendar(i, values[i], timeStart, daysFromToday, colour, duration);
  }
}

function _addEventToCalendar(index, title, timeStart, daysFromToday, colour, duration) {
  var timeParts = _parseTimeStart(timeStart);
  if (!timeParts) {
    SpreadsheetApp.getUi().alert('The value in C1 is not a valid time.');
    return;
  }
  var startTime = _addDays(new Date(), daysFromToday);
  startTime.setHours(timeParts.hours, timeParts.minutes, 0);
  startTime.setMinutes(startTime.getMinutes() + index*duration);
  var endTime = new Date(startTime.getTime());
  endTime.setMinutes(endTime.getMinutes() + duration);
  
  //var calendar = CalendarApp.getDefaultCalendar();
  var calendar = CalendarApp.getOwnedCalendarById(AppConfig.calendarId);
  var event = calendar.createEvent(title, startTime, endTime);
  event.setColor(CalendarApp.EventColor.YELLOW);
  event.setVisibility(CalendarApp.Visibility.PRIVATE);

  var eventId = event.getId().slice(0,event.getId().length-11); // remove  @google.com
  var calendarId = calendar.getId();
  var changes = {
    transparency: "transparent"
  };
  Calendar.Events.patch(changes, calendarId, eventId);
}

function _parseTimeStart(value) {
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

function _addDays(date, days) {
  var result = new Date(date);
  result.setDate(result.getDate() + days);
  return result;
}
