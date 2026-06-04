// File: ClearPrivateEventsOnADate.gs.js
// Purpose: Clears private events from the specified Google Calendar for the week containing the date in cell K1 of the 'Private Events To Add' sheet.
// Author: Toni Tassani

function clearPrivateEventsOnTheWeekOfAGivenDate() {
  var sheet = SpreadsheetApp.getActive().getSheetByName(AppConfig.tabNamePrivateEvents);
  var dateValue = sheet.getRange('K1').getValue();  
  var yellowColorId = '5';
  
  if (!(dateValue instanceof Date)) {
    SpreadsheetApp.getUi().alert('The value in K1 is not a valid date.');
    return;
  }
  
  // --- Calculate the Monday and Sunday of the given week ---
  var inputDate = new Date(dateValue);
  var day = inputDate.getDay(); // Sunday = 0, Monday = 1, ..., Saturday = 6
  
  // Calculate the difference in days to get to Monday
  // If the day is Sunday (0), we go back 6 days. Otherwise, we go back (day - 1) days.
  var diffToMonday = inputDate.getDate() - day + (day === 0 ? -6 : 1);
  
  // Set the date to Monday of that week
  var monday = new Date(inputDate.setDate(diffToMonday));
  monday.setHours(0, 0, 0, 0); // Start of Monday

  // Create the Sunday date by adding 6 days to Monday
  var sunday = new Date(monday);
  sunday.setDate(monday.getDate() + 6);
  sunday.setHours(23, 59, 59, 999); // End of Sunday

  // --- End of new date calculation logic ---

  // Yellow calendar
  const calendarId = AppConfig.calendarId; 

  const options = { 
    timeMin: monday.toISOString(), 
    timeMax: sunday.toISOString(), 
    singleEvents: true, 
    orderBy: 'startTime', 
    maxResults: 250 
  };
  
    try {
    const eventList = Calendar.Events.list(calendarId, options);
    const events = eventList.items || [];

    if (events.length === 0) {
      console.log('No events found for the week of ' + monday.toLocaleDateString());
      return;
    }

    events.forEach(event => {
      try {
        if (event.visibility !== 'private' || event.colorId !== yellowColorId) {
          console.log(
            'Skipped event: "' +
              event.summary +
              '" (visibility=' +
              event.visibility +
              ', colorId=' +
              event.colorId +
              ')'
          );
          return;
        }

        Calendar.Events.remove(calendarId, event.id);
        console.log(`Deleted event: "${event.summary}"`);
      } catch (err) {
        console.error(`Failed to delete event "${event.summary}". Reason: ${err.message}`);
      }
    });
    
  } catch (e) {
    console.error(`Error fetching events: ${e.message}`);
  }
}
