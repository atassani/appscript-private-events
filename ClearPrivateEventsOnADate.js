// File: ClearPrivateEventsOnADate.gs.js
// Purpose: Clears private events from the specified Google Calendar for a given week based on the date in cell K1 of the 'Private Events To Add' sheet.
// Author: Toni Tassani

function clearPrivateEventsOnADate() {
  var sheet = SpreadsheetApp.getActive().getSheetByName("Private Events To Add");
  var dateValue = sheet.getRange('K1').getValue();  
  
  if (!(dateValue instanceof Date)) {
    SpreadsheetApp.getUi().alert('The value in K1 is not a valid date.');
    return;
  }
  
  // --- Calculate the Monday and Friday of the given week ---
  var inputDate = new Date(dateValue);
  var day = inputDate.getDay(); // Sunday = 0, Monday = 1, ..., Saturday = 6
  
  // Calculate the difference in days to get to Monday
  // If the day is Sunday (0), we go back 6 days. Otherwise, we go back (day - 1) days.
  var diffToMonday = inputDate.getDate() - day + (day === 0 ? -6 : 1);
  
  // Set the date to Monday of that week
  var monday = new Date(inputDate.setDate(diffToMonday));
  monday.setHours(0, 0, 0, 0); // Start of Monday

  // Create the Friday date by adding 4 days to Monday
  var friday = new Date(monday);
  friday.setDate(monday.getDate() + 4);
  friday.setHours(23, 59, 59, 999); // End of Friday

  // --- End of new date calculation logic ---

  // Yellow calendar
  const calendarId = AppConfig.calendarId; 

  const options = { 
    timeMin: monday.toISOString(), 
    timeMax: friday.toISOString(), 
    singleEvents: true, 
    orderBy: 'startTime', 
    maxResults: 250 
  };
  
    try {
    const eventList = Calendar.Events.list(calendarId, options);

    if (eventList.items.length === 0) {
      console.log('No events found for the week of ' + monday.toLocaleDateString());
      return;
    }

    eventList.items.forEach(event => {
      try {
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