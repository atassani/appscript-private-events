# AppScript private events

## Overview

Automates the creation of private events and manages calendar events (create/update/delete) from a Google Sheet.

## How to Update the Code in AppScripts Using clasp

### Prerequisites

- Install [Node.js](https://nodejs.org/)
- Install [clasp](https://github.com/google/clasp) globally:

  ```bash
  npm install -g @google/clasp
  ```

- Authenticate clasp with your Google account:

  ```bash
  clasp login
  ```

### Setup

### AppScript Code in the Spreadsheet

1. Clone or download this repository to your local machine.
2. Get your Calendar ID from Google Calendar: Go to your calendar settings, find the "Integrate calendar" section, and copy the "Calendar ID".
3. In the project root, ensure you have an `appsscript.json` file and your script files (e.g., `.js`, `.gs`).
4. Copy the file `clasp-example.json` to `.clasp.json`.
5. Find and open your Spreadsheet ID: Open your spreadsheet in the browser. The ID is the long string of characters in the URL: `https://docs.google.com/spreadsheets/d/YOUR_SPREADSHEET_ID/edit`.
6. Copy your Spreadsheet ID and paste it into the `parentId` field in your local `.clasp.json`.
7. Go to Extensions > Apps Script.
8. Copy the Script ID from Project Settings (the gear icon).
9. Paste that ID into your local `.clasp.json` under "scriptId": 
10. Clone the AppScript in your Spreadsheet.

```bash
clasp clone <scriptId>
```

10. Remove `Code.js`, if it was empty.
11. Push the code to the AppScript:

```bash
clasp push
```

#### Configure the Spreadsheet

Private events tab (for `addPrivateEvents` and `clearPrivateEventsOnTheWeekOfAGivenDate`):
- Rename the tab to match `AppConfig.tabNamePrivateEvents` in `config.js`.
- In column A, starting from row 2, add the event titles.
- In cell C1, add the start time for the events as text (e.g., `'9:00`) or as a time value.
- In cell E1, add the number of days from today for the events to be created (e.g., `3`).
- In cell I1, add the duration for the events in minutes (e.g., `30`).

Events management tab (for `manageEvents`):
- Rename the tab to match `AppConfig.tabNameEvents` in `config.js`.
- In cell K1, put the Calendar ID to update.
- The script writes progress status to cell K10.
- Columns starting at A (row 2 and below):
  - A: Date
  - B: Start Time
  - C: End Time
  - D: Title
  - E: Description
  - F: Action (`UPSERT`, `NEW`, `INSERT`, `UPDATE`, `DELETE`)
  - G: Id
  - H: Hash (autofilled by the script)

Add images to activate the script. Once the image is on your sheet, Right-click the image. Click the three vertical dots (⋮) in the top right corner of the image. Select Assign script. In the box that appears, type the exact name of the function you wrote in your script (`addPrivateEvents`, `clearPrivateEventsOnTheWeekOfAGivenDate`, and `manageEvents`). Click OK.

#### Authorize the Script

- On the first run you will receive the message "Authorisation required. A script attached to this document needs your permission to run.". Click OK.
- On the next screen, click Advanced.
- Go to My Project Name (unsafe).
- Click on Select All and Continue.
- Run it once from the Apps Script editor to ensure it works and to trigger the authorization flow. Go to Extensions > Apps Script, select the function `addPrivateEvents` from the dropdown, and click the Run button (▶️). Follow the prompts to authorize the script.

### Deploying Updates

1. Make your code changes locally.
2. Push your changes to Google Apps Script:

```bash
clasp push
```

3. (Optional) Pull remote changes to your local project:

```bash
clasp pull
```

### Notes

- Make sure you have the correct permissions for the Google account linked to clasp.
- After pushing, you may need to reload your Google Sheet or Calendar to see the changes.
- For more clasp commands and options, see the [clasp documentation](https://github.com/google/clasp).
