TEAM TIME TRACKER

An Excel Online add-in that records time spent per row (File ID) in a shared
tracker workbook, and builds time reports.

ADDRESS
  https://praxesdevteam.github.io/team-time-tracker/

INSTALL (each team member, once)
  1. Open the tracker workbook in Excel Online.
  2. Home > Add-ins > More Add-ins > My Add-ins > Upload My Add-in.
  3. Choose manifest.xml > Upload.
  4. Open Time Tracker from the Home tab and type your initials.

WHERE THE DATA GOES
  Time records are saved to a separate "Time Tracking Log" workbook in
  SharePoint/OneDrive, using each person's Microsoft 365 sign-in.
  The link to that workbook is stored inside the tracker workbook,
  not on GitHub.
  Only File IDs, initials, activities and times are saved. The tool does
  not read or copy any other cell contents.

REPORTS
  Open the Time Tracking Log workbook > Time Tracker > Report tab >
  Create full report.

FILES
  manifest.xml          Add-in definition (uploaded into Excel)
  taskpane.html         The side panel
  app.js, core.js       Tracking and reports
  cloud.js, auth.html   Microsoft 365 sign-in and saving to the log workbook
  config.js             Settings: column groups, activities, time limits
  msal-browser.min.js   Microsoft sign-in library (MIT licence)
  commands.html, assets Add-in button and icons

CHANGING SETTINGS
  Edit config.js, upload it here, and wait about 10 minutes.
