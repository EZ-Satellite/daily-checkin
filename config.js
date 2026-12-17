// App settings. Safe to publish: nothing here is secret.
window.APP_CONFIG = {
  version: '1.0.0',

  // Application (client) ID from the Microsoft Entra app registration.
  // Leave empty to run in demo mode with sample data.
  clientId: '',
  authority: 'https://login.microsoftonline.com/common',

  // Least privilege: OneDrive files only. No mail, contacts or calendar.
  scopes: ['Files.ReadWrite'],

  // Default location of the tracker in OneDrive (can be changed in Settings).
  filePath: 'Documents/6 Health Medical/BestBuilt Kevin/Prep 2026/Tracker/Kevin K Prep Tracker.xlsx',
  sheetName: 'Daily Tracker',
};
