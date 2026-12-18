// Settings for the HH Notes & Works app. See SETUP.md.
window.CONFIG = {
  // Application (client) ID from your Microsoft app registration (SETUP.md, step 2).
  // This is the HH Ledger's registration; the app address is added to it as a redirect URI.
  CLIENT_ID: '1f7292cb-c413-48e3-b150-31ebd576ad28',

  // Where the Excel file is inside your OneDrive, with folders separated by /.
  // If the file isn't there yet, the app creates it on first sign-in.
  FILE_PATH: 'HH Works and Schedules/HH Works and Schedules.xlsx',

  // A folder next to the file that gets one backup copy on each day you make changes.
  // Set to '' to turn daily backups off.
  BACKUP_FOLDER: 'Backups',

  // Phone notifications: the address of the notification relay and its public key (SETUP.md, step 6).
  // Leave both '' to hide notifications.
  PUSH_URL: 'https://hh-notes-works-relay.harmony-house-vizag.workers.dev',
  VAPID_PUBLIC_KEY: 'BA_Z4Rms4qUY6JtXQs6TcWJwj6MrkzbFXpTbyS0hNQjBexwqbHOg-NZFxdasTOyZJ4A3-uxC0lAnd7S6OAkwx5M',

  // Microsoft endpoints for personal accounts (Microsoft 365 Family). Leave as they are.
  AUTHORITY: 'https://login.microsoftonline.com/consumers/oauth2/v2.0',
  GRAPH: 'https://graph.microsoft.com/v1.0',
};
