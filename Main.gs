/** @file Public Apps Script entry points and dependency wiring. */

/**
 * Starts Microsoft authorization for the configured SharePoint tenant.
 */
function authorizeMicrosoft() {
  new SharePointClient(AppConfig.load()).authorize();
}

/**
 * Handles the Microsoft OAuth redirect back to Apps Script.
 * @param {Object} request OAuth callback request.
 * @return {GoogleAppsScript.HTML.HtmlOutput} Authorization result page.
 */
function authCallback(request) {
  const authorized = new SharePointClient(AppConfig.load()).handleCallback(request);
  return HtmlService.createHtmlOutput(
    authorized ? 'Microsoft authorization succeeded. You can close this window.' :
      'Microsoft authorization was denied. Check the Apps Script execution log.'
  );
}

/** Runs a non-delivery preview of the due reminders. */
function previewReminders() {
  runReminders_(true);
}

/** Sends due reminders; intended for a daily time-driven trigger. */
function sendReminders() {
  runReminders_(false);
}

/**
 * Builds the reminder dependencies and starts a processing run.
 * @param {boolean} preview Whether to log rather than send reminders.
 * @private
 */
function runReminders_(preview) {
  const config = AppConfig.load();
  const properties = PropertiesService.getScriptProperties();
  const service = new ReminderService(
    config,
    new SharePointClient(config),
    new EmailAdapter(config),
    new ReminderStateStore(properties, config)
  );
  service.run(preview);
}
