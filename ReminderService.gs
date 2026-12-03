/** @file Reminder orchestration and sent-state persistence. */

/**
 * Coordinates list retrieval, due-date checks, email delivery, and send state.
 */
class ReminderService {
  /**
   * @param {AppConfig} config Application configuration.
   * @param {SharePointClient} sharePointClient SharePoint list adapter.
   * @param {EmailAdapter} emailAdapter Gmail delivery adapter.
   * @param {ReminderStateStore} stateStore Idempotency state store.
   */
  constructor(config, sharePointClient, emailAdapter, stateStore) {
    this.config = config;
    this.sharePointClient = sharePointClient;
    this.emailAdapter = emailAdapter;
    this.stateStore = stateStore;
  }

  /**
   * Processes due reminders in preview mode or sends them.
   * @param {boolean} preview When true, logs recipients without sending mail.
   * @throws {Error} If processing fails or item/recipient issues are found.
   */
  run(preview) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) throw new Error('Another reminder run is in progress.');

    try {
      const today = Utilities.formatDate(new Date(), this.config.timeZone, 'yyyy-MM-dd');
      const todayKey = this.config.sentPrefix + today + ':';
      if (!preview) this.stateStore.clearPreviousDays(todayKey);

      let processed = 0;
      let issues = 0;
      this.sharePointClient.forEachItem(function (rawItem) {
        const item = new ExpiryListItem(rawItem, this.config);
        if (item.isRemoved()) return;

        let details;
        try {
          details = item.getReminderDetails(today, this.config.timeZone);
        } catch (error) {
          console.error(error.message);
          issues++;
          return;
        }
        if (!details) return;

        try {
          item.getCategory();
        } catch (error) {
          console.error(error.message);
          issues++;
          return;
        }

        let recipients;
        try {
          recipients = item.getRecipients();
        } catch (error) {
          console.error(error.message);
          issues++;
          return;
        }
        recipients.issues.forEach(function (message) {
          console.error(message);
          issues++;
        });

        const key = this.stateStore.getKey(todayKey, item, details, recipients);
        if (this.stateStore.hasSent(key)) return;
        if (preview) {
          console.log('Would email test recipient ' + this.config.testRecipient + ': ' + item.title +
            ' expires ' + details.expiryDay + ' (' + details.daysUntilExpiry + ' days).');
        } else {
          this.emailAdapter.sendReminder(recipients, item, details);
          this.stateStore.markSent(key);
        }
        processed++;
      }.bind(this));

      console.log((preview ? 'Would send ' : 'Sent ') + processed + ' reminder(s).');
      if (issues) throw new Error(issues + ' item/recipient issue(s); see execution logs.');
    } finally {
      lock.releaseLock();
    }
  }
}
