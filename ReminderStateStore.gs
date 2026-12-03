/** @file Persistence adapter for sent-reminder markers. */

/**
 * Stores reminder-send markers in Apps Script Script Properties.
 */
class ReminderStateStore {
  /**
   * @param {GoogleAppsScript.Properties.Properties} properties Script Properties store.
   * @param {AppConfig} config Application configuration.
   */
  constructor(properties, config) {
    this.properties = properties;
    this.config = config;
  }

  /**
   * Removes old reminder markers to keep the property store bounded.
   * @param {string} todayKey Prefix for markers from the current day.
   */
  clearPreviousDays(todayKey) {
    Object.keys(this.properties.getProperties()).forEach(function (key) {
      if (key.indexOf(this.config.sentPrefix) === 0 && key.indexOf(todayKey) !== 0) {
        this.properties.deleteProperty(key);
      }
    }, this);
  }

  /**
   * Checks whether a recipient's reminder has already been sent today.
   * @param {string} key Reminder marker key.
   * @return {boolean} True if the marker exists.
   */
  hasSent(key) {
    return Boolean(this.properties.getProperty(key));
  }

  /**
   * Records a reminder after Gmail accepts the message.
   * @param {string} key Reminder marker key.
   */
  markSent(key) {
    this.properties.setProperty(key, 'sent');
  }

  /**
   * Builds a stable marker key for an item, expiry date, and recipient.
   * @param {string} todayKey Prefix for markers from the current day.
   * @param {ExpiryListItem} item Reminder target.
   * @param {Object} details Expiry day and days remaining.
   * @param {Object} recipients To and Cc recipient groups.
   * @return {string} Hashed state key.
   */
  getKey(todayKey, item, details, recipients) {
    const to = recipients.to.map(function (recipient) { return recipient.email; }).sort().join(',');
    const cc = recipients.cc.map(function (recipient) { return recipient.email; }).sort().join(',');
    const digest = Utilities.base64EncodeWebSafe(
      Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
        [item.id, details.expiryDay, 'to:' + to, 'cc:' + cc].join('|'))
    ).replace(/=+$/, '');
    return todayKey + digest;
  }
}
