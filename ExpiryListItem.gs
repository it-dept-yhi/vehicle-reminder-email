/** @file SharePoint list-item model and expiry/recipient validation. */

/**
 * Models a SharePoint list item and derives reminder and recipient data.
 */
class ExpiryListItem {
  /**
   * @param {Object} item Raw SharePoint list item.
   * @param {AppConfig} config Application configuration.
   */
  constructor(item, config) {
    this.config = config;
    this.rawItem = item;
    this.id = item.Id;
    this.title = item.Title || 'Item ' + item.Id;
    this.rawExpiryDate = item[config.expiryField];
    const vehicleNumber = item[config.vehicleNumberField];
    this.vehicleNumber = vehicleNumber == null ? '' : String(vehicleNumber);
    const category = item[config.categoryField];
    this.category = category && typeof category === 'object' ? String(category.Value || '') :
      String(category || '');
    const status = item[config.statusField];
    this.status = status && typeof status === 'object' ? String(status.Value || '') :
      String(status || '');
  }

  /**
   * Checks whether this item is marked as removed.
   * @return {boolean} True when the item's status is Removed.
   */
  isRemoved() {
    return this.status.trim().toLowerCase() === 'removed';
  }

  /**
   * Returns reminder details when the item is due, or null when it is not.
   * @param {string} today Current day formatted as yyyy-MM-dd.
   * @param {string} timeZone Time zone used to format the expiry date.
   * @return {?Object} Expiry day and days remaining, or null if not due.
   */
  getReminderDetails(today, timeZone) {
    if (!this.rawExpiryDate) return null;

    const expiry = new Date(this.rawExpiryDate);
    if (isNaN(expiry.getTime())) {
      throw new Error('Item ' + this.id + ' has an invalid expiry date.');
    }

    const expiryDay = Utilities.formatDate(expiry, timeZone, 'yyyy-MM-dd');
    const daysUntilExpiry = this.dayNumber_(expiryDay) - this.dayNumber_(today);
    if (this.config.reminderDays.indexOf(daysUntilExpiry) === -1) return null;

    return {
      expiryDay: expiryDay,
      dueDate: Utilities.formatDate(expiry, timeZone, 'dd MMM yyyy'),
      daysUntilExpiry: daysUntilExpiry,
      reminderLabel: this.config.getReminderLabel(daysUntilExpiry)
    };
  }

  /**
   * Returns the item's category for the reminder body.
   * @return {string} Category choice value.
   * @throws {Error} If the due item has no category.
   */
  getCategory() {
    const category = this.category.trim();
    if (!category) throw new Error('Item ' + this.id + ' has no category.');
    return category;
  }

  /**
   * Builds the unique To and Cc recipients and reports invalid person values.
   * @return {{to: Object[], cc: Object[], issues: string[]}} Recipient groups.
   * @throws {Error} If no valid To recipient is assigned to the item.
   */
  getRecipients() {
    const recipients = { to: [], cc: [], issues: [] };
    const seenEmails = {};
    this.collectRecipients_(this.config.toPersonFields, recipients.to, recipients, seenEmails);
    this.collectRecipients_(this.config.ccPersonFields, recipients.cc, recipients, seenEmails);
    if (recipients.to.length === 0) {
      throw new Error('Item ' + this.id + ' has no valid To recipients.');
    }
    return recipients;
  }

  /**
   * Adds valid, nonduplicate people from the specified SharePoint fields.
   * @param {string[]} fields Person field internal names.
   * @param {Object[]} target Recipient group to populate.
   * @param {Object} recipients Recipient groups and issues.
   * @param {Object<string, boolean>} seenEmails Addresses already assigned.
   * @private
   */
  collectRecipients_(fields, target, recipients, seenEmails) {
    fields.forEach(function (field) {
      this.getPersonEntries_(this.rawItem[field]).forEach(function (person) {
        const emailValue = person && (person.EMail || person.Email);
        const email = emailValue ? emailValue.trim().toLowerCase() : '';
        if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(email)) {
          recipients.issues.push('Item ' + this.id + ' has a person without a valid email address.');
          return;
        }
        if (seenEmails[email]) return;

        seenEmails[email] = true;
        target.push({
          email: email,
          displayName: person.Title || person.DisplayName || email
        });
      }, this);
    }, this);
  }

  /**
   * Normalizes a SharePoint single- or multi-person field into person entries.
   * @param {*} value Raw SharePoint person field.
   * @return {Object[]} Person entries.
   * @private
   */
  getPersonEntries_(value) {
    if (!value) return [];
    if (Array.isArray(value.results)) return value.results;
    if (Array.isArray(value)) return value;
    if (typeof value === 'object') return [value];
    return [];
  }

  /**
   * Converts a yyyy-MM-dd date to an integer UTC day number.
   * @param {string} date Date formatted as yyyy-MM-dd.
   * @return {number} Integer day number.
   * @private
   */
  dayNumber_(date) {
    const parts = date.split('-').map(Number);
    return Date.UTC(parts[0], parts[1] - 1, parts[2]) / 86400000;
  }
}
