/** @file Gmail delivery adapter and HTML email rendering. */

/**
 * Sends reminder emails through the Gmail service.
 */
class EmailAdapter {
  /**
   * @param {AppConfig} config Application configuration.
   */
  constructor(config) {
    this.config = config;
  }

  /**
   * Renders the HTML template and sends an HTML email with a plain-text fallback.
   * @param {Object} recipients To and Cc recipient groups.
   * @param {ExpiryListItem} item Item that is nearing expiry.
   * @param {Object} details Formatted due date and reminder label.
   */
  sendReminder(recipients, item, details) {
    const isFirstReminder = details.reminderLabel === 'FIRST';
    const templateName = isFirstReminder ? 'FirstReminderEmail' : 'SubsequentReminderEmail';
    const template = HtmlService.createTemplateFromFile(templateName);
    template.recipientName = recipients.to[0].displayName;
    template.title = item.title;
    template.category = item.category;
    template.emailTitleLowerCase = item.category.toLowerCase();
    template.vehicleNumber = item.vehicleNumber;
    template.dueDate = details.dueDate;
    template.reminderLabel = details.reminderLabel;
    template.isFinalReminder = details.reminderLabel === 'FINAL';
    template.listUrl = this.config.listUrl;

    const vehicleNumber = item.vehicleNumber ? ' (Vehicle number: ' + item.vehicleNumber + ')' : '';
    const reminderMessage = isFirstReminder ?
      'Please be reminded to arrange the ' + item.category + ' for this Vehicle: ' +
        item.title + vehicleNumber :
      'This is the ' + details.reminderLabel +
        ' reminder for you to take immediate action to arrange the ' + item.category +
        ' for this Vehicle: ' + item.title + vehicleNumber;
    const textBody = 'Dear ' + template.recipientName + ',\n\n' + reminderMessage +
      '\n\nDue date: ' + details.dueDate +
      '\n\nOnce the ' + item.category.toLowerCase() +
      ' is done, please update \'Due Date\' via the following link:\n\n' + template.listUrl +
      '\n\nPlease note that this is an automated email. Replies to this message are not monitored.';
    const subject = isFirstReminder ?
      'First ' + item.category + ' Reminder - ' + item.title + ' [Do not reply]' :
      details.reminderLabel + ' ' + item.category + ' Reminder - ' + item.title +
        ' [Do not reply]';
    const options = { htmlBody: template.evaluate().getContent() };
    // Test routing: direct all messages to the configured test recipient.
    // Restore these lines to resume normal To/Cc delivery.
    // const to = recipients.to.map(function (recipient) { return recipient.email; }).join(',');
    // if (recipients.cc.length) {
    //   options.cc = recipients.cc.map(function (recipient) { return recipient.email; }).join(',');
    // }
    GmailApp.sendEmail(this.config.testRecipient, subject, textBody, options);
  }
}
