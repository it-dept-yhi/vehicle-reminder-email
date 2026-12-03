/** @file Configuration model and Script Properties validation. */

/**
 * Optional inline configuration. Non-empty values override Script Properties.
 * Keep CLIENT_SECRET in Script Properties; never put it in source code.
 */
const HARDCODED_CONFIG = {
  TENANT_ID: '456995bd-c4fb-4044-8f9b-59bdc5071f04',
  CLIENT_ID: '2d99b6fc-d4aa-4fd3-ba1a-5be3caafec8a',
  SITE_URL: 'https://yhisg-my.sharepoint.com/personal/yhi_automate_yhi_com_sg/Lists/Company%20Vehicles%20Reminder/AllItems.aspx?env=WebViewList',
  LIST_ID: '%7Be51860bf-54ea-45eb-9831-fbc5c5e9cb42%7D',
  EXPIRY_FIELD: 'DueDate',
  PERSON_FIELD: '',
  VEHICLE_FIELD: 'LinkTitle',
  CATEGORY_FIELD: 'Category',
  STATUS_FIELD: 'Status',
  LIST_URL: '',
  TEST_RECIPIENT: 'terencelee@yhi.com.sg'
};

/**
 * Loads and exposes the validated configuration for the reminder application.
 */
class AppConfig {
  /**
   * Creates the configuration model from validated values.
   * @param {Object} values Normalized configuration values.
   */
  constructor(values) {
    this._tenantId = values.tenantId;
    this._clientId = values.clientId;
    this._clientSecret = values.clientSecret;
    this._siteUrl = values.siteUrl;
    this._origin = values.origin;
    this._listId = values.listId;
    this._expiryField = values.expiryField;
    this._personField = values.personField;
    this._vehicleNumberField = values.vehicleNumberField;
    this._categoryField = values.categoryField;
    this._statusField = values.statusField;
    this._listUrl = values.listUrl;
    this._testRecipient = values.testRecipient;
  }

  /** @return {string} Microsoft Entra tenant ID. */
  get tenantId() {
    return this._tenantId;
  }

  /** @return {string} Microsoft Entra application client ID. */
  get clientId() {
    return this._clientId;
  }

  /** @return {string} Microsoft Entra application client secret. */
  get clientSecret() {
    return this._clientSecret;
  }

  /** @return {string} Normalized SharePoint site URL. */
  get siteUrl() {
    return this._siteUrl;
  }

  /** @return {string} SharePoint tenant origin used as the OAuth resource. */
  get origin() {
    return this._origin;
  }

  /** @return {string} SharePoint list GUID. */
  get listId() {
    return this._listId;
  }

  /** @return {string} SharePoint internal name for the expiry date field. */
  get expiryField() {
    return this._expiryField;
  }

  /** @return {string} SharePoint internal name for the people field. */
  get personField() {
    return this._personField;
  }

  /** @return {string[]} Person fields included in To. */
  get toPersonFields() {
    return [this.personField, 'AdditionalPIC1', 'AdditionalPIC2'];
  }

  /** @return {string[]} Person fields included in Cc. */
  get ccPersonFields() {
    return ['AdditionalPIC3', 'AdditionalPIC4', 'AdditionalPIC5', 'AdditionalPIC6'];
  }

  /** @return {string[]} All expanded person fields on a list item. */
  get personFields() {
    return this.toPersonFields.concat(this.ccPersonFields);
  }

  /** @return {string} SharePoint internal name for the vehicle number field. */
  get vehicleNumberField() {
    return this._vehicleNumberField;
  }

  /** @return {string} SharePoint internal name for the category field. */
  get categoryField() {
    return this._categoryField;
  }

  /** @return {string} SharePoint internal name for the status field. */
  get statusField() {
    return this._statusField;
  }

  /** @return {string} Link to the Microsoft List view. */
  get listUrl() {
    return this._listUrl;
  }

  /** @return {string} Temporary destination for all reminder emails. */
  get testRecipient() {
    return this._testRecipient;
  }

  /** @return {string} Time zone used to evaluate reminder dates. */
  get timeZone() {
    return 'Asia/Singapore';
  }

  /** @return {number[]} Days before expiry when reminders are due. */
  get reminderDays() {
    return [7, 14, 21, 30];
  }

  /** @return {Object<number, string>} Reminder labels keyed by days remaining. */
  get reminderLabels() {
    return { 30: 'FIRST', 21: 'SECOND', 14: 'FINAL', 7: 'FINAL' };
  }

  /**
   * Returns the display label for a reminder threshold.
   * @param {number} daysUntilExpiry Days remaining until the due date.
   * @return {string} Reminder label, or an empty string when not scheduled.
   */
  getReminderLabel(daysUntilExpiry) {
    return this.reminderLabels[daysUntilExpiry] || '';
  }

  /** @return {string} Prefix used for sent-reminder properties. */
  get sentPrefix() {
    return 'reminder:';
  }

  /**
   * Reads, validates, and normalizes configuration from Script Properties.
   * @return {AppConfig} Validated application configuration.
   */
  static load() {
    const properties = PropertiesService.getScriptProperties();
    const values = {};
    Object.keys(HARDCODED_CONFIG).forEach(function (name) {
      const hardcodedValue = HARDCODED_CONFIG[name];
      const value = hardcodedValue && hardcodedValue.trim() ?
        hardcodedValue : properties.getProperty(name);
      if (!value || !value.trim()) throw new Error('Missing script property: ' + name);
      values[name] = value.trim();
    });
    const clientSecret = properties.getProperty('CLIENT_SECRET');
    if (!clientSecret || !clientSecret.trim()) {
      throw new Error('Missing script property: CLIENT_SECRET');
    }

    const guid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
    if (!guid.test(values.TENANT_ID) || !guid.test(values.CLIENT_ID) || !guid.test(values.LIST_ID)) {
      throw new Error('TENANT_ID, CLIENT_ID and LIST_ID must be GUIDs.');
    }

    const siteUrl = values.SITE_URL.replace(/\/+$/, '');
    const match = /^(https:\/\/[a-z0-9-]+\.sharepoint\.com)(\/[^?#]*)?$/i.exec(siteUrl);
    if (!match) throw new Error('SITE_URL must be an HTTPS SharePoint Online site URL.');
    const fieldNames = [values.EXPIRY_FIELD, values.PERSON_FIELD, values.VEHICLE_FIELD,
      values.CATEGORY_FIELD, values.STATUS_FIELD];
    if (!fieldNames.every(function (name) {
      return /^[a-zA-Z_][a-zA-Z0-9_]*$/.test(name);
    })) {
      throw new Error('Field names must be SharePoint internal names.');
    }
    if (!/^https:\/\/[a-z0-9-]+\.sharepoint\.com\/[^#\s]*$/i.test(values.LIST_URL)) {
      throw new Error('LIST_URL must be an HTTPS SharePoint list URL.');
    }
    if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(values.TEST_RECIPIENT)) {
      throw new Error('TEST_RECIPIENT must be a valid email address.');
    }

    return new AppConfig({
      tenantId: values.TENANT_ID,
      clientId: values.CLIENT_ID,
      clientSecret: clientSecret.trim(),
      siteUrl: siteUrl,
      origin: match[1],
      listId: values.LIST_ID,
      expiryField: values.EXPIRY_FIELD,
      personField: values.PERSON_FIELD,
      vehicleNumberField: values.VEHICLE_FIELD,
      categoryField: values.CATEGORY_FIELD,
      statusField: values.STATUS_FIELD,
      listUrl: values.LIST_URL,
      testRecipient: values.TEST_RECIPIENT
    });
  }
}
