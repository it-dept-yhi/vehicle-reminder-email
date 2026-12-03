/** @file Microsoft OAuth and SharePoint list access adapter. */

/**
 * Handles Microsoft OAuth and reads items from the configured SharePoint list.
 */
class SharePointClient {
  /**
   * @param {AppConfig} config Validated application configuration.
   */
  constructor(config) {
    this.config = config;
  }

  /**
   * Builds the OAuth2 service used for delegated SharePoint access.
   * @return {Object} Configured OAuth2 service.
   */
  createOAuthService() {
    const endpoint = 'https://login.microsoftonline.com/' + this.config.tenantId + '/oauth2/v2.0/';
    return OAuth2.createService('sharepoint')
      .setAuthorizationBaseUrl(endpoint + 'authorize')
      .setTokenUrl(endpoint + 'token')
      .setClientId(this.config.clientId)
      .setClientSecret(this.config.clientSecret)
      .setCallbackFunction('authCallback')
      .setPropertyStore(PropertiesService.getUserProperties())
      .setLock(LockService.getUserLock())
      .setScope(this.config.origin + '/AllSites.Read offline_access');
  }

  /** Starts Microsoft authorization when no valid token is stored. */
  authorize() {
    const service = this.createOAuthService();
    if (service.hasAccess()) {
      console.log('Microsoft authorization is already active.');
    } else {
      console.log('Open this URL to authorize Microsoft: ' + service.getAuthorizationUrl());
    }
  }

  /**
   * Completes the OAuth callback initiated by Microsoft.
   * @param {Object} request Apps Script callback request.
   * @return {boolean} Whether the authorization completed successfully.
   */
  handleCallback(request) {
    return this.createOAuthService().handleCallback(request);
  }

  /**
   * Fetches every list page and invokes the callback once per item.
   * @param {Function} callback Receives each raw SharePoint list item.
   */
  forEachItem(callback) {
    const service = this.createOAuthService();
    if (!service.hasAccess()) {
      throw new Error('Microsoft authorization unavailable. Run authorizeMicrosoft and sign in.');
    }

    const personFields = this.config.personFields;
    const personProperties = [];
    personFields.forEach(function (field) {
      personProperties.push(field + '/EMail', field + '/Title');
    });
    const select = ['Id', 'Title', this.config.expiryField, this.config.vehicleNumberField,
      this.config.categoryField, this.config.statusField].concat(personProperties).join(',');
    let url = this.config.siteUrl + "/_api/web/lists(guid'" + this.config.listId +
      "')/items?$select=" + encodeURIComponent(select) +
      '&$expand=' + encodeURIComponent(personFields.join(',')) + '&$top=200';
    while (url) {
      if (url.indexOf(this.config.siteUrl + '/_api/') !== 0) {
        throw new Error('Unexpected SharePoint pagination URL.');
      }
      const response = UrlFetchApp.fetch(url, {
        headers: {
          Authorization: 'Bearer ' + service.getAccessToken(),
          Accept: 'application/json;odata=verbose'
        },
        muteHttpExceptions: true
      });
      if (response.getResponseCode() !== 200) {
        throw new Error('SharePoint request failed with HTTP ' + response.getResponseCode() +
          ': ' + response.getContentText().slice(0, 1000));
      }
      const data = JSON.parse(response.getContentText()).d;
      if (!data || !Array.isArray(data.results)) {
        throw new Error('Unexpected SharePoint response.');
      }
      data.results.forEach(callback);
      url = data.__next || '';
    }
  }
}
