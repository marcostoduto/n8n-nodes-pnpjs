import { IExecuteFunctions, IDataObject, INodeProperties } from 'n8n-workflow';
import { sharePointApiRequest, sharePointApiRequestAllItems } from '../GenericFunctions';

export const advancedProperties: INodeProperties[] = [
  {
    displayName: 'Resource',
    name: 'advancedResource',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['features', 'recycleBin', 'hubsites', 'subscriptions', 'userCustomActions', 'fields', 'forms', 'relatedItems', 'columnDefaults', 'regionalSettings', 'utility'] } },
    description: 'Used for internal routing',
  },
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['features'] } },
    options: [
      { name: 'Get All (Web)', value: 'getAllWeb', action: 'Get web features', description: 'Get all activated features for the web' },
      { name: 'Get All (Site)', value: 'getAllSite', action: 'Get site features', description: 'Get all activated features for the site collection' },
      { name: 'Activate (Web)', value: 'activateWeb', action: 'Activate web feature', description: 'Activate a feature on the web' },
      { name: 'Activate (Site)', value: 'activateSite', action: 'Activate site feature', description: 'Activate a feature on the site collection' },
      { name: 'Deactivate (Web)', value: 'deactivateWeb', action: 'Deactivate web feature', description: 'Deactivate a feature on the web' },
      { name: 'Deactivate (Site)', value: 'deactivateSite', action: 'Deactivate site feature', description: 'Deactivate a feature on the site collection' },
    ],
    default: 'getAllWeb',
  },
  {
    displayName: 'Feature ID (GUID)',
    name: 'featureId',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['features'], operation: ['activateWeb', 'activateSite', 'deactivateWeb', 'deactivateSite'] } },
    description: 'GUID of the feature to activate/deactivate',
  },
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['recycleBin'] } },
    options: [
      { name: 'Get All', value: 'getAll', action: 'Get recycle bin items', description: 'Get all items in the recycle bin' },
      { name: 'Restore', value: 'restore', action: 'Restore item', description: 'Restore an item from the recycle bin' },
      { name: 'Delete', value: 'delete', action: 'Delete item', description: 'Permanently delete an item from the recycle bin' },
    ],
    default: 'getAll',
  },
  {
    displayName: 'Recycle Bin Item ID',
    name: 'recycleItemId',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['recycleBin'], operation: ['restore', 'delete'] } },
    description: 'GUID of the recycle bin item',
  },
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['hubsites'] } },
    options: [
      { name: 'Get All', value: 'getAll', action: 'Get all hub sites', description: 'Get all hub site configurations' },
      { name: 'Get', value: 'get', action: 'Get hub site', description: 'Get hub site by ID' },
      { name: 'Register', value: 'register', action: 'Register hub site', description: 'Register a site as a hub site' },
      { name: 'Unregister', value: 'unregister', action: 'Unregister hub site', description: 'Unregister a hub site' },
      { name: 'Sync To Hub', value: 'syncToHub', action: 'Sync to hub', description: 'Sync a site to a hub site' },
      { name: 'Unsync From Hub', value: 'unsyncFromHub', action: 'Unsync from hub', description: 'Unsync a site from its hub' },
    ],
    default: 'getAll',
  },
  {
    displayName: 'Hub Site ID',
    name: 'hubSiteId',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['hubsites'], operation: ['get', 'register', 'unregister', 'syncToHub'] } },
    description: 'GUID of the hub site',
  },
  {
    displayName: 'Target Site URL',
    name: 'targetSiteUrl',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['hubsites'], operation: ['syncToHub'] } },
    description: 'Server relative URL of the site to connect to the hub',
  },
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['subscriptions'] } },
    options: [
      { name: 'Get All', value: 'getAll', action: 'Get all subscriptions', description: 'Get all webhook subscriptions on a list' },
      { name: 'Add', value: 'add', action: 'Add subscription', description: 'Add a webhook subscription to a list' },
      { name: 'Update', value: 'update', action: 'Update subscription', description: 'Update a webhook subscription' },
      { name: 'Delete', value: 'delete', action: 'Delete subscription', description: 'Delete a webhook subscription' },
    ],
    default: 'getAll',
  },
  {
    displayName: 'List Identifier',
    name: 'listIdentifier',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['subscriptions'] } },
    description: 'List title or GUID',
  },
  {
    displayName: 'Notification URL',
    name: 'notificationUrl',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['subscriptions'], operation: ['add', 'update'] } },
    description: 'The webhook notification URL',
  },
  {
    displayName: 'Expiration Date',
    name: 'expirationDate',
    type: 'dateTime',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['subscriptions'], operation: ['add', 'update'] } },
    description: 'Expiration date for the subscription (max 6 months)',
  },
  {
    displayName: 'Subscription ID',
    name: 'subscriptionId',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['subscriptions'], operation: ['update', 'delete'] } },
    description: 'GUID of the subscription',
  },
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['userCustomActions'] } },
    options: [
      { name: 'Get All (Web)', value: 'getAllWeb', action: 'Get web user custom actions', description: 'Get all user custom actions for the web' },
      { name: 'Get All (Site)', value: 'getAllSite', action: 'Get site user custom actions', description: 'Get all user custom actions for the site collection' },
      { name: 'Get', value: 'get', action: 'Get user custom action', description: 'Get a user custom action by ID' },
      { name: 'Add', value: 'add', action: 'Add user custom action', description: 'Add a user custom action' },
      { name: 'Remove', value: 'remove', action: 'Remove user custom action', description: 'Remove a user custom action' },
    ],
    default: 'getAllWeb',
  },
  {
    displayName: 'Custom Action ID',
    name: 'customActionId',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['userCustomActions'], operation: ['get', 'remove'] } },
    description: 'GUID of the user custom action',
  },
  {
    displayName: 'Custom Action Title',
    name: 'customActionTitle',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['userCustomActions'], operation: ['add'] } },
    description: 'Title of the user custom action',
  },
  {
    displayName: 'Custom Action Location',
    name: 'customActionLocation',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['userCustomActions'], operation: ['add'] } },
    description: 'Location of the custom action (e.g. ScriptLink, EditControlBlock)',
  },
  {
    displayName: 'Script Block',
    name: 'scriptBlock',
    type: 'string',
    default: '',
    displayOptions: { show: { resource: ['userCustomActions'], operation: ['add'] } },
    description: 'JavaScript to execute for the custom action',
  },
  {
    displayName: 'Script Src',
    name: 'scriptSrc',
    type: 'string',
    default: '',
    displayOptions: { show: { resource: ['userCustomActions'], operation: ['add'] } },
    description: 'URL to a JavaScript file to load',
  },
  {
    displayName: 'Sequence',
    name: 'sequence',
    type: 'number',
    default: 0,
    displayOptions: { show: { resource: ['userCustomActions'], operation: ['add'] } },
    description: 'Sequence number for ordering',
  },
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['fields'] } },
    options: [
      { name: 'Get All (Web)', value: 'getAllWeb', action: 'Get all web fields', description: 'Get all fields from the web' },
      { name: 'Get All (Site)', value: 'getAllSite', action: 'Get all site fields', description: 'Get all fields from the site collection' },
      { name: 'Add Text', value: 'addText', action: 'Add text field', description: 'Add a text field to the web' },
      { name: 'Add Note', value: 'addNote', action: 'Add note field', description: 'Add a note (multi-line text) field' },
      { name: 'Add Number', value: 'addNumber', action: 'Add number field', description: 'Add a number field' },
      { name: 'Add Choice', value: 'addChoice', action: 'Add choice field', description: 'Add a choice field' },
      { name: 'Add Boolean', value: 'addBoolean', action: 'Add boolean field', description: 'Add a boolean field' },
      { name: 'Add DateTime', value: 'addDateTime', action: 'Add date/time field', description: 'Add a date/time field' },
      { name: 'Add Currency', value: 'addCurrency', action: 'Add currency field', description: 'Add a currency field' },
      { name: 'Add Lookup', value: 'addLookup', action: 'Add lookup field', description: 'Add a lookup field' },
    ],
    default: 'getAllWeb',
  },
  {
    displayName: 'Field Display Name',
    name: 'fieldDisplayName',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['fields'], operation: ['addText', 'addNote', 'addNumber', 'addChoice', 'addBoolean', 'addDateTime', 'addCurrency', 'addLookup'] } },
    description: 'Display name of the field',
  },
  {
    displayName: 'Field Internal Name',
    name: 'fieldInternalName',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['fields'], operation: ['addText', 'addNote', 'addNumber', 'addChoice', 'addLookup'] } },
    description: 'Internal name of the field',
  },
  {
    displayName: 'Choices (JSON Array)',
    name: 'choices',
    type: 'string',
    default: '["Choice 1","Choice 2"]',
    required: true,
    displayOptions: { show: { resource: ['fields'], operation: ['addChoice'] } },
    description: 'JSON array of choices',
  },
  {
    displayName: 'Lookup List ID',
    name: 'lookupListId',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['fields'], operation: ['addLookup'] } },
    description: 'GUID of the lookup list',
  },
  {
    displayName: 'Lookup Field Name',
    name: 'lookupFieldName',
    type: 'string',
    default: 'Title',
    required: true,
    displayOptions: { show: { resource: ['fields'], operation: ['addLookup'] } },
    description: 'The field in the lookup list to show',
  },
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['forms'] } },
    options: [
      { name: 'Get All', value: 'getAll', action: 'Get all forms', description: 'Get all forms for a list' },
      { name: 'Get', value: 'get', action: 'Get form', description: 'Get form by ID' },
    ],
    default: 'getAll',
  },
  {
    displayName: 'List Identifier',
    name: 'listIdentifier',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['forms'] } },
    description: 'List title or GUID',
  },
  {
    displayName: 'Form ID',
    name: 'formId',
    type: 'string',
    default: '',
    displayOptions: { show: { resource: ['forms'], operation: ['get'] } },
    description: 'ID of the form',
  },
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['relatedItems'] } },
    options: [
      { name: 'Get', value: 'get', action: 'Get related items', description: 'Get related items for a list item' },
    ],
    default: 'get',
  },
  {
    displayName: 'List Identifier',
    name: 'listIdentifier',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['relatedItems'] } },
    description: 'List title or GUID',
  },
  {
    displayName: 'Item ID',
    name: 'itemId',
    type: 'number',
    default: 0,
    required: true,
    displayOptions: { show: { resource: ['relatedItems'] } },
    description: 'ID of the list item',
  },
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['columnDefaults'] } },
    options: [
      { name: 'Get', value: 'get', action: 'Get column defaults', description: 'Get column default values for a folder' },
      { name: 'Set', value: 'set', action: 'Set column defaults', description: 'Set column default values for a folder' },
    ],
    default: 'get',
  },
  {
    displayName: 'List Identifier',
    name: 'listIdentifier',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['columnDefaults'] } },
    description: 'List title or GUID',
  },
  {
    displayName: 'Folder Path',
    name: 'folderPath',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['columnDefaults'] } },
    placeholder: '/sites/mysite/Shared Documents/Subfolder',
    description: 'Server relative folder path',
  },
  {
    displayName: 'Column Defaults (JSON)',
    name: 'columnDefaultsJson',
    type: 'string',
    default: '{}',
    required: true,
    displayOptions: { show: { resource: ['columnDefaults'], operation: ['set'] } },
    description: 'JSON object of column name/value pairs. Example: {"Status": "Active", "Department": "IT"}',
  },
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['regionalSettings'] } },
    options: [
      { name: 'Get', value: 'get', action: 'Get regional settings', description: 'Get regional settings for the web' },
    ],
    default: 'get',
  },
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['utility'] } },
    options: [
      { name: 'Send Email', value: 'sendEmail', action: 'Send email', description: 'Send an email via SharePoint utility' },
      { name: 'Get Current User Email', value: 'getCurrentUserEmail', action: 'Get current user email', description: 'Get current user email addresses' },
      { name: 'Resolve Principal', value: 'resolvePrincipal', action: 'Resolve principal', description: 'Resolve a principal (user/group)' },
      { name: 'Search Principals', value: 'searchPrincipals', action: 'Search principals', description: 'Search for principals' },
    ],
    default: 'sendEmail',
  },
  {
    displayName: 'To (JSON Array)',
    name: 'emailTo',
    type: 'string',
    default: '[]',
    required: true,
    displayOptions: { show: { resource: ['utility'], operation: ['sendEmail'] } },
    description: 'JSON array of recipient email addresses. Example: ["user@tenant.com"]',
  },
  {
    displayName: 'CC (JSON Array)',
    name: 'emailCc',
    type: 'string',
    default: '[]',
    displayOptions: { show: { resource: ['utility'], operation: ['sendEmail'] } },
    description: 'JSON array of CC email addresses',
  },
  {
    displayName: 'Subject',
    name: 'emailSubject',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['utility'], operation: ['sendEmail'] } },
    description: 'Email subject',
  },
  {
    displayName: 'Body',
    name: 'emailBody',
    type: 'string',
    default: '',
    required: true,
    typeOptions: { rows: 6 },
    displayOptions: { show: { resource: ['utility'], operation: ['sendEmail'] } },
    description: 'Email body (HTML)',
  },
  {
    displayName: 'Search Input',
    name: 'searchInput',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['utility'], operation: ['resolvePrincipal', 'searchPrincipals'] } },
    description: 'Search query for resolving principals',
  },
  {
    displayName: 'Principal Type',
    name: 'principalType',
    type: 'options',
    displayOptions: { show: { resource: ['utility'], operation: ['resolvePrincipal', 'searchPrincipals'] } },
    options: [
      { name: 'All', value: 0 },
      { name: 'Users', value: 1 },
      { name: 'Distribution Lists', value: 2 },
      { name: 'Security Groups', value: 4 },
      { name: 'SharePoint Groups', value: 8 },
    ],
    default: 0,
    description: 'Type of principal to search for',
  },
  {
    displayName: 'Max Results',
    name: 'maxResults',
    type: 'number',
    default: 10,
    displayOptions: { show: { resource: ['utility'], operation: ['searchPrincipals'] } },
    description: 'Maximum number of results',
  },
  {
    displayName: 'Simplify Output',
    name: 'simplify',
    type: 'boolean',
    default: true,
    displayOptions: { show: { resource: ['features', 'recycleBin', 'hubsites', 'subscriptions', 'userCustomActions', 'fields', 'forms', 'relatedItems', 'columnDefaults', 'regionalSettings', 'utility'] } },
    description: 'Whether to simplify the output',
  },
];

export async function handleAdvanced(
  this: IExecuteFunctions,
  resource: string,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  switch (resource) {
    case 'features':
      return handleFeatures.call(this, operation, i, simplify);
    case 'recycleBin':
      return handleRecycleBin.call(this, operation, i, simplify);
    case 'hubsites':
      return handleHubsites.call(this, operation, i, simplify);
    case 'subscriptions':
      return handleSubscriptions.call(this, operation, i);
    case 'userCustomActions':
      return handleUserCustomActions.call(this, operation, i, simplify);
    case 'fields':
      return handleFields.call(this, operation, i, simplify);
    case 'forms':
      return handleForms.call(this, operation, i, simplify);
    case 'relatedItems':
      return handleRelatedItems.call(this, operation, i, simplify);
    case 'columnDefaults':
      return handleColumnDefaults.call(this, operation, i);
    case 'regionalSettings':
      return handleRegionalSettings.call(this, operation, i, simplify);
    case 'utility':
      return handleUtility.call(this, operation, i);
    default:
      throw new Error(`Resource "${resource}" not supported in advanced handler`);
  }
}

async function handleFeatures(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  switch (operation) {
    case 'getAllWeb': {
      const response = await sharePointApiRequestAllItems.call(this, 'GET', '/web/features?$select=DefinitionId,DisplayName,Enabled');
      return simplify ? response : { results: response };
    }
    case 'getAllSite': {
      const response = await sharePointApiRequestAllItems.call(this, 'GET', '/site/features?$select=DefinitionId,DisplayName,Enabled');
      return simplify ? response : { results: response };
    }
    case 'activateWeb': {
      const featureId = this.getNodeParameter('featureId', i) as string;
      await sharePointApiRequest.call(this, 'POST', '/web/features/add', { featureId });
      return { success: true, message: `Feature ${featureId} activated on web` };
    }
    case 'activateSite': {
      const featureId = this.getNodeParameter('featureId', i) as string;
      await sharePointApiRequest.call(this, 'POST', '/site/features/add', { featureId });
      return { success: true, message: `Feature ${featureId} activated on site` };
    }
    case 'deactivateWeb': {
      const featureId = this.getNodeParameter('featureId', i) as string;
      await sharePointApiRequest.call(this, 'DELETE', `/web/features('${featureId}')`);
      return { success: true, message: `Feature ${featureId} deactivated on web` };
    }
    case 'deactivateSite': {
      const featureId = this.getNodeParameter('featureId', i) as string;
      await sharePointApiRequest.call(this, 'DELETE', `/site/features('${featureId}')`);
      return { success: true, message: `Feature ${featureId} deactivated on site` };
    }
    default:
      throw new Error(`Operation "${operation}" not supported for features`);
  }
}

async function handleRecycleBin(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  _simplify: boolean,
): Promise<any> {
  switch (operation) {
    case 'getAll': {
      const response = await sharePointApiRequestAllItems.call(this, 'GET', '/web/recyclebin?$select=Id,Title,DeletedBy,DeletedDate,DirName,ItemType,Size');
      return response;
    }
    case 'restore': {
      const itemId = this.getNodeParameter('recycleItemId', i) as string;
      await sharePointApiRequest.call(this, 'POST', `/web/recyclebin/restore('${itemId}')`);
      return { success: true, message: `Item ${itemId} restored from recycle bin` };
    }
    case 'delete': {
      const itemId = this.getNodeParameter('recycleItemId', i) as string;
      await sharePointApiRequest.call(this, 'POST', `/web/recyclebin/delete('${itemId}')`);
      return { success: true, message: `Item ${itemId} permanently deleted from recycle bin` };
    }
    default:
      throw new Error(`Operation "${operation}" not supported for recycleBin`);
  }
}

async function handleHubsites(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  switch (operation) {
    case 'getAll': {
      const response = await sharePointApiRequestAllItems.call(this, 'GET', '/_api/hubsites?$select=ID,Title,Description,SiteUrl,LogoUrl');
      return simplify ? response : { results: response };
    }
    case 'get': {
      const hubId = this.getNodeParameter('hubSiteId', i) as string;
      const response = await sharePointApiRequest.call(this, 'GET', `/_api/hubsites('${hubId}')`);
      return simplify ? [response] : response;
    }
    case 'register': {
      const hubId = this.getNodeParameter('hubSiteId', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', '/_api/hubsites/register', { siteId: hubId });
      return { success: true, message: 'Hub site registered', details: response };
    }
    case 'unregister': {
      const hubId = this.getNodeParameter('hubSiteId', i) as string;
      await sharePointApiRequest.call(this, 'POST', `/_api/hubsites/unregister('${hubId}')`);
      return { success: true, message: 'Hub site unregistered' };
    }
    case 'syncToHub': {
      const hubId = this.getNodeParameter('hubSiteId', i) as string;
      const targetUrl = this.getNodeParameter('targetSiteUrl', i) as string;
      await sharePointApiRequest.call(this, 'POST', '/_api/site/joinHubSite', { hubSiteId: hubId, siteUrl: targetUrl });
      return { success: true, message: `Site synced to hub ${hubId}` };
    }
    case 'unsyncFromHub': {
      await sharePointApiRequest.call(this, 'POST', '/_api/site/unjoinHubSite');
      return { success: true, message: 'Site unsynced from hub' };
    }
    default:
      throw new Error(`Operation "${operation}" not supported for hubsites`);
  }
}

async function handleSubscriptions(
  this: IExecuteFunctions,
  operation: string,
  i: number,
): Promise<any> {
  const listId = this.getNodeParameter('listIdentifier', i) as string;
  const listEndpoint = `/lists/getByTitle('${listId.replace(/'/g, "''")}')`;

  switch (operation) {
    case 'getAll': {
      const response = await sharePointApiRequestAllItems.call(this, 'GET', `${listEndpoint}/subscriptions?$select=Id,NotificationUrl,ExpirationDateTime,Resource`);
      return { results: response };
    }
    case 'add': {
      const notificationUrl = this.getNodeParameter('notificationUrl', i) as string;
      const expirationDate = this.getNodeParameter('expirationDate', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', `${listEndpoint}/subscriptions`, {
        resource: listEndpoint,
        notificationUrl,
        expirationDateTime: new Date(expirationDate).toISOString(),
      });
      return { success: true, message: 'Subscription added', details: response };
    }
    case 'update': {
      const subId = this.getNodeParameter('subscriptionId', i) as string;
      const notificationUrl = this.getNodeParameter('notificationUrl', i) as string;
      const expirationDate = this.getNodeParameter('expirationDate', i) as string;
      await sharePointApiRequest.call(this, 'PATCH', `${listEndpoint}/subscriptions('${subId}')`, {
        notificationUrl,
        expirationDateTime: new Date(expirationDate).toISOString(),
      });
      return { success: true, message: 'Subscription updated' };
    }
    case 'delete': {
      const subId = this.getNodeParameter('subscriptionId', i) as string;
      await sharePointApiRequest.call(this, 'DELETE', `${listEndpoint}/subscriptions('${subId}')`);
      return { success: true, message: 'Subscription deleted' };
    }
    default:
      throw new Error(`Operation "${operation}" not supported for subscriptions`);
  }
}

async function handleUserCustomActions(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  const isSite = operation.includes('Site');
  const scope = isSite ? '/site' : '/web';

  switch (operation) {
    case 'getAllWeb':
    case 'getAllSite': {
      const response = await sharePointApiRequestAllItems.call(this, 'GET', `${scope}/usercustomactions?$select=Id,Name,Title,Location,ScriptBlock,ScriptSrc,Sequence,RegistrationId`);
      return simplify ? response : { results: response };
    }
    case 'get': {
      const actionId = this.getNodeParameter('customActionId', i) as string;
      const response = await sharePointApiRequest.call(this, 'GET', `${scope}/usercustomactions('${actionId}')`);
      return simplify ? [response] : response;
    }
    case 'add': {
      const title = this.getNodeParameter('customActionTitle', i) as string;
      const location = this.getNodeParameter('customActionLocation', i) as string;
      const scriptBlock = this.getNodeParameter('scriptBlock', i, '') as string;
      const scriptSrc = this.getNodeParameter('scriptSrc', i, '') as string;
      const sequence = this.getNodeParameter('sequence', i, 0) as number;
      const body: IDataObject = { Title: title, Location: location, Sequence: sequence };
      if (scriptBlock) body.ScriptBlock = scriptBlock;
      if (scriptSrc) body.ScriptSrc = scriptSrc;
      const response = await sharePointApiRequest.call(this, 'POST', `${scope}/usercustomactions`, body);
      return simplify ? [response] : response;
    }
    case 'remove': {
      const actionId = this.getNodeParameter('customActionId', i) as string;
      await sharePointApiRequest.call(this, 'DELETE', `${scope}/usercustomactions('${actionId}')`);
      return { success: true, message: `Custom action ${actionId} removed` };
    }
    default:
      throw new Error(`Operation "${operation}" not supported for userCustomActions`);
  }
}

async function handleFields(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  const isSite = operation.includes('Site');
  const scope = isSite ? '/site/rootweb' : '/web';
  const baseOp = operation.replace('AllWeb', '').replace('AllSite', '').replace('Web', '').replace('Site', '');

  switch (baseOp || operation) {
    case 'getAll':
    case '': {
      const response = await sharePointApiRequestAllItems.call(this, 'GET', `${scope}/fields?$select=Title,InternalName,TypeDisplayName,Required,Hidden,FieldTypeKind,Group`);
      return simplify ? response : { results: response };
    }

    case 'addText': {
      const displayName = this.getNodeParameter('fieldDisplayName', i) as string;
      const internalName = this.getNodeParameter('fieldInternalName', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', `${scope}/fields`, {
        FieldTypeKind: 2,
        Title: displayName,
        InternalName: internalName,
        StaticName: internalName,
      });
      return simplify ? [response] : response;
    }

    case 'addNote': {
      const displayName = this.getNodeParameter('fieldDisplayName', i) as string;
      const internalName = this.getNodeParameter('fieldInternalName', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', `${scope}/fields`, {
        FieldTypeKind: 3,
        Title: displayName,
        InternalName: internalName,
        StaticName: internalName,
        NoteType: 'Text',
      });
      return simplify ? [response] : response;
    }

    case 'addNumber': {
      const displayName = this.getNodeParameter('fieldDisplayName', i) as string;
      const internalName = this.getNodeParameter('fieldInternalName', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', `${scope}/fields`, {
        FieldTypeKind: 9,
        Title: displayName,
        InternalName: internalName,
        StaticName: internalName,
      });
      return simplify ? [response] : response;
    }

    case 'addChoice': {
      const displayName = this.getNodeParameter('fieldDisplayName', i) as string;
      const internalName = this.getNodeParameter('fieldInternalName', i) as string;
      const choices = JSON.parse(this.getNodeParameter('choices', i) as string);
      const response = await sharePointApiRequest.call(this, 'POST', `${scope}/fields`, {
        FieldTypeKind: 6,
        Title: displayName,
        InternalName: internalName,
        StaticName: internalName,
        Choices: { results: choices },
      });
      return simplify ? [response] : response;
    }

    case 'addBoolean': {
      const displayName = this.getNodeParameter('fieldDisplayName', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', `${scope}/fields`, {
        FieldTypeKind: 8,
        Title: displayName,
        InternalName: displayName.replace(/\s+/g, '_x0020_'),
      });
      return simplify ? [response] : response;
    }

    case 'addDateTime': {
      const displayName = this.getNodeParameter('fieldDisplayName', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', `${scope}/fields`, {
        FieldTypeKind: 4,
        Title: displayName,
        InternalName: displayName.replace(/\s+/g, '_x0020_'),
      });
      return simplify ? [response] : response;
    }

    case 'addCurrency': {
      const displayName = this.getNodeParameter('fieldDisplayName', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', `${scope}/fields`, {
        FieldTypeKind: 10,
        Title: displayName,
        InternalName: displayName.replace(/\s+/g, '_x0020_'),
      });
      return simplify ? [response] : response;
    }

    case 'addLookup': {
      const displayName = this.getNodeParameter('fieldDisplayName', i) as string;
      const internalName = this.getNodeParameter('fieldInternalName', i) as string;
      const lookupListId = this.getNodeParameter('lookupListId', i) as string;
      const lookupFieldName = this.getNodeParameter('lookupFieldName', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', `${scope}/fields`, {
        FieldTypeKind: 7,
        Title: displayName,
        InternalName: internalName,
        StaticName: internalName,
        LookupList: lookupListId,
        LookupField: lookupFieldName,
      });
      return simplify ? [response] : response;
    }

    default:
      throw new Error(`Operation "${operation}" not supported for fields`);
  }
}

async function handleForms(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  const listId = this.getNodeParameter('listIdentifier', i) as string;
  const listEndpoint = `/lists/getByTitle('${listId.replace(/'/g, "''")}')`;

  switch (operation) {
    case 'getAll': {
      const response = await sharePointApiRequestAllItems.call(this, 'GET', `${listEndpoint}/forms?$select=Id,ServerRelativeUrl,FormType,Title`);
      return simplify ? response : { results: response };
    }
    case 'get': {
      const formId = this.getNodeParameter('formId', i) as string;
      const response = await sharePointApiRequest.call(this, 'GET', `${listEndpoint}/forms('${formId}')`);
      return simplify ? [response] : response;
    }
    default:
      throw new Error(`Operation "${operation}" not supported for forms`);
  }
}

async function handleRelatedItems(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  const listId = this.getNodeParameter('listIdentifier', i) as string;
  const itemId = this.getNodeParameter('itemId', i) as number;
  const listEndpoint = `/lists/getByTitle('${listId.replace(/'/g, "''")}')`;

  switch (operation) {
    case 'get': {
      const response = await sharePointApiRequest.call(this, 'GET', `${listEndpoint}/items(${itemId})/getrelateditems`);
      const data = response as IDataObject;
      return simplify ? (data.results || [response]) : response;
    }
    default:
      throw new Error(`Operation "${operation}" not supported for relatedItems`);
  }
}

async function handleColumnDefaults(
  this: IExecuteFunctions,
  operation: string,
  i: number,
): Promise<any> {
  const listId = this.getNodeParameter('listIdentifier', i) as string;
  const folderPath = this.getNodeParameter('folderPath', i) as string;
  const listEndpoint = `/lists/getByTitle('${listId.replace(/'/g, "''")}')`;

  switch (operation) {
    case 'get': {
      const encodedPath = folderPath.split('/').map(s => encodeURIComponent(s)).join('/');
      const response = await sharePointApiRequest.call(this, 'GET', `${listEndpoint}/getFolderByServerRelativeUrl('${encodedPath}')/defaultColumnValues`);
      return response;
    }
    case 'set': {
      const defaultsJson = this.getNodeParameter('columnDefaultsJson', i) as string;
      const defaults = JSON.parse(defaultsJson) as IDataObject;
      const folderBody: IDataObject = { ...defaults };
      const encodedPath = folderPath.split('/').map(s => encodeURIComponent(s)).join('/');
      await sharePointApiRequest.call(this, 'MERGE', `${listEndpoint}/getFolderByServerRelativeUrl('${encodedPath}')`, folderBody);
      return { success: true, message: 'Column defaults set' };
    }
    default:
      throw new Error(`Operation "${operation}" not supported for columnDefaults`);
  }
}

async function handleRegionalSettings(
  this: IExecuteFunctions,
  operation: string,
  _i: number,
  simplify: boolean,
): Promise<any> {
  switch (operation) {
    case 'get': {
      const response = await sharePointApiRequest.call(this, 'GET', '/web/regionalsettings?$select=LocaleId,Time24,TimeZone,FirstDayOfWeek,WorkDayStartHour,WorkDayEndHour');
      return simplify ? [response] : response;
    }
    default:
      throw new Error(`Operation "${operation}" not supported for regionalSettings`);
  }
}

async function handleUtility(
  this: IExecuteFunctions,
  operation: string,
  i: number,
): Promise<any> {
  switch (operation) {
    case 'sendEmail': {
      const to = JSON.parse(this.getNodeParameter('emailTo', i) as string);
      const cc = JSON.parse(this.getNodeParameter('emailCc', i, '[]') as string);
      const subject = this.getNodeParameter('emailSubject', i) as string;
      const body = this.getNodeParameter('emailBody', i) as string;
      const emailBody: IDataObject = {
        properties: {
          __metadata: { type: 'SP.Utilities.EmailProperties' },
          From: '',
          To: { results: to },
          Cc: { results: cc },
          Subject: subject,
          Body: body,
        },
      };
      await sharePointApiRequest.call(this, 'POST', '/_api/SP.Utilities.Utility.SendEmail', emailBody);
      return { success: true, message: 'Email sent' };
    }

    case 'getCurrentUserEmail': {
      const response = await sharePointApiRequest.call(this, 'GET', '/_api/SP.Utilities.Utility.GetCurrentUserEmailAddresses');
      return { emailAddresses: response };
    }

    case 'resolvePrincipal': {
      const input = this.getNodeParameter('searchInput', i) as string;
      const principalType = this.getNodeParameter('principalType', i, 0) as number;
      const response = await sharePointApiRequest.call(this, 'GET', `/_api/SP.Utilities.Utility.ResolvePrincipal(input=@s,scopes=15,sources@t=@s)?@s='${encodeURIComponent(input)}'&@t=${principalType}`);
      return { resolved: response };
    }

    case 'searchPrincipals': {
      const input = this.getNodeParameter('searchInput', i) as string;
      const principalType = this.getNodeParameter('principalType', i, 0) as number;
      const maxResults = this.getNodeParameter('maxResults', i, 10) as number;
      const response = await sharePointApiRequest.call(this, 'GET', `/_api/SP.Utilities.Utility.SearchPrincipals(input=@s,scopes=15,sources@t=@s,maxResults=${maxResults})?@s='${encodeURIComponent(input)}'&@t=${principalType}`);
      const data = response as IDataObject;
      return data.results || [response];
    }

    default:
      throw new Error(`Operation "${operation}" not supported for utility`);
  }
}
