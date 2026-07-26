import { ICredentialTestRequest, ICredentialType, INodeProperties } from 'n8n-workflow';

export class PnPJsApi implements ICredentialType {
  name = 'pnpJsApi';
  displayName = 'PnPJS SharePoint API';
  documentationUrl = 'https://pnp.github.io/pnpjs/';
  properties: INodeProperties[] = [
    {
      displayName: 'SharePoint Site URL',
      name: 'siteUrl',
      type: 'string',
      default: '',
      placeholder: 'https://tenant.sharepoint.com/sites/mysite',
      required: true,
      description: 'Full URL of the SharePoint site, including the site path if applicable',
    },
    {
      displayName: 'Authentication Method',
      name: 'authMethod',
      type: 'options',
      options: [
        {
          name: 'App-Only (Client Credentials)',
          value: 'appOnly',
          description: 'Uses Microsoft Entra ID app registration with client credentials flow',
        },
        {
          name: 'Access Token',
          value: 'accessToken',
          description: 'Directly provide an OAuth 2.0 access token',
        },
      ],
      default: 'appOnly',
      description: 'How to authenticate with SharePoint',
    },
    {
      displayName: 'Tenant ID',
      name: 'tenantId',
      type: 'string',
      default: '',
      required: true,
      displayOptions: { show: { authMethod: ['appOnly'] } },
      description: 'Microsoft Entra ID (Azure AD) tenant ID',
    },
    {
      displayName: 'Client ID',
      name: 'clientId',
      type: 'string',
      default: '',
      required: true,
      displayOptions: { show: { authMethod: ['appOnly'] } },
      description: 'Application (client) ID of the app registration',
    },
    {
      displayName: 'Client Secret',
      name: 'clientSecret',
      type: 'string',
      typeOptions: { password: true },
      default: '',
      required: true,
      displayOptions: { show: { authMethod: ['appOnly'] } },
      description: 'Client secret value from the app registration',
    },
    {
      displayName: 'Access Token',
      name: 'accessToken',
      type: 'string',
      typeOptions: { password: true },
      default: '',
      required: true,
      displayOptions: { show: { authMethod: ['accessToken'] } },
      description: 'OAuth 2.0 access token for SharePoint. Must have appropriate permissions.',
    },
  ];

  test: ICredentialTestRequest = {
    request: {
      baseURL: '={{$credentials.siteUrl.replace(/\\/+$/, "")}}',
      url: '/_api/web?$select=Title,Url',
      method: 'GET',
      headers: {
        Accept: 'application/json',
      },
    },
  };
}
