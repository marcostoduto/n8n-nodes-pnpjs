import {
  IExecuteFunctions,
  IHookFunctions,
  ILoadOptionsFunctions,
  IWebhookFunctions,
  IDataObject,
  IHttpRequestOptions,
  NodeApiError,
} from 'n8n-workflow';

export interface ISpCredentials {
  siteUrl: string;
  authMethod: string;
  tenantId?: string;
  clientId?: string;
  clientSecret?: string;
  accessToken?: string;
}

export async function getSharePointAccessToken(
  this: IExecuteFunctions | IHookFunctions | ILoadOptionsFunctions | IWebhookFunctions,
): Promise<string> {
  const credentials = await this.getCredentials('pnpJsApi') as unknown as ISpCredentials;

  if (credentials.authMethod === 'accessToken') {
    return credentials.accessToken as string;
  }

  const tenantId = credentials.tenantId;
  const clientId = credentials.clientId;
  const clientSecret = credentials.clientSecret;
  const siteUrl = credentials.siteUrl;

  const urlObj = new URL(siteUrl);
  const hostname = urlObj.hostname;
  const scope = `https://${hostname}/.default`;

  const tokenEndpoint = `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`;

  const body = new URLSearchParams({
    client_id: clientId as string,
    client_secret: clientSecret as string,
    scope,
    grant_type: 'client_credentials',
  });

  const options: IHttpRequestOptions = {
    method: 'POST',
    url: tokenEndpoint,
    body: body.toString(),
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
    },
    json: false,
  };

  const response = await this.helpers.httpRequest(options);
  let parsed: IDataObject;
  try {
    parsed = typeof response === 'string' ? JSON.parse(response) : response;
  } catch {
    throw new NodeApiError(this.getNode(), {
      message: 'Failed to acquire SharePoint access token',
      description: 'Invalid response from token endpoint',
    });
  }

  if (parsed.error) {
    throw new NodeApiError(this.getNode(), {
      message: `Token acquisition failed: ${parsed.error_description || parsed.error}`,
      description: JSON.stringify(parsed),
    });
  }

  return parsed.access_token as string;
}

export async function getFormDigest(
  this: IExecuteFunctions | IHookFunctions | ILoadOptionsFunctions | IWebhookFunctions,
  siteUrl: string,
  accessToken: string,
): Promise<string> {
  const cleanUrl = siteUrl.replace(/\/+$/, '');
  const options: IHttpRequestOptions = {
    method: 'POST',
    url: `${cleanUrl}/_api/contextinfo`,
    headers: {
      Accept: 'application/json',
      Authorization: `Bearer ${accessToken}`,
    },
  };

  const response = await this.helpers.httpRequest(options);
  const respData = response as IDataObject;
  const d = respData.d as IDataObject | undefined;
  if (d) {
    const ctxInfo = d.GetContextWebInformation as IDataObject | undefined;
    return (ctxInfo?.FormDigestValue as string) || '';
  }
  return '';
}

export async function sharePointApiRequest(
  this: IExecuteFunctions | ILoadOptionsFunctions | IHookFunctions | IWebhookFunctions,
  method: string,
  endpoint: string,
  body?: IDataObject,
  qs?: IDataObject,
  binaryResponse = false,
): Promise<any> {
  const credentials = await this.getCredentials('pnpJsApi') as unknown as ISpCredentials;
  const siteUrl = credentials.siteUrl.replace(/\/+$/, '');
  const accessToken = await getSharePointAccessToken.call(this);

  const url = `${siteUrl}/_api${endpoint}`;

  const headers: IDataObject = {
    Accept: 'application/json',
    Authorization: `Bearer ${accessToken}`,
  };

  if (['POST', 'PUT', 'PATCH', 'MERGE'].includes(method) && body) {
    const digest = await getFormDigest.call(this, siteUrl, accessToken);
    headers['X-RequestDigest'] = digest;
    headers['Content-Type'] = 'application/json;odata=verbose';
  }

  if (method === 'MERGE') {
    headers['X-HTTP-Method'] = 'MERGE';
    method = 'POST';
  }

  const options: IHttpRequestOptions = {
    method: method as any,
    url,
    headers,
    json: !binaryResponse,
  };

  if (body) {
    options.body = body;
  }

  if (qs) {
    const queryString = Object.entries(qs)
      .map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(String(v))}`)
      .join('&');
    options.url = `${url}?${queryString}`;
  }

  try {
    const response = await this.helpers.httpRequest(options);

    if (binaryResponse) {
      return response;
    }

    const data = response as IDataObject;
    if (data && data.d) {
      return data.d;
    }

    return data;
  } catch (error: any) {
    if (error instanceof NodeApiError) {
      throw error;
    }

    let message = 'SharePoint API request failed';
    let description = error.message || '';

    if (error.response) {
      const status = error.response.status;
      const statusText = error.response.statusText || '';
      message = `HTTP ${status}: ${statusText}`;

      let responseData = error.response.data;
      if (typeof responseData === 'string') {
        try {
          responseData = JSON.parse(responseData);
        } catch (e) {
          // ignore parse error, use raw string
        }
      }

      if (responseData && (responseData as IDataObject).error) {
        const apiError = (responseData as IDataObject).error as IDataObject;
        const msg = apiError.message as IDataObject | string | undefined;
        const msgValue = typeof msg === 'object' ? (msg as IDataObject).value : msg;
        description = `${msgValue || JSON.stringify(responseData)}`;
      } else {
        description = JSON.stringify(responseData);
      }
    } else if (error.code === 'ECONNREFUSED') {
      message = 'Connection refused - SharePoint server is unreachable';
      description = `Unable to connect to ${url}`;
    } else if (error.code === 'ENOTFOUND') {
      message = 'Host not found - Invalid URL or DNS issue';
      description = `Cannot resolve hostname: ${siteUrl}`;
    } else if (error.code === 'ETIMEDOUT') {
      message = 'Connection timeout - Server is not responding';
      description = 'Request timed out';
    }

    throw new NodeApiError(this.getNode(), {
      message,
      description,
      httpCode: error.response?.status,
    });
  }
}

export async function sharePointApiRequestAllItems(
  this: IExecuteFunctions | ILoadOptionsFunctions,
  method: string,
  endpoint: string,
  body?: IDataObject,
  qs?: IDataObject,
): Promise<any[]> {
  const allItems: any[] = [];

  const response = await sharePointApiRequest.call(this, method, endpoint, body, qs);

  const data = response as IDataObject;
  const results = data.results || data;

  if (Array.isArray(results)) {
    allItems.push(...results);
  } else {
    return [results];
  }

  return allItems;
}

export function buildListEndpoint(listIdentifier: string): string {
  if (listIdentifier.startsWith("'") || listIdentifier.startsWith('guid')) {
    return `/lists(${listIdentifier})`;
  }
  if (/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(listIdentifier)) {
    return `/lists(guid'${listIdentifier}')`;
  }
  return `/lists/getByTitle('${encodeURIComponent(listIdentifier).replace(/'/g, "''")}')`;
}
