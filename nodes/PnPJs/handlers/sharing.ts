import { IExecuteFunctions, IDataObject, INodeProperties } from 'n8n-workflow';
import { sharePointApiRequest } from '../GenericFunctions';

export const sharingProperties: INodeProperties[] = [
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['sharing'] } },
    options: [
      { name: 'Share', value: 'shareWith', action: 'Share with user', description: 'Share a resource with a user/group' },
      { name: 'Get Share Link', value: 'getShareLink', action: 'Get sharing link', description: 'Create/get a sharing link' },
      { name: 'Unshare', value: 'unshare', action: 'Unshare', description: 'Unshare a resource' },
      { name: 'Delete Sharing Link', value: 'deleteSharingLink', action: 'Delete sharing link', description: 'Delete a sharing link by kind' },
      { name: 'Check Permissions', value: 'checkPermissions', action: 'Check sharing permissions', description: 'Check sharing permissions for users' },
      { name: 'Get Sharing Info', value: 'getSharingInfo', action: 'Get sharing information', description: 'Get sharing information for a resource' },
      { name: 'Get Sharing Settings', value: 'getSharingSettings', action: 'Get sharing settings', description: 'Get object sharing settings' },
    ],
    default: 'shareWith',
  },
  {
    displayName: 'Target Type',
    name: 'shareTargetType',
    type: 'options',
    displayOptions: { show: { resource: ['sharing'] } },
    options: [
      { name: 'Web', value: 'web' },
      { name: 'Folder', value: 'folder' },
      { name: 'File', value: 'file' },
    ],
    default: 'file',
    description: 'Type of resource to share',
  },
  {
    displayName: 'Server Relative URL',
    name: 'serverRelativeUrl',
    type: 'string',
    default: '',
    required: true,
    placeholder: '/sites/mysite/Shared Documents/file.txt',
    displayOptions: { show: { resource: ['sharing'], shareTargetType: ['folder', 'file'] } },
    description: 'Server relative URL of the file or folder',
  },
  {
    displayName: 'User/Group Login Name',
    name: 'loginName',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['sharing'], operation: ['shareWith', 'checkPermissions'] } },
    placeholder: 'i:0#.f|membership|user@tenant.com',
    description: 'Login name of the user or group to share with',
  },
  {
    displayName: 'Share Role',
    name: 'shareRole',
    type: 'options',
    displayOptions: { show: { resource: ['sharing'], operation: ['shareWith'] } },
    options: [
      { name: 'View', value: 'view' },
      { name: 'Edit', value: 'edit' },
    ],
    default: 'view',
    description: 'Permission role to grant',
  },
  {
    displayName: 'Share Link Kind',
    name: 'shareLinkKind',
    type: 'options',
    displayOptions: { show: { resource: ['sharing'], operation: ['getShareLink', 'deleteSharingLink'] } },
    options: [
      { name: 'Anonymous View', value: 1 },
      { name: 'Anonymous Edit', value: 2 },
      { name: 'Organization View', value: 4 },
      { name: 'Organization Edit', value: 8 },
      { name: 'Flexible', value: 32 },
      { name: 'Direct', value: 0 },
    ],
    default: 1,
    description: 'Type of sharing link',
  },
  {
    displayName: 'Expiration Days',
    name: 'expirationDays',
    type: 'number',
    default: 0,
    displayOptions: { show: { resource: ['sharing'], operation: ['getShareLink'] } },
    description: 'Number of days until the link expires (0 = no expiration)',
  },
  {
    displayName: 'Email Subject',
    name: 'emailSubject',
    type: 'string',
    default: '',
    displayOptions: { show: { resource: ['sharing'], operation: ['shareWith'] } },
    description: 'Optional email subject for the sharing invitation',
  },
  {
    displayName: 'Send Email',
    name: 'sendEmail',
    type: 'boolean',
    default: false,
    displayOptions: { show: { resource: ['sharing'], operation: ['shareWith'] } },
    description: 'Whether to send an email notification',
  },
  {
    displayName: 'Simplify Output',
    name: 'simplify',
    type: 'boolean',
    default: true,
    displayOptions: { show: { resource: ['sharing'] } },
    description: 'Whether to simplify the output',
  },
];

export async function handleSharing(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  const targetType = this.getNodeParameter('shareTargetType', i) as string;
  const loginName = this.getNodeParameter('loginName', i, '') as string;
  const serverRelativeUrl = this.getNodeParameter('serverRelativeUrl', i, '') as string;

  let targetEndpoint: string;
  if (targetType === 'web') {
    targetEndpoint = '/web';
  } else if (targetType === 'folder') {
    const encoded = serverRelativeUrl.split('/').map(s => encodeURIComponent(s)).join('/');
    targetEndpoint = `/web/getFolderByServerRelativeUrl('${encoded}')`;
  } else {
    const encoded = serverRelativeUrl.split('/').map(s => encodeURIComponent(s)).join('/');
    targetEndpoint = `/web/getFileByServerRelativeUrl('${encoded}')`;
  }

  switch (operation) {
    case 'shareWith': {
      const role = this.getNodeParameter('shareRole', i, 'view') as string;
      const roleValue = role === 'edit' ? SharingRoleEdit : SharingRoleView;
      const sendEmail = this.getNodeParameter('sendEmail', i, false) as boolean;
      const emailSubject = this.getNodeParameter('emailSubject', i, '') as string;

      if (targetType === 'web') {
        const response = await sharePointApiRequest.call(this, 'POST', `/_api/web/shareweb`, {
          request: {
            peoplePickerInput: [{ Key: loginName }],
            roleValue,
            sendEmail,
            emailSubject: emailSubject || undefined,
          },
        });
        return simplify ? [response] : response;
      }

      const response = await sharePointApiRequest.call(this, 'POST', `${targetEndpoint}/sharewith`, {
        request: {
          peoplePickerInput: [{ Key: loginName }],
          roleValue,
          sendEmail,
          emailSubject: emailSubject || undefined,
        },
      });
      return simplify ? [response] : response;
    }

    case 'getShareLink': {
      const linkKind = this.getNodeParameter('shareLinkKind', i, 1) as number;
      const expirationDays = this.getNodeParameter('expirationDays', i, 0) as number;
      let body: IDataObject = { request: { linkKind } };
      if (expirationDays > 0) {
        const expDate = new Date();
        expDate.setDate(expDate.getDate() + expirationDays);
        body = { request: { linkKind, expiration: expDate.toISOString() } };
      }
      const response = await sharePointApiRequest.call(this, 'POST', `${targetEndpoint}/shareLink`, body);
      return simplify ? [response] : response;
    }

    case 'unshare': {
      const response = await sharePointApiRequest.call(this, 'POST', `${targetEndpoint}/unshare`);
      return { success: true, message: 'Resource unshared', details: response };
    }

    case 'deleteSharingLink': {
      const linkKind = this.getNodeParameter('shareLinkKind', i, 1) as number;
      const response = await sharePointApiRequest.call(this, 'POST', `${targetEndpoint}/deletesharinglinkbykind`, {
        linkKind,
      });
      return { success: true, message: 'Sharing link deleted', details: response };
    }

    case 'checkPermissions': {
      const response = await sharePointApiRequest.call(this, 'POST', `${targetEndpoint}/checksharingpermissions`, {
        users: [{ alias: loginName }],
      });
      const data = response as IDataObject;
      return simplify ? (data.results || [response]) : response;
    }

    case 'getSharingInfo': {
      const response = await sharePointApiRequest.call(this, 'POST', `${targetEndpoint}/getsharinginformation`, {
        request: { maxPrincipalsToReturn: 50 },
      });
      return simplify ? [response] : response;
    }

    case 'getSharingSettings': {
      const response = await sharePointApiRequest.call(this, 'POST', `${targetEndpoint}/getobjectsharingsettings`);
      return simplify ? [response] : response;
    }

    default:
      throw new Error(`Operation "${operation}" not supported for sharing`);
  }
}

const SharingRoleView = 'role: 1973741327';
const SharingRoleEdit = 'role: 1973741329';
