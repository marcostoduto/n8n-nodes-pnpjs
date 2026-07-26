import { IExecuteFunctions, IDataObject, INodeProperties } from 'n8n-workflow';
import { sharePointApiRequest } from '../GenericFunctions';

export const attachmentsProperties: INodeProperties[] = [
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['attachment'] } },
    options: [
      { name: 'Get All', value: 'getAll', action: 'Get all attachments', description: 'Get all attachments for an item' },
      { name: 'Get', value: 'get', action: 'Get attachment', description: 'Get an attachment by filename' },
      { name: 'Add', value: 'add', action: 'Add attachment', description: 'Add an attachment to an item' },
      { name: 'Update Content', value: 'update', action: 'Update attachment content', description: 'Update attachment content' },
      { name: 'Delete', value: 'delete', action: 'Delete attachment', description: 'Delete an attachment' },
      { name: 'Recycle', value: 'recycle', action: 'Recycle attachment', description: 'Recycle an attachment' },
    ],
    default: 'getAll',
  },
  {
    displayName: 'List Identifier',
    name: 'listIdentifier',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['attachment'] } },
    description: 'List title or GUID',
  },
  {
    displayName: 'Item ID',
    name: 'itemId',
    type: 'number',
    default: 0,
    required: true,
    displayOptions: { show: { resource: ['attachment'] } },
    description: 'ID of the list item',
  },
  {
    displayName: 'Attachment File Name',
    name: 'fileName',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['attachment'], operation: ['get', 'update', 'delete', 'recycle'] } },
    description: 'Name of the attachment file',
  },
  {
    displayName: 'Attachment Content',
    name: 'attachmentContent',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['attachment'], operation: ['add', 'update'] } },
    description: 'Content of the attachment (text content for small files, or use binary for binary files)',
  },
  {
    displayName: 'Binary Property',
    name: 'binaryPropertyName',
    type: 'string',
    default: 'data',
    displayOptions: { show: { resource: ['attachment'], operation: ['add', 'update'] } },
    description: 'Name of the binary property containing the file data (for binary files)',
  },
  {
    displayName: 'Use Binary Data',
    name: 'useBinary',
    type: 'boolean',
    default: false,
    displayOptions: { show: { resource: ['attachment'], operation: ['add', 'update'] } },
    description: 'Whether to upload from binary data instead of text content',
  },
  {
    displayName: 'Simplify Output',
    name: 'simplify',
    type: 'boolean',
    default: true,
    displayOptions: { show: { resource: ['attachment'] } },
    description: 'Whether to simplify the output',
  },
];

export async function handleAttachment(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  const listId = this.getNodeParameter('listIdentifier', i) as string;
  const itemId = this.getNodeParameter('itemId', i) as number;
  const listEndpoint = `/lists/getByTitle('${listId.replace(/'/g, "''")}')`;
  const baseEndpoint = `${listEndpoint}/items(${itemId})/AttachmentFiles`;

  switch (operation) {
    case 'getAll': {
      const response = await sharePointApiRequest.call(this, 'GET', `${baseEndpoint}?$select=FileName,ServerRelativeUrl,Id,TimeCreated`);
      const data = response as IDataObject;
      const results = data.results || [response];
      return simplify ? results : { results };
    }

    case 'get': {
      const fileName = this.getNodeParameter('fileName', i) as string;
      const response = await sharePointApiRequest.call(this, 'GET', `${baseEndpoint}/getByName('${fileName}')`);
      return simplify ? [response] : response;
    }

    case 'add': {
      const fileName = this.getNodeParameter('fileName', i) as string;
      const useBinary = this.getNodeParameter('useBinary', i, false) as boolean;

      let content: string;
      if (useBinary) {
        const binaryProp = this.getNodeParameter('binaryPropertyName', i) as string;
        const binaryData = await this.helpers.getBinaryDataBuffer(i, binaryProp);
        if (binaryData) {
          content = binaryData.toString('base64');
        } else {
          throw new Error('Binary data not found');
        }
      } else {
        content = this.getNodeParameter('attachmentContent', i) as string;
      }

      const response = await sharePointApiRequest.call(this, 'POST', baseEndpoint, {
        __metadata: { type: 'SP.Attachment' },
        FileName: fileName,
        content,
      });
      return simplify ? [response] : response;
    }

    case 'update': {
      const fileName = this.getNodeParameter('fileName', i) as string;
      const useBinary = this.getNodeParameter('useBinary', i, false) as boolean;

      let content: string;
      if (useBinary) {
        const binaryProp = this.getNodeParameter('binaryPropertyName', i) as string;
        const binaryData = await this.helpers.getBinaryDataBuffer(i, binaryProp);
        if (binaryData) {
          content = binaryData.toString('base64');
        } else {
          throw new Error('Binary data not found');
        }
      } else {
        content = this.getNodeParameter('attachmentContent', i) as string;
      }

      await sharePointApiRequest.call(this, 'PUT', `${baseEndpoint}/getByName('${fileName}')`, {
        __metadata: { type: 'SP.Attachment' },
        FileName: fileName,
        content,
      });
      return { success: true, message: `Attachment "${fileName}" updated` };
    }

    case 'delete': {
      const fileName = this.getNodeParameter('fileName', i) as string;
      await sharePointApiRequest.call(this, 'DELETE', `${baseEndpoint}/getByName('${fileName}')`);
      return { success: true, message: `Attachment "${fileName}" deleted` };
    }

    case 'recycle': {
      const fileName = this.getNodeParameter('fileName', i) as string;
      await sharePointApiRequest.call(this, 'POST', `${baseEndpoint}/getByName('${fileName}')/recycle`);
      return { success: true, message: `Attachment "${fileName}" recycled` };
    }

    default:
      throw new Error(`Operation "${operation}" not supported for attachment`);
  }
}
