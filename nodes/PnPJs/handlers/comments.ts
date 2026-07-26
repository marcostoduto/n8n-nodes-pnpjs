import { IExecuteFunctions, IDataObject, INodeProperties } from 'n8n-workflow';
import { sharePointApiRequest } from '../GenericFunctions';

export const commentsProperties: INodeProperties[] = [
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['comment'] } },
    options: [
      { name: 'Get All', value: 'getAll', action: 'Get all comments', description: 'Get all comments for an item' },
      { name: 'Add', value: 'add', action: 'Add comment', description: 'Add a comment to an item' },
      { name: 'Delete', value: 'delete', action: 'Delete comment', description: 'Delete a comment' },
      { name: 'Like', value: 'like', action: 'Like comment', description: 'Like a comment' },
      { name: 'Unlike', value: 'unlike', action: 'Unlike comment', description: 'Unlike a comment' },
      { name: 'Reply', value: 'reply', action: 'Reply to comment', description: 'Reply to a comment' },
      { name: 'Get Replies', value: 'getReplies', action: 'Get replies', description: 'Get replies to a comment' },
    ],
    default: 'getAll',
  },
  {
    displayName: 'List Identifier',
    name: 'listIdentifier',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['comment'] } },
    description: 'List title or GUID',
  },
  {
    displayName: 'Item ID',
    name: 'itemId',
    type: 'number',
    default: 0,
    required: true,
    displayOptions: { show: { resource: ['comment'] } },
    description: 'ID of the list item',
  },
  {
    displayName: 'Comment ID',
    name: 'commentId',
    type: 'number',
    default: 0,
    required: true,
    displayOptions: { show: { resource: ['comment'], operation: ['delete', 'like', 'unlike', 'reply', 'getReplies'] } },
    description: 'ID of the comment',
  },
  {
    displayName: 'Comment Text',
    name: 'commentText',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['comment'], operation: ['add', 'reply'] } },
    description: 'The comment text content',
  },
  {
    displayName: 'Simplify Output',
    name: 'simplify',
    type: 'boolean',
    default: true,
    displayOptions: { show: { resource: ['comment'] } },
    description: 'Whether to simplify the output',
  },
];

export async function handleComment(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  const listId = this.getNodeParameter('listIdentifier', i) as string;
  const itemId = this.getNodeParameter('itemId', i) as number;
  const listEndpoint = `/lists/getByTitle('${listId.replace(/'/g, "''")}')`;
  const itemEndpoint = `${listEndpoint}/items(${itemId})`;

  switch (operation) {
    case 'getAll': {
      const response = await sharePointApiRequest.call(this, 'GET', `${itemEndpoint}/comments?$orderby=createdDate desc`);
      const data = response as IDataObject;
      const results = data.results || [response];
      return simplify ? results : { results };
    }

    case 'add': {
      const text = this.getNodeParameter('commentText', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', `${itemEndpoint}/comments`, { text });
      return simplify ? [response] : response;
    }

    case 'delete': {
      const commentId = this.getNodeParameter('commentId', i) as number;
      await sharePointApiRequest.call(this, 'DELETE', `${itemEndpoint}/comments(${commentId})`);
      return { success: true, message: `Comment ${commentId} deleted` };
    }

    case 'like': {
      const commentId = this.getNodeParameter('commentId', i) as number;
      await sharePointApiRequest.call(this, 'POST', `${itemEndpoint}/comments(${commentId})/like`);
      return { success: true, message: `Comment ${commentId} liked` };
    }

    case 'unlike': {
      const commentId = this.getNodeParameter('commentId', i) as number;
      await sharePointApiRequest.call(this, 'POST', `${itemEndpoint}/comments(${commentId})/unlike`);
      return { success: true, message: `Comment ${commentId} unliked` };
    }

    case 'reply': {
      const commentId = this.getNodeParameter('commentId', i) as number;
      const text = this.getNodeParameter('commentText', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', `${itemEndpoint}/comments(${commentId})/comments`, { text });
      return simplify ? [response] : response;
    }

    case 'getReplies': {
      const commentId = this.getNodeParameter('commentId', i) as number;
      const response = await sharePointApiRequest.call(this, 'GET', `${itemEndpoint}/comments(${commentId})/comments`);
      const data = response as IDataObject;
      const results = data.results || [response];
      return simplify ? results : { results };
    }

    default:
      throw new Error(`Operation "${operation}" not supported for comment`);
  }
}
