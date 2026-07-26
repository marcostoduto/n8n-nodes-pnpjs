import { IExecuteFunctions, INodeProperties } from 'n8n-workflow';
import { sharePointApiRequest, sharePointApiRequestAllItems } from '../GenericFunctions';

export const securityProperties: INodeProperties[] = [
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['security'] } },
    options: [
      { name: 'Get Role Assignments', value: 'getRoleAssignments', action: 'Get role assignments', description: 'Get role assignments on a securable' },
      { name: 'Add Role Assignment', value: 'addRoleAssignment', action: 'Add role assignment', description: 'Add a role assignment' },
      { name: 'Remove Role Assignment', value: 'removeRoleAssignment', action: 'Remove role assignment', description: 'Remove a role assignment' },
      { name: 'Get Role Definitions', value: 'getRoleDefinitions', action: 'Get role definitions', description: 'Get role definitions for the web' },
      { name: 'Get Role Definition', value: 'getRoleDefinition', action: 'Get role definition', description: 'Get a role definition by name' },
      { name: 'Break Role Inheritance', value: 'breakRoleInheritance', action: 'Break role inheritance', description: 'Break role inheritance on a securable' },
      { name: 'Reset Role Inheritance', value: 'resetRoleInheritance', action: 'Reset role inheritance', description: 'Reset role inheritance' },
      { name: 'Get User Permissions', value: 'getUserPermissions', action: 'Get user permissions', description: 'Get user effective permissions' },
      { name: 'Check User Permissions', value: 'checkUserPermissions', action: 'Check user permissions', description: 'Check if user has a permission' },
    ],
    default: 'getRoleAssignments',
  },
  {
    displayName: 'Securable Type',
    name: 'securableType',
    type: 'options',
    displayOptions: { show: { resource: ['security'] } },
    options: [
      { name: 'Web', value: 'web' },
      { name: 'List', value: 'list' },
      { name: 'List Item', value: 'item' },
    ],
    default: 'web',
    description: 'Type of securable object',
  },
  {
    displayName: 'List Identifier',
    name: 'listIdentifier',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['security'], securableType: ['list', 'item'] } },
    description: 'List title or GUID',
  },
  {
    displayName: 'Item ID',
    name: 'itemId',
    type: 'number',
    default: 0,
    required: true,
    displayOptions: { show: { resource: ['security'], securableType: ['item'] } },
    description: 'ID of the list item',
  },
  {
    displayName: 'Principal ID (User/Group ID)',
    name: 'principalId',
    type: 'number',
    default: 0,
    required: true,
    displayOptions: { show: { resource: ['security'], operation: ['addRoleAssignment', 'removeRoleAssignment'] } },
    description: 'ID of the user or group',
  },
  {
    displayName: 'Role Definition ID',
    name: 'roleDefId',
    type: 'number',
    default: 0,
    required: true,
    displayOptions: { show: { resource: ['security'], operation: ['addRoleAssignment', 'removeRoleAssignment'] } },
    description: 'ID of the role definition (e.g. 1073741829 for Full Control, 1073741827 for Edit, 1073741826 for Read)',
  },
  {
    displayName: 'Role Definition Name',
    name: 'roleDefName',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['security'], operation: ['getRoleDefinition'] } },
    description: 'Name of the role definition (e.g. "Full Control", "Read", "Edit")',
  },
  {
    displayName: 'Copy Role Assignments',
    name: 'copyRoleAssignments',
    type: 'boolean',
    default: true,
    displayOptions: { show: { resource: ['security'], operation: ['breakRoleInheritance'] } },
    description: 'Whether to copy existing role assignments',
  },
  {
    displayName: 'Clear Subscopes',
    name: 'clearSubscopes',
    type: 'boolean',
    default: false,
    displayOptions: { show: { resource: ['security'], operation: ['breakRoleInheritance'] } },
    description: 'Whether to clear subscopes',
  },
  {
    displayName: 'User Login Name',
    name: 'userLoginName',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['security'], operation: ['getUserPermissions', 'checkUserPermissions'] } },
    placeholder: 'i:0#.f|membership|user@tenant.com',
    description: 'Login name of the user',
  },
  {
    displayName: 'Permission Kind',
    name: 'permissionKind',
    type: 'number',
    default: 0,
    required: true,
    displayOptions: { show: { resource: ['security'], operation: ['checkUserPermissions'] } },
    description: 'Permission kind number (e.g. 2=ViewListItems, 3=AddListItems, 4=EditListItems, 6=DeleteListItems, 21=ApproveItems, 37=ManageWeb)',
  },
  {
    displayName: 'Simplify Output',
    name: 'simplify',
    type: 'boolean',
    default: true,
    displayOptions: { show: { resource: ['security'] } },
    description: 'Whether to simplify the output',
  },
];

function getSecurableEndpoint(
  securableType: string,
  listId?: string,
  itemId?: number,
): string {
  switch (securableType) {
    case 'web':
      return '/web';
    case 'list':
      return `/lists/getByTitle('${(listId || '').replace(/'/g, "''")}')`;
    case 'item':
      return `/lists/getByTitle('${(listId || '').replace(/'/g, "''")}')/items(${itemId})`;
    default:
      return '/web';
  }
}

export async function handleSecurity(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  const securableType = this.getNodeParameter('securableType', i) as string;
  const listId = this.getNodeParameter('listIdentifier', i, '') as string;
  const itemId = this.getNodeParameter('itemId', i, 0) as number;
  const base = getSecurableEndpoint(securableType, listId, itemId);

  switch (operation) {
    case 'getRoleAssignments': {
      const response = await sharePointApiRequestAllItems.call(this, 'GET', `${base}/roleassignments?$select=PrincipalId,RoleDefinitionBindings/Id,RoleDefinitionBindings/Name&$expand=RoleDefinitionBindings`);
      return simplify ? response : { results: response };
    }

    case 'addRoleAssignment': {
      const principalId = this.getNodeParameter('principalId', i) as number;
      const roleDefId = this.getNodeParameter('roleDefId', i) as number;
      const response = await sharePointApiRequest.call(this, 'POST', `${base}/roleassignments`, {
        principalId,
        roleDefId,
      });
      return simplify ? [response] : response;
    }

    case 'removeRoleAssignment': {
      const principalId = this.getNodeParameter('principalId', i) as number;
      const roleDefId = this.getNodeParameter('roleDefId', i) as number;
      await sharePointApiRequest.call(this, 'DELETE', `${base}/roleassignments/removeroleassignment(principalid=${principalId},roledefid=${roleDefId})`);
      return { success: true, message: 'Role assignment removed' };
    }

    case 'getRoleDefinitions': {
      const response = await sharePointApiRequestAllItems.call(this, 'GET', '/web/roledefinitions?$select=Id,Name,Description,Order');
      return simplify ? response : { results: response };
    }

    case 'getRoleDefinition': {
      const name = this.getNodeParameter('roleDefName', i) as string;
      const response = await sharePointApiRequest.call(this, 'GET', `/web/roledefinitions/getByName('${name}')`);
      return simplify ? [response] : response;
    }

    case 'breakRoleInheritance': {
      const copyRoleAssignments = this.getNodeParameter('copyRoleAssignments', i, true) as boolean;
      const clearSubscopes = this.getNodeParameter('clearSubscopes', i, false) as boolean;
      await sharePointApiRequest.call(this, 'POST', `${base}/breakroleinheritance(copyroleassignments=${copyRoleAssignments},clearsubscopes=${clearSubscopes})`);
      return { success: true, message: 'Role inheritance broken' };
    }

    case 'resetRoleInheritance': {
      await sharePointApiRequest.call(this, 'POST', `${base}/resetroleinheritance`);
      return { success: true, message: 'Role inheritance reset' };
    }

    case 'getUserPermissions': {
      const loginName = this.getNodeParameter('userLoginName', i) as string;
      const response = await sharePointApiRequest.call(this, 'GET', `${base}/getusereffectivepermissions(@user)?@user='${encodeURIComponent(loginName)}'`);
      return simplify ? [response] : response;
    }

    case 'checkUserPermissions': {
      const loginName = this.getNodeParameter('userLoginName', i) as string;
      const permKind = this.getNodeParameter('permissionKind', i) as number;
      const response = await sharePointApiRequest.call(this, 'GET', `${base}/userhaspermissions(@user,@perm)?@user='${encodeURIComponent(loginName)}'&@perm=${permKind}`);
      return { userHasPermissions: response === true || response?.value === true || response === 'true' };
    }

    default:
      throw new Error(`Operation "${operation}" not supported for security`);
  }
}
