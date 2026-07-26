import { IExecuteFunctions, IDataObject, INodeProperties } from 'n8n-workflow';
import { sharePointApiRequest } from '../GenericFunctions';

export const profilesSocialProperties: INodeProperties[] = [
  {
    displayName: 'Operation',
    name: 'operation',
    type: 'options',
    noDataExpression: true,
    displayOptions: { show: { resource: ['profile'] } },
    options: [
      { name: 'Get My Properties', value: 'myProperties', action: 'Get my profile properties', description: 'Get profile properties for the current user' },
      { name: 'Get Properties For', value: 'getPropertiesFor', action: 'Get profile for user', description: 'Get profile properties for a specified user' },
      { name: 'Get User Profile Property', value: 'getUserProfileProperty', action: 'Get profile property', description: 'Get a specific user profile property' },
      { name: 'Set Single Value Property', value: 'setSingleValueProperty', action: 'Set profile property', description: 'Set a single-value profile property' },
      { name: 'Set Multi-Value Property', value: 'setMultiValueProperty', action: 'Set multi-value property', description: 'Set a multi-value profile property' },
      { name: 'Get Edit Profile Link', value: 'getEditProfileLink', action: 'Get edit profile link', description: 'Get the edit profile link for current user' },
      { name: 'Is My People List Public', value: 'isMyPeopleListPublic', action: 'Check people list privacy', description: 'Check if my people list is public' },
      { name: 'Am I Following', value: 'amIFollowing', action: 'Check if following', description: 'Check if current user is following a user' },
      { name: 'Am I Followed By', value: 'amIFollowedBy', action: 'Check if followed by', description: 'Check if current user is followed by another user' },
      { name: 'Follow', value: 'follow', action: 'Follow user', description: 'Follow a user' },
      { name: 'Stop Following', value: 'stopFollowing', action: 'Stop following', description: 'Stop following a user' },
      { name: 'Get Followers For', value: 'getFollowersFor', action: 'Get followers', description: 'Get followers for a user' },
      { name: 'Get People Followed By', value: 'getPeopleFollowedBy', action: 'Get followed people', description: 'Get people a user is following' },
      { name: 'Get Followed Tags', value: 'getFollowedTags', action: 'Get followed tags', description: 'Get tags the current user follows' },
      { name: 'Get Trending Tags', value: 'trendingTags', action: 'Get trending tags', description: 'Get trending hash tags' },
      { name: 'Resolve User', value: 'resolveUser', action: 'Resolve user', description: 'Resolve a user or group' },
      { name: 'Search Users', value: 'searchUsers', action: 'Search users', description: 'Search for users or groups' },
    ],
    default: 'myProperties',
  },
  {
    displayName: 'Login Name',
    name: 'loginName',
    type: 'string',
    default: '',
    required: true,
    displayOptions: {
      show: {
        resource: ['profile'],
        operation: ['getPropertiesFor', 'getUserProfileProperty', 'setSingleValueProperty', 'setMultiValueProperty', 'amIFollowing', 'amIFollowedBy', 'follow', 'stopFollowing', 'getFollowersFor', 'getPeopleFollowedBy'],
      },
    },
    placeholder: 'i:0#.f|membership|user@tenant.com',
    description: 'Login name of the user',
  },
  {
    displayName: 'Property Name',
    name: 'propertyName',
    type: 'string',
    default: '',
    required: true,
    displayOptions: {
      show: { resource: ['profile'], operation: ['getUserProfileProperty', 'setSingleValueProperty', 'setMultiValueProperty'] },
    },
    description: 'Name of the profile property (e.g. AccountName, CellPhone, AboutMe, SPS-Skills)',
  },
  {
    displayName: 'Property Value',
    name: 'propertyValue',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['profile'], operation: ['setSingleValueProperty'] } },
    description: 'Value to set for the profile property',
  },
  {
    displayName: 'Property Values (JSON Array)',
    name: 'propertyValuesJson',
    type: 'string',
    default: '[]',
    required: true,
    displayOptions: { show: { resource: ['profile'], operation: ['setMultiValueProperty'] } },
    description: 'JSON array of values for the multi-value property. Example: ["SharePoint","Azure","PnPJS"]',
  },
  {
    displayName: 'Search Query',
    name: 'searchQuery',
    type: 'string',
    default: '',
    required: true,
    displayOptions: { show: { resource: ['profile'], operation: ['resolveUser', 'searchUsers'] } },
    description: 'Query string to search for users',
  },
  {
    displayName: 'Simplify Output',
    name: 'simplify',
    type: 'boolean',
    default: true,
    displayOptions: { show: { resource: ['profile'] } },
    description: 'Whether to simplify the output',
  },
];

const peopleManagerEndpoint = '/_api/sp.userprofiles.peoplemanager';

export async function handleProfile(
  this: IExecuteFunctions,
  operation: string,
  i: number,
  simplify: boolean,
): Promise<any> {
  switch (operation) {
    case 'myProperties': {
      const response = await sharePointApiRequest.call(this, 'POST', '/_api/sp.userprofiles.profileloader.getprofileloader/getuserprofile');
      if (simplify) {
        const profile = response as IDataObject;
        const props = profile.UserProfileProperties as IDataObject[] || [];
        const parsed: IDataObject = {};
        for (const p of props) {
          parsed[p.Key as string] = p.Value;
        }
        return [{ ...profile, UserProfileProperties: parsed }];
      }
      return [response];
    }

    case 'getPropertiesFor': {
      const loginName = this.getNodeParameter('loginName', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', `${peopleManagerEndpoint}/GetPropertiesFor`, {
        accountName: loginName,
      });
      if (simplify) {
        const profile = response as IDataObject;
        const props = profile.UserProfileProperties as IDataObject[] || [];
        const parsed: IDataObject = {};
        for (const p of props) {
          parsed[p.Key as string] = p.Value;
        }
        return [{ ...profile, UserProfileProperties: parsed }];
      }
      return [response];
    }

    case 'getUserProfileProperty': {
      const loginName = this.getNodeParameter('loginName', i) as string;
      const propName = this.getNodeParameter('propertyName', i) as string;
      const response = await sharePointApiRequest.call(this, 'GET', `${peopleManagerEndpoint}/GetUserProfilePropertyFor(accountName=@v,propertyName=@p)?@v='${encodeURIComponent(loginName)}'&@p='${propName}'`);
      return { propertyName: propName, value: response };
    }

    case 'setSingleValueProperty': {
      const loginName = this.getNodeParameter('loginName', i) as string;
      const propName = this.getNodeParameter('propertyName', i) as string;
      const propValue = this.getNodeParameter('propertyValue', i) as string;
      await sharePointApiRequest.call(this, 'POST', `${peopleManagerEndpoint}/SetSingleValueProfileProperty`, {
        accountName: loginName,
        propertyName: propName,
        propertyValue: propValue,
      });
      return { success: true, message: `Property "${propName}" set for ${loginName}` };
    }

    case 'setMultiValueProperty': {
      const loginName = this.getNodeParameter('loginName', i) as string;
      const propName = this.getNodeParameter('propertyName', i) as string;
      const valuesJson = this.getNodeParameter('propertyValuesJson', i) as string;
      const propValues = JSON.parse(valuesJson);
      await sharePointApiRequest.call(this, 'POST', `${peopleManagerEndpoint}/SetMultiValuedProfileProperty`, {
        accountName: loginName,
        propertyName: propName,
        propertyValues: propValues,
      });
      return { success: true, message: `Multi-value property "${propName}" set for ${loginName}` };
    }

    case 'getEditProfileLink': {
      const response = await sharePointApiRequest.call(this, 'GET', `${peopleManagerEndpoint}/GetEditProfileLink`);
      return { editProfileLink: response };
    }

    case 'isMyPeopleListPublic': {
      const response = await sharePointApiRequest.call(this, 'GET', `${peopleManagerEndpoint}/GetIsMyPeopleListPublic`);
      return { isPublic: response === true || response?.value === true };
    }

    case 'amIFollowing': {
      const loginName = this.getNodeParameter('loginName', i) as string;
      const response = await sharePointApiRequest.call(this, 'GET', `${peopleManagerEndpoint}/AmIFollowing(accountName=@v)?@v='${encodeURIComponent(loginName)}'`);
      return { isFollowing: response === true || response?.value === true };
    }

    case 'amIFollowedBy': {
      const loginName = this.getNodeParameter('loginName', i) as string;
      const response = await sharePointApiRequest.call(this, 'GET', `${peopleManagerEndpoint}/AmIFollowedBy(accountName=@v)?@v='${encodeURIComponent(loginName)}'`);
      return { isFollowedBy: response === true || response?.value === true };
    }

    case 'follow': {
      const loginName = this.getNodeParameter('loginName', i) as string;
      await sharePointApiRequest.call(this, 'POST', `${peopleManagerEndpoint}/Follow`, {
        accountName: loginName,
      });
      return { success: true, message: `Now following ${loginName}` };
    }

    case 'stopFollowing': {
      const loginName = this.getNodeParameter('loginName', i) as string;
      await sharePointApiRequest.call(this, 'POST', `${peopleManagerEndpoint}/StopFollowing`, {
        accountName: loginName,
      });
      return { success: true, message: `Stopped following ${loginName}` };
    }

    case 'getFollowersFor': {
      const loginName = this.getNodeParameter('loginName', i) as string;
      await sharePointApiRequest.call(this, 'POST', `${peopleManagerEndpoint}/GetFollowersFor`, {
        accountName: loginName,
      });
      return { message: `Followers retrieved for ${loginName}`, loginName };
    }

    case 'getPeopleFollowedBy': {
      const loginName = this.getNodeParameter('loginName', i) as string;
      await sharePointApiRequest.call(this, 'POST', `${peopleManagerEndpoint}/GetPeopleFollowedBy`, {
        accountName: loginName,
      });
      return { message: `People followed by ${loginName} retrieved`, loginName };
    }

    case 'getFollowedTags': {
      const response = await sharePointApiRequest.call(this, 'GET', `${peopleManagerEndpoint}/GetFollowedTags`);
      const data = response as IDataObject;
      return simplify ? (data.results || []) : response;
    }

    case 'trendingTags': {
      const response = await sharePointApiRequest.call(this, 'GET', `${peopleManagerEndpoint}/TrendingTags`);
      return simplify ? [response as IDataObject] : response;
    }

    case 'resolveUser': {
      const query = this.getNodeParameter('searchQuery', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', '/_api/sp.userprofiles.peoplepicker/ResolveUser', {
        queryParams: {
          __metadata: { type: 'SP.UserProfiles.PeoplePicker.QueryParameters' },
          AllowEmailAddresses: true,
          AllowMultipleEntities: false,
          MaximumEntitySuggestions: 25,
          QueryString: query,
        },
      });
      return simplify ? [response as IDataObject] : response;
    }

    case 'searchUsers': {
      const query = this.getNodeParameter('searchQuery', i) as string;
      const response = await sharePointApiRequest.call(this, 'POST', '/_api/sp.userprofiles.peoplepicker/SearchUsers', {
        queryParams: {
          __metadata: { type: 'SP.UserProfiles.PeoplePicker.QueryParameters' },
          AllowEmailAddresses: true,
          AllowMultipleEntities: false,
          MaximumEntitySuggestions: 25,
          QueryString: query,
        },
      });
      const data = response as IDataObject;
      return simplify ? (data.results || [response]) : response;
    }

    default:
      throw new Error(`Operation "${operation}" not supported for profile`);
  }
}
