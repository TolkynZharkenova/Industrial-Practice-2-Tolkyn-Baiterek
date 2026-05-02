import {
  ICredentialDataDecryptedObject,
  ICredentialType,
  IHttpRequestOptions,
  INodeProperties,
} from 'n8n-workflow';

export class OneC implements ICredentialType {
  name = 'oneCApi';
  displayName = '1C API';

  async authenticate(
    credentials: ICredentialDataDecryptedObject,
    requestOptions: IHttpRequestOptions,
  ): Promise<IHttpRequestOptions> {
    const baseUrl = (credentials.baseUrl as string).replace(/\/+$/, '');
    const endpoint = (requestOptions.url || '').replace(/^\/+/, '');

    requestOptions.url = `${baseUrl}/${endpoint}`;
    requestOptions.auth = {
      username: credentials.username as string,
      password: credentials.password as string,
      sendImmediately: true,
    };

    return requestOptions;
  }

  properties: INodeProperties[] = [
    {
      displayName: 'Base URL',
      name: 'baseUrl',
      type: 'string',
      default: '',
      placeholder: 'http://192.168.1.50/ERP',
    },
    {
      displayName: 'Username',
      name: 'username',
      type: 'string',
      default: '',
    },
    {
      displayName: 'Password',
      name: 'password',
      type: 'string',
      typeOptions: { password: true },
      default: '',
    },
  ];
}
