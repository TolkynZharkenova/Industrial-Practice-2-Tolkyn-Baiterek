"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.OneC = void 0;
class OneC {
    name = 'oneCApi';
    displayName = '1C API';
    async authenticate(credentials, requestOptions) {
        const baseUrl = credentials.baseUrl.replace(/\/+$/, '');
        const endpoint = (requestOptions.url || '').replace(/^\/+/, '');
        requestOptions.url = `${baseUrl}/${endpoint}`;
        requestOptions.auth = {
            username: credentials.username,
            password: credentials.password,
            sendImmediately: true,
        };
        return requestOptions;
    }
    properties = [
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
exports.OneC = OneC;
