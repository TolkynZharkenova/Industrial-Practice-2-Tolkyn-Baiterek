"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.OneC = void 0;
class OneC {
    description = {
        displayName: '1C',
        name: 'oneC',
        group: ['transform'],
        version: 1,
        description: '1C HTTP Service integration',
        defaults: {
            name: '1C',
        },
        icon: 'file:oneC.svg',
        inputs: ['main'],
        outputs: ['main'],
        credentials: [
            {
                name: 'oneCApi',
                required: true,
            },
        ],
        properties: [
            {
                displayName: 'Endpoint',
                name: 'endpoint',
                type: 'string',
                default: '/hs/api',
                description: '1C HTTP Service endpoint (e.g. /hs/my_service/test)',
                required: true,
            },
            {
                displayName: 'HTTP Method',
                name: 'method',
                type: 'options',
                options: [
                    { name: 'GET', value: 'GET' },
                    { name: 'POST', value: 'POST' },
                    { name: 'PUT', value: 'PUT' },
                    { name: 'DELETE', value: 'DELETE' },
                ],
                default: 'GET',
            },
            {
                displayName: 'Request Body',
                name: 'body',
                type: 'json',
                default: '{}',
                description: 'JSON body for POST / PUT requests',
                displayOptions: {
                    show: {
                        method: ['POST', 'PUT'],
                    },
                },
            },
        ],
    };
    async execute() {
        const endpoint = this.getNodeParameter('endpoint', 0);
        const method = this.getNodeParameter('method', 0);
        const body = this.getNodeParameter('body', 0, {});
        try {
            const response = await this.helpers.requestWithAuthentication.call(this, 'oneCApi', {
                method,
                url: endpoint,
                body,
                json: true,
            });
            return [[
                    {
                        json: {
                            success: true,
                            data: response,
                        },
                    },
                ]];
        }
        catch (error) {
            throw new Error(`1C request failed: ${error.message}`);
        }
    }
}
exports.OneC = OneC;
