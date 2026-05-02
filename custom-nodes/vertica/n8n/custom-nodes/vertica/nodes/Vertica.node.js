const { NodeOperationError } = require('n8n-workflow');

class Vertica {
	description = {
		displayName: 'Vertica',
		name: 'vertica',
		group: ['transform'],
		version: 1,
		description: 'Run SQL queries on Vertica',
		defaults: {
			name: 'Vertica',
		},
		inputs: ['main'],
		outputs: ['main'],
		credentials: [
			{
				name: 'verticaCredentials',
				required: true,
			},
		],
		properties: [
			{
				displayName: 'SQL Query',
				name: 'query',
				type: 'string',
				typeOptions: {
					rows: 6,
				},
				default: '',
				required: true,
				placeholder: 'SELECT * FROM table',
			},
		],
	};

	async execute() {
		const query = this.getNodeParameter('query', 0);
		const creds = await this.getCredentials('verticaCredentials');

		try {
			const response = await this.helpers.httpRequest({
				method: 'POST',
				url: `${creds.apiUrl}/query`,
				headers: {
					'Content-Type': 'application/json',
				},
				body: {
					sql: query,
					host: creds.dbHost,
					db: creds.dbName,
					user: creds.user,
					password: creds.password,
				},
				json: true,
			});

			// если Java API возвращает массив строк
			return [this.helpers.returnJsonArray(response)];
		} catch (error) {
			throw new NodeOperationError(
				this.getNode(),
				error.message || 'Vertica query failed'
			);
		}
	}
}

module.exports = { Vertica };
