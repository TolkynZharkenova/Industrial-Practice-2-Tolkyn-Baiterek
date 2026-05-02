class Vertica {
	constructor() {
		this.name = 'verticaCredentials';
		this.displayName = 'Vertica Database';
		this.properties = [
			{
				displayName: 'API URL',
				name: 'apiUrl',
				type: 'string',
				default: 'http://vertica-api:8080',
				required: true,
			},
			{
				displayName: 'DB Host',
				name: 'dbHost',
				type: 'string',
				required: true,
			},
			{
				displayName: 'DB Name',
				name: 'dbName',
				type: 'string',
				required: true,
			},
			{
				displayName: 'User',
				name: 'user',
				type: 'string',
				required: true,
			},
			{
				displayName: 'Password',
				name: 'password',
				type: 'string',
				typeOptions: { password: true },
				required: true,
			},
		];
	}
}

module.exports = { Vertica };
