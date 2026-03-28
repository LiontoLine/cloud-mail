import settingService from './setting-service';

const TOKEN_URL = 'https://login.microsoftonline.com/common/oauth2/v2.0/token';
const GRAPH_API = 'https://graph.microsoft.com/v1.0/me/drive/root:';

const onedriveService = {

	async getAccessToken(c) {
		const { odClientId, odClientSecret, odRefreshToken } = await settingService.query(c);
		
		const response = await fetch(TOKEN_URL, {
			method: 'POST',
			headers: {
				'Content-Type': 'application/x-www-form-urlencoded'
			},
			body: new URLSearchParams({
				client_id: odClientId,
				client_secret: odClientSecret,
				refresh_token: odRefreshToken,
				grant_type: 'refresh_token',
				scope: 'https://graph.microsoft.com/.default offline_access'
			})
		});

		if (!response.ok) {
			throw new Error('OneDrive token refresh failed');
		}

		const data = await response.json();
		return data.access_token;
	},

	async ensureFolder(c, accessToken) {
		const { odFolder } = await settingService.query(c);
		const folderPath = odFolder || '/cloud-mail';
		const folders = folderPath.split('/').filter(f => f);
		
		let currentPath = '';
		for (const folder of folders) {
			currentPath += '/' + folder;
			await this.createFolder(c, accessToken, currentPath);
		}
	},

	async createFolder(c, accessToken, folderPath) {
		const parentPath = folderPath.substring(0, folderPath.lastIndexOf('/'));
		const folderName = folderPath.substring(folderPath.lastIndexOf('/') + 1);
		
		const url = parentPath 
			? `${GRAPH_API}${encodeURIComponent(parentPath)}:/children`
			: 'https://graph.microsoft.com/v1.0/me/drive/root/children';

		await fetch(url, {
			method: 'POST',
			headers: {
				'Authorization': `Bearer ${accessToken}`,
				'Content-Type': 'application/json'
			},
			body: JSON.stringify({
				name: folderName,
				folder: {},
				'@microsoft.graph.conflictBehavior': 'fail'
			})
		});
	},

	async putObj(c, key, content, metadata) {
		const accessToken = await this.getAccessToken(c);
		await this.ensureFolder(c, accessToken);
		
		const { odFolder } = await settingService.query(c);
		const folderPath = odFolder || '/cloud-mail';
		const filePath = `${folderPath}/${key}`;

		const headers = {
			'Authorization': `Bearer ${accessToken}`
		};

		if (metadata?.contentType) {
			headers['Content-Type'] = metadata.contentType;
		}

		const response = await fetch(`${GRAPH_API}${encodeURIComponent(filePath)}:/content`, {
			method: 'PUT',
			headers,
			body: content
		});

		if (!response.ok) {
			const error = await response.text();
			throw new Error(`OneDrive upload failed: ${error}`);
		}

		return await response.json();
	},

	async deleteObj(c, keys) {
		if (typeof keys === 'string') {
			keys = [keys];
		}

		if (keys.length === 0) {
			return;
		}

		const accessToken = await this.getAccessToken(c);
		const { odFolder } = await settingService.query(c);
		const folderPath = odFolder || '/cloud-mail';

		await Promise.all(keys.map(async (key) => {
			const filePath = `${folderPath}/${key}`;
			await fetch(`${GRAPH_API}${encodeURIComponent(filePath)}`, {
				method: 'DELETE',
				headers: {
					'Authorization': `Bearer ${accessToken}`
				}
			});
		}));
	},

	async getDownloadUrl(c, key) {
		const accessToken = await this.getAccessToken(c);
		const { odFolder } = await settingService.query(c);
		const folderPath = odFolder || '/cloud-mail';
		const filePath = `${folderPath}/${key}`;

		const response = await fetch(`${GRAPH_API}${encodeURIComponent(filePath)}:?select=@microsoft.graph.downloadUrl`, {
			headers: {
				'Authorization': `Bearer ${accessToken}`
			}
		});

		if (!response.ok) {
			throw new Error('OneDrive file not found');
		}

		const data = await response.json();
		return data['@microsoft.graph.downloadUrl'];
	}
};

export default onedriveService;
