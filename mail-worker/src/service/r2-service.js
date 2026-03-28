import s3Service from './s3-service';
import settingService from './setting-service';
import kvObjService from './kv-obj-service';
import onedriveService from './onedrive-service';

const r2Service = {

	async storageType(c) {

		const setting = await settingService.query(c);
		const { bucket, endpoint, s3AccessKey, s3SecretKey, odClientId, odClientSecret, odRefreshToken, odStatus } = setting;

		if (odStatus === 0 && odClientId && odClientSecret && odRefreshToken) {
			return 'ONEDRIVE';
		}

		if (bucket && endpoint && s3AccessKey && s3SecretKey) {
			return 'S3';
		}

		if (c.env.r2) {
			return 'R2';
		}

		return 'KV';
	},

	async putObj(c, key, content, metadata) {

		const storageType = await this.storageType(c);

		if (storageType === 'KV') {
			await kvObjService.putObj(c, key, content, metadata);
		}

		if (storageType === 'R2') {
			await c.env.r2.put(key, content, {
				httpMetadata: { ...metadata }
			});
		}

		if (storageType === 'S3') {
			await s3Service.putObj(c, key, content, metadata);
		}

		if (storageType === 'ONEDRIVE') {
			await onedriveService.putObj(c, key, content, metadata);
		}

	},

	async getObj(c, key) {
		return await c.env.r2.get(key);
	},

	async delete(c, key) {

		const storageType = await this.storageType(c);

		if (storageType === 'KV') {
			await kvObjService.deleteObj(c, key);
		}

		if (storageType === 'R2') {
			await c.env.r2.delete(key);
		}

		if (storageType === 'S3'){
			await s3Service.deleteObj(c, key);
		}

		if (storageType === 'ONEDRIVE') {
			await onedriveService.deleteObj(c, key);
		}

	}

};
export default r2Service;
