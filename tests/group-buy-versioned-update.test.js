import { expect, jest, test } from '@jest/globals';
import { versionedUpdate } from '../app/group-buy/versioned-update.js';

const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function fixture() {
  return {
    metadata: jest.fn().mockResolvedValue({ id: 'test-file', etag: 'version-a', mimeType }),
    download: jest.fn().mockResolvedValue({ id: 'test-file', mimeType, content: Buffer.from('original').toString('base64') }),
    upload: jest.fn().mockResolvedValue({ id: 'revision' }),
  };
}

test('寫入時傳送下載前的版本條件', async () => {
  const client = fixture();
  await versionedUpdate(client, 'test-file', async (bytes) => Buffer.concat([bytes, Buffer.from('-updated')]));
  expect(client.upload).toHaveBeenCalledWith({ fileId: 'test-file', contentMimeType: mimeType, base64Content: Buffer.from('original-updated').toString('base64'), etag: 'version-a' });
});

test('下載期間版本變更時不寫入', async () => {
  const client = fixture();
  client.metadata.mockResolvedValueOnce({ id: 'test-file', etag: 'version-a', mimeType }).mockResolvedValueOnce({ id: 'test-file', etag: 'version-b', mimeType });
  await expect(versionedUpdate(client, 'test-file', async (bytes) => bytes)).rejects.toThrow('下載期間檔案已變更');
  expect(client.upload).not.toHaveBeenCalled();
});

test('缺少版本資訊時不下載或寫入', async () => {
  const client = fixture();
  client.metadata.mockResolvedValue({ mimeType });
  await expect(versionedUpdate(client, 'test-file', async (bytes) => bytes)).rejects.toThrow('無法確認 Excel 檔案版本');
  expect(client.download).not.toHaveBeenCalled();
  expect(client.upload).not.toHaveBeenCalled();
});

test('服務端回報版本衝突時不重試覆寫', async () => {
  const client = fixture();
  client.upload.mockRejectedValue(new Error('FAILED_PRECONDITION'));
  await expect(versionedUpdate(client, 'test-file', async (bytes) => bytes)).rejects.toThrow('FAILED_PRECONDITION');
  expect(client.upload).toHaveBeenCalledTimes(1);
});

test('服務端沒有確認新版本時不回報成功', async () => {
  const client = fixture();
  client.upload.mockResolvedValue({});
  await expect(versionedUpdate(client, 'test-file', async (bytes) => bytes)).rejects.toThrow('無法確認 Google Drive 寫入結果');
});
