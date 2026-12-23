import { expect, jest, test } from '@jest/globals';
import { createDriveMcpClient, refreshGoogleToken, VersionConflict } from '../app/group-buy/drive-mcp.js';

test('僅 Google 明確拒絕過期版本時判定為衝突', async () => {
  const transport = { post: jest.fn()
    .mockResolvedValueOnce({ data: { result: { isError: true, content: [{ text: 'FAILED_PRECONDITION' }] } } })
    .mockRejectedValueOnce({ response: { status: 403 } }) };
  const client = createDriveMcpClient({ accessToken: 'test', transport });
  const args = { fileId: 'test', etag: 'old', base64Content: 'eA==' };
  await expect(client.upload(args)).rejects.toBeInstanceOf(VersionConflict);
  await expect(client.upload(args)).rejects.toThrow('403');
});

test('更新後的授權範圍不可超出 drive.file', async () => {
  const transport = { post: jest.fn().mockResolvedValue({ data: { access_token: 'fixture', scope: 'https://www.googleapis.com/auth/drive' } }) };
  await expect(refreshGoogleToken({ clientId: 'test', clientSecret: 'test', refreshToken: 'test', transport })).rejects.toThrow('範圍不符');
});

test('Google Drive 寫入保留版本條件', async () => {
  const transport = { post: jest.fn().mockResolvedValue({ data: { result: { structuredContent: { id: 'revision' } } } }) };
  const client = createDriveMcpClient({ accessToken: 'test', transport });
  await client.upload({ fileId: 'test-file', etag: 'version-a', base64Content: 'eA==', contentMimeType: 'application/test' });
  expect(transport.post.mock.calls[0][1].params.arguments.etag).toBe('version-a');
  expect(transport.post.mock.calls[0][2].maxRedirects).toBe(0);
});

test('Google 要求人工授權時停止而不視為成功', async () => {
  const transport = { post: jest.fn().mockResolvedValue({ data: { result: { resultType: 'input_required' } } }) };
  const client = createDriveMcpClient({ accessToken: 'test', transport });
  await expect(client.metadata('test-file')).rejects.toThrow('需要人工授權');
});

test('沒有刷新憑證時不發出請求', async () => {
  const transport = { post: jest.fn() };
  await expect(refreshGoogleToken({ clientId: 'test', clientSecret: 'test', transport })).rejects.toThrow('設定不完整');
  expect(transport.post).not.toHaveBeenCalled();
});

test('缺少版本條件時絕不呼叫上傳', () => {
  const transport = { post: jest.fn() };
  const client = createDriveMcpClient({ accessToken: 'test', transport });
  expect(() => client.upload({ fileId: 'test-file', base64Content: 'eA==' })).toThrow('缺少寫入版本條件');
  expect(transport.post).not.toHaveBeenCalled();
});
