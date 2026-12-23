import { expect, jest, test } from '@jest/globals';
import { createDriveSyncHandler, ORIGINAL_FILE_ID } from '../app/group-buy/drive-sync.js';

function response() {
  const res = { status: jest.fn(), json: jest.fn() };
  res.status.mockReturnValue(res);
  return res;
}

test('關閉時不執行 Google Drive 更新', async () => {
  const old = process.env.GROUP_BUY_DRIVE_TEST_ENABLED;
  delete process.env.GROUP_BUY_DRIVE_TEST_ENABLED;
  const refresh = jest.fn();
  const res = response();
  await createDriveSyncHandler({ refresh })({ body: {} }, res);
  expect(res.status).toHaveBeenCalledWith(503);
  expect(refresh).not.toHaveBeenCalled();
  if (old !== undefined) process.env.GROUP_BUY_DRIVE_TEST_ENABLED = old;
});

test('啟用時固定更新測試副本並處理訂單', async () => {
  const old = process.env.GROUP_BUY_DRIVE_TEST_ENABLED;
  process.env.GROUP_BUY_DRIVE_TEST_ENABLED = 'true';
  const update = jest.fn(async (client, id, transform) => transform(Buffer.from('file')));
  const res = response();
  try {
    const handler = createDriveSyncHandler({ refresh: async () => 'token', createClient: () => ({}), update, price: async () => ({ orders: [] }), workbook: async () => Buffer.from('output') });
    await handler({ body: { order: JSON.stringify({ text: '測試訂單', eventTimestamp: Date.now() }), fileId: 'other-file' } }, res);
    expect(update.mock.calls[0][1]).toBe('1QZ794QgSWmEoSwZ-ZIbFhP_Hsydp_VZR');
    expect(res.status).toHaveBeenCalledWith(200);
  } finally {
    if (old === undefined) delete process.env.GROUP_BUY_DRIVE_TEST_ENABLED; else process.env.GROUP_BUY_DRIVE_TEST_ENABLED = old;
  }
});

test('原檔必須獨立啟用，且不接受外部指定檔案', async () => {
  const old = process.env.GROUP_BUY_DRIVE_PROD_ENABLED;
  const update = jest.fn(async () => ({ id: 'revision' }));
  const handler = createDriveSyncHandler({
    refresh: async () => 'token', createClient: () => ({}), update,
  }, true);
  const req = { body: { order: JSON.stringify({ text: '測試', eventTimestamp: Date.now() }), fileId: 'other' } };
  try {
    delete process.env.GROUP_BUY_DRIVE_PROD_ENABLED;
    const disabled = response();
    await handler(req, disabled);
    expect(disabled.status).toHaveBeenCalledWith(503);
    expect(update).not.toHaveBeenCalled();
    process.env.GROUP_BUY_DRIVE_PROD_ENABLED = 'true';
    const enabled = response();
    await handler(req, enabled);
    expect(update.mock.calls[0][1]).toBe(ORIGINAL_FILE_ID);
    expect(enabled.json).toHaveBeenCalledWith({ status: 'updated-original' });
  } finally {
    if (old === undefined) delete process.env.GROUP_BUY_DRIVE_PROD_ENABLED;
    else process.env.GROUP_BUY_DRIVE_PROD_ENABLED = old;
  }
});
