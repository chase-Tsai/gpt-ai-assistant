import { createDriveMcpClient, refreshGoogleToken, VersionConflict } from './drive-mcp.js';
import { versionedUpdate } from './versioned-update.js';
import { priceGroupBuy, OrderValidationError } from './price.js';
import { updateWorkbook } from './workbook.js';

// 僅允許測試副本；正式檔必須等衝突測試通過後另外修改設定。
export const TEST_FILE_ID = '1QZ794QgSWmEoSwZ-ZIbFhP_Hsydp_VZR';
export const ORIGINAL_FILE_ID = '1G1Ryx_okdAurn8ScMSYGOv1ShWM1KAjY';

export function createDriveSyncHandler(deps = {}, production = false) {
  const refresh = deps.refresh || refreshGoogleToken;
  const createClient = deps.createClient || createDriveMcpClient;
  const update = deps.update || versionedUpdate;
  const price = deps.price || priceGroupBuy;
  const workbook = deps.workbook || updateWorkbook;

  return async (req, res) => {
    const enabled = production ? process.env.GROUP_BUY_DRIVE_PROD_ENABLED : process.env.GROUP_BUY_DRIVE_TEST_ENABLED;
    if (enabled !== 'true') return res.status(503).json({ error: '寫入功能尚未啟用' });
    if (typeof req.body?.order !== 'string' || req.body.order.length > 20000) return res.status(400).json({ error: '訂單資料無效' });
    let order;
    try { order = JSON.parse(req.body.order); } catch { return res.status(400).json({ error: '訂單資料無效' }); }
    if (!order || typeof order.text !== 'string' || !Number.isSafeInteger(order.eventTimestamp)
        || order.eventTimestamp <= 0 || order.eventTimestamp > Date.now() + 60000) {
      return res.status(400).json({ error: '訂單資料或訊息時間無效' });
    }

    try {
      const accessToken = await refresh({ clientId: process.env.GOOGLE_OAUTH_CLIENT_ID, clientSecret: process.env.GOOGLE_OAUTH_CLIENT_SECRET, refreshToken: process.env.GOOGLE_OAUTH_REFRESH_TOKEN });
      const client = createClient({ accessToken });
      await update(client, production ? ORIGINAL_FILE_ID : TEST_FILE_ID, async (bytes) => {
        const priced = await price(bytes, order);
        // 此日期已確認由 12/23 09:50 的正式重播建立，後續人工儲存移除了舊 XML 註解。
        const legacyEventTimestamp = production && priced.sheetName === '20261222' ? 1797990213586 : undefined;
        return workbook(bytes, { ...priced, eventTimestamp: order.eventTimestamp, legacyEventTimestamp });
      });
      return res.status(200).json({ status: production ? 'updated-original' : 'updated-test-copy' });
    } catch (error) {
      // OAuth 與服務端錯誤可能包含憑證或訂單資料，不記錄原始錯誤。
      if (error instanceof VersionConflict) return res.status(409).json({ error: 'Google Drive 拒絕過期版本' });
      if (error instanceof OrderValidationError) return res.status(422).json({ error: error.message.slice(0, 500) });
      return res.status(422).json({ error: '更新未確認，請檢查授權、訂單順序及試算表，請勿自動重試' });
    }
  };
}
