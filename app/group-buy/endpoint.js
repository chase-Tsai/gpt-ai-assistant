import crypto from 'crypto';
import multer from 'multer';
import { updateWorkbook } from './workbook.js';
import { priceGroupBuy } from './price.js';

const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 2 * 1024 * 1024, files: 1, fields: 1 } });

export function authorize(req, res, next) {
  const secret = process.env.GROUP_BUY_API_SECRET;
  const header = req.get('x-group-buy-secret') || '';
  if (!secret || secret.length < 32) return res.status(503).json({ error: '功能尚未設定' });
  const actual = crypto.createHash('sha256').update(header).digest();
  const expected = crypto.createHash('sha256').update(secret).digest();
  if (!crypto.timingSafeEqual(actual, expected)) return res.status(401).json({ error: '驗證失敗' });
  return next();
}

export const receiveWorkbook = upload.single('workbook');

export async function processWorkbook(req, res) {
  try {
    if (!req.file || !req.body.order) return res.status(400).json({ error: '缺少 Excel 或訂單資料' });
    let data = JSON.parse(req.body.order);
    if (data.text !== undefined) data = await priceGroupBuy(req.file.buffer, data);
    const result = await updateWorkbook(req.file.buffer, data);
    return res.status(200).json({ fileName: 'group-buy.xlsx', fileBase64: result.toString('base64') });
  } catch (error) {
    console.error('團購 Excel 處理失敗：', error.message);
    return res.status(400).json({ error: 'Excel 處理失敗，請檢查檔案及訂單資料' });
  }
}
