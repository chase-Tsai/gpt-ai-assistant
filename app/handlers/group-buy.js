import parseGroupBuy from '../group-buy/parse.js';
import axios from 'axios';

// 預設關閉；僅允許指定群組使用，避免改變既有對話。
export default async function groupBuyHandler(context) {
  const allowedGroup = process.env.GROUP_BUY_GROUP_ID;
  if (process.env.GROUP_BUY_DISCOVERY === 'true' && context.event.isGroup
      && context.event.text.trim() === '查詢團購群組ID') {
    context.pushText(`此群組的團購群組 ID：${context.groupId}`);
    return context;
  }
  if ((process.env.GROUP_BUY_PREVIEW !== 'true' && process.env.GROUP_BUY_ENABLED !== 'true') || !allowedGroup
      || !context.event.isGroup || context.groupId !== allowedGroup) return false;
  if (!/^\d{1,2}[/／-]\d{1,2}/.test(context.event.text.trim())) return false;
  const result = parseGroupBuy(context.event.text);
  if (result.errors.length) {
    context.pushText(`團購內容需要確認，尚未更新 Excel：\n${result.errors.join('\n')}`);
    return context;
  }
  if (process.env.GROUP_BUY_ENABLED === 'true') {
    const webhook = process.env.GROUP_BUY_MAKE_WEBHOOK;
    const apiKey = process.env.GROUP_BUY_MAKE_API_KEY;
    if (!webhook || !/^https:\/\/hook\.[a-z0-9-]+\.make\.com\//i.test(webhook) || !apiKey
        || !Number.isFinite(context.event.timestamp)) {
      context.pushText('團購功能設定不完整，尚未更新 Excel。');
      return context;
    }
    const receivedAt = new Intl.DateTimeFormat('sv-SE', { timeZone: 'Asia/Taipei' }).format(new Date(context.event.timestamp));
    try {
      await axios.post(webhook, { order: JSON.stringify({ text: context.event.text, receivedAt, eventTimestamp: context.event.timestamp }) }, {
        timeout: 10000,
        headers: { 'x-make-apikey': apiKey },
        maxRedirects: 0,
      });
      context.pushText('已送出團購清單處理，請確認 Excel 的更新結果。');
    } catch (error) {
      context.pushText('團購清單傳送失敗或逾時，請檢查 Make 執行紀錄及試算表。');
    }
    return context;
  }
  const count = result.orders.reduce((total, order) => (
    total + order.items.reduce((sum, item) => sum + item.quantity, 0)
  ), 0);
  context.pushText(`已辨識 ${result.month}/${result.day} ${result.title}：${result.orders.length} 人、${count} 件。\n目前為辨識測試，尚未更新 Excel。`);
  return context;
}
