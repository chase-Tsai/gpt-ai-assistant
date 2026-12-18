import parseGroupBuy from '../group-buy/parse.js';

// 預設關閉；僅允許指定群組使用，避免改變既有對話。
export default function groupBuyHandler(context) {
  const allowedGroup = process.env.GROUP_BUY_GROUP_ID;
  if (process.env.GROUP_BUY_PREVIEW !== 'true' || !allowedGroup
      || !context.event.isGroup || context.groupId !== allowedGroup) return false;
  if (!/^\d{1,2}[/／-]\d{1,2}/.test(context.event.text.trim())) return false;
  const result = parseGroupBuy(context.event.text);
  if (result.errors.length) {
    context.pushText(`團購內容需要確認，尚未更新 Excel：\n${result.errors.join('\n')}`);
    return context;
  }
  const count = result.orders.reduce((total, order) => (
    total + order.items.reduce((sum, item) => sum + item.quantity, 0)
  ), 0);
  context.pushText(`已辨識 ${result.month}/${result.day} ${result.title}：${result.orders.length} 人、${count} 件。\n目前為辨識測試，尚未更新 Excel。`);
  return context;
}
