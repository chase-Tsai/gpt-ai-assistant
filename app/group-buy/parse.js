/** 解析完整接龍；有疑義時回傳錯誤。 */
export default function parseGroupBuy(text) {
  const lines = text.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
  const errors = [];
  const orders = [];
  const names = new Set();
  const header = (lines[0] || '').match(/^(\d{1,2})[/／-](\d{1,2})\s*(.*)$/);
  if (!header) return { errors: ['第一行須包含日期，例如 12/17 團購'], orders };
  const month = Number(header[1]);
  const day = Number(header[2]);
  const date = new Date(Date.UTC(2000, month - 1, day));
  if (date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) errors.push('日期無效');
  if (!header[3].trim()) errors.push('日期後需填寫團購名稱');
  lines.slice(1).forEach((line, index) => {
    const row = line.match(/^([^:：]+)[:：](.+)$/);
    if (!row) { errors.push(`第 ${index + 2} 行缺少姓名或訂單`); return; }
    const name = row[1].trim();
    if (!name || names.has(name)) { errors.push(`第 ${index + 2} 行姓名空白或重複`); return; }
    names.add(name);
    const items = [];
    const products = new Set();
    row[2].trim().split(/[\s,，、]+/).filter(Boolean).forEach((part) => {
      const item = part.match(/^(.+?)(\d+)$/);
      if (!item || !Number.isSafeInteger(Number(item[2])) || Number(item[2]) < 1) {
        errors.push(`第 ${index + 2} 行無法辨識：${part}`);
      } else if (products.has(item[1])) {
        errors.push(`第 ${index + 2} 行商品重複：${item[1]}`);
      } else {
        products.add(item[1]);
        items.push({ product: item[1], quantity: Number(item[2]) });
      }
    });
    if (items.length) orders.push({ name, items });
  });
  if (!orders.length) errors.push('沒有可辨識的訂單');
  return { month, day, title: header[3].trim(), orders, errors };
}
