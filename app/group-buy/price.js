import JSZip from 'jszip';
import { DOMParser } from '@xmldom/xmldom';
import parseGroupBuy from './parse.js';

const aliases = { 司康: '司康葡萄鬆餅', 波羅: '波蘿', 無花果: '無花果乳酪' };

/** 依工作簿價目表解析接龍，無法確定的品項一律停止。 */
export async function priceGroupBuy(buffer, data) {
  if (typeof data.text !== 'string' || data.text.length > 20000
      || typeof data.receivedAt !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(data.receivedAt)) {
    throw new Error('接龍內容或接收日期不正確');
  }
  const parsed = parseGroupBuy(data.text);
  if (parsed.errors.length) throw new Error(parsed.errors.join('；'));
  const received = new Date(`${data.receivedAt}T00:00:00Z`);
  if (Number.isNaN(received.getTime()) || received.toISOString().slice(0, 10) !== data.receivedAt) {
    throw new Error('接收日期無效');
  }
  const year = received.getUTCFullYear();
  const candidates = [year - 1, year, year + 1].map((y) => new Date(Date.UTC(y, parsed.month - 1, parsed.day)))
    .filter((d) => d.getUTCMonth() === parsed.month - 1 && d.getUTCDate() === parsed.day)
    .sort((a, b) => Math.abs(a - received) - Math.abs(b - received));
  if (!candidates.length || Math.abs(candidates[0] - received) > 183 * 86400000) throw new Error('無法判定團購年份');
  const zip = await JSZip.loadAsync(buffer);
  const readXml = async (path) => {
    const file = zip.file(path);
    if (!file) throw new Error('Excel 價目表結構不完整');
    return new DOMParser({ onError: (level) => { if (level !== 'warning') throw new Error('Excel XML 格式錯誤'); } }).parseFromString(await file.async('string'), 'application/xml');
  };
  const nodes = (parent, name) => Array.from(parent.getElementsByTagNameNS('*', name));
  const text = (parent) => nodes(parent, 't').map((n) => n.textContent).join('');
  const workbook = await readXml('xl/workbook.xml');
  const sheets = nodes(workbook, 'sheet').filter((s) => ['價目表', '蛋糕好吃｜價目表'].includes(s.getAttribute('name')));
  if (sheets.length !== 1) throw new Error('價目表分頁不存在或不唯一');
  const relId = sheets[0].getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
  const rels = await readXml('xl/_rels/workbook.xml.rels');
  const rel = nodes(rels, 'Relationship').find((r) => r.getAttribute('Id') === relId);
  const target = rel?.getAttribute('Target') || '';
  if (!/^worksheets\/sheet\d+\.xml$/.test(target)) throw new Error('價目表路徑不支援');
  const sheet = await readXml(`xl/${target}`);
  let strings = [];
  if (zip.file('xl/sharedStrings.xml')) strings = nodes(await readXml('xl/sharedStrings.xml'), 'si').map(text);
  const value = (cell) => {
    if (!cell) return null;
    if (cell.getAttribute('t') === 'inlineStr') return text(cell);
    const v = nodes(cell, 'v')[0]?.textContent;
    if (v === undefined) return null;
    if (cell.getAttribute('t') === 's') return strings[Number(v)];
    if (cell.getAttribute('t') === 'str') return v;
    return Number(v);
  };
  const catalog = new Map();
  nodes(sheet, 'row').forEach((row) => {
    const cells = nodes(row, 'c');
    const name = value(cells.find((cell) => /^B\d+$/.test(cell.getAttribute('r'))));
    const price = value(cells.find((cell) => /^D\d+$/.test(cell.getAttribute('r'))));
    if (typeof name !== 'string' || !name.trim() || !Number.isSafeInteger(price) || price < 0) return;
    const key = name.trim();
    if (!catalog.has(key)) catalog.set(key, []);
    catalog.get(key).push(price);
  });
  const orders = parsed.orders.map((order) => ({
    name: order.name,
    items: order.items.map((item) => {
      const product = aliases[item.product] || item.product;
      const prices = catalog.get(product) || [];
      if (prices.length !== 1) throw new Error(`商品「${item.product}」價格不存在或規格不唯一，請確認`);
      return { product, quantity: item.quantity, price: prices[0] };
    }),
  }));
  return { sheetName: candidates[0].toISOString().slice(0, 10).replaceAll('-', ''), orders };
}
