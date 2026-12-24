import JSZip from 'jszip';
import { DOMParser } from '@xmldom/xmldom';
import parseGroupBuy from './parse.js';

const aliases = {
  司康: '司康葡萄鬆餅',
  波羅: '波蘿',
  菠蘿: '波蘿',
  無花果: '無花果乳酪',
  蒜香乳酪: '蒜香乳酪軟法',
  '蛋糕吐司(綜合口味)': '蛋糕吐司',
};

export class OrderValidationError extends Error {}

// 正規化空白、全形標點與常見的尺寸寫法，價目仍以 Excel 為準。
function normalizeProduct(value) {
  return value.normalize('NFKC').replace(/\s+/g, '').replace(/(\d+)寸/g, '$1吋');
}

// 只接受價目表可唯一辨識的「品名＋數量」組合，規格中的數字不當成數量。
function splitContinuousItems(token, candidates) {
  if (token.length > 500) return null;
  const memo = new Map();
  function find(offset) {
    if (offset === token.length) return [[]];
    if (memo.has(offset)) return memo.get(offset);
    const results = [];
    const signatures = new Set();
    for (const [name, product] of candidates) {
      if (!token.startsWith(name, offset)) continue;
      const start = offset + name.length;
      const digits = token.slice(start).match(/^\d+/)?.[0] || '';
      for (let length = 1; length <= digits.length && length <= 5; length += 1) {
        const quantity = Number(digits.slice(0, length));
        if (quantity < 1 || quantity > 10000) continue;
        for (const tail of find(start + length)) {
          if (tail.length >= 50) continue;
          const items = [{ ...product, quantity }, ...tail];
          const signature = JSON.stringify(items);
          if (!signatures.has(signature)) {
            signatures.add(signature);
            results.push(items);
          }
          if (results.length > 1) {
            memo.set(offset, results);
            return results;
          }
        }
      }
    }
    memo.set(offset, results);
    return results;
  }
  const results = find(0);
  return results.length === 1 ? results[0] : null;
}

/** 依工作簿價目表解析接龍，無法確定的品項一律停止。 */
export async function priceGroupBuy(buffer, data) {
  if (typeof data.text !== 'string' || data.text.length > 20000
      || typeof data.receivedAt !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(data.receivedAt)) {
    throw new Error('接龍內容或接收日期不正確');
  }
  const parsed = parseGroupBuy(data.text);
  if (parsed.errors.length) throw new OrderValidationError(parsed.errors.join('；'));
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
    const specification = value(cells.find((cell) => /^C\d+$/.test(cell.getAttribute('r'))));
    const key = normalizeProduct(name.trim());
    if (!catalog.has(key)) catalog.set(key, []);
    catalog.get(key).push({ name: name.trim(), specification: typeof specification === 'string' ? specification.trim() : '', price });
  });
  const specifications = new Map();
  for (const [name, variants] of catalog) {
    for (const variant of variants) {
      if (!variant.specification) continue;
      const key = normalizeProduct(name + variant.specification);
      if (!specifications.has(key)) specifications.set(key, []);
      specifications.get(key).push(variant);
    }
  }
  const lookup = (key) => {
    const name = aliases[key] || key;
    return catalog.get(name) || specifications.get(name) || [];
  };
  const pricedProduct = (variant) => ({
    product: catalog.get(normalizeProduct(variant.name)).length > 1
      ? `${variant.name} ${variant.specification}` : variant.name,
    price: variant.price,
  });
  const keys = new Set([...catalog.keys(), ...specifications.keys(), ...Object.keys(aliases)]);
  const candidatesForSplit = [...keys].filter((key) => lookup(key).length === 1)
    .map((key) => [key, pricedProduct(lookup(key)[0])]);
  const orders = parsed.orders.map((order) => {
    const items = order.items.flatMap((item) => {
      const key = normalizeProduct(item.product);
      const matches = lookup(key);
      if (matches.length === 1) return [{ ...pricedProduct(matches[0]), quantity: item.quantity }];
      const split = matches.length === 0 ? splitContinuousItems(key + item.quantity, candidatesForSplit) : null;
      if (!split || split.length < 2) throw new OrderValidationError(`商品「${item.product}」價格不存在或規格不唯一，請確認`);
      return split;
    });
    const seen = new Set();
    for (const item of items) {
      if (seen.has(item.product)) throw new OrderValidationError(`訂單商品「${item.product}」重複，請確認`);
      seen.add(item.product);
    }
    return { name: order.name, items };
  });
  return { sheetName: candidates[0].toISOString().slice(0, 10).replaceAll('-', ''), orders };
}
