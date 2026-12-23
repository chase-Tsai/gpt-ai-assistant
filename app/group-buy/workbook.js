import JSZip from 'jszip';
import { createHash } from 'node:crypto';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';

const marker = 'LINE_GROUP_BUY_V1';
const sheetPattern = /^\d{8}$/;
const fingerprint = (xml) => createHash('sha256').update(xml).digest('hex');

/** 更新程式建立的團購分頁，保留其他分頁。 */
export async function updateWorkbook(buffer, data) {
  if (!data || !sheetPattern.test(data.sheetName || '') || !Array.isArray(data.orders)
      || !data.orders.length || data.orders.length > 200) throw new Error('日期或訂單資料格式錯誤');
  const date = data.sheetName;
  const { eventTimestamp } = data;
  if (eventTimestamp !== undefined && (!Number.isSafeInteger(eventTimestamp) || eventTimestamp <= 0)) {
    throw new Error('訊息時間無效');
  }
  const y = Number(date.slice(0, 4));
  const m = Number(date.slice(4, 6));
  const d = Number(date.slice(6, 8));
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (y < 2000 || y > 2100 || dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1
      || dt.getUTCDate() !== d) throw new Error('日期無效');
  const people = new Set();
  const products = new Map();
  data.orders.forEach((order) => {
    if (typeof order.name !== 'string' || !order.name.trim() || order.name.length > 80
        || people.has(order.name.trim()) || !Array.isArray(order.items) || !order.items.length) {
      throw new Error('訂購人或訂單格式錯誤');
    }
    people.add(order.name.trim());
    const seen = new Set();
    order.items.forEach((item) => {
      if (typeof item.product !== 'string' || !item.product.trim() || item.product.length > 80
          || !Number.isSafeInteger(item.quantity) || item.quantity < 1 || item.quantity > 10000
          || !Number.isSafeInteger(item.price) || item.price < 0 || item.price > 1000000) {
        throw new Error('商品、數量或價格不正確');
      }
      const product = item.product.trim();
      if (seen.has(product) || (products.has(product) && products.get(product) !== item.price)) {
        throw new Error('商品重複或單價不一致');
      }
      seen.add(product);
      products.set(product, item.price);
    });
  });
  if (products.size > 50) throw new Error('商品數量過多');
  const zip = await JSZip.loadAsync(buffer);
  const read = async (path) => {
    if (!zip.file(path)) throw new Error('Excel 結構不完整');
    return zip.file(path).async('string');
  };
  const parse = (xml) => new DOMParser({ onError: (level) => { if (level !== 'warning') throw new Error('Excel XML 格式錯誤'); } }).parseFromString(xml, 'application/xml');
  const serialize = (doc) => new XMLSerializer().serializeToString(doc);
  const workbookPath = 'xl/workbook.xml';
  const relsPath = 'xl/_rels/workbook.xml.rels';
  const typesPath = '[Content_Types].xml';
  const book = parse(await read(workbookPath));
  const rels = parse(await read(relsPath));
  const sheets = Array.from(book.getElementsByTagNameNS('*', 'sheet'));
  const relationships = Array.from(rels.getElementsByTagNameNS('*', 'Relationship'));
  const existing = sheets.find((s) => s.getAttribute('name') === date);
  let sheetPath;
  if (existing) {
    const rid = existing.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    const rel = relationships.find((r) => r.getAttribute('Id') === rid);
    if (!rel || !/^worksheets\/sheet\d+\.xml$/.test(rel.getAttribute('Target'))) throw new Error('目標分頁路徑不支援');
    sheetPath = `xl/${rel.getAttribute('Target')}`;
    const oldSheet = await read(sheetPath);
    if (!oldSheet.includes(`<!-- ${marker} -->`)) throw new Error('目標日期分頁已存在且不是程式建立，停止更新');
    // 已納入版本檢查的分頁不可透過舊流程覆寫，也不能覆蓋人工編輯。
    const stamp = oldSheet.match(/<!-- LINE_EVENT (\d+) ([a-f0-9]{64}) -->$/);
    if (stamp || eventTimestamp !== undefined) {
      if (!stamp || fingerprint(oldSheet.slice(0, stamp.index)) !== stamp[2]) {
        throw new Error('分頁已變更或缺少版本紀錄，停止更新');
      }
      if (!eventTimestamp || eventTimestamp <= Number(stamp[1])) throw new Error('接龍重複或已過期');
    }
  } else {
    const usedIds = new Set(relationships.map((r) => r.getAttribute('Id')));
    let ridNumber = 1;
    while (usedIds.has(`rId${ridNumber}`)) ridNumber += 1;
    let sheetNumber = 1;
    while (zip.file(`xl/worksheets/sheet${sheetNumber}.xml`)) sheetNumber += 1;
    sheetPath = `xl/worksheets/sheet${sheetNumber}.xml`;
    const sheetId = Math.max(0, ...sheets.map((s) => Number(s.getAttribute('sheetId')) || 0)) + 1;
    const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const relNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const sheet = book.createElementNS(ns, 'sheet');
    sheet.setAttribute('name', date); sheet.setAttribute('sheetId', String(sheetId));
    sheet.setAttributeNS(relNs, 'r:id', `rId${ridNumber}`);
    const parent = book.getElementsByTagNameNS(ns, 'sheets')[0];
    if (!parent) throw new Error('Excel 分頁清單不存在');
    parent.appendChild(sheet);
    const rel = rels.createElementNS('http://schemas.openxmlformats.org/package/2006/relationships', 'Relationship');
    rel.setAttribute('Id', `rId${ridNumber}`);
    rel.setAttribute('Type', `${relNs}/worksheet`);
    rel.setAttribute('Target', `worksheets/sheet${sheetNumber}.xml`);
    rels.documentElement.appendChild(rel);
    const types = parse(await read(typesPath));
    const content = types.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override');
    content.setAttribute('PartName', `/${sheetPath}`);
    content.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml');
    types.documentElement.appendChild(content);
    zip.file(workbookPath, serialize(book)); zip.file(relsPath, serialize(rels)); zip.file(typesPath, serialize(types));
  }
  const productNames = [...products.keys()];
  const totalCol = productNames.length + 2;
  const rows = [];
  const colName = (n) => { let s = ''; while (n > 0) { n -= 1; s = String.fromCharCode(65 + (n % 26)) + s; n = Math.floor(n / 26); } return s; };
  const escape = (v) => String(v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const cell = (column, row, value) => typeof value === 'number'
    ? `<c r="${colName(column)}${row}"><v>${value}</v></c>`
    : `<c r="${colName(column)}${row}" t="inlineStr"><is><t xml:space="preserve">${escape(value)}</t></is></c>`;
  const writeRow = (r, values) => { rows.push(`<row r="${r}">${values.map(([column, value]) => cell(column, r, value)).join('')}</row>`); };
  writeRow(1, [[1, date], ...productNames.map((p, i) => [i + 2, p]), [totalCol, '金額小計']]);
  writeRow(2, [[1, '價錢'], ...productNames.map((p, i) => [i + 2, products.get(p)])]);
  const totals = new Array(productNames.length).fill(0);
  let grandTotal = 0;
  data.orders.forEach((order, index) => {
    const row = index + 3;
    let total = 0;
    const entries = [[1, order.name.trim()]];
    order.items.forEach((item) => {
      const columnIndex = productNames.indexOf(item.product.trim());
      entries.push([columnIndex + 2, item.quantity]);
      totals[columnIndex] += item.quantity;
      total += item.quantity * item.price;
    });
    entries.sort((a, b) => a[0] - b[0]);
    entries.push([totalCol, total]); writeRow(row, entries);
    grandTotal += total;
  });
  const summaryRow = data.orders.length + 3;
  writeRow(summaryRow, [[1, '小計'], ...totals.map((v, i) => [i + 2, v]), [totalCol, grandTotal]]);
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><!-- ${marker} --><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows.join('')}</sheetData></worksheet>`;
  zip.file(sheetPath, eventTimestamp ? xml + `<!-- LINE_EVENT ${eventTimestamp} ${fingerprint(xml)} -->` : xml);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
