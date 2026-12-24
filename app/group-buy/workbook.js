import JSZip from 'jszip';
import { createHash } from 'node:crypto';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { mergeOrderSheet } from './merge-workbook.js';

const marker = 'LINE_GROUP_BUY_V1';
const sheetPattern = /^\d{8}$/;
const fingerprint = (xml) => createHash('sha256').update(xml).digest('hex');
const stateName = '_LINE_GROUP_BUY_STATE';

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
  const sheets = () => Array.from(book.getElementsByTagNameNS('*', 'sheet'));
  const relationships = () => Array.from(rels.getElementsByTagNameNS('*', 'Relationship'));
  const pathFor = (sheet) => {
    const rid = sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    const rel = relationships().find((r) => r.getAttribute('Id') === rid);
    if (!rel || !/^worksheets\/sheet\d+\.xml$/.test(rel.getAttribute('Target'))) throw new Error('目標分頁路徑不支援');
    return `xl/${rel.getAttribute('Target')}`;
  };
  const addSheet = async (name, hidden = false) => {
    const usedIds = new Set(relationships().map((r) => r.getAttribute('Id')));
    let ridNumber = 1;
    while (usedIds.has(`rId${ridNumber}`)) ridNumber += 1;
    let sheetNumber = 1;
    while (zip.file(`xl/worksheets/sheet${sheetNumber}.xml`)) sheetNumber += 1;
    const sheetPath = `xl/worksheets/sheet${sheetNumber}.xml`;
    const sheetId = Math.max(0, ...sheets().map((s) => Number(s.getAttribute('sheetId')) || 0)) + 1;
    const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const relNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const sheet = book.createElementNS(ns, 'sheet');
    sheet.setAttribute('name', name); sheet.setAttribute('sheetId', String(sheetId));
    if (hidden) sheet.setAttribute('state', 'hidden');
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
    // 先佔用新路徑，避免同一次更新新增兩張工作表時重用編號。
    zip.file(sheetPath, '');
    return sheetPath;
  };
  let strings = [];
  if (zip.file('xl/sharedStrings.xml')) {
    strings = Array.from(parse(await read('xl/sharedStrings.xml')).getElementsByTagNameNS('*', 'si'))
      .map((si) => Array.from(si.getElementsByTagNameNS('*', 't')).map((t) => t.textContent).join(''));
  }
  const state = new Map();
  const stateSheet = sheets().find((s) => s.getAttribute('name') === stateName);
  let statePath;
  if (stateSheet) {
    statePath = pathFor(stateSheet);
    const doc = parse(await read(statePath));
    const value = (c) => {
      const raw = c?.getElementsByTagNameNS('*', 'v')[0]?.textContent;
      if (c?.getAttribute('t') === 's') return strings[Number(raw)];
      if (c?.getAttribute('t') === 'inlineStr') return Array.from(c.getElementsByTagNameNS('*', 't')).map((x) => x.textContent).join('');
      return raw;
    };
    const rows = Array.from(doc.getElementsByTagNameNS('*', 'row'));
    for (const row of rows) {
      const cells = Array.from(row.getElementsByTagNameNS('*', 'c'));
      if (!cells.length) continue;
      const rowNo = row.getAttribute('r');
      const key = value(cells.find((c) => c.getAttribute('r') === 'A' + rowNo));
      const timestamp = value(cells.find((c) => c.getAttribute('r') === 'B' + rowNo));
      if (!key && !timestamp) continue;
      if (rowNo === '1' && key === 'LINE_GROUP_BUY_STATE' && timestamp === '1') continue;
      if (!sheetPattern.test(key || '') || !Number.isSafeInteger(Number(timestamp)) || Number(timestamp) <= 0 || state.has(key)) throw new Error('團購時間紀錄不正確');
      state.set(key, Number(timestamp));
    }
    const first = rows.find((r) => r.getAttribute('r') === '1');
    if (!first || value(first.getElementsByTagNameNS('*', 'c')[0]) !== 'LINE_GROUP_BUY_STATE') throw new Error('團購時間紀錄不正確');
  }
  const existing = sheets().find((s) => s.getAttribute('name') === date);
  let sheetPath;
  if (existing) {
    sheetPath = pathFor(existing);
    const oldSheet = await read(sheetPath);
    const stamp = oldSheet.match(/<!-- LINE_EVENT (\d+) ([a-f0-9]{64}) -->$/);
    const lastEvent = state.get(date) || (stamp ? Number(stamp[1]) : 0) || data.legacyEventTimestamp;
    if (!oldSheet.includes(`<!-- ${marker} -->`) && !lastEvent) throw new Error('目標日期分頁已存在且不是程式建立，停止更新');
    if (lastEvent) {
      if (!eventTimestamp || eventTimestamp <= lastEvent) throw new Error('接龍重複或已過期');
    } else if (eventTimestamp) throw new Error('缺少版本紀錄，停止更新');
    const merged = mergeOrderSheet(oldSheet, strings, data, products);
    zip.file(sheetPath, merged);
    if (parse(merged).getElementsByTagNameNS('*', 'f').length) {
      const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
      let calc = book.getElementsByTagNameNS(ns, 'calcPr')[0];
      if (!calc) {
        calc = book.createElementNS(ns, 'calcPr');
        const following = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];
        const next = Array.from(book.documentElement.childNodes).find((node) => following.includes(node.localName));
        book.documentElement.insertBefore(calc, next || null);
      }
      calc.setAttribute('fullCalcOnLoad', '1');
      zip.file(workbookPath, serialize(book));
    }
  } else {
    sheetPath = await addSheet(date);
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
  if (!existing) zip.file(sheetPath, eventTimestamp ? xml + `<!-- LINE_EVENT ${eventTimestamp} ${fingerprint(xml)} -->` : xml);
  if (eventTimestamp) {
    state.set(date, eventTimestamp);
    if (!statePath) statePath = await addSheet(stateName, true);
    const header = '<row r="1"><c r="A1" t="inlineStr"><is><t>LINE_GROUP_BUY_STATE</t></is></c><c r="B1"><v>1</v></c></row>';
    const stateRows = [...state.entries()].map(([key, timestamp], i) => {
      const r = i + 2;
      return `<row r="${r}"><c r="A${r}" t="inlineStr"><is><t>${key}</t></is></c><c r="B${r}"><v>${timestamp}</v></c></row>`;
    }).join('');
    zip.file(statePath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${header}${stateRows}</sheetData></worksheet>`);
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
