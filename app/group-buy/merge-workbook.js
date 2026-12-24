import { DOMParser, XMLSerializer } from '@xmldom/xmldom';

const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const nodes = (parent, name) => Array.from(parent.getElementsByTagNameNS('*', name));
const columnName = (number) => {
  let name = '';
  for (let n = number; n; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + (n - 1) % 26) + name;
  return name;
};
const columnNumber = (name) => [...name].reduce((number, char) => number * 26 + char.charCodeAt(0) - 64, 0);

export function mergeOrderSheet(xml, strings, order, products) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const sheetData = nodes(doc, 'sheetData')[0];
  if (!sheetData) throw new Error('日期分頁結構不完整');
  const rows = new Map(nodes(sheetData, 'row').map((row) => [Number(row.getAttribute('r')), row]));
  const cells = new Map(nodes(sheetData, 'c').map((cell) => [cell.getAttribute('r'), cell]));
  const value = (cell) => {
    if (!cell) return '';
    const raw = nodes(cell, 'v')[0]?.textContent;
    if (cell.getAttribute('t') === 's') return strings[Number(raw)] || '';
    if (cell.getAttribute('t') === 'inlineStr') return nodes(cell, 't').map((t) => t.textContent).join('');
    return raw ?? '';
  };
  const formula = (cell) => !!cell && nodes(cell, 'f').length > 0;
  const at = (row, col) => cells.get(columnName(col) + row);
  const text = (row, col) => value(at(row, col));
  const hasData = (cell) => formula(cell) || value(cell) !== '';
  if (text(1, 1) !== order.sheetName || text(2, 1) !== '價錢') throw new Error('目標日期分頁已存在且不是程式建立，停止更新');
  const headers = nodes(rows.get(1), 'c');
  const totals = headers.filter((cell) => value(cell) === '金額小計');
  const summaries = [...rows.keys()].filter((row) => text(row, 1) === '小計');
  if (totals.length !== 1 || summaries.length !== 1 || summaries[0] < 3) throw new Error('日期分頁訂單範圍不唯一');
  const oldTotal = columnNumber(totals[0].getAttribute('r').replace(/\d+$/, ''));
  const oldSummary = summaries[0];
  const names = [];
  for (let col = 2; col < oldTotal; col += 1) {
    const product = text(1, col);
    if (!product || names.includes(product)) throw new Error('日期分頁商品欄不完整或重複');
    names.push(product);
  }
  const orderedProducts = new Map(names.map((name, index) => [name, index + 2]));
  for (const name of products.keys()) {
    if (!orderedProducts.has(name)) orderedProducts.set(name, orderedProducts.size + 2);
  }
  const totalCol = orderedProducts.size + 2;
  const existingPeople = new Map();
  const emptyRows = [];
  for (let row = 3; row < oldSummary; row += 1) {
    const person = text(row, 1);
    if (!person) {
      if (![...cells.values()].some((cell) => cell.getAttribute('r').match(/\d+$/)?.[0] === String(row) && hasData(cell))) emptyRows.push(row);
      continue;
    }
    if (existingPeople.has(person)) throw new Error('日期分頁訂購人重複');
    existingPeople.set(person, row);
  }
  const wanted = new Map(order.orders.map((person) => [person.name.trim(), person]));
  const placements = new Map();
  for (const name of wanted.keys()) if (existingPeople.has(name)) placements.set(name, existingPeople.get(name));
  // 只重用未填寫的列，避免把原訂購人的人工備註套到新訂購人。
  let nextRow = oldSummary;
  for (const name of wanted.keys()) if (!placements.has(name)) placements.set(name, emptyRows.shift() ?? nextRow++);
  const summaryRow = Math.max(oldSummary, nextRow);
  const oldTable = (row, col) => row <= oldSummary && col <= oldTotal;
  if (totalCol > 100 || summaryRow > 500) throw new Error('日期分頁超過安全更新範圍');
  const planned = new Map();
  const assign = (row, col, val, isTotal = false) => planned.set(columnName(col) + row, { row, col, val, isTotal });
  for (const [name, col] of orderedProducts) {
    assign(1, col, name);
    const price = products.has(name) ? products.get(name) : text(2, col);
    if (price !== '' && !Number.isFinite(Number(price))) throw new Error('舊商品單價不是數字');
    assign(2, col, price === '' ? '' : Number(price));
  }
  assign(1, totalCol, '金額小計');
  assign(2, totalCol, '');
  const productTotals = new Map([...orderedProducts.keys()].map((name) => [name, 0]));
  let grandTotal = 0;
  for (let row = 3; row < summaryRow; row += 1) {
    const person = [...placements.entries()].find(([, location]) => location === row)?.[0];
    const oldPerson = text(row, 1);
    // 舊合計列移到新位置，清除其舊管理欄；其他人工空白列不變。
    if (!person && !oldPerson) continue;
    assign(row, 1, person || '');
    const quantities = new Map((person ? wanted.get(person).items : []).map((item) => [item.product.trim(), item]));
    let total = 0;
    for (const [name, col] of orderedProducts) {
      const item = quantities.get(name);
      assign(row, col, item?.quantity || '');
      if (item) { productTotals.set(name, productTotals.get(name) + item.quantity); total += item.quantity * item.price; }
    }
    assign(row, totalCol, person ? total : '', !!person);
    grandTotal += total;
  }
  assign(summaryRow, 1, '小計');
  for (const [name, col] of orderedProducts) assign(summaryRow, col, productTotals.get(name), true);
  assign(summaryRow, totalCol, grandTotal, true);
  const layoutChanged = totalCol !== oldTotal || summaryRow !== oldSummary;
  for (const [address, { row, col, val, isTotal }] of planned) {
    const cell = cells.get(address);
    const oldValue = value(cell);
    if (!oldTable(row, col) && hasData(cell)) throw new Error(`新增訂單範圍與人工資料衝突（${address}）`);
    if (formula(cell)) {
      if (layoutChanged || (!isTotal && String(val) !== oldValue)) throw new Error(`訂單更新與既有公式衝突（${address}）`);
    }
  }
  if (layoutChanged && [...cells.values()].some((cell) => formula(cell)
    && Number(cell.getAttribute('r').match(/\d+$/)?.[0]) <= oldSummary
    && columnNumber(cell.getAttribute('r').replace(/\d+$/, '')) <= oldTotal)) {
    throw new Error('新增列或欄與既有訂單公式衝突，停止更新');
  }
  const make = (tag) => doc.createElementNS(ns, tag);
  const ensureCell = (row, col) => {
    const address = columnName(col) + row;
    if (cells.has(address)) return cells.get(address);
    let rowNode = rows.get(row);
    if (!rowNode) {
      rowNode = make('row');
      rowNode.setAttribute('r', String(row));
      const next = [...rows.entries()].filter(([r]) => r > row).sort((a, b) => a[0] - b[0])[0];
      sheetData.insertBefore(rowNode, next?.[1] || null);
      rows.set(row, rowNode);
    }
    const cell = make('c');
    cell.setAttribute('r', address);
    const nextCell = nodes(rowNode, 'c').find((c) => columnNumber(c.getAttribute('r').replace(/\d+$/, '')) > col);
    rowNode.insertBefore(cell, nextCell || null);
    cells.set(address, cell);
    return cell;
  };
  for (const [address, { row, col, val, isTotal }] of planned) {
    const oldCell = cells.get(address);
    if (formula(oldCell)) {
      // 不猜測自訂公式的運算結果，讓 Excel 開啟時重新計算。
      continue;
    }
    if (String(val) === value(oldCell)) continue;
    if (!oldCell && val === '') continue;
    const cell = ensureCell(row, col);
    for (const child of Array.from(cell.childNodes)) if (['v', 'is'].includes(child.localName)) cell.removeChild(child);
    cell.removeAttribute('t');
    if (val === '') continue;
    if (typeof val === 'number') {
      const v = make('v'); v.textContent = String(val); cell.appendChild(v);
    } else {
      cell.setAttribute('t', 'inlineStr');
      const inline = make('is'); const content = make('t');
      content.setAttribute('xml:space', 'preserve'); content.textContent = val;
      inline.appendChild(content); cell.appendChild(inline);
    }
  }
  // 保留樣式、列高、欄寬、附註、合併儲存格及其他工作表 XML。
  const dim = nodes(doc, 'dimension')[0];
  if (dim) {
    const end = dim.getAttribute('ref').split(':').at(-1)?.match(/^([A-Z]+)(\d+)$/);
    if (end) dim.setAttribute('ref', `A1:${columnName(Math.max(totalCol, columnNumber(end[1])))}${Math.max(summaryRow, Number(end[2]))}`);
  }
  return new XMLSerializer().serializeToString(doc);
}
