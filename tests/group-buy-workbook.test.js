import { expect, test } from '@jest/globals';
import ExcelJS from 'exceljs';
import { updateWorkbook } from '../app/group-buy/workbook.js';

const order = { sheetName: '20270103', orders: [
  { name: '小明', items: [{ product: '司康', quantity: 2, price: 90 }] },
  { name: '小美', items: [{ product: '司康', quantity: 1, price: 90 }, { product: '波羅', quantity: 2, price: 25 }] },
] };

test('新增與更新程式分頁，保留其他分頁內容及公式', async () => {
  const original = new ExcelJS.Workbook();
  const old = original.addWorksheet('歷史');
  old.getCell('A1').value = '保留';
  old.getCell('B1').value = { formula: '1+2', result: 3 };
  let bytes = await updateWorkbook(await original.xlsx.writeBuffer(), order);
  const first = new ExcelJS.Workbook();
  await first.xlsx.load(bytes);
  expect(first.getWorksheet('歷史').getCell('B1').value.formula).toBe('1+2');
  expect(first.getWorksheet('20270103').getCell('D5').value).toBe(320);
  const replacement = { ...order, orders: [order.orders[0]] };
  bytes = await updateWorkbook(bytes, replacement);
  const second = new ExcelJS.Workbook();
  await second.xlsx.load(bytes);
  expect(second.getWorksheet('20270103').getCell('C4').value).toBe(180);
  expect(second.getWorksheet('歷史').getCell('A1').value).toBe('保留');
});

test('不覆蓋既有非程式分頁與不明價格', async () => {
  const original = new ExcelJS.Workbook();
  original.addWorksheet('20270103').getCell('A1').value = '既有資料';
  const bytes = await original.xlsx.writeBuffer();
  await expect(updateWorkbook(bytes, order)).rejects.toThrow('不是程式建立');
  await expect(updateWorkbook(bytes, { ...order, orders: [{ name: '小明', items: [{ product: '司康', quantity: 1 }] }] })).rejects.toThrow('價格');
});
