import { expect, test } from '@jest/globals';
import ExcelJS from 'exceljs';
import { priceGroupBuy } from '../app/group-buy/price.js';
import { updateWorkbook } from '../app/group-buy/workbook.js';

test('依價目表計價並以最新完整清單更新同一分頁', async () => {
  const book = new ExcelJS.Workbook();
  const catalog = book.addWorksheet('蛋糕好吃｜價目表');
  catalog.addRow(['類別', '司康葡萄鬆餅', '8 入', 90]);
  catalog.addRow(['類別', '波蘿', '', 25]);
  catalog.addRow(['類別', '生日蛋糕', '6 吋', 460]);
  catalog.addRow(['類別', '生日蛋糕', '8 吋', 600]);
  book.addWorksheet('歷史').getCell('A1').value = { formula: '1+2', result: 3 };
  let buffer = await book.xlsx.writeBuffer();
  const request = { text: '1/3團購\n小育：司康1、波羅2', receivedAt: '2026-12-21' };
  const priced = await priceGroupBuy(buffer, request);
  expect(priced.sheetName).toBe('20270103');
  expect(priced.orders[0].items[1].price).toBe(25);
  buffer = await updateWorkbook(buffer, priced);
  const newer = await priceGroupBuy(buffer, { ...request, text: '1/3團購\n小育：司康2' });
  buffer = await updateWorkbook(buffer, newer);
  const result = new ExcelJS.Workbook();
  await result.xlsx.load(buffer);
  expect(result.getWorksheet('20270103').getCell('C4').value).toBe(180);
  expect(result.getWorksheet('歷史').getCell('A1').value.formula).toBe('1+2');
  await expect(priceGroupBuy(buffer, { ...request, text: '1/3團購\n小育：生日蛋糕1' })).rejects.toThrow('規格不唯一');
  await expect(priceGroupBuy(buffer, { ...request, text: '1/3團購\n小育：不存在1' })).rejects.toThrow('價格不存在');
});
