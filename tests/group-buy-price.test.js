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
  expect(result.getWorksheet('20270103').getCell('D4').value).toBe(180);
  expect(result.getWorksheet('20270103').getCell('C4').value).toBe(0);
  expect(result.getWorksheet('歷史').getCell('A1').value.formula).toBe('1+2');
  await expect(priceGroupBuy(buffer, { ...request, text: '1/3團購\n小育：生日蛋糕1' })).rejects.toThrow('規格不唯一');
  await expect(priceGroupBuy(buffer, { ...request, text: '1/3團購\n小育：不存在1' })).rejects.toThrow('價格不存在');
});

test('辨識商品別名及精確規格，避免同品名不同規格混用價格', async () => {
  const book = new ExcelJS.Workbook();
  const catalog = book.addWorksheet('價目表');
  catalog.addRows([
    ['麵包', '波蘿', '', 25],
    ['麵包', '蒜香乳酪軟法', '半條', 35],
    ['麵包', '蛋糕吐司', '', 100],
    ['蛋糕', '古早味蛋糕', '6 吋', 55],
    ['蛋糕', '古早味蛋糕', '8 吋', 100],
  ]);
  const buffer = await book.xlsx.writeBuffer();
  const price = async (order) => priceGroupBuy(buffer, { text: '12/22團購\n測試：' + order, receivedAt: '2026-12-23' });
  const items = (await price('菠蘿2 蒜香乳酪1、蛋糕吐司（綜合口味）1、古早味蛋糕6寸2、古早味蛋糕8吋1')).orders[0].items;
  expect(items).toEqual([
    { product: '波蘿', quantity: 2, price: 25 },
    { product: '蒜香乳酪軟法', quantity: 1, price: 35 },
    { product: '蛋糕吐司', quantity: 1, price: 100 },
    { product: '古早味蛋糕 6 吋', quantity: 2, price: 55 },
    { product: '古早味蛋糕 8 吋', quantity: 1, price: 100 },
  ]);
  await expect(price('古早味蛋糕1')).rejects.toThrow('規格不唯一');
  await expect(price('抹茶奶凍1')).rejects.toThrow('價格不存在');
  const continuous = (await price('古早味蛋糕6寸2蛋糕吐司（綜合口味）1菠蘿2')).orders[0].items;
  expect(continuous).toEqual([
    { product: '古早味蛋糕 6 吋', quantity: 2, price: 55 },
    { product: '蛋糕吐司', quantity: 1, price: 100 },
    { product: '波蘿', quantity: 2, price: 25 },
  ]);
  expect((await price('古早味蛋糕8吋12菠蘿20')).orders[0].items.map((item) => item.quantity)).toEqual([12, 20]);
  await expect(price('古早味蛋糕2菠蘿2')).rejects.toThrow('規格不唯一');
  await expect(price('蛋糕吐司1未知品項2')).rejects.toThrow('價格不存在');
  await expect(price('蛋糕吐司1菠蘿1波蘿2')).rejects.toThrow('重複');
});
