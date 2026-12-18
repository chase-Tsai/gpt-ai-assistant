import { expect, test } from '@jest/globals';
import parseGroupBuy from '../app/group-buy/parse.js';
import groupBuyHandler from '../app/handlers/group-buy.js';

test('辨識完整接龍並保留商品數量', () => {
  const result = parseGroupBuy('12/17麵包車（預定）\n小育：司康1、波羅1、無花果乳酪1\n惠朱:司康1、無花果乳酪1 肉鬆貝貝1\n小傑：司康2');
  expect(result.errors).toEqual([]);
  expect(result.orders).toHaveLength(3);
  expect(result.orders[1].items[2]).toEqual({ product: '肉鬆貝貝', quantity: 1 });
});

test('錯誤日期、重複姓名與不明數量應標示', () => {
  const result = parseGroupBuy('2/30團購\n小明：蘋果1、香蕉\n小明：蘋果2');
  expect(result.errors).toHaveLength(3);
});

test('未設定或群組不符時不攔截既有對話', () => {
  const previousPreview = process.env.GROUP_BUY_PREVIEW;
  const previousGroup = process.env.GROUP_BUY_GROUP_ID;
  try {
    delete process.env.GROUP_BUY_PREVIEW;
    process.env.GROUP_BUY_GROUP_ID = 'group-a';
    const context = { event: { isGroup: true, text: '12/17團購\n小明：蘋果1' }, groupId: 'group-a' };
    expect(groupBuyHandler(context)).toBe(false);
    process.env.GROUP_BUY_PREVIEW = 'true';
    context.groupId = 'group-b';
    expect(groupBuyHandler(context)).toBe(false);
    context.groupId = 'group-a';
    context.pushText = (text) => { context.reply = text; };
    expect(groupBuyHandler(context)).toBe(context);
    expect(context.reply).toContain('尚未更新 Excel');
  } finally {
    if (previousPreview === undefined) delete process.env.GROUP_BUY_PREVIEW;
    else process.env.GROUP_BUY_PREVIEW = previousPreview;
    if (previousGroup === undefined) delete process.env.GROUP_BUY_GROUP_ID;
    else process.env.GROUP_BUY_GROUP_ID = previousGroup;
  }
});
