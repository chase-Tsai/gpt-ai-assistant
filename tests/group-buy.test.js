import { expect, jest, test } from '@jest/globals';
import axios from 'axios';
import parseGroupBuy from '../app/group-buy/parse.js';
import groupBuyHandler from '../app/handlers/group-buy.js';
import handleEvents from '../app/app.js';
import { isGroupBuyOnlyEvent } from '../app/app.js';

test('辨識完整接龍並保留商品數量', () => {
  const result = parseGroupBuy('12/17麵包車（預定）\n小育：司康1、波羅1、無花果乳酪1\n惠朱:司康1、無花果乳酪1 肉鬆貝貝1\n小傑：司康2');
  expect(result.errors).toEqual([]);
  expect(result.orders).toHaveLength(3);
  expect(result.orders[1].items[2]).toEqual({ product: '肉鬆貝貝', quantity: 1 });
});

test('團購專用群組普通聊天及手動 AI 指令皆被忽略', async () => {
  const previous = { ...process.env };
  const request = jest.spyOn(axios, 'post');
  try {
    process.env.GROUP_BUY_ONLY = 'true';
    process.env.GROUP_BUY_ENABLED = 'true';
    process.env.GROUP_BUY_GROUP_ID = 'group-a';
    const event = (text) => ({
      type: 'message', replyToken: 'test-only', timestamp: Date.now(),
      source: { type: 'group', groupId: 'group-a', userId: 'test-user' },
      message: { type: 'text', text },
    });
    expect(isGroupBuyOnlyEvent(event('聊天'))).toBe(true);
    expect(isGroupBuyOnlyEvent({ source: { type: 'group', groupId: 'other' } })).toBe(false);
    expect(await handleEvents([event('聊天'), event('請問你好'), event('開啟自動回覆')])).toEqual([]);
    expect(request).not.toHaveBeenCalled();
  } finally {
    process.env = previous;
    request.mockRestore();
  }
});

test('僅向指定 Make 觸發器送出完整清單並回報處理狀態', async () => {
  const previous = { ...process.env };
  const post = jest.spyOn(axios, 'post').mockResolvedValue({ status: 200 });
  try {
    process.env.GROUP_BUY_ENABLED = 'true';
    process.env.GROUP_BUY_GROUP_ID = 'group-a';
    process.env.GROUP_BUY_MAKE_WEBHOOK = 'https://hook.us2.make.com/test-only';
    process.env.GROUP_BUY_MAKE_API_KEY = 'test-only-key';
    const context = { event: { isGroup: true, text: '1/3團購\n小育：司康2', timestamp: Date.parse('2026-12-21T12:00:00Z') }, groupId: 'group-a', pushText(text) { this.reply = text; } };
    await groupBuyHandler(context);
    const payload = JSON.parse(post.mock.calls[0][1].order);
    expect(payload).toEqual({ text: context.event.text, receivedAt: '2026-12-21', eventTimestamp: context.event.timestamp });
    expect(post.mock.calls[0][2].headers['x-make-apikey']).toBe('test-only-key');
    expect(post.mock.calls[0][2].maxRedirects).toBe(0);
    expect(context.reply).toContain('已送出');
    post.mockRejectedValueOnce(new Error('unavailable'));
    await groupBuyHandler(context);
    expect(context.reply).toContain('失敗或逾時');
    delete process.env.GROUP_BUY_MAKE_API_KEY;
    await groupBuyHandler(context);
    expect(context.reply).toContain('設定不完整');
    expect(post).toHaveBeenCalledTimes(2);
  } finally {
    process.env = previous;
    post.mockRestore();
  }
});

test('錯誤日期、重複姓名與不明數量應標示', () => {
  const result = parseGroupBuy('2/30團購\n小明：蘋果1、香蕉\n小明：蘋果2');
  expect(result.errors).toHaveLength(3);
});

test('群組識別僅在明確啟用時回覆', async () => {
  const previous = process.env.GROUP_BUY_DISCOVERY;
  try {
    const context = { event: { isGroup: true, text: '查詢團購群組ID' }, groupId: 'group-a', pushText(text) { this.reply = text; } };
    delete process.env.GROUP_BUY_DISCOVERY;
    expect(await groupBuyHandler(context)).toBe(false);
    process.env.GROUP_BUY_DISCOVERY = 'true';
    expect(await groupBuyHandler(context)).toBe(context);
    expect(context.reply).toContain('group-a');
  } finally {
    if (previous === undefined) delete process.env.GROUP_BUY_DISCOVERY;
    else process.env.GROUP_BUY_DISCOVERY = previous;
  }
});

test('未設定或群組不符時不攔截既有對話', async () => {
  const previousPreview = process.env.GROUP_BUY_PREVIEW;
  const previousGroup = process.env.GROUP_BUY_GROUP_ID;
  try {
    delete process.env.GROUP_BUY_PREVIEW;
    process.env.GROUP_BUY_GROUP_ID = 'group-a';
    const context = { event: { isGroup: true, text: '12/17團購\n小明：蘋果1' }, groupId: 'group-a' };
    expect(await groupBuyHandler(context)).toBe(false);
    process.env.GROUP_BUY_PREVIEW = 'true';
    context.groupId = 'group-b';
    expect(await groupBuyHandler(context)).toBe(false);
    context.groupId = 'group-a';
    context.pushText = (text) => { context.reply = text; };
    expect(await groupBuyHandler(context)).toBe(context);
    expect(context.reply).toContain('尚未更新 Excel');
  } finally {
    if (previousPreview === undefined) delete process.env.GROUP_BUY_PREVIEW;
    else process.env.GROUP_BUY_PREVIEW = previousPreview;
    if (previousGroup === undefined) delete process.env.GROUP_BUY_GROUP_ID;
    else process.env.GROUP_BUY_GROUP_ID = previousGroup;
  }
});
