import { replyMessage } from '../utils/index.js';
import {
  activateHandler,
  commandHandler,
  continueHandler,
  deactivateHandler,
  deployHandler,
  docHandler,
  drawHandler,
  forgetHandler,
  enquireHandler,
  reportHandler,
  retryHandler,
  searchHandler,
  talkHandler,
  versionHandler,
} from './handlers/index.js';
import Context from './context.js';
import Event from './models/event.js';
import groupBuyHandler from './handlers/group-buy.js';

export const isGroupBuyOnlyEvent = (event) => process.env.GROUP_BUY_ONLY === 'true'
  && event.source?.type === 'group' && event.source.groupId === process.env.GROUP_BUY_GROUP_ID;

/**
 * @param {Context} context
 * @returns {Promise<Context>}
 */
const handleContext = async (context) => (
  (await groupBuyHandler(context))
  || activateHandler(context)
  || commandHandler(context)
  || continueHandler(context)
  || deactivateHandler(context)
  || deployHandler(context)
  || docHandler(context)
  || drawHandler(context)
  || forgetHandler(context)
  || enquireHandler(context)
  || reportHandler(context)
  || retryHandler(context)
  || searchHandler(context)
  || versionHandler(context)
  || talkHandler(context)
  || context
);

// 團購專用群組先分流，普通聊天不需要查詢 LINE 使用者資料或呼叫 AI。
async function initializeContext(context) {
  if (isGroupBuyOnlyEvent(context.event)) {
    await groupBuyHandler(context);
    return context;
  }
  return context.initialize();
}

const handleEvents = async (events = []) => (
  (Promise.all(
    (await Promise.all(
      (await Promise.all(events
        .map((event) => new Event(event))
        .filter((event) => event.isMessage && event.isText)
        .map((event) => new Context(event))
        .map(initializeContext)))
        .map((context) => (!context.error && !isGroupBuyOnlyEvent(context.event) ? handleContext(context) : context)),
    ))
      .filter((context) => context.messages.length > 0)
      .map((context) => replyMessage(context)),
  ))
);

export default handleEvents;
