import express from 'express';
import { handleEvents, printPrompts } from '../app/index.js';
import { isGroupBuyOnlyEvent } from '../app/app.js';
import config from '../config/index.js';
import { validateLineSignature } from '../middleware/index.js';
import storage from '../storage/index.js';
import { fetchVersion, getVersion } from '../utils/index.js';
import { authorize, receiveWorkbook, processWorkbook } from '../app/group-buy/endpoint.js';
import { createDriveSyncHandler } from '../app/group-buy/drive-sync.js';

const app = express();

app.post('/group-buy/workbook', authorize, receiveWorkbook, processWorkbook);

app.use(express.json({
  verify: (req, res, buf) => {
    req.rawBody = buf.toString();
  },
}));

app.post('/group-buy/drive-sync-test', authorize, createDriveSyncHandler());
app.post('/group-buy/drive-sync', authorize, createDriveSyncHandler({}, true));

app.get('/', (req, res) => {
  if (config.APP_URL) {
    res.redirect(config.APP_URL);
    return;
  }
  res.sendStatus(200);
});

app.get('/info', async (req, res) => {
  const currentVersion = getVersion();
  const latestVersion = await fetchVersion();
  res.status(200).send({ currentVersion, latestVersion });
});

app.post(config.APP_WEBHOOK_PATH, validateLineSignature, async (req, res) => {
  try {
    const events = Array.isArray(req.body.events) ? req.body.events : [];
    if (events.some((event) => !isGroupBuyOnlyEvent(event))) await storage.initialize();
    await handleEvents(events);
    res.sendStatus(200);
  } catch (err) {
    console.error(err.message);
    if (err.config?.baseURL) console.error(`${err.config.method.toUpperCase()} ${err.config.baseURL}${err.config.url}`);
    if (err.response?.data) console.error(err.response.data);
    res.sendStatus(500);
  }
  if (config.APP_DEBUG) printPrompts();
});

if (config.APP_PORT) {
  app.listen(config.APP_PORT);
}

export default app;
