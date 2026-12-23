import axios from 'axios';

export class VersionConflict extends Error {
  constructor() { super('Google Drive 拒絕過期版本'); }
}

function checkConflict(error) {
  if (error?.status === 'FAILED_PRECONDITION' || error?.data?.status === 'FAILED_PRECONDITION'
      || /\bFAILED_PRECONDITION\b/.test(error?.message || '')
      || error?.message === "The provided etag does not match the item's current etag.") throw new VersionConflict();
}

// 不把存取憑證或服務端回傳的檔案內容寫入紀錄。
export function createDriveMcpClient({ accessToken, transport = axios }) {
  if (!accessToken) throw new Error('缺少 Google 授權');

  async function call(name, args) {
    const response = await transport.post('https://drivemcp.googleapis.com/mcp/v1', {
      jsonrpc: '2.0', id: 1, method: 'tools/call',
      params: { name, arguments: args },
    }, {
      headers: { Authorization: `Bearer ${accessToken}`, 'Content-Type': 'application/json', Accept: 'application/json, text/event-stream' },
      timeout: 30000, maxRedirects: 0,
    }).catch((err) => {
      if (name === 'upload_file_revision') checkConflict(err.response?.data?.error);
      const status = err.response?.status;
      throw new Error('Google Drive ' + name + ' 失敗 ' + (status || '連線異常'));
    });
    let payload = response.data;
    if (typeof payload === 'string') {
      const message = payload.split('\n').find((line) => line.startsWith('data:'));
      payload = JSON.parse(message ? message.slice(5).trim() : payload);
    }
    if (name === 'upload_file_revision') {
      checkConflict(payload?.error);
      if (payload?.result?.isError) {
        for (const part of payload.result.content || []) checkConflict({ message: part.text });
      }
    }
    if (!payload || payload.error || !payload.result || payload.result.isError || payload.result.resultType === 'input_required') {
      throw new Error('Google Drive 操作失敗或需要人工授權');
    }
    const { result } = payload;
    if (result.structuredContent) return result.structuredContent;
    const text = result.content?.find((item) => item.type === 'text')?.text;
    if (!text) throw new Error('Google Drive 回應格式無法確認');
    try { return JSON.parse(text); } catch { throw new Error('Google Drive 回應格式無法確認'); }
  }

  return {
    metadata: (fileId) => call('get_file_metadata', { fileId, excludeContentSnippets: true }),
    download: (fileId) => call('download_file_content', { fileId }),
    upload: (args) => {
      if (!args?.etag || !args.fileId || !args.base64Content) throw new Error('缺少寫入版本條件或檔案資料');
      return call('upload_file_revision', args);
    },
  };
}

export async function refreshGoogleToken({ clientId, clientSecret, refreshToken, transport = axios }) {
  if (!clientId || !clientSecret || !refreshToken) throw new Error('Google OAuth 設定不完整');
  const body = new URLSearchParams({ client_id: clientId, client_secret: clientSecret, refresh_token: refreshToken, grant_type: 'refresh_token' });
  const response = await transport.post('https://oauth2.googleapis.com/token', body.toString(), {
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, timeout: 15000, maxRedirects: 0,
  });
  if (!response.data?.access_token || response.data.scope !== 'https://www.googleapis.com/auth/drive.file') {
    throw new Error('Google OAuth 更新授權失敗或範圍不符');
  }
  return response.data.access_token;
}
