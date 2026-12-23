const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

// 所有版本檢查及寫入失敗時均停止，避免覆蓋其他人的修改。
export async function readVersion(client, fileId) {
  const before = await client.metadata(fileId);
  if (!before || before.id !== fileId || typeof before.etag !== 'string' || !before.etag.trim()
      || before.trashed || before.readOnly || before.mimeType !== XLSX_MIME) {
    throw new Error('無法確認 Excel 檔案版本');
  }
  const file = await client.download(fileId);
  if (!file || file.id !== fileId || file.mimeType !== XLSX_MIME || !file.content) {
    throw new Error('無法確認下載的 Excel 檔案');
  }
  const after = await client.metadata(fileId);
  if (!after || after.id !== fileId || after.etag !== before.etag || after.mimeType !== XLSX_MIME) {
    throw new Error('下載期間檔案已變更，請重新處理');
  }
  return { etag: before.etag, bytes: Buffer.from(file.content, 'base64') };
}

export async function versionedUpdate(client, fileId, transform) {
  const before = await readVersion(client, fileId);
  const result = await transform(before.bytes);
  if (!Buffer.isBuffer(result) || result.length === 0) throw new Error('Excel 處理結果無效');
  const revision = await client.upload({ fileId, contentMimeType: XLSX_MIME, base64Content: result.toString('base64'), etag: before.etag });
  if (!revision || typeof revision.id !== 'string' || !revision.id) throw new Error('無法確認 Google Drive 寫入結果');
  return revision;
}
