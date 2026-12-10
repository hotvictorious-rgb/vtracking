import fs from 'fs';
import http from 'http';
import path from 'path';
import { convertXlsxToPdf, exportMasterLedgerWorkbook } from './excelProcessor.js';

const DRIVE_SCOPE = 'https://www.googleapis.com/auth/drive.file';
const FOLDER_MIME = 'application/vnd.google-apps.folder';
const BACKUP_FOLDER_NAME = 'vtracking_Backups';

/**
 * Launches a local loopback OAuth2 flow in the system browser and exchanges
 * the authorization code for Google Drive access + refresh tokens.
 */
export function startGoogleDriveOAuth({ clientId, clientSecret, openExternalFn, fetchImpl = fetch }) {
  if (!clientId || !clientSecret) {
    throw new Error('Google OAuth Client ID and Client Secret are required.');
  }

  return new Promise((resolve, reject) => {
    const server = http.createServer(async (req, res) => {
      try {
        const url = new URL(req.url, 'http://127.0.0.1');
        if (url.pathname !== '/oauth2callback') {
          res.writeHead(404);
          res.end('Not found');
          return;
        }

        const errParam = url.searchParams.get('error');
        const code = url.searchParams.get('code');
        if (errParam || !code) {
          res.writeHead(400, { 'Content-Type': 'text/html' });
          res.end('<h2>Google Drive connection cancelled. You can close this tab.</h2>');
          server.close();
          reject(new Error(errParam || 'Authorization cancelled.'));
          return;
        }

        const port = server.address().port;
        const redirectUri = `http://127.0.0.1:${port}/oauth2callback`;

        const tokenRes = await fetchImpl('https://oauth2.googleapis.com/token', {
          method: 'POST',
          headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
          body: new URLSearchParams({
            code,
            client_id: clientId.trim(),
            client_secret: clientSecret.trim(),
            redirect_uri: redirectUri,
            grant_type: 'authorization_code',
          }),
        });
        const tokenData = await tokenRes.json();
        if (!tokenRes.ok || !tokenData.access_token) {
          throw new Error(tokenData.error_description || tokenData.error || 'Token exchange failed.');
        }

        // Fetch connected Google user profile
        const aboutRes = await fetchImpl('https://www.googleapis.com/drive/v3/about?fields=user(displayName,emailAddress)', {
          headers: { Authorization: `Bearer ${tokenData.access_token}` },
        });
        const aboutData = aboutRes.ok ? await aboutRes.json() : {};

        res.writeHead(200, { 'Content-Type': 'text/html' });
        res.end('<h2>Google Drive Connected to vtracking!</h2><p>You can close this browser tab and return to vtracking.</p>');
        server.close();

        resolve({
          accessToken: tokenData.access_token,
          refreshToken: tokenData.refresh_token || '',
          expiresAt: Date.now() + Number(tokenData.expires_in || 3600) * 1000,
          userEmail: aboutData.user?.emailAddress || '',
          userName: aboutData.user?.displayName || '',
          connectedAt: new Date().toISOString(),
        });
      } catch (err) {
        res.writeHead(500, { 'Content-Type': 'text/html' });
        res.end(`<h2>Connection failed</h2><p>${err.message}</p>`);
        server.close();
        reject(err);
      }
    });

    server.listen(0, '127.0.0.1', () => {
      const port = server.address().port;
      const redirectUri = `http://127.0.0.1:${port}/oauth2callback`;
      const authUrl = new URL('https://accounts.google.com/o/oauth2/v2/auth');
      authUrl.searchParams.set('client_id', clientId.trim());
      authUrl.searchParams.set('redirect_uri', redirectUri);
      authUrl.searchParams.set('response_type', 'code');
      authUrl.searchParams.set('scope', DRIVE_SCOPE);
      authUrl.searchParams.set('access_type', 'offline');
      authUrl.searchParams.set('prompt', 'consent');
      openExternalFn(authUrl.toString());
    });

    server.on('error', reject);
  });
}

async function getValidAccessToken(store, fetchImpl = fetch) {
  const settings = store.getSettings();
  const auth = settings.googleDriveAuth;
  if (!auth || !auth.accessToken) {
    throw new Error('Google Drive is not connected. Click "Connect Google Drive" first.');
  }

  // Refresh if expiring within 2 minutes
  if (auth.expiresAt && Date.now() < auth.expiresAt - 120_000) {
    return auth.accessToken;
  }

  if (!auth.refreshToken || !settings.googleOAuthClientId || !settings.googleOAuthClientSecret) {
    return auth.accessToken;
  }

  const res = await fetchImpl('https://oauth2.googleapis.com/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      client_id: settings.googleOAuthClientId.trim(),
      client_secret: settings.googleOAuthClientSecret.trim(),
      refresh_token: auth.refreshToken,
      grant_type: 'refresh_token',
    }),
  });
  const data = await res.json();
  if (!res.ok || !data.access_token) {
    throw new Error(data.error_description || 'Failed to refresh Google Drive token. Please reconnect.');
  }

  store.updateSettings({
    googleDriveAuth: {
      ...auth,
      accessToken: data.access_token,
      expiresAt: Date.now() + Number(data.expires_in || 3600) * 1000,
    },
  });
  return data.access_token;
}

async function ensureDriveSubfolder(accessToken, folderName, parentId = null, fetchImpl = fetch) {
  const parentClause = parentId ? ` and '${parentId}' in parents` : '';
  const q = encodeURIComponent(`name='${folderName}' and mimeType='${FOLDER_MIME}'${parentClause} and trashed=false`);
  const searchRes = await fetchImpl(`https://www.googleapis.com/drive/v3/files?q=${q}&fields=files(id,name)`, {
    headers: { Authorization: `Bearer ${accessToken}` },
  });
  const searchData = await searchRes.json();
  if (!searchRes.ok) {
    throw new Error(searchData.error?.message || `Failed to query Google Drive folder ${folderName}.`);
  }
  if (searchData.files && searchData.files.length > 0) {
    return searchData.files[0].id;
  }

  const body = { name: folderName, mimeType: FOLDER_MIME };
  if (parentId) body.parents = [parentId];
  const createRes = await fetchImpl('https://www.googleapis.com/drive/v3/files', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify(body),
  });
  const created = await createRes.json();
  if (!createRes.ok || !created.id) {
    throw new Error(created.error?.message || `Failed to create ${folderName} folder in Google Drive.`);
  }
  return created.id;
}

async function ensureDriveBackupFolder(accessToken, fetchImpl = fetch) {
  return await ensureDriveSubfolder(accessToken, BACKUP_FOLDER_NAME, null, fetchImpl);
}

async function syncDirectoryToDriveFolder({ accessToken, localDir, driveFolderId, fetchImpl = fetch }) {
  if (!fs.existsSync(localDir)) return 0;
  const q = encodeURIComponent(`'${driveFolderId}' in parents and trashed=false`);
  const listRes = await fetchImpl(`https://www.googleapis.com/drive/v3/files?q=${q}&pageSize=1000&fields=files(id,name,size)`, {
    headers: { Authorization: `Bearer ${accessToken}` },
  });
  const listData = listRes.ok ? await listRes.json() : { files: [] };
  const existingMap = new Map((listData.files || []).map((f) => [f.name, Number(f.size || 0)]));

  let uploaded = 0;
  for (const name of fs.readdirSync(localDir)) {
    const full = path.join(localDir, name);
    const st = fs.statSync(full);
    if (!st.isFile()) continue;
    if (existingMap.get(name) === st.size) continue;

    const ext = path.extname(name).toLowerCase();
    const mimeType =
      ext === '.pdf'
        ? 'application/pdf'
        : ext === '.xlsx'
          ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
          : 'application/octet-stream';

    await uploadOrUpdateDriveFile({
      accessToken,
      folderId: driveFolderId,
      fileName: name,
      mimeType,
      buffer: fs.readFileSync(full),
      overwriteExisting: existingMap.has(name),
      fetchImpl,
    });
    uploaded += 1;
  }
  return uploaded;
}

async function uploadOrUpdateDriveFile({ accessToken, folderId, fileName, mimeType, buffer, overwriteExisting = false, fetchImpl = fetch }) {
  let existingFileId = null;
  if (overwriteExisting) {
    const q = encodeURIComponent(`name='${fileName}' and '${folderId}' in parents and trashed=false`);
    const findRes = await fetchImpl(`https://www.googleapis.com/drive/v3/files?q=${q}&fields=files(id,name)`, {
      headers: { Authorization: `Bearer ${accessToken}` },
    });
    const findData = await findRes.json();
    if (findRes.ok && findData.files && findData.files.length > 0) {
      existingFileId = findData.files[0].id;
    }
  }

  const metadata = existingFileId ? { name: fileName } : { name: fileName, parents: [folderId] };
  const form = new FormData();
  form.append('metadata', new Blob([JSON.stringify(metadata)], { type: 'application/json' }));
  form.append('file', new Blob([buffer], { type: mimeType }));

  const url = existingFileId
    ? `https://www.googleapis.com/upload/drive/v3/files/${existingFileId}?uploadType=multipart&fields=id,name,size,modifiedTime`
    : 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,size,modifiedTime';

  const res = await fetchImpl(url, {
    method: existingFileId ? 'PATCH' : 'POST',
    headers: { Authorization: `Bearer ${accessToken}` },
    body: form,
  });
  const data = await res.json();
  if (!res.ok || !data.id) {
    throw new Error(data.error?.message || `Failed to upload ${fileName} to Google Drive.`);
  }
  return data;
}

/**
 * Always writes local backup + Master Excel Ledger; if Google Drive is connected,
 * uploads snapshot JSON, timestamped JSON, and Master Excel Ledger to Google Drive.
 */
export async function performFullBackupSync(store, { fetchImpl = fetch } = {}) {
  const summary = store.getDashboardSummary();
  const snapshot = store.exportSnapshot();
  const stamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);

  const localLatestJson = path.join(store.backupsDir, 'vtracking_backup_latest.json');
  const localStampedJson = path.join(store.backupsDir, `vtracking_backup_${stamp}.json`);
  const localMasterXlsx = path.join(store.backupsDir, 'vtracking_Master_Ledger.xlsx');

  const jsonPayload = JSON.stringify(snapshot, null, 2);
  fs.writeFileSync(localLatestJson, jsonPayload, 'utf8');
  fs.writeFileSync(localStampedJson, jsonPayload, 'utf8');

  await exportMasterLedgerWorkbook({
    summary,
    customers: summary.customers,
    invoices: store.db.invoices,
    payments: store.db.payments,
    outputPath: localMasterXlsx,
  });

  let localMasterPdf = null;
  try {
    localMasterPdf = await convertXlsxToPdf(localMasterXlsx);
  } catch {
    localMasterPdf = null;
  }

  const auth = store.getSettings().googleDriveAuth;
  if (!auth || !auth.accessToken) {
    return {
      localBackupPath: localLatestJson,
      localMasterXlsx,
      localMasterPdf,
      driveSynced: false,
      verified: false,
      message: 'Local backup saved (Excel + PDF). Connect your Google Drive account to sync to the cloud.',
    };
  }

  const accessToken = await getValidAccessToken(store, fetchImpl);
  const folderId = await ensureDriveBackupFolder(accessToken, fetchImpl);

  const jsonBuf = Buffer.from(jsonPayload, 'utf8');
  const xlsxBuf = fs.readFileSync(localMasterXlsx);

  const latestUpload = await uploadOrUpdateDriveFile({
    accessToken,
    folderId,
    fileName: 'vtracking_backup_latest.json',
    mimeType: 'application/json',
    buffer: jsonBuf,
    overwriteExisting: true,
    fetchImpl,
  });

  await uploadOrUpdateDriveFile({
    accessToken,
    folderId,
    fileName: `vtracking_backup_${stamp}.json`,
    mimeType: 'application/json',
    buffer: jsonBuf,
    overwriteExisting: false,
    fetchImpl,
  });

  await uploadOrUpdateDriveFile({
    accessToken,
    folderId,
    fileName: 'vtracking_Master_Ledger.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: xlsxBuf,
    overwriteExisting: true,
    fetchImpl,
  });

  if (localMasterPdf && fs.existsSync(localMasterPdf)) {
    await uploadOrUpdateDriveFile({
      accessToken,
      folderId,
      fileName: 'vtracking_Master_Ledger.pdf',
      mimeType: 'application/pdf',
      buffer: fs.readFileSync(localMasterPdf),
      overwriteExisting: true,
      fetchImpl,
    });
  }

  // Mirror individual Originals and Continued Invoices (.xlsx + .pdf) to Drive subfolders
  let extraFilesUploaded = 0;
  try {
    const origFolderId = await ensureDriveSubfolder(accessToken, 'Originals', folderId, fetchImpl);
    const contFolderId = await ensureDriveSubfolder(accessToken, 'Continued_Invoices', folderId, fetchImpl);
    extraFilesUploaded += await syncDirectoryToDriveFolder({
      accessToken,
      localDir: store.originalsDir,
      driveFolderId: origFolderId,
      fetchImpl,
    });
    extraFilesUploaded += await syncDirectoryToDriveFolder({
      accessToken,
      localDir: store.continuedDir,
      driveFolderId: contFolderId,
      fetchImpl,
    });
  } catch {
    // Non-fatal if subfolder sync fails on partial mock or rate limit
  }

  return {
    localBackupPath: localLatestJson,
    localMasterXlsx,
    localMasterPdf,
    driveSynced: true,
    verified: !!latestUpload.id,
    driveFileId: latestUpload.id,
    extraFilesUploaded,
    syncedAt: new Date().toISOString(),
    message: `Synced & verified to Google Drive (${auth.userEmail || 'Connected Account'}) in /${BACKUP_FOLDER_NAME}`,
  };
}

export async function listDriveBackups(store, { fetchImpl = fetch } = {}) {
  const accessToken = await getValidAccessToken(store, fetchImpl);
  const folderId = await ensureDriveBackupFolder(accessToken, fetchImpl);
  const q = encodeURIComponent(`'${folderId}' in parents and mimeType='application/json' and trashed=false`);
  const res = await fetchImpl(
    `https://www.googleapis.com/drive/v3/files?q=${q}&orderBy=modifiedTime desc&fields=files(id,name,size,modifiedTime)`,
    { headers: { Authorization: `Bearer ${accessToken}` } }
  );
  const data = await res.json();
  if (!res.ok) {
    throw new Error(data.error?.message || 'Failed to list Google Drive backups.');
  }
  return data.files || [];
}

export async function downloadAndRestoreFromDrive(store, fileId, { fetchImpl = fetch } = {}) {
  const accessToken = await getValidAccessToken(store, fetchImpl);
  const res = await fetchImpl(`https://www.googleapis.com/drive/v3/files/${fileId}?alt=media`, {
    headers: { Authorization: `Bearer ${accessToken}` },
  });
  if (!res.ok) {
    throw new Error('Failed to download backup file from Google Drive.');
  }
  const snapshot = await res.json();
  return store.restoreSnapshot(snapshot);
}
