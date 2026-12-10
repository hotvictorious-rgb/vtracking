const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('vtrackingApi', {
  getDashboard: () => ipcRenderer.invoke('get-dashboard'),
  pickExcelFile: () => ipcRenderer.invoke('pick-excel-file'),
  parseExcelFile: (filePath) => ipcRenderer.invoke('parse-excel-file', filePath),
  previewSettlement: (payload) => ipcRenderer.invoke('preview-settlement', payload),
  saveAndExportInvoice: (payload) => ipcRenderer.invoke('save-and-export-invoice', payload),
  reExportInvoice: (invoiceNo) => ipcRenderer.invoke('re-export-invoice', invoiceNo),
  getCustomer: (name) => ipcRenderer.invoke('get-customer', name),
  upsertCustomer: (payload) => ipcRenderer.invoke('upsert-customer', payload),
  getCustomerStatement: (name) => ipcRenderer.invoke('get-customer-statement', name),
  exportCustomerStatement: (name) => ipcRenderer.invoke('export-customer-statement', name),
  recordPayment: (payload) => ipcRenderer.invoke('record-payment', payload),
  getSettings: () => ipcRenderer.invoke('get-settings'),
  updateSettings: (patch) => ipcRenderer.invoke('update-settings', patch),
  connectGoogleDrive: (creds) => ipcRenderer.invoke('connect-google-drive', creds),
  disconnectGoogleDrive: () => ipcRenderer.invoke('disconnect-google-drive'),
  listDriveBackups: () => ipcRenderer.invoke('list-drive-backups'),
  restoreDriveBackup: (fileId) => ipcRenderer.invoke('restore-drive-backup', fileId),
  syncBackupNow: () => ipcRenderer.invoke('sync-backup-now'),
  restoreBackupFile: () => ipcRenderer.invoke('restore-backup-file'),
  openPath: (targetPath) => ipcRenderer.invoke('open-path', targetPath),
});
