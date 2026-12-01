/**
 * Описание: Безопасный мост для окна ввода пароля доступа (license-lock.html).
 * Версия: 3.8.1
 * Автор: Новожилов Артем
 */

const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('licenseApi', {
  verifyPassword: (password) => ipcRenderer.invoke('license:verify-password', password)
});
