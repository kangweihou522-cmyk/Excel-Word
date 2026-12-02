const { contextBridge, ipcRenderer, webUtils } = require('electron');

async function invoke(channel, ...args) {
  const reply = await ipcRenderer.invoke(channel, ...args);
  if (reply.error) throw new Error(reply.details ? reply.error + ' [' + reply.details + ']' : reply.error);
  return reply.value;
}

contextBridge.exposeInMainWorld('workbench', {
  paste: input => invoke('file:paste', input),
  open: () => invoke('file:open'),
  drop: file => {
    const target = webUtils.getPathForFile(file);
    return target ? invoke('file:open', target) : null;
  },
  save: request => invoke('file:save', request),
  ocr: (image, language) => invoke('image:ocr', image, language),
  memory: () => invoke('memory:read'),
  setMemory: settings => invoke('memory:settings', settings),
  removeMemory: route => invoke('memory:remove', route),
  status: () => invoke('account:status'),
  login: () => invoke('account:login'),
  cancelLogin: () => invoke('account:cancel'),
  models: () => invoke('account:models'),
  logout: () => invoke('account:logout'),
  usage: () => invoke('account:usage'),
  onLoginStep: callback => ipcRenderer.on('account:step', (_, value) => callback(value)),
  send: request => invoke('chat:send', request),
  cancelChat: () => invoke('chat:cancel')
});
