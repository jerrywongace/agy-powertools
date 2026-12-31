import { timingSafeEqual } from 'node:crypto';
import { createServer } from 'node:http';
import { existsSync, readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { toZhTw } from './zh-tw.mjs';

function findPreloadJs(env) {
  const candidates = [
    env.ANTIGRAVITY_APP_DATA_DIR && join(env.ANTIGRAVITY_APP_DATA_DIR, 'lib', 'node_modules', 'sidecar_sdk', 'preload.js'),
    join(homedir(), '.gemini', 'antigravity', 'lib', 'node_modules', 'sidecar_sdk', 'preload.js')
  ].filter(Boolean);
  for (const path of candidates) {
    if (existsSync(path)) {
      try { return readFileSync(path, 'utf8'); } catch {}
    }
  }
  return '';
}

function readJsonBody(req, maxBytes = 4096) {
  return new Promise((resolve, reject) => {
    let raw = '';
    req.on('data', chunk => {
      raw += chunk;
      if (raw.length > maxBytes) {
        reject(new Error('请求体过大'));
        req.destroy();
      }
    });
    req.on('end', () => {
      if (!raw.trim()) { resolve({}); return; }
      try { resolve(JSON.parse(raw)); }
      catch { reject(new Error('请求格式无效')); }
    });
    req.on('error', reject);
  });
}

import { getLocalePack, SUPPORTED_LANGUAGES } from './locales/index.mjs';
import { createOfficePreviewRequestHandler } from './sidecar-office-ui.mjs';

export function renderAuxPaneHtml({ version = '', language = 'zh-CN' } = {}) {
  const initialLang = SUPPORTED_LANGUAGES.includes(language) ? language : 'zh-CN';
  const zhTwCopy = {
    upgradeTitle: toZhTw('需要重启 Antigravity 以启用 Powertools 插件'),
    upgradeDesc: toZhTw('当前客户端未开启本地调试端口（首次安装、客户端升级或从无参数快捷方式启动时会出现）。后台已尝试自动修复常用快捷方式，点击下方按钮可带参数重启；若无法自动重启，请完全退出客户端后从快捷方式或终端手动启动。'),
    compatTitlePrefix: toZhTw('检测到 Antigravity '),
    compatTitleSuffix: toZhTw(' 与当前插件暂不兼容'),
    compatTitleFallback: toZhTw('检测到 Antigravity 升级导致当前插件暂不兼容'),
    compatDesc: toZhTw('客户端升级后部分原生界面组件发生变化，左侧栏 Powertools 入口暂时无法挂载。无需手动重装，可直接在此处检查并一键更新到适配版本。'),
    activeTitle: toZhTw('Powertools 运行正常'),
    activeDesc: toZhTw('原生输入框圆环、紧凑排版、原位消息编辑与左侧栏 Powertools 面板均已启用。'),
    disabledTitle: toZhTw('Powertools 当前已暂停'),
    disabledDesc: '重新啟用後即可恢復 Powertools 功能。',
    reenable: '重新啟用 Powertools',
    reenableFailed: '無法重新啟用 Powertools，請重試。',
    sshTitle: toZhTw('当前处于 SSH 远端模式'),
    sshDesc: toZhTw('远端主机上没有本地 Antigravity 桌面调试接口，远端服务无法直接接管本地客户端界面。请在本地桌面端安装 Powertools，开启本地客户端后即可自动增强远程 SSH 窗口并实时同步远端会话统计。'),
    relaunch: toZhTw('立即重启启用'),
    relaunchProxy: toZhTw('带代理重启启用'),
    proxyPendingDesc: toZhTw('已开启免 TUN 本地代理但当前窗口尚未生效，点击下方按钮可带完整代理参数重启 Antigravity。'),
    relaunching: toZhTw('正在重启 Antigravity…'),
    relaunchSent: toZhTw('已触发后台重启，正在关闭并重新打开 Antigravity，请稍候…'),
    relaunchTimeout: toZhTw('等待重启超时，请完全退出 Antigravity（含系统托盘）后从桌面/开始菜单快捷方式重新打开，或在终端运行下方命令。'),
    relaunchBlocked: toZhTw('自动重启未启动或被安全软件拦截，请完全退出 Antigravity（含系统托盘）后手动重新打开，或在终端运行下方命令。'),
    relaunchFailed: toZhTw('自动重启失败，请完全退出 Antigravity 后手动重新打开，或在终端运行下方命令。'),
    macAutoRelaunchTitle: toZhTw('冷启动自动重启启用（macOS）'),
    macAutoRelaunchDesc: toZhTw('直接打开原版 Antigravity 时若未检测到调试端口，自动带参数重启一次启用插件（内置防循环保护，无需第二个图标）；关闭后可随时手动点击上方按钮重启。'),
    copyCmd: toZhTw('复制启动命令'),
    copiedCmd: toZhTw('已复制命令'),
    copyDiag: toZhTw('复制诊断信息'),
    copiedDiag: toZhTw('已复制诊断信息'),
    checkUpdate: toZhTw('检查插件更新'),
    checkingUpdate: toZhTw('正在检查更新…'),
    installUpdatePrefix: toZhTw('立即更新到 v'),
    installUpdateFallback: toZhTw('立即更新'),
    updating: toZhTw('正在更新…'),
    openDownload: toZhTw('打开下载页'),
    upToDate: toZhTw('已是最新版本'),
    upToDateCompat: toZhTw('已是当前最新版本（如刚升级 Antigravity，请稍候作者发布适配版后再次检查）'),
    availablePrefix: toZhTw('发现适配新版 v'),
    availableSuffix: toZhTw('，点击下方按钮即可一键校验更新。'),
    checkFailed: toZhTw('检查更新失败，请检查网络连接或稍后重试。'),
    rateLimited: toZhTw('检查次数过多，请稍后重试。'),
    noRelease: toZhTw('暂未检测到可用正式版本。'),
    progress: {
      preparing: toZhTw('正在准备更新…'),
      downloading: toZhTw('正在下载安装包…'),
      verifying: toZhTw('正在校验 SHA-256…'),
      installing: toZhTw('正在安装并启动新版本…'),
      completed: toZhTw('更新完成，插件正在重新接入窗口…'),
      'rolled-back': toZhTw('更新启动失败，已自动回滚至旧版本。'),
      failed: toZhTw('更新失败，请稍后重试。')
    }
  };
  return `<!doctype html>
<html lang="${initialLang}">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Powertools</title>
  <script src="/preload.js"></script>
  <style>
    :root {
      color-scheme: light dark;
    }
    * { box-sizing: border-box; }
    [hidden] { display: none !important; }
    body {
      margin: 0;
      padding: 16px;
      background: var(--background, #fafafa);
      color: var(--foreground, #1f2328);
      font: 13px/1.5 -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    }
    .card {
      border: 1px solid var(--border, rgba(127, 127, 127, 0.22));
      background: var(--card, rgba(127, 127, 127, 0.05));
      border-radius: 12px;
      padding: 16px;
      display: flex;
      flex-direction: column;
      gap: 12px;
    }
    .badge {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 12px;
      font-weight: 500;
      color: var(--muted-foreground, #667085);
    }
    .dot {
      width: 8px;
      height: 8px;
      border-radius: 50%;
      background: #f59e0b;
      flex-shrink: 0;
    }
    .dot[data-healthy="true"] {
      background: #16a34a;
    }
    .dot[data-state="incompatible"] {
      background: #dc2626;
    }
    h1 {
      margin: 0;
      font-size: 14px;
      font-weight: 600;
      line-height: 1.45;
    }
    p {
      margin: 0;
      font-size: 12px;
      color: var(--muted-foreground, #667085);
      line-height: 1.55;
    }
    button, a.btn {
      appearance: none;
      border: 0;
      border-radius: 8px;
      padding: 8px 14px;
      font: inherit;
      font-size: 12px;
      font-weight: 500;
      cursor: pointer;
      text-decoration: none;
      display: inline-flex;
      align-items: center;
      background: var(--primary, #2563eb);
      color: var(--primary-foreground, #ffffff);
      transition: opacity 120ms ease;
      align-self: flex-start;
    }
    button:hover:not(:disabled), a.btn:hover { opacity: 0.9; }
    button:disabled { opacity: 0.6; cursor: default; }
    .actions {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      align-items: center;
    }
    button.secondary, a.btn.secondary {
      background: var(--secondary, rgba(127, 127, 127, 0.14));
      color: var(--foreground, #1f2328);
    }
    .cmd-box {
      font: 11px/1.45 ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      padding: 8px 10px;
      border-radius: 8px;
      background: var(--secondary, rgba(127, 127, 127, 0.1));
      color: var(--foreground, #1f2328);
      word-break: break-all;
      user-select: all;
    }
    .meta {
      font-size: 11px;
      color: var(--muted-foreground, #667085);
      font-variant-numeric: tabular-nums;
      line-height: 1.5;
    }
    .toggle-row {
      display: flex;
      align-items: flex-start;
      justify-content: space-between;
      gap: 10px;
      padding: 10px 12px;
      border-radius: 10px;
      background: var(--secondary, rgba(127, 127, 127, 0.08));
      border: 1px solid var(--border, rgba(127, 127, 127, 0.16));
    }
    .toggle-row-text { display: flex; flex-direction: column; gap: 3px; min-width: 0; }
    .toggle-row-title { font-size: 12px; font-weight: 600; color: var(--foreground, #1f2328); }
    .toggle-row-desc { font-size: 11px; line-height: 1.45; color: var(--muted-foreground, #667085); }
    .toggle-row input[type=checkbox] { width: 16px; height: 16px; margin-top: 2px; flex: none; accent-color: var(--primary, #2563eb); cursor: pointer; }
    .update-box {
      border-top: 1px solid var(--border, rgba(127, 127, 127, 0.18));
      padding-top: 12px;
      display: flex;
      flex-direction: column;
      gap: 8px;
    }
    .update-notes {
      margin: 0;
      padding: 8px 10px;
      border-radius: 8px;
      background: var(--secondary, rgba(127, 127, 127, 0.08));
      color: var(--muted-foreground, #667085);
      font: 11px/1.5 -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      white-space: pre-wrap;
      overflow-wrap: anywhere;
      max-height: 140px;
      overflow: auto;
    }
    /* === Full Powertools Aux Pane Dashboard === */
    html, body {
      max-width: 100%;
      overflow-x: hidden;
    }
    #pt-aux-app {
      display: flex;
      flex-direction: column;
      height: 100vh;
      width: 100%;
      max-width: 100%;
      min-width: 0;
      box-sizing: border-box;
      overflow: hidden;
      background: var(--background, #141414);
      color: var(--foreground, #ededed);
    }
    body:has(#pt-aux-app:not([hidden])) {
      padding: 0;
      overflow: hidden;
    }
    .ptx-head {
      flex: none;
      display: flex;
      flex-direction: column;
      gap: 10px;
      padding: 12px 14px 10px;
      width: 100%;
      max-width: 100%;
      min-width: 0;
      box-sizing: border-box;
      border-bottom: 1px solid var(--border, rgba(255,255,255,0.09));
      background: var(--background, #141414);
    }
    .ptx-head-top {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      min-width: 0;
    }
    .ptx-brand {
      display: inline-flex;
      align-items: center;
      gap: 7px;
      min-width: 0;
    }
    .ptx-brand-title {
      font-size: 13px;
      font-weight: 600;
      letter-spacing: -0.01em;
      white-space: nowrap;
    }
    .ptx-ver {
      font-size: 11px;
      color: var(--muted-foreground, #8b8f98);
      font-variant-numeric: tabular-nums;
      padding: 1px 6px;
      border-radius: 999px;
      border: 1px solid var(--border, rgba(255,255,255,0.1));
      background: var(--secondary, rgba(127,127,127,0.1));
    }
    .ptx-actions {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      flex: none;
    }
    .ptx-icon-btn {
      appearance: none;
      border: 0;
      background: transparent;
      color: var(--muted-foreground, #8b8f98);
      width: 26px;
      height: 26px;
      padding: 0;
      border-radius: 7px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      cursor: pointer;
      transition: background-color 120ms ease, color 120ms ease;
    }
    .ptx-icon-btn:hover:not(:disabled) {
      background: var(--secondary, rgba(127,127,127,0.16));
      color: var(--foreground, #ededed);
    }
    .ptx-icon-btn:disabled { opacity: 0.45; cursor: default; }
    .ptx-icon-btn svg { width: 14px; height: 14px; display: block; }
    .ptx-spin { animation: ptx-spin 0.8s linear infinite; }
    @keyframes ptx-spin { to { transform: rotate(360deg); } }
    .ptx-tabs {
      position: relative;
      display: inline-flex;
      align-items: center;
      gap: 2px;
      padding: 2px;
      border-radius: 999px;
      border: 1px solid var(--border, rgba(255,255,255,0.1));
      background: color-mix(in srgb, var(--secondary, rgba(127,127,127,0.12)) 55%, transparent);
      max-width: 100%;
      overflow-x: auto;
      scrollbar-width: none;
      align-self: flex-start;
    }
    .ptx-tabs::-webkit-scrollbar { display: none; }
    .ptx-tab-pill {
      position: absolute;
      top: 2px;
      left: 0;
      height: calc(100% - 4px);
      border-radius: 999px;
      background: var(--card, rgba(255,255,255,0.1));
      box-shadow: 0 1px 2px rgba(0,0,0,0.16);
      border: 1px solid color-mix(in srgb, var(--foreground, #fff) 8%, transparent);
      pointer-events: none;
      transition: transform 160ms cubic-bezier(.2,.8,.2,1), width 160ms cubic-bezier(.2,.8,.2,1);
      will-change: transform, width;
    }
    .ptx-tab {
      position: relative;
      z-index: 1;
      appearance: none;
      border: 0;
      background: transparent;
      color: var(--muted-foreground, #8b8f98);
      font: inherit;
      font-size: 12px;
      font-weight: 500;
      line-height: 1;
      padding: 6px 10px;
      border-radius: 999px;
      cursor: pointer;
      white-space: nowrap;
      flex: none;
      transition: color 120ms ease;
    }
    .ptx-tab:hover { color: var(--foreground, #ededed); }
    .ptx-tab[aria-selected="true"] { color: var(--foreground, #ededed); }
    .ptx-body {
      flex: 1;
      width: 100%;
      max-width: 100%;
      min-width: 0;
      min-height: 0;
      box-sizing: border-box;
      overflow-y: auto;
      overflow-x: hidden;
      padding: 12px 14px 20px;
      display: flex;
      flex-direction: column;
      gap: 12px;
    }
    .ptx-panel {
      width: 100%;
      max-width: 100%;
      min-width: 0;
      box-sizing: border-box;
      display: flex;
      flex-direction: column;
      gap: 12px;
    }
    .ptx-panel.ptx-animate-in {
      animation: ptx-fade-in 145ms cubic-bezier(.2,0,0,1) both;
    }
    @keyframes ptx-fade-in {
      from { opacity: 0; transform: translateY(5px); }
      to { opacity: 1; transform: none; }
    }
    .ptx-range-row {
      width: 100%;
      max-width: 100%;
      min-width: 0;
      box-sizing: border-box;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      flex-wrap: wrap;
    }
    .ptx-chips {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      flex-wrap: wrap;
    }
    .ptx-chip {
      appearance: none;
      border: 1px solid var(--border, rgba(127,127,127,0.18));
      background: transparent;
      color: var(--muted-foreground, #8b8f98);
      font: inherit;
      font-size: 11px;
      font-weight: 500;
      padding: 4px 9px;
      border-radius: 999px;
      cursor: pointer;
      transition: background-color 110ms ease, color 110ms ease, border-color 110ms ease;
    }
    .ptx-chip:hover { color: var(--foreground, #ededed); background: var(--secondary, rgba(127,127,127,0.12)); }
    .ptx-chip[data-active="true"] {
      background: var(--secondary, rgba(127,127,127,0.22));
      border-color: color-mix(in srgb, var(--foreground, #fff) 18%, var(--border, rgba(127,127,127,0.22)));
      color: var(--foreground, #ededed);
    }
    .ptx-kpis {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 8px;
    }
    @media (min-width: 680px) {
      .ptx-kpis { grid-template-columns: repeat(4, minmax(0, 1fr)); }
    }
    .ptx-kpi {
      border: 1px solid var(--border, rgba(127,127,127,0.18));
      background: var(--card, rgba(127,127,127,0.05));
      border-radius: 10px;
      padding: 10px 12px;
      display: flex;
      flex-direction: column;
      gap: 4px;
      min-width: 0;
    }
    .ptx-kpi-label {
      font-size: 11px;
      color: var(--muted-foreground, #8b8f98);
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }
    .ptx-kpi-val {
      font-size: 18px;
      font-weight: 600;
      letter-spacing: -0.02em;
      font-variant-numeric: tabular-nums;
      line-height: 1.2;
    }
    .ptx-kpi-sub {
      font-size: 11px;
      color: var(--muted-foreground, #8b8f98);
      font-variant-numeric: tabular-nums;
    }
    .ptx-section {
      border: 1px solid var(--border, rgba(127,127,127,0.18));
      background: var(--card, rgba(127,127,127,0.04));
      border-radius: 10px;
      padding: 12px;
      display: flex;
      flex-direction: column;
      gap: 9px;
      min-width: 0;
    }
    .ptx-sec-head {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }
    .ptx-sec-title {
      font-size: 12px;
      font-weight: 600;
      letter-spacing: -0.01em;
    }
    .ptx-muted {
      font-size: 11px;
      color: var(--muted-foreground, #8b8f98);
      font-variant-numeric: tabular-nums;
    }
    .ptx-bars {
      display: flex;
      align-items: flex-end;
      gap: 3px;
      height: 76px;
      padding-top: 6px;
    }
    .ptx-bar-col {
      flex: 1;
      min-width: 4px;
      height: 100%;
      display: flex;
      flex-direction: column;
      justify-content: flex-end;
      align-items: center;
      gap: 3px;
      position: relative;
    }
    .ptx-bar-fill {
      width: 100%;
      min-height: 2px;
      border-radius: 3px 3px 1px 1px;
      background: color-mix(in srgb, var(--primary, #3b82f6) 76%, transparent);
      transition: height 180ms cubic-bezier(.2,.8,.2,1), background-color 110ms ease;
    }
    .ptx-bar-col:hover .ptx-bar-fill {
      background: var(--primary, #3b82f6);
    }
    .ptx-bar-label {
      font-size: 9px;
      color: var(--muted-foreground, #8b8f98);
      font-variant-numeric: tabular-nums;
      white-space: nowrap;
    }
    .ptx-list {
      display: flex;
      flex-direction: column;
      gap: 6px;
    }
    .ptx-row-bar {
      display: flex;
      flex-direction: column;
      gap: 4px;
    }
    .ptx-row-bar-top {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      font-size: 12px;
      min-width: 0;
    }
    .ptx-row-name {
      min-width: 0;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      font-weight: 500;
    }
    .ptx-row-meta {
      flex: none;
      font-size: 11px;
      color: var(--muted-foreground, #8b8f98);
      font-variant-numeric: tabular-nums;
      white-space: nowrap;
    }
    .ptx-track {
      height: 5px;
      width: 100%;
      border-radius: 999px;
      background: var(--secondary, rgba(127,127,127,0.16));
      overflow: hidden;
    }
    .ptx-track-fill {
      height: 100%;
      border-radius: 999px;
      background: var(--primary, #3b82f6);
      transition: width 200ms cubic-bezier(.2,.8,.2,1);
    }
    .ptx-track-fill[data-tone="warn"] { background: #f59e0b; }
    .ptx-track-fill[data-tone="bad"] { background: #ef4444; }
    .ptx-track-fill[data-tone="good"] { background: #22c55e; }
    .ptx-filter-row {
      display: flex;
      gap: 6px;
      flex-wrap: wrap;
      align-items: center;
    }
    .ptx-input, .ptx-select {
      height: 28px;
      padding: 0 9px;
      border-radius: 7px;
      border: 1px solid var(--border, rgba(127,127,127,0.22));
      background: var(--card, rgba(127,127,127,0.06));
      color: var(--foreground, #ededed);
      font: inherit;
      font-size: 12px;
      outline: none;
    }
    .ptx-input { flex: 1; min-width: 120px; }
    .ptx-input:focus, .ptx-select:focus {
      border-color: color-mix(in srgb, var(--primary, #3b82f6) 65%, var(--border, rgba(127,127,127,0.22)));
    }
    .ptx-table-wrap {
      overflow-x: auto;
      border: 1px solid var(--border, rgba(127,127,127,0.18));
      border-radius: 10px;
      background: var(--card, rgba(127,127,127,0.04));
    }
    .ptx-table {
      width: 100%;
      border-collapse: collapse;
      font-size: 11.5px;
      font-variant-numeric: tabular-nums;
    }
    .ptx-table th {
      text-align: left;
      padding: 7px 9px;
      font-size: 11px;
      font-weight: 500;
      color: var(--muted-foreground, #8b8f98);
      border-bottom: 1px solid var(--border, rgba(127,127,127,0.16));
      white-space: nowrap;
    }
    .ptx-table td {
      padding: 7px 9px;
      border-bottom: 1px solid color-mix(in srgb, var(--border, rgba(127,127,127,0.14)) 65%, transparent);
      vertical-align: middle;
      white-space: nowrap;
    }
    .ptx-table tr:last-child td { border-bottom: 0; }
    .ptx-table .num { text-align: right; }
    .ptx-pill {
      display: inline-flex;
      align-items: center;
      padding: 1px 6px;
      border-radius: 999px;
      font-size: 10.5px;
      font-weight: 500;
      background: var(--secondary, rgba(127,127,127,0.16));
      color: var(--foreground, #ededed);
    }
    .ptx-pill[data-tone="ok"] { background: rgba(34,197,94,0.15); color: #22c55e; }
    .ptx-pill[data-tone="err"] { background: rgba(239,68,68,0.15); color: #ef4444; }
    .ptx-pill[data-tone="warn"] { background: rgba(245,158,11,0.16); color: #f59e0b; }
    .ptx-err-card {
      border: 1px solid rgba(239,68,68,0.25);
      background: rgba(239,68,68,0.06);
      border-radius: 9px;
      padding: 9px 11px;
      display: flex;
      flex-direction: column;
      gap: 4px;
    }
    .ptx-err-msg {
      font-size: 11.5px;
      color: var(--foreground, #ededed);
      word-break: break-word;
      white-space: pre-wrap;
    }
    .ptx-quota-card {
      border: 1px solid var(--border, rgba(127,127,127,0.18));
      background: var(--card, rgba(127,127,127,0.04));
      border-radius: 10px;
      padding: 11px 12px;
      display: flex;
      flex-direction: column;
      gap: 8px;
    }
    .ptx-quota-row {
      display: flex;
      flex-direction: column;
      gap: 4px;
    }
    .ptx-set-row {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      padding: 8px 0;
      border-bottom: 1px solid color-mix(in srgb, var(--border, rgba(127,127,127,0.14)) 65%, transparent);
    }
    .ptx-set-row:last-child { border-bottom: 0; padding-bottom: 2px; }
    .ptx-set-row:first-child { padding-top: 2px; }
    .ptx-set-info { display: flex; flex-direction: column; gap: 2px; min-width: 0; }
    .ptx-set-title { font-size: 12px; font-weight: 500; }
    .ptx-set-desc { font-size: 11px; color: var(--muted-foreground, #8b8f98); line-height: 1.4; }
    .ptx-switch {
      position: relative;
      width: 32px;
      height: 18px;
      flex: none;
      appearance: none;
      border: 0;
      border-radius: 999px;
      background: var(--secondary, rgba(127,127,127,0.28));
      cursor: pointer;
      transition: background-color 140ms ease;
      padding: 0;
    }
    .ptx-switch::after {
      content: "";
      position: absolute;
      top: 2px;
      left: 2px;
      width: 14px;
      height: 14px;
      border-radius: 50%;
      background: #fff;
      box-shadow: 0 1px 2px rgba(0,0,0,0.25);
      transition: transform 150ms cubic-bezier(.2,.8,.2,1);
    }
    .ptx-switch[aria-checked="true"] {
      background: var(--primary, #2563eb);
    }
    .ptx-switch[aria-checked="true"]::after {
      transform: translateX(14px);
    }
    .ptx-empty {
      padding: 20px 12px;
      text-align: center;
      font-size: 12px;
      color: var(--muted-foreground, #8b8f98);
    }
    .ptx-btn-sm {
      flex: none;
      white-space: nowrap;
      appearance: none;
      border: 1px solid var(--border, rgba(127,127,127,0.22));
      background: var(--secondary, rgba(127,127,127,0.12));
      color: var(--foreground, #ededed);
      font: inherit;
      font-size: 11.5px;
      font-weight: 500;
      padding: 5px 10px;
      border-radius: 7px;
      cursor: pointer;
      align-self: flex-start;
      transition: opacity 110ms ease, background-color 110ms ease;
    }
    .ptx-btn-sm:hover:not(:disabled) { opacity: 0.9; }
    .ptx-btn-sm.primary {
      background: var(--primary, #2563eb);
      color: var(--primary-foreground, #fff);
      border-color: transparent;
    }
    @media (prefers-reduced-motion: reduce) {
      .ptx-panel, .ptx-tab-pill, .ptx-bar-fill, .ptx-track-fill, .ptx-switch, .ptx-switch::after, .ptx-spin, .ptx-beacon::after, .ptx-stage-dot[data-active="true"]::after, .ptx-tab-dot {
        animation: none !important;
        transition: none !important;
      }
    }
    /* === Agent State-Machine Board (compositor-only lightweight motion) === */
    .ptx-tab-dot {
      display: inline-block;
      width: 5px;
      height: 5px;
      border-radius: 50%;
      background: #22c55e;
      margin-left: 4px;
      vertical-align: middle;
      will-change: opacity;
      animation: ptx-pulse-op 1.8s ease-in-out infinite;
    }
    @keyframes ptx-pulse-op {
      0%, 100% { opacity: 1; }
      50% { opacity: 0.35; }
    }
    @keyframes ptx-beacon-ring {
      0% { transform: scale(1); opacity: 0.55; }
      100% { transform: scale(2.2); opacity: 0; }
    }
    .ptx-agent-summary {
      display: flex;
      align-items: center;
      gap: 6px;
      flex-wrap: wrap;
    }
    .ptx-agent-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(220px, 1fr));
      gap: 8px;
      width: 100%;
      min-width: 0;
    }
    .ptx-agent-idle-bar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      padding: 8px 12px;
      border: 1px solid var(--border, rgba(127,127,127,0.16));
      background: var(--card, rgba(127,127,127,0.03));
      border-radius: 10px;
      min-width: 0;
    }
    .ptx-agent-card[data-idle="true"] {
      opacity: 0.78;
      padding: 8px 10px;
      gap: 5px;
    }
    .ptx-agent-card[data-idle="true"]:hover {
      opacity: 1;
    }
    .ptx-agent-card {
      border: 1px solid var(--border, rgba(127,127,127,0.18));
      background: var(--card, rgba(127,127,127,0.04));
      border-radius: 10px;
      padding: 10px 12px;
      display: flex;
      flex-direction: column;
      gap: 8px;
      cursor: pointer;
      transition: border-color 120ms ease, background-color 120ms ease;
    }
    .ptx-agent-card:hover {
      border-color: color-mix(in srgb, var(--foreground, #fff) 22%, var(--border, rgba(127,127,127,0.22)));
      background: color-mix(in srgb, var(--secondary, rgba(127,127,127,0.1)) 42%, var(--card, rgba(127,127,127,0.04)));
    }
    .ptx-agent-card[data-status="waiting"] {
      border-color: rgba(245, 158, 11, 0.42);
    }
    .ptx-agent-card[data-status="running"] {
      border-color: color-mix(in srgb, var(--primary, #3b82f6) 36%, var(--border, rgba(127,127,127,0.2)));
    }
    .ptx-agent-top {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      min-width: 0;
    }
    .ptx-agent-title-wrap {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      min-width: 0;
      flex: 1;
    }
    .ptx-beacon {
      position: relative;
      width: 8px;
      height: 8px;
      border-radius: 50%;
      flex: none;
      background: #6b7280;
    }
    .ptx-beacon[data-status="running"] { background: #22c55e; }
    .ptx-beacon[data-status="waiting"] { background: #f59e0b; }
    .ptx-beacon[data-status="stopping"] { background: #94a3b8; }
    .ptx-beacon[data-status="error"] { background: #ef4444; }
    .ptx-beacon[data-status="running"]::after,
    .ptx-beacon[data-status="waiting"]::after {
      content: "";
      position: absolute;
      inset: 0;
      border-radius: 50%;
      background: inherit;
      pointer-events: none;
      will-change: transform, opacity;
      animation: ptx-beacon-ring 1.9s cubic-bezier(0.2, 0.6, 0.35, 1) infinite;
    }
    .ptx-agent-title {
      font-size: 12.5px;
      font-weight: 600;
      letter-spacing: -0.01em;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      min-width: 0;
    }
    .ptx-agent-meta {
      display: flex;
      align-items: center;
      gap: 5px;
      flex-wrap: wrap;
    }
    .ptx-meta-tag {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      padding: 2px 7px;
      border-radius: 6px;
      font-size: 10.5px;
      font-variant-numeric: tabular-nums;
      background: color-mix(in srgb, var(--secondary, rgba(127,127,127,0.14)) 72%, transparent);
      color: var(--muted-foreground, #8b8f98);
      max-width: 100%;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }
    .ptx-meta-tag.model {
      color: var(--foreground, #ededed);
    }
    /* 4-stage mini state machine rail */
    .ptx-fsm {
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 4px;
      align-items: center;
      padding-top: 2px;
    }
    .ptx-stage {
      display: flex;
      flex-direction: column;
      gap: 3px;
      min-width: 0;
    }
    .ptx-stage-rail {
      position: relative;
      height: 3px;
      border-radius: 999px;
      background: var(--secondary, rgba(127,127,127,0.2));
      overflow: hidden;
    }
    .ptx-stage-rail-fill {
      position: absolute;
      inset: 0;
      background: var(--primary, #3b82f6);
      transform-origin: left center;
      transform: scaleX(0);
      transition: transform 200ms cubic-bezier(.2,.8,.2,1);
    }
    .ptx-stage[data-state="done"] .ptx-stage-rail-fill {
      transform: scaleX(1);
      opacity: 0.65;
    }
    .ptx-stage[data-state="active"] .ptx-stage-rail-fill {
      transform: scaleX(1);
      background: #22c55e;
      animation: ptx-pulse-op 1.6s ease-in-out infinite;
    }
    .ptx-stage[data-state="waiting"] .ptx-stage-rail-fill {
      transform: scaleX(1);
      background: #f59e0b;
      animation: ptx-pulse-op 1.6s ease-in-out infinite;
    }
    .ptx-stage[data-state="error"] .ptx-stage-rail-fill {
      transform: scaleX(1);
      background: #ef4444;
    }
    .ptx-stage-label {
      font-size: 10px;
      color: var(--muted-foreground, #8b8f98);
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }
    .ptx-stage[data-state="active"] .ptx-stage-label,
    .ptx-stage[data-state="waiting"] .ptx-stage-label {
      color: var(--foreground, #ededed);
      font-weight: 500;
    }
    .ptx-agent-activity {
      font-size: 11px;
      color: var(--muted-foreground, #8b8f98);
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }
    /* Weekly quota pace marker */
    .ptx-track.has-pace {
      position: relative;
      overflow: visible;
    }
    .ptx-track.has-pace .ptx-track-fill {
      border-radius: 999px;
    }
    .ptx-pace-mark {
      position: absolute;
      top: -2px;
      bottom: -2px;
      width: 1.5px;
      background: var(--foreground, #fff);
      opacity: 0.62;
      border-radius: 1px;
      pointer-events: none;
    }
  </style>
</head>
<body>
  <section class="card" id="root">
    <div class="badge"><span class="dot" id="dot"></span><span id="state-text">Agy Powertools ${version}</span></div>
    <h1 id="title"></h1>
    <p id="desc"></p>
    <label class="toggle-row" id="mac-auto-relaunch-row" hidden>
      <span class="toggle-row-text">
        <span class="toggle-row-title" id="mac-auto-relaunch-title"></span>
        <span class="toggle-row-desc" id="mac-auto-relaunch-desc"></span>
      </span>
      <input type="checkbox" id="mac-auto-relaunch-toggle" />
    </label>
    <div class="cmd-box" id="compat-box" hidden></div>
    <div class="actions" id="primary-actions" hidden>
      <button type="button" id="reenable-btn" hidden></button>
      <button type="button" id="relaunch-btn" hidden></button>
      <button type="button" id="copy-cmd-btn" class="secondary" hidden></button>
      <button type="button" id="copy-diag-btn" class="secondary" hidden></button>
    </div>
    <div class="cmd-box" id="cmd-box" hidden></div>
    <div class="meta" id="feedback" hidden></div>
    <div class="update-box" id="update-box">
      <div class="actions">
        <button type="button" id="check-update-btn" class="secondary"></button>
        <button type="button" id="install-update-btn" hidden></button>
        <a id="download-link" class="btn secondary" target="_blank" rel="noopener noreferrer" hidden></a>
      </div>
      <div class="meta" id="update-feedback" hidden></div>
      <pre class="update-notes" id="update-notes" hidden></pre>
    </div>
  </section>
  <main id="pt-aux-app" hidden>
    <header class="ptx-head">
      <div class="ptx-head-top">
        <div class="ptx-brand">
          <span class="dot" data-healthy="true"></span>
          <span class="ptx-brand-title">Powertools</span>
          <span class="ptx-ver" id="ptx-ver">v${version}</span>
        </div>
        <div class="ptx-actions">
          <button type="button" class="ptx-icon-btn" id="ptx-refresh-btn" title="刷新数据" aria-label="刷新数据">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12a9 9 0 1 1-2.64-6.36"/><path d="M21 3v6h-6"/></svg>
          </button>
          <button type="button" class="ptx-icon-btn" id="ptx-open-full-btn" title="打开完整页" aria-label="打开完整页">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M15 3h6v6"/><path d="M10 14 21 3"/><path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/></svg>
          </button>
        </div>
      </div>
      <nav class="ptx-tabs" id="ptx-tabs" role="tablist" aria-label="Powertools">
        <span class="ptx-tab-pill" id="ptx-tab-pill" aria-hidden="true"></span>
        <button type="button" class="ptx-tab" role="tab" data-tab="overview" aria-selected="true">概览</button>
        <button type="button" class="ptx-tab" role="tab" data-tab="agents" aria-selected="false">智能体</button>
        <button type="button" class="ptx-tab" role="tab" data-tab="quota" aria-selected="false">额度</button>
        <button type="button" class="ptx-tab" role="tab" data-tab="requests" aria-selected="false">请求</button>
        <button type="button" class="ptx-tab" role="tab" data-tab="errors" aria-selected="false">错误</button>
        <button type="button" class="ptx-tab" role="tab" data-tab="pricing" aria-selected="false">价格</button>
        <button type="button" class="ptx-tab" role="tab" data-tab="settings" aria-selected="false">设置</button>
      </nav>
    </header>
    <div class="ptx-body" id="ptx-body">
      <div class="ptx-empty">正在加载数据…</div>
    </div>
  </main>
  <script>
    (() => {
      const params = new URLSearchParams(location.search);
      const token = params.get('token') || '';
      const dot = document.getElementById('dot');
      const stateText = document.getElementById('state-text');
      const title = document.getElementById('title');
      const desc = document.getElementById('desc');
      const macAutoRow = document.getElementById('mac-auto-relaunch-row');
      const macAutoTitle = document.getElementById('mac-auto-relaunch-title');
      const macAutoDesc = document.getElementById('mac-auto-relaunch-desc');
      const macAutoToggle = document.getElementById('mac-auto-relaunch-toggle');
      const compatBox = document.getElementById('compat-box');
      const primaryActions = document.getElementById('primary-actions');
      const btn = document.getElementById('relaunch-btn');
      const reenableBtn = document.getElementById('reenable-btn');
      const copyBtn = document.getElementById('copy-cmd-btn');
      const copyDiagBtn = document.getElementById('copy-diag-btn');
      const cmdBox = document.getElementById('cmd-box');
      const feedback = document.getElementById('feedback');
      const updateBox = document.getElementById('update-box');
      const checkBtn = document.getElementById('check-update-btn');
      const installBtn = document.getElementById('install-update-btn');
      const downloadLink = document.getElementById('download-link');
      const updateFeedback = document.getElementById('update-feedback');
      const updateNotes = document.getElementById('update-notes');
      const diagRoot = document.getElementById('root');
      const auxApp = document.getElementById('pt-aux-app');
      const auxVer = document.getElementById('ptx-ver');
      const auxTabsNav = document.getElementById('ptx-tabs');
      const auxTabPill = document.getElementById('ptx-tab-pill');
      const auxBody = document.getElementById('ptx-body');
      const auxRefreshBtn = document.getElementById('ptx-refresh-btn');
      const auxOpenFullBtn = document.getElementById('ptx-open-full-btn');

      const AUX_TABS = ['overview', 'agents', 'quota', 'requests', 'errors', 'pricing', 'settings'];
      let auxActive = false;
      let auxTab = 'overview';
      let auxRange = '7d';
      let auxSearch = '';
      let auxModelFilter = '';
      let auxReqLimit = 40;
      let auxDash = null;
      let auxAgents = null;
      let auxAgentsLoading = false;
      let auxLoading = false;
      let auxLastSeq = 0;
      let auxLastLoadedAt = 0;
      const AUX_TAB_KEY = 'ptx_aux_active_tab';
      const AUX_AGENT_FILTER_KEY = 'ptx_aux_agent_filter';
      let auxAgentFilter = 'active';
      try {
        const savedFilter = localStorage.getItem(AUX_AGENT_FILTER_KEY);
        if (savedFilter === 'active' || savedFilter === 'all') auxAgentFilter = savedFilter;
      } catch {}
      try {
        const saved = localStorage.getItem(AUX_TAB_KEY);
        if (saved && AUX_TABS.includes(saved)) auxTab = saved;
      } catch {}

      const ptxZh = () => String(currentLang || '').startsWith('zh');
      const ptxL = (zh, en) => ptxZh() ? zh : en;
      const ptxEsc = v => String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
      const ptxFmtNum = v => {
        const num = Number(v) || 0;
        const unit = auxDash?.settings?.tokenUnit || 'compact';
        if (unit === 'zh') {
          if (Math.abs(num) >= 1e8) return (num / 1e8).toFixed(2).replace(/\\.0+$|(\\.\\d*[1-9])0+$/, '$1') + '亿';
          if (Math.abs(num) >= 1e4) return (num / 1e4).toFixed(Math.abs(num) >= 1e6 ? 1 : 2).replace(/\\.0+$|(\\.\\d*[1-9])0+$/, '$1') + '万';
          return String(Math.round(num));
        }
        return new Intl.NumberFormat('en-US', { notation: 'compact', maximumFractionDigits: 2 }).format(num);
      };
      const CURRENCY_SYM = { USD: '$', CNY: '¥', HKD: 'HK$', TWD: 'NT$', EUR: '€', GBP: '£', JPY: '¥', KRW: '₩', SGD: 'S$', CAD: 'C$', AUD: 'A$' };
      const ptxFmtMoney = usd => {
        const cur = auxDash?.settings?.currency || 'USD';
        const rate = cur === 'USD' ? 1 : (Number(auxDash?.fxRates?.[cur]) || 1);
        const sym = CURRENCY_SYM[cur] || (cur + ' ');
        const val = (Number(usd) || 0) * rate;
        if (cur === 'JPY' || cur === 'KRW') return sym + Math.round(val).toLocaleString('en-US');
        return sym + val.toFixed(val > 0 && val < 0.01 ? 4 : 2);
      };
      const ptxFmtTime = ms => {
        if (!Number.isFinite(ms)) return '-';
        const d = new Date(ms);
        const p = x => String(x).padStart(2, '0');
        return p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes());
      };
      const ptxFmtCountdown = ms => {
        if (!Number.isFinite(ms)) return '-';
        const diff = ms - Date.now();
        if (diff <= 0) return ptxL('已重置', 'Reset');
        const totalMin = Math.floor(diff / 60000);
        const d = Math.floor(totalMin / 1440);
        const h = Math.floor((totalMin % 1440) / 60);
        const m = totalMin % 60;
        if (d > 0) return d + 'd ' + h + 'h';
        if (h > 0) return h + 'h ' + m + 'm';
        return m + 'm';
      };

      function syncAuxTabChrome() {
        const labels = {
          overview: ptxL('概览', 'Overview'),
          agents: ptxL('智能体', 'Agents'),
          quota: ptxL('额度', 'Quota'),
          requests: ptxL('请求', 'Requests'),
          errors: ptxL('错误', 'Errors'),
          pricing: ptxL('价格', 'Pricing'),
          settings: ptxL('设置', 'Settings')
        };
        const liveRunningCount = (auxAgents?.running || auxDash?.agents?.running || []).length;
        if (auxRefreshBtn) {
          auxRefreshBtn.title = ptxL('刷新数据', 'Refresh');
          auxRefreshBtn.setAttribute('aria-label', ptxL('刷新数据', 'Refresh'));
        }
        if (auxOpenFullBtn) {
          auxOpenFullBtn.title = ptxL('打开完整页', 'Open full page');
          auxOpenFullBtn.setAttribute('aria-label', ptxL('打开完整页', 'Open full page'));
        }
        if (!auxTabsNav) return;
        const buttons = auxTabsNav.querySelectorAll('.ptx-tab');
        let activeBtn = null;
        for (const b of buttons) {
          const id = b.dataset.tab;
          if (id === 'agents' && liveRunningCount > 0) {
            b.innerHTML = ptxEsc(labels[id]) + '<span class="ptx-tab-dot" aria-hidden="true"></span>';
          } else {
            b.textContent = labels[id] || id;
          }
          const sel = id === auxTab;
          b.setAttribute('aria-selected', sel ? 'true' : 'false');
          if (sel) activeBtn = b;
        }
        if (activeBtn && auxTabPill) {
          const x = activeBtn.offsetLeft;
          const w = activeBtn.offsetWidth;
          if (w > 0) {
            auxTabPill.style.transform = 'translateX(' + x + 'px)';
            auxTabPill.style.width = w + 'px';
          }
        }
      }

      let auxLastRenderedHtml = '';
      let auxLastRenderedTab = '';
      let lastOvAgentsHtml = '';
      function setAuxTab(next) {
        if (!AUX_TABS.includes(next)) return;
        const changed = next !== auxTab;
        auxTab = next;
        try { localStorage.setItem(AUX_TAB_KEY, next); } catch {}
        syncAuxTabChrome();
        if (changed) renderAuxPanel({ animate: true });
      }

      async function loadAuxDashboard(force = false) {
        if (auxLoading && !force) return;
        auxLoading = true;
        auxRefreshBtn?.querySelector('svg')?.classList.add('ptx-spin');
        try {
          const res = await fetch(authUrl('/api/dashboard') + (force ? (token ? '&' : '?') + 'force=1' : ''), { headers: authHeaders(false) });
          if (!res.ok) throw new Error('HTTP ' + res.status);
          auxDash = await res.json();
          if (auxDash?.agents) auxAgents = auxDash.agents;
          auxLastLoadedAt = Date.now();
          if (auxDash?.auxTabRequest?.seq > auxLastSeq) {
            auxLastSeq = auxDash.auxTabRequest.seq;
            if (AUX_TABS.includes(auxDash.auxTabRequest.tab)) setAuxTab(auxDash.auxTabRequest.tab);
          }
          syncAuxTabChrome();
          renderAuxPanel();
        } catch (err) {
          if (!auxDash && auxBody) {
            auxBody.innerHTML = '<div class="ptx-empty">' + ptxEsc(ptxL('加载失败：', 'Failed to load: ') + (err?.message || '')) + '</div>';
          }
        } finally {
          auxLoading = false;
          auxRefreshBtn?.querySelector('svg')?.classList.remove('ptx-spin');
        }
      }

      async function patchAuxSetting(patch) {
        try {
          const res = await fetch(authUrl('/api/settings'), { method: 'POST', headers: authHeaders(true), body: JSON.stringify(patch) });
          if (!res.ok) return;
          const data = await res.json().catch(() => ({}));
          if (data?.settings && auxDash) auxDash.settings = data.settings;
          else if (auxDash?.settings) auxDash.settings = { ...auxDash.settings, ...patch };
          if (patch.language) {
            currentLang = patch.language;
            syncAuxTabChrome();
          }
          if (patch.pricingMode || patch.currency) {
            void loadAuxDashboard(true);
            return;
          }
          renderAuxPanel();
        } catch {}
      }

      function filterRequestsByRange(list) {
        if (!Array.isArray(list)) return [];
        const now = Date.now();
        if (auxRange === '24h') return list.filter(r => r.timestampMs >= now - 86400000);
        if (auxRange === 'today') {
          const d = new Date(); d.setHours(0, 0, 0, 0);
          return list.filter(r => r.timestampMs >= d.getTime());
        }
        if (auxRange === '7d') return list.filter(r => r.timestampMs >= now - 7 * 86400000);
        if (auxRange === '30d') return list.filter(r => r.timestampMs >= now - 30 * 86400000);
        return list;
      }

      function renderOverviewHtml() {
        const d = auxDash;
        const useAllTotals = auxRange === 'all' && d.totals;
        const scoped = useAllTotals ? [] : filterRequestsByRange(d.requests || []);
        let reqCount = 0, tokens = 0, inputT = 0, cachedT = 0, cost = 0, latSum = 0, latN = 0;
        const modelMap = new Map();
        const projMap = new Map();
        if (useAllTotals) {
          reqCount = d.totals.requests || 0;
          tokens = d.totals.tokens || 0;
          inputT = d.totals.inputTokens || 0;
          cachedT = d.totals.cacheReadTokens || 0;
          cost = d.totals.costUsd || 0;
          latSum = d.totals.avgLatencyMs || 0;
          latN = latSum > 0 ? 1 : 0;
        } else {
          for (const r of scoped) {
            const inp = Number(r.inputTokens) || 0;
            const out = Number(r.outputTokens) || 0;
            const cch = Number(r.cacheReadTokens) || 0;
            const tot = Number(r.totalTokens) || (inp + out + cch);
            reqCount += 1; tokens += tot; inputT += inp; cachedT += cch; cost += Number(r.costUsd) || 0;
            const lat = Number(r.durationMs || r.latencyMs) || 0;
            if (lat > 0) { latSum += lat; latN += 1; }
            const mk = String(r.model || r.modelName || 'unknown');
            const m = modelMap.get(mk) || { model: mk, requests: 0, tokens: 0, inputTokens: 0, cacheReadTokens: 0, costUsd: 0 };
            m.requests += 1; m.tokens += tot; m.inputTokens += inp; m.cacheReadTokens += cch; m.costUsd += Number(r.costUsd) || 0;
            modelMap.set(mk, m);
            const pk = String(r.workspace || r.project || r.projectName || 'Default');
            const p = projMap.get(pk) || { project: pk, requests: 0, tokens: 0, costUsd: 0 };
            p.requests += 1; p.tokens += tot; p.costUsd += Number(r.costUsd) || 0;
            projMap.set(pk, p);
          }
        }
        const cacheRate = (inputT + cachedT) > 0 ? (cachedT / (inputT + cachedT)) * 100 : 0;
        const avgLatSec = latN > 0 ? ((latSum / latN) / 1000).toFixed(1) + 's' : '-';
        const models = useAllTotals ? (d.modelSummary || []) : [...modelMap.values()].sort((a, b) => b.tokens - a.tokens).slice(0, 8);
        const projects = useAllTotals ? (d.projectSummary || []) : [...projMap.values()].sort((a, b) => b.tokens - a.tokens).slice(0, 6);
        const maxModelTok = Math.max(1, ...models.map(m => m.tokens || 0));
        const maxProjTok = Math.max(1, ...projects.map(p => p.tokens || 0));
        const days = (d.dailySummary || []).slice(-14);
        const maxDayTok = Math.max(1, ...days.map(x => x.tokens || 0));
        const ranges = [
          ['today', ptxL('今日', 'Today')],
          ['24h', '24h'],
          ['7d', ptxL('7 天', '7d')],
          ['30d', ptxL('30 天', '30d')],
          ['all', ptxL('全部', 'All')]
        ];
        return '<div class="ptx-panel">' +
          '<div id="ptx-ov-agents">' + renderOverviewAgentsSectionHtml() + '</div>' +
          '<div class="ptx-range-row">' +
            '<div class="ptx-chips">' + ranges.map(([k, lbl]) => '<button type="button" class="ptx-chip" data-range="' + k + '" data-active="' + (auxRange === k) + '">' + ptxEsc(lbl) + '</button>').join('') + '</div>' +
            '<span class="ptx-muted">' + ptxEsc(ptxL('均耗 ', 'Avg ') + avgLatSec) + '</span>' +
          '</div>' +
          '<div class="ptx-kpis">' +
            '<div class="ptx-kpi"><span class="ptx-kpi-label">' + ptxL('请求次数', 'Requests') + '</span><span class="ptx-kpi-val">' + ptxFmtNum(reqCount) + '</span><span class="ptx-kpi-sub">' + ptxEsc((d.totalErrors || 0) + ' ' + ptxL('错误', 'errors')) + '</span></div>' +
            '<div class="ptx-kpi"><span class="ptx-kpi-label">' + ptxL('总 Token', 'Tokens') + '</span><span class="ptx-kpi-val">' + ptxFmtNum(tokens) + '</span><span class="ptx-kpi-sub">' + ptxEsc(ptxL('缓存 ', 'Cache ') + ptxFmtNum(cachedT)) + '</span></div>' +
            '<div class="ptx-kpi"><span class="ptx-kpi-label">' + ptxL('缓存命中率', 'Cache Hit') + '</span><span class="ptx-kpi-val">' + cacheRate.toFixed(1) + '%</span><span class="ptx-kpi-sub">' + ptxEsc(ptxL('输入 ', 'In ') + ptxFmtNum(inputT)) + '</span></div>' +
            '<div class="ptx-kpi"><span class="ptx-kpi-label">' + ptxL('参考费用', 'Est. Cost') + '</span><span class="ptx-kpi-val">' + ptxEsc(ptxFmtMoney(cost)) + '</span><span class="ptx-kpi-sub">' + ptxEsc(d.pricing?.mode === 'promo' ? ptxL('优惠口径', 'Promo') : ptxL('标准口径', 'Standard')) + '</span></div>' +
          '</div>' +
          (days.length ? '<div class="ptx-section"><div class="ptx-sec-head"><span class="ptx-sec-title">' + ptxL('近期用量趋势', 'Daily Activity') + '</span><span class="ptx-muted">' + ptxL('近 14 天', 'Last 14d') + '</span></div>' +
            '<div class="ptx-bars">' + days.map(day => {
              const pct = Math.max(3, Math.round(((day.tokens || 0) / maxDayTok) * 100));
              const tip = day.day + ' · ' + ptxFmtNum(day.tokens) + ' tok · ' + ptxFmtMoney(day.costUsd);
              return '<div class="ptx-bar-col" title="' + ptxEsc(tip) + '"><div class="ptx-bar-fill" style="height:' + pct + '%"></div><span class="ptx-bar-label">' + ptxEsc(day.day.slice(5)) + '</span></div>';
            }).join('') + '</div></div>' : '') +
          '<div class="ptx-section"><div class="ptx-sec-head"><span class="ptx-sec-title">' + ptxL('模型分布', 'Models') + '</span><span class="ptx-muted">' + models.length + '</span></div>' +
            (models.length ? '<div class="ptx-list">' + models.map(m => {
              const pct = Math.round(((m.tokens || 0) / maxModelTok) * 100);
              const cr = (m.inputTokens + m.cacheReadTokens) > 0 ? ((m.cacheReadTokens / (m.inputTokens + m.cacheReadTokens)) * 100).toFixed(0) + '%' : '-';
              return '<div class="ptx-row-bar"><div class="ptx-row-bar-top"><span class="ptx-row-name" title="' + ptxEsc(m.model) + '">' + ptxEsc(m.model) + '</span><span class="ptx-row-meta">' + ptxFmtNum(m.tokens) + ' · ' + ptxEsc(ptxFmtMoney(m.costUsd)) + ' · ' + cr + '</span></div><div class="ptx-track"><div class="ptx-track-fill" style="width:' + pct + '%"></div></div></div>';
            }).join('') + '</div>' : '<div class="ptx-empty">' + ptxL('暂无模型用量记录', 'No model usage yet') + '</div>') +
          '</div>' +
          (projects.length ? '<div class="ptx-section"><div class="ptx-sec-head"><span class="ptx-sec-title">' + ptxL('项目排行', 'Projects') + '</span><span class="ptx-muted">' + projects.length + '</span></div><div class="ptx-list">' +
            projects.map(p => {
              const pct = Math.round(((p.tokens || 0) / maxProjTok) * 100);
              const name = String(p.project || '').split(/[\\\\/]/).filter(Boolean).pop() || p.project || 'Default';
              return '<div class="ptx-row-bar"><div class="ptx-row-bar-top"><span class="ptx-row-name" title="' + ptxEsc(p.project) + '">' + ptxEsc(name) + '</span><span class="ptx-row-meta">' + ptxFmtNum(p.tokens) + ' · ' + ptxEsc(ptxFmtMoney(p.costUsd)) + '</span></div><div class="ptx-track"><div class="ptx-track-fill" style="width:' + pct + '%"></div></div></div>';
            }).join('') + '</div></div>' : '') +
        '</div>';
      }

      function renderRequestsHtml() {
        const list = auxDash?.requests || [];
        const modelSet = [...new Set(list.map(r => String(r.model || r.modelName || '')).filter(Boolean))].sort();
        const q = auxSearch.trim().toLowerCase();
        const filtered = list.filter(r => {
          if (auxModelFilter && String(r.model || r.modelName || '') !== auxModelFilter) return false;
          if (q && !(String(r.model || r.modelName || '') + ' ' + (r.workspace || '') + ' ' + (r.conversationTitle || '')).toLowerCase().includes(q)) return false;
          return true;
        });
        const shown = filtered.slice(0, auxReqLimit);
        return '<div class="ptx-panel">' +
          '<div class="ptx-filter-row">' +
            '<input type="search" class="ptx-input" id="ptx-req-search" placeholder="' + ptxEsc(ptxL('搜索模型 / 项目…', 'Filter model / project…')) + '" value="' + ptxEsc(auxSearch) + '" />' +
            '<select class="ptx-select" id="ptx-req-model"><option value="">' + ptxL('全部模型', 'All models') + '</option>' + modelSet.map(m => '<option value="' + ptxEsc(m) + '"' + (auxModelFilter === m ? ' selected' : '') + '>' + ptxEsc(m) + '</option>').join('') + '</select>' +
          '</div>' +
          '<div class="ptx-table-wrap"><table class="ptx-table"><thead><tr><th>' + ptxL('时间', 'Time') + '</th><th>' + ptxL('模型', 'Model') + '</th><th class="num">Token</th><th class="num">' + ptxL('缓存', 'Cache') + '</th><th class="num">' + ptxL('费用', 'Cost') + '</th></tr></thead><tbody>' +
            (shown.length ? shown.map(r => {
              const inp = Number(r.inputTokens) || 0, cch = Number(r.cacheReadTokens) || 0, out = Number(r.outputTokens) || 0;
              const tot = Number(r.totalTokens) || (inp + cch + out);
              const cr = (inp + cch) > 0 ? Math.round((cch / (inp + cch)) * 100) + '%' : '-';
              return '<tr><td>' + ptxEsc(ptxFmtTime(r.timestampMs)) + '</td><td title="' + ptxEsc(r.model || r.modelName || '') + '">' + ptxEsc(String(r.model || r.modelName || '-').slice(0, 26)) + '</td><td class="num">' + ptxFmtNum(tot) + '</td><td class="num">' + cr + '</td><td class="num">' + ptxEsc(ptxFmtMoney(r.costUsd)) + '</td></tr>';
            }).join('') : '<tr><td colspan="5" class="ptx-empty">' + ptxL('无匹配请求', 'No matching requests') + '</td></tr>') +
          '</tbody></table></div>' +
          (filtered.length > auxReqLimit ? '<button type="button" class="ptx-btn-sm" id="ptx-req-more">' + ptxEsc(ptxL('加载更多（剩余 ', 'Load more (') + (filtered.length - auxReqLimit) + ptxL(' 条）', ' left)')) + '</button>' : '') +
        '</div>';
      }

      function renderErrorsHtml() {
        const list = auxDash?.errors || [];
        const q = auxSearch.trim().toLowerCase();
        const filtered = q ? list.filter(e => JSON.stringify(e).toLowerCase().includes(q)) : list;
        return '<div class="ptx-panel">' +
          '<div class="ptx-filter-row">' +
            '<input type="search" class="ptx-input" id="ptx-err-search" placeholder="' + ptxEsc(ptxL('搜索错误内容…', 'Filter errors…')) + '" value="' + ptxEsc(auxSearch) + '" />' +
            '<span class="ptx-pill" data-tone="' + (filtered.length ? 'err' : 'ok') + '">' + filtered.length + ' ' + ptxL('条记录', 'items') + '</span>' +
          '</div>' +
          (filtered.length ? filtered.slice(0, 80).map(e =>
            '<div class="ptx-err-card">' +
              '<div class="ptx-row-bar-top"><span class="ptx-muted">' + ptxEsc(ptxFmtTime(e.timestampMs)) + '</span><span class="ptx-pill" data-tone="err">' + ptxEsc(e.code || e.status || e.model || 'ERROR') + '</span></div>' +
              '<div class="ptx-err-msg">' + ptxEsc(e.message || e.error || e.reason || '-') + '</div>' +
            '</div>'
          ).join('') : '<div class="ptx-empty">' + ptxL('近期无错误记录', 'No recent errors') + '</div>') +
        '</div>';
      }

      function collectAgentLists() {
        const snap = auxAgents || auxDash?.agents || { running: [], current: null, all: [], subagents: [], externalWorkers: [] };
        const runningRaw = Array.isArray(snap.running) ? snap.running : [];
        const allRaw = Array.isArray(snap.all) ? snap.all : [];
        const current = snap.current || null;
        const subagents = Array.isArray(snap.subagents) ? snap.subagents : [];
        const workers = Array.isArray(snap.externalWorkers) ? snap.externalWorkers : [];
        const isActiveStatus = s => s === 'waiting' || s === 'running' || s === 'stopping';
        const merged = new Map();
        for (const r of runningRaw) {
          if (r?.id) merged.set(r.id, r);
        }
        if (current?.id && !merged.has(current.id)) merged.set(current.id, current);
        for (const a of allRaw) {
          if (!a?.id) continue;
          if (merged.has(a.id)) {
            const cur = merged.get(a.id);
            if (!cur.projectName && a.projectName) cur.projectName = a.projectName;
            if (!cur.model && a.model) cur.model = a.model;
            continue;
          }
          merged.set(a.id, a);
        }
        const statusRank = s => s === 'waiting' ? 0 : s === 'running' ? 1 : s === 'stopping' ? 2 : s === 'error' ? 3 : 4;
        const all = [...merged.values()].sort((a, b) => (statusRank(a.status) - statusRank(b.status)) || ((b.updatedAtMs || 0) - (a.updatedAtMs || 0)));
        const active = all.filter(x => isActiveStatus(x.status));
        const runCount = active.filter(x => x.status === 'running').length;
        const waitCount = active.filter(x => x.status === 'waiting').length;
        const activeSubCount = subagents.filter(x => x.status === 'running' || x.status === 'waiting').length
          + workers.filter(x => x.status === 'running' || x.status === 'waiting').length;
        return { active, all, subagents, workers, runCount, waitCount, activeSubCount };
      }

      function renderAgentTileHtml(c, { compact = false } = {}) {
        const st = c.status || 'idle';
        const ph = c.phase || st;
        const isIdle = st === 'idle' || st === 'complete';
        const stageLabels = [
          ptxL('思考', 'Think'),
          ptxL('工具', 'Tool'),
          ptxL('生成', 'Stream'),
          ptxL('待审 / 完成', 'Gate / Done')
        ];
        const statusText = (s, p) => {
          if (s === 'waiting' || p === 'waiting') return ptxL('等待审批', 'Waiting');
          if (s === 'stopping' || p === 'stopping') return ptxL('正在停止', 'Stopping');
          if (s === 'error' || p === 'error') return ptxL('出错', 'Error');
          if (s === 'running') {
            if (p === 'tool') return ptxL('工具执行', 'Tool');
            if (p === 'streaming') return ptxL('生成回复', 'Streaming');
            if (p === 'idle') return ptxL('后台运行', 'Background');
            return ptxL('思考推演', 'Thinking');
          }
          return ptxL('空闲', 'Idle');
        };
        const pillTone = s => s === 'waiting' ? 'warn' : s === 'running' ? 'ok' : s === 'error' ? 'err' : '';
        const fsmStates = (s, p) => {
          if (s === 'waiting' || p === 'waiting') return ['done', 'done', 'done', 'waiting'];
          if (s === 'error' || p === 'error') return ['done', 'done', 'error', ''];
          if (s === 'running') {
            if (p === 'streaming') return ['done', 'done', 'active', ''];
            if (p === 'tool') return ['done', 'active', '', ''];
            return ['active', '', '', ''];
          }
          if (s === 'stopping') return ['done', 'done', '', ''];
          return ['done', 'done', 'done', 'done'];
        };
        const shortProj = p => {
          const s = typeof p === 'string' ? p.trim() : '';
          if (!s || s === '[object Object]') return '';
          return s.split(/[\\\\/]/).filter(Boolean).pop() || s;
        };
        const states = fsmStates(st, ph);
        const proj = shortProj(c.projectName);
        const act = c.activity || (st === 'running' ? ptxL('执行中…', 'Working…') : ptxL('空闲待命', 'Idle'));
        return '<div class="ptx-agent-card"' + (isIdle ? ' data-idle="true"' : '') + (compact ? ' style="padding:8px 10px;gap:6px"' : '') + ' data-status="' + ptxEsc(st) + '" data-agent-id="' + ptxEsc(c.id) + '" title="' + ptxEsc(ptxL('点击切换到该对话', 'Click to jump to conversation')) + '">' +
          '<div class="ptx-agent-top">' +
            '<div class="ptx-agent-title-wrap">' +
              '<span class="ptx-beacon" data-status="' + ptxEsc(st) + '"></span>' +
              '<span class="ptx-agent-title">' + ptxEsc(c.title || c.id) + '</span>' +
            '</div>' +
            '<span class="ptx-pill" data-tone="' + pillTone(st) + '">' + ptxEsc(statusText(st, ph)) + '</span>' +
          '</div>' +
          '<div class="ptx-agent-meta">' +
            (c.model ? '<span class="ptx-meta-tag model">' + ptxEsc(c.model) + '</span>' : '') +
            (proj ? '<span class="ptx-meta-tag">' + ptxEsc(proj) + '</span>' : '') +
            (c.activeSubagents > 0 ? '<span class="ptx-meta-tag">' + ptxEsc(c.activeSubagents + ' ' + ptxL('子任务', 'sub')) + '</span>' : '') +
            (isIdle && c.updatedAtMs ? '<span class="ptx-meta-tag">' + ptxEsc(ptxFmtTime(c.updatedAtMs)) + '</span>' : '') +
          '</div>' +
          (!isIdle ? '<div class="ptx-fsm">' +
            stageLabels.map((lbl, idx) =>
              '<div class="ptx-stage" data-state="' + (states[idx] || 'idle') + '">' +
                '<div class="ptx-stage-rail"><div class="ptx-stage-rail-fill"></div></div>' +
                '<span class="ptx-stage-label">' + ptxEsc(lbl) + '</span>' +
              '</div>'
            ).join('') +
          '</div><div class="ptx-agent-activity">' + ptxEsc(act) + '</div>' : '') +
        '</div>';
      }

      function renderOverviewAgentsSectionHtml() {
        const { active, all, runCount, waitCount, activeSubCount } = collectAgentLists();
        if (!active.length && !activeSubCount) {
          return '<div class="ptx-agent-idle-bar">' +
            '<div class="ptx-agent-summary">' +
              '<span class="ptx-beacon" data-status="idle"></span>' +
              '<span class="ptx-muted">' + ptxL('智能体 · 当前无运行中任务', 'Agents · No active tasks') + '</span>' +
            '</div>' +
            '<button type="button" class="ptx-btn-sm" data-jump-tab="agents">' + ptxEsc(ptxL('全部 ', 'All ') + '(' + all.length + ') →') + '</button>' +
          '</div>';
        }
        return '<div class="ptx-section">' +
          '<div class="ptx-sec-head">' +
            '<div class="ptx-agent-summary">' +
              '<span class="ptx-sec-title">' + ptxL('运行中智能体', 'Active Agents') + '</span>' +
              '<span class="ptx-pill" data-tone="' + (runCount ? 'ok' : '') + '">' + ptxL('工作中 ', 'Active ') + runCount + '</span>' +
              (waitCount ? '<span class="ptx-pill" data-tone="warn">' + ptxL('等待审批 ', 'Waiting ') + waitCount + '</span>' : '') +
              (activeSubCount ? '<span class="ptx-pill">' + ptxL('子代理 ', 'Sub ') + activeSubCount + '</span>' : '') +
            '</div>' +
            '<button type="button" class="ptx-btn-sm" data-jump-tab="agents">' + ptxEsc(ptxL('全部 ', 'All ') + '(' + all.length + ') →') + '</button>' +
          '</div>' +
          '<div class="ptx-agent-grid">' + active.map(c => renderAgentTileHtml(c, { compact: true })).join('') + '</div>' +
        '</div>';
      }

      function bindAgentCardEvents(root) {
        if (!root) return;
        root.querySelectorAll('[data-jump-tab]').forEach(el => {
          el.addEventListener('click', () => {
            const target = el.dataset.jumpTab;
            if (target) setAuxTab(target);
          });
        });
        root.querySelectorAll('[data-agent-filter]').forEach(el => {
          el.addEventListener('click', () => {
            const next = el.dataset.agentFilter;
            if (next === 'active' || next === 'all') {
              auxAgentFilter = next;
              try { localStorage.setItem(AUX_AGENT_FILTER_KEY, next); } catch {}
              renderAuxPanel();
            }
          });
        });
        root.querySelectorAll('[data-agent-id]').forEach(el => {
          el.addEventListener('click', () => {
            const id = el.dataset.agentId;
            if (!id) return;
            void fetch(authUrl('/api/focus-agent'), { method: 'POST', headers: authHeaders(true), body: JSON.stringify({ id }) }).catch(() => {});
          });
        });
      }

      async function loadAuxAgents() {
        if (auxAgentsLoading || !auxActive || document.hidden) return;
        auxAgentsLoading = true;
        try {
          const res = await fetch(authUrl('/api/agents'), { headers: authHeaders(false) });
          if (!res.ok) return;
          const data = await res.json();
          if (data?.agents) {
            auxAgents = data.agents;
            syncAuxTabChrome();
            if (auxTab === 'agents') {
              renderAuxPanel();
            } else if (auxTab === 'overview') {
              const slot = auxBody?.querySelector('#ptx-ov-agents');
              if (slot) {
                const nextOv = renderOverviewAgentsSectionHtml();
                if (nextOv !== lastOvAgentsHtml) {
                  lastOvAgentsHtml = nextOv;
                  slot.innerHTML = nextOv;
                  bindAgentCardEvents(slot);
                }
              }
            }
          }
        } catch {} finally {
          auxAgentsLoading = false;
        }
      }

      function renderAgentsHtml() {
        const { active, all, subagents, workers, runCount, waitCount, activeSubCount } = collectAgentLists();
        const shown = auxAgentFilter === 'all' ? all : active;
        const shortProj = p => {
          const s = typeof p === 'string' ? p.trim() : '';
          if (!s || s === '[object Object]') return '';
          return s.split(/[\\\\/]/).filter(Boolean).pop() || s;
        };
        const shownSubs = auxAgentFilter === 'all' ? subagents : subagents.filter(x => x.status === 'running' || x.status === 'waiting');
        const shownWorkers = auxAgentFilter === 'all' ? workers : workers.filter(x => x.status === 'running' || x.status === 'waiting');
        return '<div class="ptx-panel">' +
          '<div class="ptx-range-row">' +
            '<div class="ptx-chips">' +
              '<button type="button" class="ptx-chip" data-agent-filter="active" data-active="' + (auxAgentFilter === 'active') + '">' + ptxEsc(ptxL('仅运行中', 'Active') + ' (' + active.length + ')') + '</button>' +
              '<button type="button" class="ptx-chip" data-agent-filter="all" data-active="' + (auxAgentFilter === 'all') + '">' + ptxEsc(ptxL('全部对话', 'All') + ' (' + all.length + ')') + '</button>' +
            '</div>' +
            '<button type="button" class="ptx-btn-sm" id="ptx-agents-refresh">' + ptxL('刷新', 'Refresh') + '</button>' +
          '</div>' +
          '<div class="ptx-agent-summary">' +
            '<span class="ptx-pill" data-tone="' + (runCount ? 'ok' : '') + '">' + ptxL('工作中 ', 'Active ') + runCount + '</span>' +
            '<span class="ptx-pill" data-tone="' + (waitCount ? 'warn' : '') + '">' + ptxL('等待审批 ', 'Waiting ') + waitCount + '</span>' +
            '<span class="ptx-pill">' + ptxL('子代理 ', 'Subagents ') + activeSubCount + '</span>' +
          '</div>' +
          (shown.length
            ? '<div class="ptx-agent-grid">' + shown.map(c => renderAgentTileHtml(c)).join('') + '</div>'
            : '<div class="ptx-empty" style="display:flex;flex-direction:column;align-items:center;gap:8px">' +
                '<span>' + ptxL('当前没有运行中的智能体（空闲对话已隐藏）。', 'No running agents right now (idle ones are hidden).') + '</span>' +
                (all.length ? '<button type="button" class="ptx-btn-sm" data-agent-filter="all">' + ptxEsc(ptxL('显示全部 ', 'Show all ') + all.length + ptxL(' 个对话', ' conversations')) + '</button>' : '') +
              '</div>') +
          ((shownSubs.length || shownWorkers.length) ? '<div class="ptx-section"><div class="ptx-sec-head"><span class="ptx-sec-title">' + ptxL('子智能体与外部 Worker', 'Subagents & Workers') + '</span><span class="ptx-muted">' + (shownSubs.length + shownWorkers.length) + '</span></div><div class="ptx-list">' +
            shownSubs.map(s =>
              '<div class="ptx-row-bar-top" style="padding:4px 0;border-bottom:1px solid color-mix(in srgb,var(--border,rgba(127,127,127,.14)) 60%,transparent)">' +
                '<span class="ptx-agent-title-wrap"><span class="ptx-beacon" data-status="' + ptxEsc(s.status === 'running' ? 'running' : s.status === 'waiting' ? 'waiting' : 'idle') + '"></span><span class="ptx-row-name">' + ptxEsc(s.title) + '</span></span>' +
                '<span class="ptx-row-meta">' + ptxEsc((s.model ? s.model + ' · ' : '') + s.status) + '</span>' +
              '</div>'
            ).join('') +
            shownWorkers.map(w =>
              '<div class="ptx-row-bar-top" style="padding:4px 0;border-bottom:1px solid color-mix(in srgb,var(--border,rgba(127,127,127,.14)) 60%,transparent)">' +
                '<span class="ptx-agent-title-wrap"><span class="ptx-beacon" data-status="' + ptxEsc(w.status === 'running' ? 'running' : w.status === 'waiting' ? 'waiting' : w.status === 'error' ? 'error' : 'idle') + '"></span><span class="ptx-row-name">' + ptxEsc(w.role) + '</span></span>' +
                '<span class="ptx-row-meta">' + ptxEsc((w.model ? w.model + ' · ' : '') + (shortProj(w.workspace) ? shortProj(w.workspace) + ' · ' : '') + w.status) + '</span>' +
              '</div>'
            ).join('') +
          '</div></div>' : '') +
        '</div>';
      }

      function renderQuotaHtml() {
        const liveGroups = auxDash?.liveAccount?.groups || [];
        const snapshots = auxDash?.quotaSnapshots && typeof auxDash.quotaSnapshots === 'object' ? auxDash.quotaSnapshots : {};
        const accts = auxDash?.accounts?.accounts || [];
        let activeEmail = String(auxDash?.activeEmail || '').trim().toLowerCase();
        let groups = liveGroups;
        let sourceLabel = ptxL('实时', 'Live');
        if (!groups.length && activeEmail && snapshots[activeEmail]?.groups?.length) {
          groups = snapshots[activeEmail].groups;
          const obs = snapshots[activeEmail].observedAt;
          sourceLabel = ptxL('缓存', 'Cached') + (obs ? ' · ' + ptxFmtTime(obs) : '');
        }
        if (!groups.length) {
          const snapEntry = Object.values(snapshots).find(s => Array.isArray(s?.groups) && s.groups.length);
          if (snapEntry) {
            groups = snapEntry.groups;
            if (!activeEmail && snapEntry.email) activeEmail = snapEntry.email;
            sourceLabel = ptxL('缓存', 'Cached') + (snapEntry.observedAt ? ' · ' + ptxFmtTime(snapEntry.observedAt) : '');
          }
        }
        if (!groups.length) {
          const hit = accts.find(a => a.email?.toLowerCase() === activeEmail && a.groups?.length) || accts.find(a => a.groups?.length);
          if (hit) {
            groups = hit.groups;
            if (!activeEmail && hit.email) activeEmail = hit.email;
            sourceLabel = ptxL('账号缓存', 'Account cache');
          }
        }
        const readFrac = b => {
          const raw = b?.remaining?.case === 'remainingFraction' ? b.remaining.value : b?.remainingFraction;
          return typeof raw === 'number' && Number.isFinite(raw) ? Math.max(0, Math.min(1, raw)) : null;
        };
        const toMs = v => typeof v === 'number' ? v : (v && v.seconds != null ? Number(v.seconds) * 1000 : null);
        const nowMs = Date.now();
        return '<div class="ptx-panel">' +
          '<div class="ptx-range-row">' +
            '<div class="ptx-agent-summary">' +
              '<span class="ptx-pill" data-tone="' + (liveGroups.length ? 'ok' : '') + '">' + ptxEsc(sourceLabel) + '</span>' +
              (activeEmail ? '<span class="ptx-muted">' + ptxEsc(activeEmail) + '</span>' : '') +
            '</div>' +
            '<button type="button" class="ptx-btn-sm" id="ptx-quota-refresh">' + ptxL('刷新额度', 'Refresh') + '</button>' +
          '</div>' +
          '<div class="ptx-section">' +
          (groups.length ? groups.map(g => {
            const name = g.displayName || 'Quota';
            const buckets = (g.buckets || []).filter(b => !b.disabled);
            return '<div class="ptx-quota-card"><div class="ptx-sec-head"><span class="ptx-sec-title">' + ptxEsc(name) + '</span></div>' +
              buckets.map(b => {
                const frac = readFrac(b);
                const pct = frac == null ? 0 : Math.round(frac * 100);
                const isWeekly = b.window === 'weekly' || /weekly/i.test(b.bucketId || '');
                const tone = pct < 15 ? 'bad' : pct < 35 ? 'warn' : 'good';
                const resetMs = toMs(b.resetTime ?? b.resetTimeMs);
                let paceLeftPct = null;
                if (isWeekly && Number.isFinite(resetMs) && resetMs > nowMs) {
                  const weekMs = 7 * 86400000;
                  const elapsed = Math.max(0, Math.min(1, (nowMs - (resetMs - weekMs)) / weekMs));
                  paceLeftPct = Math.round((1 - elapsed) * 100);
                }
                const paceTip = paceLeftPct != null ? ptxL('匀速参考剩余 ', 'Linear pace target ') + paceLeftPct + '%' : '';
                return '<div class="ptx-quota-row">' +
                  '<div class="ptx-row-bar-top">' +
                    '<span class="ptx-muted">' + (isWeekly ? ptxL('周限额', 'Weekly') : ptxL('5 小时限额', '5h Limit')) + '</span>' +
                    '<span class="ptx-row-meta">' + (frac == null ? '-' : (Math.round(frac * 1000) / 10) + '%') + (resetMs ? ' · ' + ptxEsc(ptxFmtCountdown(resetMs)) : '') + '</span>' +
                  '</div>' +
                  '<div class="ptx-track' + (paceLeftPct != null ? ' has-pace' : '') + '" title="' + ptxEsc(paceTip) + '">' +
                    '<div class="ptx-track-fill" data-tone="' + tone + '" style="width:' + pct + '%"></div>' +
                    (paceLeftPct != null ? '<span class="ptx-pace-mark" style="left:' + paceLeftPct + '%"></span>' : '') +
                  '</div>' +
                  (paceLeftPct != null ? '<span class="ptx-muted" style="font-size:10px">' + ptxEsc(paceTip + (pct >= paceLeftPct ? ptxL(' · 节奏健康', ' · on pace') : ptxL(' · 略快于匀速', ' · ahead of pace'))) + '</span>' : '') +
                '</div>';
              }).join('') +
            '</div>';
          }).join('') : '<div class="ptx-empty">' + ptxL('暂未获取到额度数据，点击上方“刷新额度”重试。', 'No quota data yet. Click Refresh above.') + '</div>') +
          '</div>' +
        '</div>';
      }

      function renderPricingHtml() {
        const rates = auxDash?.pricing?.rates || {};
        const mode = auxDash?.settings?.pricingMode || 'standard';
        const cur = auxDash?.settings?.currency || 'USD';
        const entries = Object.entries(rates);
        return '<div class="ptx-panel">' +
          '<div class="ptx-range-row">' +
            '<div class="ptx-chips">' +
              '<button type="button" class="ptx-chip" data-price-mode="standard" data-active="' + (mode === 'standard') + '">' + ptxL('标准价', 'Standard') + '</button>' +
              '<button type="button" class="ptx-chip" data-price-mode="promo" data-active="' + (mode === 'promo') + '">' + ptxL('优惠价', 'Promo') + '</button>' +
            '</div>' +
            '<select class="ptx-select" id="ptx-currency-sel">' + Object.keys(CURRENCY_SYM).map(c => '<option value="' + c + '"' + (cur === c ? ' selected' : '') + '>' + c + '</option>').join('') + '</select>' +
          '</div>' +
          '<div class="ptx-table-wrap"><table class="ptx-table"><thead><tr><th>' + ptxL('模型', 'Model') + '</th><th class="num">' + ptxL('输入/1M', 'In/1M') + '</th><th class="num">' + ptxL('缓存/1M', 'Cache/1M') + '</th><th class="num">' + ptxL('输出/1M', 'Out/1M') + '</th></tr></thead><tbody>' +
            (entries.length ? entries.map(([id, r]) => {
              const row = mode === 'promo' && r?.promo ? r.promo : r;
              return '<tr><td>' + ptxEsc(id) + '</td><td class="num">' + ptxEsc(ptxFmtMoney(row?.input)) + '</td><td class="num">' + ptxEsc(ptxFmtMoney(row?.cacheRead ?? row?.cached)) + '</td><td class="num">' + ptxEsc(ptxFmtMoney(row?.output)) + '</td></tr>';
            }).join('') : '<tr><td colspan="4" class="ptx-empty">' + ptxL('暂无价格表', 'No pricing rates') + '</td></tr>') +
          '</tbody></table></div>' +
        '</div>';
      }

      function renderSettingsHtml() {
        const s = auxDash?.settings || {};
        const tog = (key, tZh, tEn, dZh, dEn) =>
          '<div class="ptx-set-row"><div class="ptx-set-info"><span class="ptx-set-title">' + ptxEsc(ptxL(tZh, tEn)) + '</span><span class="ptx-set-desc">' + ptxEsc(ptxL(dZh, dEn)) + '</span></div>' +
          '<button type="button" class="ptx-switch" role="switch" data-setting="' + key + '" aria-checked="' + (s[key] ? 'true' : 'false') + '"></button></div>';
        const sel = (key, tZh, tEn, dZh, dEn, opts) =>
          '<div class="ptx-set-row"><div class="ptx-set-info"><span class="ptx-set-title">' + ptxEsc(ptxL(tZh, tEn)) + '</span><span class="ptx-set-desc">' + ptxEsc(ptxL(dZh, dEn)) + '</span></div>' +
          '<select class="ptx-select" data-setting-sel="' + key + '">' + opts.map(([v, l]) => '<option value="' + ptxEsc(v) + '"' + (String(s[key]) === String(v) ? ' selected' : '') + '>' + ptxEsc(l) + '</option>').join('') + '</select></div>';
        const t = copy[currentLang];
        const installingUpdate = updateInProgress(updatePhase);
        return '<div class="ptx-panel">' +
          '<div class="ptx-section"><div class="ptx-sec-title">' + ptxL('常规与显示', 'General & Display') + '</div>' +
            sel('language', '界面语言', 'Language', '插件面板与客户端本地化语言', 'UI language', [['zh-CN', '简体中文'], ['zh-TW', '繁體中文'], ['en', 'English']]) +
            tog('compact', '紧凑排版', 'Compact layout', '收紧对话行高与工具间距', 'Tighten chat spacing') +
            tog('titlebarQuickPanel', '标题栏快捷概览', 'Titlebar quick overview', '右上角保留快捷浮窗入口', 'Show quick overview popover') +
            tog('userBubbleTint', '用户气泡着色', 'User bubble tint', '为用户消息添加柔和底色与边框', 'Tint user message bubbles') +
            tog('customCssEnabled', '自定义样式 (CSS)', 'Custom CSS', '启用本地 custom.css 热重载', 'Enable hot-reloaded custom CSS') +
          '</div>' +
          '<div class="ptx-section"><div class="ptx-sec-title">' + ptxL('动效与侧栏', 'Motion & Sidebar') + '</div>' +
            tog('composerWorkingBeam', '工作时输入框流光', 'Composer working beam', '执行任务时沿输入框显示流光', 'Show beam while working') +
            tog('composerQuotaHalo', '输入框额度光环', 'Composer quota halo', '沿输入框外框显示剩余额度', 'Show remaining quota halo') +
            tog('sidebarRunningBeam', '侧栏运行中流光', 'Sidebar running beam', '运行中会话显示边框动效', 'Animate active sidebar rows') +
            tog('pinOverview', '窄窗固定概览面板', 'Pin overview panel', '缩窄窗口时保持右侧概览侧停', 'Keep overview docked when narrow') +
          '</div>' +
          '<div class="ptx-section"><div class="ptx-sec-title">' + ptxL('统计与增强', 'Telemetry & Tools') + '</div>' +
            tog('contextRing', '上下文圆环', 'Context ring', '输入框旁显示上下文拆解圆环', 'Show context ring in composer') +
            tog('speedStats', '速度与统计', 'Speed stats', '显示吞吐速度与缓存命中', 'Show token speed & cache rate') +
            tog('composerQuota', '输入框额度指示器', 'Composer quota badge', '在圆环旁显示剩余额度', 'Show quota indicator') +
            tog('progressOrb', '3D 任务进度粒子球', '3D progress orb', '右侧概览显示状态粒子球', 'Show 3D progress orb') +
            sel('tokenUnit', '计数单位', 'Number unit', 'Token 与请求数显示格式', 'Display unit', [['compact', 'K / M / B'], ['zh', '万 / 亿']]) +
            sel('currency', '显示币种', 'Currency', '参考费用折算币种', 'Cost display currency', Object.keys(CURRENCY_SYM).map(c => [c, c])) +
          '</div>' +
          '<div class="ptx-section"><div class="ptx-sec-head"><span class="ptx-sec-title">' + ptxL('更新与关于', 'Updates & About') + '</span><span class="ptx-ver">v' + ptxEsc(currentVersion) + '</span></div>' +
            sel('updateChannel', '更新渠道', 'Update channel', '切换稳定版或测试版更新源', 'Switch stable or beta channel', [['stable', '稳定版 (Stable)'], ['beta', '测试版 (Beta)']]) +
            '<div class="actions" style="padding-top:4px">' +
              '<button type="button" class="ptx-btn-sm" id="ptx-check-update"' + (checkingUpdate || installingUpdate ? ' disabled' : '') + '>' + ptxEsc(checkingUpdate ? t.checkingUpdate : t.checkUpdate) + '</button>' +
              (availableUpdate && availableUpdate.status === 'available' && availableUpdate.canInstall
                ? '<button type="button" class="ptx-btn-sm primary" id="ptx-install-update"' + (installingUpdate ? ' disabled' : '') + '>' + ptxEsc(installingUpdate ? t.updating : t.installUpdate(availableUpdate.version)) + '</button>'
                : '') +
            '</div>' +
            (updateFeedback?.textContent ? '<div class="meta">' + ptxEsc(updateFeedback.textContent) + '</div>' : '') +
          '</div>' +
        '</div>';
      }

      function renderAuxPanel({ animate = false } = {}) {
        if (!auxBody) return;
        if (!auxDash) {
          auxBody.innerHTML = '<div class="ptx-empty">' + ptxL('正在加载数据…', 'Loading data…') + '</div>';
          auxLastRenderedHtml = '';
          auxLastRenderedTab = '';
          return;
        }
        let nextHtml = '';
        if (auxTab === 'overview') nextHtml = renderOverviewHtml();
        else if (auxTab === 'agents') nextHtml = renderAgentsHtml();
        else if (auxTab === 'requests') nextHtml = renderRequestsHtml();
        else if (auxTab === 'errors') nextHtml = renderErrorsHtml();
        else if (auxTab === 'quota') nextHtml = renderQuotaHtml();
        else if (auxTab === 'pricing') nextHtml = renderPricingHtml();
        else nextHtml = renderSettingsHtml();

        if (!animate && auxTab === auxLastRenderedTab && nextHtml === auxLastRenderedHtml) {
          return;
        }
        const prevScroll = auxBody.scrollTop || 0;
        const wasTabSwitch = Boolean(animate || auxTab !== auxLastRenderedTab);
        auxLastRenderedHtml = nextHtml;
        auxLastRenderedTab = auxTab;
        if (auxTab === 'overview') {
          lastOvAgentsHtml = renderOverviewAgentsSectionHtml();
        }
        auxBody.innerHTML = wasTabSwitch
          ? nextHtml.replace('<div class="ptx-panel">', '<div class="ptx-panel ptx-animate-in">')
          : nextHtml;
        if (wasTabSwitch) auxBody.scrollTop = 0;
        else auxBody.scrollTop = prevScroll;

        auxBody.querySelector('#ptx-agents-refresh')?.addEventListener('click', () => { void loadAuxAgents(); });
        auxBody.querySelector('#ptx-quota-refresh')?.addEventListener('click', () => { void loadAuxDashboard(true); });
        bindAgentCardEvents(auxBody);

        auxBody.querySelectorAll('[data-range]').forEach(el => {
          el.addEventListener('click', () => { auxRange = el.dataset.range; renderAuxPanel(); });
        });
        auxBody.querySelectorAll('[data-price-mode]').forEach(el => {
          el.addEventListener('click', () => { void patchAuxSetting({ pricingMode: el.dataset.priceMode }); });
        });
        auxBody.querySelector('#ptx-currency-sel')?.addEventListener('change', e => {
          void patchAuxSetting({ currency: e.target.value });
        });
        auxBody.querySelector('#ptx-req-search')?.addEventListener('input', e => {
          auxSearch = e.target.value;
          const pos = e.target.selectionStart;
          renderAuxPanel();
          const inp = auxBody.querySelector('#ptx-req-search');
          if (inp) { inp.focus(); try { inp.setSelectionRange(pos, pos); } catch {} }
        });
        auxBody.querySelector('#ptx-err-search')?.addEventListener('input', e => {
          auxSearch = e.target.value;
          const pos = e.target.selectionStart;
          renderAuxPanel();
          const inp = auxBody.querySelector('#ptx-err-search');
          if (inp) { inp.focus(); try { inp.setSelectionRange(pos, pos); } catch {} }
        });
        auxBody.querySelector('#ptx-req-model')?.addEventListener('change', e => {
          auxModelFilter = e.target.value; renderAuxPanel();
        });
        auxBody.querySelector('#ptx-req-more')?.addEventListener('click', () => {
          auxReqLimit += 60; renderAuxPanel();
        });
        auxBody.querySelectorAll('[data-setting]').forEach(el => {
          el.addEventListener('click', () => {
            const key = el.dataset.setting;
            const curVal = el.getAttribute('aria-checked') === 'true';
            el.setAttribute('aria-checked', String(!curVal));
            void patchAuxSetting({ [key]: !curVal });
          });
        });
        auxBody.querySelectorAll('[data-setting-sel]').forEach(el => {
          el.addEventListener('change', () => {
            void patchAuxSetting({ [el.dataset.settingSel]: el.value });
          });
        });
        auxBody.querySelector('#ptx-check-update')?.addEventListener('click', async () => {
          resumePolling();
          await checkUpdates();
          renderAuxPanel();
        });
        auxBody.querySelector('#ptx-install-update')?.addEventListener('click', async () => {
          resumePolling();
          await installUpdate();
          renderAuxPanel();
        });
      }

      auxTabsNav?.querySelectorAll('.ptx-tab').forEach(b => {
        b.addEventListener('click', () => setAuxTab(b.dataset.tab));
      });
      auxRefreshBtn?.addEventListener('click', () => { void loadAuxDashboard(true); });
      auxOpenFullBtn?.addEventListener('click', async () => {
        try {
          await fetch(authUrl('/api/open-full'), { method: 'POST', headers: authHeaders(true), body: JSON.stringify({ tab: auxTab }) });
        } catch {}
      });
      window.addEventListener('resize', () => { if (auxActive) syncAuxTabChrome(); });
      setInterval(() => {
        if (auxActive && !document.hidden && Date.now() - auxLastLoadedAt > 20000) {
          void loadAuxDashboard(false);
        }
      }, 20000);
      let auxOvAgentTick = 0;
      setInterval(() => {
        if (!auxActive || document.hidden) return;
        if (auxTab === 'agents') {
          void loadAuxAgents();
        } else if (auxTab === 'overview') {
          auxOvAgentTick = (auxOvAgentTick + 1) % 2;
          if (auxOvAgentTick === 0) void loadAuxAgents();
        }
      }, 2500);

      let currentLang = ${JSON.stringify(initialLang)};
      let currentVersion = ${JSON.stringify(version)};
      let manualCommand = '';
      let lastCompatError = '';
      let lastClientVersion = '';
      let autoCheckedCompat = false;
      let busy = false;
      let checkingUpdate = false;
      let updatePhase = 'idle';
      let nextUpdateRequest = 0;
      let lastAppliedUpdateRequest = 0;
      let statusPollInFlight = 0;
      let lastAppliedStatusRequest = 0;
      let availableUpdate = null;
      let lastUpdateActionAt = 0;
      let relaunchTimer = null;
      let keepRelaunchNotice = false;
      let relaunchNoticeForProxy = false;
      let lastProxyMismatch = false;
      let updatePollTimer = null;
      const statusPollInterval = 3000;
      const updatePollInterval = 900;
      // Both endpoints allow about 18 seconds of failed polls before pausing.
      const statusPollErrorLimit = 6;
      const updatePollErrorLimit = 7;

      const copy = {
        'zh-CN': {
          upgradeTitle: '需要重启 Antigravity 以启用 Powertools 插件',
          upgradeDesc: '当前客户端未开启本地调试端口（首次安装、客户端升级或从无参数快捷方式启动时会出现）。后台已尝试自动修复常用快捷方式，点击下方按钮可带参数重启；若无法自动重启，请完全退出客户端后从快捷方式或终端手动启动。',
          compatTitle: ver => ver ? ('检测到 Antigravity ' + ver + ' 与当前插件暂不兼容') : '检测到 Antigravity 升级导致当前插件暂不兼容',
          compatDesc: '客户端升级后部分原生界面组件发生变化，左侧栏 Powertools 入口暂时无法挂载。无需手动重装，可直接在此处检查并一键更新到适配版本。',
          activeTitle: 'Powertools 运行正常',
          activeDesc: '原生输入框圆环、紧凑排版、原位消息编辑与左侧栏 Powertools 面板均已启用。',
          disabledTitle: 'Powertools 当前已暂停',
          disabledDesc: '重新启用后即可恢复 Powertools 功能。',
          reenable: '重新启用 Powertools',
          reenableFailed: '无法重新启用 Powertools，请重试。',
          sshTitle: '当前处于 SSH 远端模式',
          sshDesc: '远端主机上没有本地 Antigravity 桌面调试接口，远端服务无法直接接管本地客户端界面。请在本地桌面端安装 Powertools，开启本地客户端后即可自动增强远程 SSH 窗口并实时同步远端会话统计。',
          relaunch: '立即重启启用',
          relaunchProxy: '带代理重启启用',
          proxyPendingDesc: '已开启免 TUN 本地代理但当前窗口尚未生效，点击下方按钮可带完整代理参数重启 Antigravity。',
          relaunching: '正在重启 Antigravity…',
          relaunchSent: '已触发后台重启，正在关闭并重新打开 Antigravity，请稍候…',
          relaunchTimeout: '等待重启超时，请完全退出 Antigravity（含系统托盘）后从桌面/开始菜单快捷方式重新打开，或在终端运行下方命令。',
          relaunchBlocked: '自动重启未启动或被安全软件拦截，请完全退出 Antigravity（含系统托盘）后手动重新打开，或在终端运行下方命令。',
          relaunchFailed: '自动重启失败，请完全退出 Antigravity 后手动重新打开，或在终端运行下方命令。',
          macAutoRelaunchTitle: '冷启动自动重启启用（macOS）',
          macAutoRelaunchDesc: '直接打开原版 Antigravity 时若未检测到调试端口，自动带参数重启一次启用插件（内置防循环保护，无需第二个图标）；关闭后可随时手动点击上方按钮重启。',
          copyCmd: '复制启动命令',
          copiedCmd: '已复制命令',
          copyDiag: '复制诊断信息',
          copiedDiag: '已复制诊断信息',
          checkUpdate: '检查插件更新',
          checkingUpdate: '正在检查更新…',
          installUpdate: ver => ver ? ('立即更新到 v' + ver) : '立即更新',
          updating: '正在更新…',
          openDownload: '打开下载页',
          upToDate: '已是最新版本',
          upToDateCompat: '已是当前最新版本（如刚升级 Antigravity，请稍候作者发布适配版后再次检查）',
          available: ver => '发现适配新版 v' + ver + '，点击下方按钮即可一键校验更新。',
          checkFailed: '检查更新失败，请检查网络连接或稍后重试。',
          rateLimited: '检查次数过多，请稍后重试。',
          noRelease: '暂未检测到可用正式版本。',
          progress: {
            preparing: '正在准备更新…',
            downloading: '正在下载安装包…',
            verifying: '正在校验 SHA-256…',
            installing: '正在安装并启动新版本…',
            completed: '更新完成，插件正在重新接入窗口…',
            'rolled-back': '更新启动失败，已自动回滚至旧版本。',
            failed: '更新失败，请稍后重试。'
          }
        },
        'zh-TW': (() => {
          const d = ${JSON.stringify(zhTwCopy)};
          return {
            ...d,
            compatTitle: ver => ver ? (d.compatTitlePrefix + ver + d.compatTitleSuffix) : d.compatTitleFallback,
            installUpdate: ver => ver ? (d.installUpdatePrefix + ver) : d.installUpdateFallback,
            available: ver => d.availablePrefix + ver + d.availableSuffix
          };
        })(),
        en: {
          upgradeTitle: 'Restart Antigravity to enable Powertools',
          upgradeDesc: 'Antigravity was launched without its local debugging port (common after a fresh install, client update, or launching from an unpatched shortcut). Click below to relaunch with debugging enabled, or quit Antigravity completely and reopen it from your shortcut or terminal.',
          compatTitle: ver => ver ? ('Antigravity ' + ver + ' is not compatible with this plugin version') : 'Antigravity update broke plugin compatibility',
          compatDesc: 'Native UI bindings changed after the client update, so the sidebar Powertools page is temporarily unavailable. Check and install a compatible update directly from here without reinstalling manually.',
          activeTitle: 'Powertools is active',
          activeDesc: 'Context ring, compact layout, in-place message editing, and the sidebar Powertools dashboard are running.',
          disabledTitle: 'Powertools is paused',
          disabledDesc: 'Re-enable Powertools to restore its features.',
          reenable: 'Re-enable Powertools',
          reenableFailed: 'Could not re-enable Powertools. Try again.',
          sshTitle: 'Running in SSH Remote mode',
          sshDesc: 'No local Antigravity desktop debugging interface is available on the remote SSH host. Install Powertools on your local desktop to automatically enhance SSH windows and sync remote session telemetry over OpenSSH.',
          relaunch: 'Restart to Enable',
          relaunchProxy: 'Restart with Proxy',
          proxyPendingDesc: 'Local non-TUN proxy is enabled but not active in this window yet. Click below to relaunch Antigravity with proxy applied.',
          relaunching: 'Restarting Antigravity…',
          relaunchSent: 'Relaunch triggered. Closing and reopening Antigravity, please wait…',
          relaunchTimeout: 'Relaunch timed out. Please quit Antigravity completely (including system tray) and reopen from your shortcut, or run the command below.',
          relaunchBlocked: 'Antigravity could not restart automatically. Your security software may have blocked it. Quit Antigravity completely, including from the system tray, then reopen it or run the command below.',
          relaunchFailed: 'Automatic restart failed. Please quit Antigravity completely and reopen it manually, or run the command below.',
          macAutoRelaunchTitle: 'Auto-relaunch on cold start (macOS)',
          macAutoRelaunchDesc: 'Automatically relaunches the original Antigravity app once with the debug flag on cold start (with loop protection and no duplicate app icon). Turn off to relaunch manually above.',
          copyCmd: 'Copy launch command',
          copiedCmd: 'Copied',
          copyDiag: 'Copy diagnostic',
          copiedDiag: 'Diagnostic copied',
          checkUpdate: 'Check for plugin updates',
          checkingUpdate: 'Checking for updates…',
          installUpdate: ver => ver ? ('Install v' + ver) : 'Install update',
          updating: 'Updating…',
          openDownload: 'Open download page',
          upToDate: 'Up to date',
          upToDateCompat: 'Already on the latest release (if Antigravity just updated, check again once a compatibility release is published).',
          available: ver => 'Version v' + ver + ' is available. Click below to verify and install.',
          checkFailed: 'Update check failed. Check your network and try again.',
          rateLimited: 'Too many checks. Try again later.',
          noRelease: 'No published release found.',
          progress: {
            preparing: 'Preparing update…',
            downloading: 'Downloading package…',
            verifying: 'Verifying SHA-256…',
            installing: 'Installing and restarting runtime…',
            completed: 'Update completed. Reattaching to Antigravity…',
            'rolled-back': 'Update failed to start. Previous version restored.',
            failed: 'Update failed. Try again later.'
          }
        }
      };

      const activeCopy = ${JSON.stringify(getLocalePack(initialLang)?.sidecar || null).replaceAll('<','\\u003c')};
      if (activeCopy) {
        copy[currentLang] = {...activeCopy};
        for (const key of ['compatTitle','installUpdate','available']) {
          copy[currentLang][key] = version => version ? activeCopy[key].replace('{version}', () => version) : activeCopy[key+'Empty'];
        }
      }

      function authUrl(path) {
        return path + (token ? '?token=' + encodeURIComponent(token) : '');
      }
      function authHeaders(json) {
        const headers = {};
        if (json) headers['Content-Type'] = 'application/json';
        if (token) headers['x-sidecar-token'] = token;
        return headers;
      }
      function isSafeHttps(url) {
        return typeof url === 'string' && /^https:\\/\\//i.test(url);
      }

      function syncPrimaryActions() {
        primaryActions.hidden = reenableBtn.hidden && btn.hidden && copyBtn.hidden && copyDiagBtn.hidden;
      }

      function showManualCommand() {
        if (!manualCommand) return;
        cmdBox.hidden = false;
        cmdBox.textContent = manualCommand;
        copyBtn.hidden = false;
        copyBtn.textContent = copy[currentLang].copyCmd;
        syncPrimaryActions();
      }

      function updateInProgress(phase) {
        return ['submitting', 'preparing', 'downloading', 'verifying', 'installing'].includes(phase);
      }

      function renderUpdateControls() {
        const t = copy[currentLang];
        const installingUpdate = updateInProgress(updatePhase);
        checkBtn.disabled = checkingUpdate || installingUpdate;
        checkBtn.textContent = checkingUpdate ? t.checkingUpdate : t.checkUpdate;
        if (availableUpdate && availableUpdate.status === 'available' && availableUpdate.canInstall) {
          installBtn.hidden = false;
          installBtn.disabled = installingUpdate || checkingUpdate;
          installBtn.textContent = installingUpdate ? t.updating : t.installUpdate(availableUpdate.version);
        } else {
          installBtn.hidden = true;
        }
        if (availableUpdate && availableUpdate.status === 'available' && isSafeHttps(availableUpdate.releaseUrl)) {
          downloadLink.hidden = false;
          downloadLink.href = availableUpdate.releaseUrl;
          downloadLink.textContent = t.openDownload;
        } else {
          downloadLink.hidden = true;
        }
        if (availableUpdate && availableUpdate.status === 'available' && availableUpdate.notes) {
          updateNotes.hidden = false;
          updateNotes.textContent = availableUpdate.notes;
        } else {
          updateNotes.hidden = true;
        }
      }

      function isVersionAtLeast(cur, target) {
        if (!cur || !target) return false;
        const parse = v => String(v).trim().match(/^v?(0|[1-9]\\d*)\\.(0|[1-9]\\d*)\\.(0|[1-9]\\d*)(?:-([0-9A-Za-z.-]+))?(?:\\+[0-9A-Za-z.-]+)?$/i);
        const a = parse(cur), b = parse(target);
        if (!a || !b) return cur === target;
        for (let i = 1; i <= 3; i++) {
          const left = Number(a[i]), right = Number(b[i]);
          if (left !== right) return left > right;
        }
        if (!a[4] && !b[4]) return true;
        if (!a[4]) return true;
        if (!b[4]) return false;
        const left = a[4].split('.'), right = b[4].split('.');
        for (let i = 0; i < Math.max(left.length, right.length); i++) {
          if (left[i] === undefined) return false;
          if (right[i] === undefined) return true;
          if (left[i] === right[i]) continue;
          const ln = /^\\d+$/.test(left[i]), rn = /^\\d+$/.test(right[i]);
          if (ln && rn) return Number(left[i]) > Number(right[i]);
          if (ln !== rn) return !ln;
          return left[i] > right[i];
        }
        return true;
      }

      function applyUpdateProgress(st, requestId, { fromUpdatePoll = false } = {}) {
        if (!st?.status) return;
        // Both polling endpoints can overlap each other and the install POST.
        if (requestId != null && (updatePhase === 'submitting' || requestId < lastAppliedUpdateRequest)) return;
        const active = updateInProgress(st.status);
        const t = copy[currentLang];
        const baseMsg = t.progress[st.status];
        if (st.status === 'idle') {
          lastAppliedUpdateRequest = requestId ?? ++nextUpdateRequest;
          // The restarted runtime may consume completed before either poll sees it.
          if (!updateInProgress(updatePhase) && updatePhase !== 'completed') return;
          updatePhase = 'idle';
          if (updatePollTimer) {
            clearInterval(updatePollTimer);
            updatePollTimer = null;
          }
          if (availableUpdate && (!currentVersion || !availableUpdate.version || isVersionAtLeast(currentVersion, availableUpdate.version))) {
            availableUpdate = null;
          }
          updateFeedback.textContent = '';
          updateFeedback.hidden = true;
          renderUpdateControls();
          if (fromUpdatePoll && !statusPollInFlight) void poll(true);
          return;
        }
        if (!baseMsg) return;
        if (requestId != null && !active && lastUpdateActionAt &&
            (st.at ? st.at < lastUpdateActionAt : !updateInProgress(updatePhase))) return;
        lastAppliedUpdateRequest = requestId ?? ++nextUpdateRequest;
        updateFeedback.hidden = false;
        updateFeedback.textContent = (st.error && (st.status === 'failed' || st.status === 'rolled-back'))
          ? (baseMsg + ' (' + st.error + ')')
          : baseMsg;
        updatePhase = st.status;
        if (updatePhase === 'completed') availableUpdate = null;
        if (!active && updatePollTimer) {
          clearInterval(updatePollTimer);
          updatePollTimer = null;
        }
        renderUpdateControls();
      }

      function applyCheckResult(data) {
        const t = copy[currentLang];
        availableUpdate = data;
        updateFeedback.hidden = false;
        if (data.status === 'available') updateFeedback.textContent = t.available(data.version || '');
        else if (data.status === 'current') updateFeedback.textContent = lastCompatError ? t.upToDateCompat : t.upToDate;
        else if (data.status === 'rate-limited') updateFeedback.textContent = t.rateLimited;
        else if (data.status === 'no-release') updateFeedback.textContent = t.noRelease;
        else updateFeedback.textContent = t.checkFailed;
      }

      function startUpdatePolling(immediate = false) {
        clearInterval(updatePollTimer);
        let errors = 0;
        let skippedTicks = 0;
        let inFlight = false;
        const timer = setInterval(pollProgress, updatePollInterval);
        updatePollTimer = timer;
        if (immediate) void pollProgress();

        async function pollProgress() {
          if (document.hidden || inFlight || updatePollTimer !== timer) return;
          if (skippedTicks > 0) {
            skippedTicks--;
            return;
          }
          const requestId = ++nextUpdateRequest;
          inFlight = true;
          try {
            const res = await fetch(authUrl('/api/update/status'), { headers: authHeaders(false) });
            if (!res.ok) throw new Error();
            const data = await res.json();
            if (updatePollTimer !== timer) return;
            errors = 0;
            applyUpdateProgress(data, requestId, { fromUpdatePoll: true });
          } catch {
            if (updatePollTimer !== timer) return;
            errors++;
            if (errors >= updatePollErrorLimit) {
              clearInterval(timer);
              updatePollTimer = null;
            } else {
              skippedTicks = 2 ** Math.min(errors - 1, 2) - 1;
            }
          } finally {
            inFlight = false;
          }
        }
      }

      async function checkUpdates() {
        if (checkingUpdate || updateInProgress(updatePhase)) return;
        checkingUpdate = true;
        updatePhase = 'idle';
        lastAppliedUpdateRequest = ++nextUpdateRequest;
        lastUpdateActionAt = Date.now();
        renderUpdateControls();
        const t = copy[currentLang];
        try {
          const res = await fetch(authUrl('/api/update/check'), { method: 'POST', headers: authHeaders(true), body: '{}' });
          const data = await res.json().catch(() => ({}));
          if (updatePhase !== 'idle') return;
          if (data?.code === 'RATE_LIMITED' || data?.status === 'rate-limited' || res.status === 429) {
            applyCheckResult({ ...data, status: 'rate-limited' });
            return;
          }
          if (!res.ok) throw new Error(data.error || 'failed');
          applyCheckResult(data);
        } catch {
          if (updatePhase !== 'idle') return;
          availableUpdate = null;
          updateFeedback.hidden = false;
          updateFeedback.textContent = t.checkFailed;
        } finally {
          checkingUpdate = false;
          renderUpdateControls();
        }
      }

      async function installUpdate() {
        if (updateInProgress(updatePhase) || checkingUpdate || !availableUpdate?.canInstall) return;
        lastUpdateActionAt = Date.now();
        updatePhase = 'submitting';
        const t = copy[currentLang];
        updateFeedback.hidden = false;
        updateFeedback.textContent = t.progress.preparing;
        renderUpdateControls();
        try {
          const res = await fetch(authUrl('/api/update/install'), {
            method: 'POST',
            headers: authHeaders(true),
            body: JSON.stringify({ version: availableUpdate.version })
          });
          const data = await res.json().catch(() => ({}));
          if (data?.code === 'VERSION_CHANGED' || /版本信息已变化/.test(String(data?.error || ''))) {
            updatePhase = 'idle';
            lastAppliedUpdateRequest = ++nextUpdateRequest;
            if (data.latest && typeof data.latest === 'object') {
              applyCheckResult(data.latest);
              renderUpdateControls();
            } else {
              renderUpdateControls();
              await checkUpdates();
            }
            return;
          }
          if (data?.code === 'RATE_LIMITED' || data?.status === 'rate-limited' || res.status === 429) {
            updatePhase = 'failed';
            lastAppliedUpdateRequest = ++nextUpdateRequest;
            updateFeedback.hidden = false;
            updateFeedback.textContent = t.rateLimited;
            renderUpdateControls();
            return;
          }
          if (!res.ok) throw new Error(data.error || 'failed');
          if (data.status !== 'idle' && !Object.hasOwn(t.progress, data.status)) throw new Error('failed');
          applyUpdateProgress(data);
          if (updateInProgress(updatePhase)) startUpdatePolling();
        } catch (err) {
          if (/版本信息已变化/.test(String(err?.message || ''))) {
            updatePhase = 'idle';
            lastAppliedUpdateRequest = ++nextUpdateRequest;
            renderUpdateControls();
            await checkUpdates();
            return;
          }
          updatePhase = 'failed';
          lastAppliedUpdateRequest = ++nextUpdateRequest;
          updateFeedback.hidden = false;
          if (err?.code === 'RATE_LIMITED' || /检查次数过多/.test(String(err?.message || ''))) {
            updateFeedback.textContent = t.rateLimited;
          } else {
            updateFeedback.textContent = err && err.message && err.message !== 'failed' ? err.message : t.progress.failed;
          }
          renderUpdateControls();
        }
      }

      function applyStatus(data, requestId) {
        if (data.language && !copy[data.language]) { location.reload(); return; }
        currentLang = data.language || currentLang;
        document.documentElement.lang = currentLang;
        if (typeof data.version === 'string' && data.version && data.version !== currentVersion) {
          currentVersion = data.version;
          if (stateText) stateText.textContent = 'Agy Powertools ' + currentVersion;
          if (availableUpdate && availableUpdate.version && isVersionAtLeast(currentVersion, availableUpdate.version)) {
            availableUpdate = null;
          }
        }
        if (typeof data.manualCommand === 'string') manualCommand = data.manualCommand;
        lastCompatError = typeof data.compatibilityError === 'string' ? data.compatibilityError : '';
        lastClientVersion = typeof data.clientVersion === 'string' ? data.clientVersion : '';
        const t = copy[currentLang];
        const healthy = Boolean(data.healthy);
        const enabled = data.enabled !== false;
        reenableBtn.hidden = enabled;
        reenableBtn.textContent = t.reenable;
        const isCompatFail = enabled && !healthy && Boolean(lastCompatError);
        dot.dataset.healthy = String(healthy);
        dot.dataset.state = isCompatFail ? 'incompatible' : (healthy ? 'healthy' : 'warning');

        const showMacAuto = data.platform === 'darwin' && enabled && data.mode !== 'ssh-remote';
        macAutoRow.hidden = !showMacAuto;
        if (showMacAuto) {
          macAutoTitle.textContent = t.macAutoRelaunchTitle;
          macAutoDesc.textContent = t.macAutoRelaunchDesc;
          macAutoToggle.checked = data.macAutoRelaunch !== false;
        }

        if (!enabled) {
          lastProxyMismatch = false;
          title.textContent = t.disabledTitle;
          desc.textContent = t.disabledDesc;
          compatBox.hidden = true;
          copyDiagBtn.hidden = true;
          btn.hidden = true;
          copyBtn.hidden = true;
          cmdBox.hidden = true;
          updateBox.hidden = false;
        } else if (data.mode === 'ssh-remote') {
          lastProxyMismatch = false;
          title.textContent = t.sshTitle;
          desc.textContent = t.sshDesc;
          compatBox.hidden = true;
          copyDiagBtn.hidden = true;
          btn.hidden = true;
          copyBtn.hidden = true;
          cmdBox.hidden = true;
          feedback.hidden = true;
          updateBox.hidden = true;
        } else if (healthy) {
          const proxyMismatch = Boolean(data.proxy && data.proxy.configured && data.proxy.mismatch);
          lastProxyMismatch = proxyMismatch;
          title.textContent = t.activeTitle;
          desc.textContent = proxyMismatch ? t.proxyPendingDesc : t.activeDesc;
          compatBox.hidden = true;
          copyDiagBtn.hidden = true;
          btn.hidden = !proxyMismatch;
          if (proxyMismatch && !busy) btn.textContent = t.relaunchProxy;
          if (keepRelaunchNotice && relaunchNoticeForProxy && !proxyMismatch) {
            keepRelaunchNotice = false;
            relaunchNoticeForProxy = false;
          }
          if (!keepRelaunchNotice && !busy) {
            copyBtn.hidden = true;
            cmdBox.hidden = true;
            feedback.hidden = true;
          } else if (manualCommand && !copyBtn.hidden) {
            copyBtn.textContent = t.copyCmd;
          }
          updateBox.hidden = false;
        } else if (isCompatFail) {
          lastProxyMismatch = false;
          title.textContent = t.compatTitle(lastClientVersion);
          desc.textContent = t.compatDesc;
          compatBox.hidden = false;
          compatBox.textContent = lastCompatError;
          copyDiagBtn.hidden = false;
          copyDiagBtn.textContent = t.copyDiag;
          btn.hidden = true;
          copyBtn.hidden = true;
          cmdBox.hidden = true;
          feedback.hidden = true;
          updateBox.hidden = false;
          if (!autoCheckedCompat) {
            autoCheckedCompat = true;
            void checkUpdates();
          }
        } else {
          const proxyMismatch = Boolean(data.proxy && data.proxy.configured && data.proxy.mismatch);
          lastProxyMismatch = proxyMismatch;
          title.textContent = t.upgradeTitle;
          desc.textContent = proxyMismatch ? t.proxyPendingDesc : t.upgradeDesc;
          compatBox.hidden = true;
          copyDiagBtn.hidden = true;
          btn.hidden = false;
          if (!busy) btn.textContent = proxyMismatch ? t.relaunchProxy : t.relaunch;
          if (manualCommand && !copyBtn.hidden) copyBtn.textContent = t.copyCmd;
          updateBox.hidden = false;
        }
        applyUpdateProgress(data.update, requestId);
        syncPrimaryActions();
        renderUpdateControls();
        if (data.auxTabRequest?.seq > auxLastSeq) {
          auxLastSeq = data.auxTabRequest.seq;
          if (AUX_TABS.includes(data.auxTabRequest.tab)) setAuxTab(data.auxTabRequest.tab);
        }
        const proxyMismatchNow = Boolean(data.proxy && data.proxy.configured && data.proxy.mismatch);
        const showDashboard = Boolean(enabled && healthy && data.mode !== 'ssh-remote' && !proxyMismatchNow);
        if (showDashboard !== auxActive) {
          auxActive = showDashboard;
          if (diagRoot) diagRoot.hidden = showDashboard;
          if (auxApp) auxApp.hidden = !showDashboard;
          if (showDashboard) {
            if (auxVer) auxVer.textContent = 'v' + currentVersion;
            requestAnimationFrame(() => syncAuxTabChrome());
            void loadAuxDashboard(false);
          }
        } else if (showDashboard && auxVer) {
          auxVer.textContent = 'v' + currentVersion;
        }
        if (showDashboard && auxTab === 'settings') renderAuxPanel();
      }

      let consecutivePollErrors = 0;
      let lastStatusPollResult = 0;
      async function poll(force = false) {
        if (!force && (document.hidden || consecutivePollErrors >= statusPollErrorLimit)) return;
        const requestId = ++nextUpdateRequest;
        statusPollInFlight++;
        try {
          const res = await fetch(authUrl('/api/status'), { headers: authHeaders(false) });
          if (!res.ok) throw new Error();
          const data = await res.json();
          if (requestId > lastStatusPollResult) {
            lastStatusPollResult = requestId;
            consecutivePollErrors = 0;
          }
          if (requestId < lastAppliedStatusRequest) return;
          lastAppliedStatusRequest = requestId;
          applyStatus(data, requestId);
        } catch {
          if (requestId > lastStatusPollResult) {
            lastStatusPollResult = requestId;
            consecutivePollErrors++;
          }
        } finally {
          statusPollInFlight--;
        }
      }

      function resumePolling(refresh = false) {
        const statusWasPaused = consecutivePollErrors >= statusPollErrorLimit;
        consecutivePollErrors = 0;
        lastStatusPollResult = nextUpdateRequest;
        if (updatePhase !== 'submitting' && updateInProgress(updatePhase) && (refresh || !updatePollTimer)) {
          startUpdatePolling(true);
        }
        if (refresh || statusWasPaused) void poll(true);
      }

      copyBtn.addEventListener('click', async () => {
        if (!manualCommand) return;
        try {
          await navigator.clipboard.writeText(manualCommand);
          copyBtn.textContent = copy[currentLang].copiedCmd;
          setTimeout(() => { copyBtn.textContent = copy[currentLang].copyCmd; }, 1600);
        } catch {}
      });

      copyDiagBtn.addEventListener('click', async () => {
        if (!lastCompatError) return;
        const text = 'Agy Powertools ' + currentVersion + (lastClientVersion ? ' | Antigravity ' + lastClientVersion : '') + '\\n' + lastCompatError;
        try {
          await navigator.clipboard.writeText(text);
          copyDiagBtn.textContent = copy[currentLang].copiedDiag;
          setTimeout(() => { copyDiagBtn.textContent = copy[currentLang].copyDiag; }, 1600);
        } catch {}
      });

      checkBtn.addEventListener('click', () => { resumePolling(); void checkUpdates(); });
      installBtn.addEventListener('click', () => { resumePolling(); void installUpdate(); });
      macAutoToggle.addEventListener('change', async () => {
        resumePolling();
        const next = Boolean(macAutoToggle.checked);
        macAutoToggle.disabled = true;
        try {
          const res = await fetch(authUrl('/api/settings'), { method: 'POST', headers: authHeaders(true), body: JSON.stringify({ macAutoRelaunch: next }) });
          if (!res.ok) macAutoToggle.checked = !next;
        } catch {
          macAutoToggle.checked = !next;
        } finally {
          macAutoToggle.disabled = false;
        }
      });

      reenableBtn.addEventListener('click', async () => {
        if (reenableBtn.disabled) return;
        resumePolling();
        reenableBtn.disabled = true;
        feedback.hidden = true;
        try {
          const res = await fetch(authUrl('/api/settings'), { method: 'POST', headers: authHeaders(true), body: JSON.stringify({ enabled: true }) });
          if (!res.ok) throw new Error();
          lastAppliedStatusRequest = nextUpdateRequest + 1;
          consecutivePollErrors = 0;
          await poll(true);
        } catch {
          feedback.textContent = copy[currentLang].reenableFailed;
          feedback.hidden = false;
        } finally {
          reenableBtn.disabled = false;
        }
      });

      btn.addEventListener('click', async () => {
        if (busy) return;
        resumePolling();
        busy = true;
        keepRelaunchNotice = false;
        relaunchNoticeForProxy = lastProxyMismatch;
        const t = copy[currentLang];
        btn.disabled = true;
        btn.textContent = t.relaunching;
        feedback.hidden = false;
        feedback.textContent = t.relaunchSent;
        clearTimeout(relaunchTimer);
        relaunchTimer = setTimeout(() => {
          busy = false;
          keepRelaunchNotice = true;
          btn.disabled = false;
          btn.textContent = lastProxyMismatch ? copy[currentLang].relaunchProxy : copy[currentLang].relaunch;
          feedback.hidden = false;
          feedback.textContent = copy[currentLang].relaunchTimeout;
          showManualCommand();
        }, 15000);
        try {
          const res = await fetch(authUrl('/api/relaunch'), { method: 'POST', headers: authHeaders(true), body: '{}' });
          const data = await res.json().catch(() => ({}));
          if (data && typeof data.manualCommand === 'string' && data.manualCommand) manualCommand = data.manualCommand;
          if (!res.ok) throw new Error(data.error || 'failed');
          if (data?.manualRestartRequired || data?.scheduled === false) {
            clearTimeout(relaunchTimer);
            busy = false;
            keepRelaunchNotice = true;
            btn.disabled = false;
            const c = copy[currentLang];
            btn.textContent = lastProxyMismatch ? c.relaunchProxy : c.relaunch;
            feedback.hidden = false;
            feedback.textContent = data.reason === 'relaunch-blocked'
              ? c.relaunchBlocked
              : (data.error && data.error !== 'failed' ? c.relaunchFailed + ' (' + data.error + ')' : c.relaunchFailed);
            showManualCommand();
          }
        } catch (err) {
          clearTimeout(relaunchTimer);
          busy = false;
          keepRelaunchNotice = true;
          btn.disabled = false;
          const c = copy[currentLang];
          btn.textContent = lastProxyMismatch ? c.relaunchProxy : c.relaunch;
          feedback.hidden = false;
          feedback.textContent = err && err.message && err.message !== 'failed' ? c.relaunchFailed + ' (' + err.message + ')' : c.relaunchFailed;
          showManualCommand();
        }
      });

      applyStatus({ healthy: false, enabled: true, language: currentLang });
      function refreshVisiblePolling() {
        if (!document.hidden) resumePolling(true);
      }
      document.addEventListener('visibilitychange', refreshVisiblePolling);
      window.addEventListener('focus', refreshVisiblePolling);
      void poll(true);
      setInterval(() => poll(), statusPollInterval);
    })();
  </script>
</body>
</html>`;
}

export function startSidecarWebUi({
  port = Number(process.env.ANTIGRAVITY_SIDECAR_WEB_PORT || 0),
  token = process.env.ANTIGRAVITY_SIDECAR_UI_TOKEN || '',
  version = '',
  getStatus,
  onRelaunch,
  onSetSettings,
  onCheckUpdate,
  onInstallUpdate,
  onUpdateStatus,
  getDashboard,
  getAgents,
  onFocusAgent,
  onApplySettings,
  onOpenFullPage,
  getAuxTabRequest,
  getAllowedWorkspaceRoots = () => [],
  isOfficePreviewEnabled = () => false,
  handleLocalHtmlPreviewRequest,
  openFile,
  env = process.env
} = {}) {
  if (!Number.isInteger(port) || port < 1 || port > 65535) {
    return Promise.resolve(async () => {});
  }
  const preloadJs = findPreloadJs(env);
  const cleanToken = typeof token === 'string' ? token.trim() : '';
  const authorized = (req, url) => {
    if (url.pathname === '/preload.js') return true;
    if (!cleanToken) return false;
    const rawHeader = req.headers['x-sidecar-token'];
    const provided = String((Array.isArray(rawHeader) ? rawHeader[0] : rawHeader) || url.searchParams.get('token') || '');
    const providedBuf = Buffer.from(provided, 'utf8');
    const expectedBuf = Buffer.from(cleanToken, 'utf8');
    if (providedBuf.length !== expectedBuf.length) return false;
    return timingSafeEqual(providedBuf, expectedBuf);
  };
  const handleOfficePreviewRequest = createOfficePreviewRequestHandler({
    authorize: authorized,
    getAllowedWorkspaceRoots,
    isOfficePreviewEnabled,
    getLanguage: async () => ((await getStatus?.())?.language || 'zh-CN'),
    version,
    openFile
  });

  const server = createServer(async (req, res) => {
    if (handleLocalHtmlPreviewRequest?.(req, res)) return;
    const url = new URL(req.url || '/', `http://127.0.0.1:${port}`);
    if (await handleOfficePreviewRequest(req, res, url)) return;
    if (req.method !== 'GET' && !authorized(req, url)) {
      res.writeHead(401, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ error: 'unauthorized' }));
      return;
    }
    if (req.method === 'GET' && url.pathname === '/preload.js') {
      res.writeHead(200, { 'Content-Type': 'application/javascript; charset=utf-8' });
      res.end(preloadJs);
      return;
    }
    if (req.method === 'GET' && url.pathname === '/') {
      const current = (await getStatus?.()) || {};
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      res.end(renderAuxPaneHtml({ version, language: current.language || 'zh-CN' }));
      return;
    }
    if (req.method === 'GET' && url.pathname === '/api/status') {
      if (!authorized(req, url)) {
        res.writeHead(401, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: 'unauthorized' }));
        return;
      }
      const current = (await getStatus?.()) || { healthy: false, enabled: true, language: 'zh-CN' };
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ version, ...current }));
      return;
    }
    if (req.method === 'GET' && url.pathname === '/api/update/status') {
      if (!authorized(req, url)) {
        res.writeHead(401, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: 'unauthorized' }));
        return;
      }
      try {
        const status = (await onUpdateStatus?.()) || { status: 'idle' };
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify(status));
      } catch (error) {
        res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: error.message }));
      }
      return;
    }
    if (req.method === 'POST' && url.pathname === '/api/update/check') {
      try {
        const result = (await onCheckUpdate?.()) || { status: 'error' };
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify(result));
      } catch (error) {
        if (error?.code === 'RATE_LIMITED') {
          res.writeHead(429, { 'Content-Type': 'application/json; charset=utf-8' });
          res.end(JSON.stringify({ ok: false, status: 'rate-limited', code: 'RATE_LIMITED', error: error.message }));
          return;
        }
        res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: error.message }));
      }
      return;
    }
    if (req.method === 'POST' && url.pathname === '/api/update/install') {
      try {
        const body = await readJsonBody(req);
        const result = await onInstallUpdate?.({ version: body?.version });
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify(result || { status: 'preparing' }));
      } catch (error) {
        if (error?.code === 'VERSION_CHANGED' && error.latestRelease) {
          res.writeHead(409, { 'Content-Type': 'application/json; charset=utf-8' });
          res.end(JSON.stringify({ ok: false, status: 'failed', code: 'VERSION_CHANGED', latest: error.latestRelease, error: error.message }));
          return;
        }
        if (error?.code === 'RATE_LIMITED') {
          res.writeHead(429, { 'Content-Type': 'application/json; charset=utf-8' });
          res.end(JSON.stringify({ ok: false, status: 'rate-limited', code: 'RATE_LIMITED', error: error.message }));
          return;
        }
        res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: error.message }));
      }
      return;
    }
    if (req.method === 'GET' && url.pathname === '/api/dashboard') {
      if (!authorized(req, url)) {
        res.writeHead(401, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: 'unauthorized' }));
        return;
      }
      try {
        const force = url.searchParams.get('force') === '1';
        const data = (await getDashboard?.({ force })) || { requests: [], errors: [], totals: {} };
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify(data));
      } catch (error) {
        res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: error.message }));
      }
      return;
    }
    if (req.method === 'GET' && url.pathname === '/api/agents') {
      if (!authorized(req, url)) {
        res.writeHead(401, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: 'unauthorized' }));
        return;
      }
      try {
        const data = (await getAgents?.()) || { agents: { running: [], current: null, subagents: [], externalWorkers: [] }, updatedAt: Date.now() };
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify(data));
      } catch (error) {
        res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: error.message }));
      }
      return;
    }
    if (req.method === 'POST' && url.pathname === '/api/focus-agent') {
      try {
        const body = await readJsonBody(req);
        const result = (await onFocusAgent?.(body?.id || '')) || { ok: false };
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify(result));
      } catch (error) {
        res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: error.message }));
      }
      return;
    }
    if (req.method === 'POST' && url.pathname === '/api/open-full') {
      try {
        const body = await readJsonBody(req);
        const result = (await onOpenFullPage?.(body?.tab || '')) || { ok: true };
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify(result));
      } catch (error) {
        res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: error.message }));
      }
      return;
    }
    if (req.method === 'POST' && url.pathname === '/api/settings') {
      try {
        const body = await readJsonBody(req);
        const entries = body && typeof body === 'object' && !Array.isArray(body) ? Object.entries(body) : [];
        if (!entries.length) {
          res.writeHead(400, { 'Content-Type': 'application/json; charset=utf-8' });
          res.end(JSON.stringify({ error: 'invalid settings patch' }));
          return;
        }
        if (typeof onApplySettings === 'function') {
          try {
            const saved = await onApplySettings(body);
            const applied = Object.fromEntries(entries.map(([key, value]) => [key, saved?.[key] ?? value]));
            res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
            res.end(JSON.stringify({ ok: true, ...applied, settings: saved }));
          } catch (err) {
            res.writeHead(400, { 'Content-Type': 'application/json; charset=utf-8' });
            res.end(JSON.stringify({ error: err?.message || 'invalid settings patch' }));
          }
          return;
        }
        if (entries.some(([key, value]) =>
          (key !== 'enabled' && key !== 'macAutoRelaunch') || typeof value !== 'boolean')) {
          res.writeHead(400, { 'Content-Type': 'application/json; charset=utf-8' });
          res.end(JSON.stringify({ error: 'invalid settings patch' }));
          return;
        }
        const saved = await onSetSettings?.(body);
        const applied = Object.fromEntries(entries.map(([key, value]) => [key, saved?.[key] ?? value]));
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ ok: true, ...applied }));
      } catch (error) {
        res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: error.message }));
      }
      return;
    }
    if (req.method === 'POST' && url.pathname === '/api/relaunch') {
      try {
        const result = await onRelaunch?.();
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ ok: true, ...result }));
      } catch (error) {
        res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ error: error.message }));
      }
      return;
    }
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Not found');
  });

  return new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(port, '127.0.0.1', () => {
      const close = () => new Promise(done => server.close(() => done()));
      close.origin = `http://127.0.0.1:${server.address().port}`;
      resolve(close);
    });
  });
}
