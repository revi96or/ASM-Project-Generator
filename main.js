/**
 * Описание: Главный файл Electron для запуска окна ASM Project Generator.
 * Версия: 3.8.1
 * Автор: Новожилов Артем
 * Изменения 3.8.0:
 * - Живой поиск по имени файла в окне "История файлов" (SQL LIKE по file_name).
 * - Проверка листа DataPredExit против новой вкладки "Warning" словаря Dict.xlsx
 *   (COMMENT+FOOTPRINT) после всех алгоритмов сопоставления - информационное
 *   предупреждающее окно со списком designator-ов и Notes, импорт не прерывает.
 * - Исправлена ложная проверка SETxx/VARIATION: реперы (DESIGNATOR начинается
 *   на REF) по стандарту имеют пустые SET/VARIATION на Лист1 и всегда
 *   корректируются ниже по цепочке - теперь они исключены из проверки.
 * Изменения 3.8.1:
 * - Добавлена парольная защита запуска (см. licenseGate.js, license-tools/).
 *   Пароль спрашивается при каждом старте программы; файл license.dat хранит
 *   только хэш пароля и подписанный срок действия, сама программа не умеет
 *   создавать/сбрасывать пароль - это делает отдельный скрипт-генератор.
 */

const { app, BrowserWindow, dialog, ipcMain, shell } = require('electron');
const { autoUpdater } = require('electron-updater');
const fs = require('fs/promises');
const { constants: fsConstants } = require('fs');
const { DatabaseSync } = require('node:sqlite');
const path = require('path');
const packageJson = require('./package.json');
const pnpPipeline = require('./pnp_pipeline_v300');
// В собранной программе подключаем обфусцированную копию проверки лицензии
// (см. scripts/build-license-dist.js), в режиме разработки - обычный файл.
const licenseGate = require(app.isPackaged ? './licenseGate.obfuscated.js' : './licenseGate.js');

// Включена ли парольная защита запуска в этой сборке. Управляется файлом
// license-gate-config.json (по умолчанию enabled:true). Нужен для того,
// чтобы по запросу собрать разовый инсталлятор без пароля, не заводя для
// этого отдельную ветку - см. npm run dist:installer:nopass и
// scripts/build-installer-nopass.js. Если файл конфигурации вдруг не
// читается, защита считается включенной (безопасный дефолт).
let licenseGateEnabled = true;
try {
  const licenseGateConfig = require('./license-gate-config.json');
  licenseGateEnabled = !licenseGateConfig || licenseGateConfig.enabled !== false;
} catch (_error) {
  licenseGateEnabled = true;
}

const REQUIRED_TEMPLATE_FILES = ['template.PR1', 'template.ISD', 'template.pxf', 'pr1_known_map.json'];
const TEMPLATE_ASSETS_DIR = 'templates';
const SNAPSHOT_SUFFIX = '_project_snapshot.json';
const PNP_LAYER_MARKER_PATTERN = /_(T|B|R)_/i;
const APP_META = {
  version: packageJson.version,
  versionDate: packageJson.versionDate || '2026-09-13'
};
const PNP_DEFAULT_STATE_FILE_NAME = 'pnp_state_v300.js';
const PNP_DEFAULT_EXPORT_FOLDER_NAME = 'pnp_exports_v300';
const PNP_ERRORS_LOG_FILE_NAME = 'Errors.log';
const DEFAULT_PATHS = {
  local: 'c:\\SMT_Project_Generator\\Printer_ASM\\',
  aoiLocal: 'c:\\SMT_Project_Generator\\AOI\\',
  printer: 'd:\\Product\\',
  aoi: '\\\\server\\common\\Любимова\\',
  placer: 'd:\\SaveTXT\\'
};
const USER_SETTINGS_FILE = 'asm-user-settings.json';
const LICENSE_FILE_NAME = 'license.dat';
const USER_SNAPSHOT_DIR = 'snapshots';
const GENERATED_FILES_HISTORY_DB_FILE = 'generated-files-history.sqlite';
const HISTORY_SECTION_KEYS = ['P&P', 'ASM', 'АОИ'];
const TEMPLATE_GENERATION_FILES = [
  { templateName: 'template.PR1', outputExtension: '.PR1' },
  { templateName: 'template.ISD', outputExtension: '.ISD' },
  { templateName: 'template.pxf', outputExtension: '.pxf' }
];
const PRINT_DIRECTION_PAIR_SPECS = [
  { pairName: 'pair1', aId: 0x00DF, bId: 0x0310, validate: (value) => value >= 0 && value <= 1000 },
  { pairName: 'pair2', aId: 0x023B, bId: 0x001B, validate: (value) => value >= 0 && value <= 1000 },
  { pairName: 'pair3', aId: 0x0314, bId: 0x00E3, validate: (value) => value >= 0 && value <= 1000 }
];
const PR1_COMMENT_RECORD_PATTERN = Buffer.from([0x10, 0x27, 0x20, 0x00]);
const PR1_COMMENT_MAX_LENGTH = 32;
const TEMPLATE_NUMERIC_FIELD_SPECS = [
  { uiKey: 'boardXInput', id: 0x000B, validate: (value) => value > 0 && value < 2000 },
  { uiKey: 'boardYInput', id: 0x000A, validate: (value) => value > 0 && value < 2000 },
  { uiKey: 'boardThicknessInput', id: 0x000C, validate: (value) => value > 0.05 && value < 20 },
  { uiKey: 'frontPressure', id: 0x0010, validate: (value) => value >= 0 && value <= 50 },
  { uiKey: 'rearPressure', id: 0x0011, validate: (value) => value >= 0 && value <= 50 },
  { uiKey: 'squeegeePasses', id: 0x0015, validate: (value) => value >= 1 && value <= 10 },
  { uiKey: 'frontSqueegeeSpeed', id: 0x01C8, validate: (value) => value >= 0 && value <= 500 },
  { uiKey: 'rearSqueegeeSpeed', id: 0x01C7, validate: (value) => value >= 0 && value <= 500 },
  { uiKey: 'separationRate', id: 0x0013, validate: (value) => value >= 0 && value <= 500 },
  { uiKey: 'separationDistance', id: 0x2715, validate: (value) => value >= 0 && value <= 100 },
  { uiKey: 'pasteStirrings', id: 0x0023, validate: (value) => value >= 0 && value <= 100 },
  { uiKey: 'cleaningFrequency', id: 0x0028, validate: (value) => value >= 1 && value <= 10000 },
  { uiKey: 'mixingPressure', id: 0x766C, validate: (value) => value >= 0 && value <= 50 },
  { uiKey: 'mixingSpeed', id: 0x766D, validate: (value) => value >= 0 && value <= 200 },
  { uiKey: 'ref1x', id: 0x0033, validate: (value) => value > -10000 && value < 10000 },
  { uiKey: 'ref1y', id: 0x0034, validate: (value) => value > -10000 && value < 10000 },
  { uiKey: 'ref2x', id: 0x0035, validate: (value) => value > -10000 && value < 10000 },
  { uiKey: 'ref2y', id: 0x0036, validate: (value) => value > -10000 && value < 10000 },
  { uiKey: 'ref3x', id: 0x0037, validate: (value) => value > -10000 && value < 10000 },
  { uiKey: 'ref3y', id: 0x0038, validate: (value) => value > -10000 && value < 10000 },
  { uiKey: 'centerBoardX0', id: 0x0046, validate: (value) => value > -10000 && value < 10000 },
  { uiKey: 'stopBoardY', id: 0x0047, validate: (value) => value > -10000 && value < 10000 },
  { uiKey: 'centerBoardMinus', id: 0x0020, validate: (value) => value > -10000 && value < 10000 },
  { uiKey: 'centerBoard3', id: 0x0021, validate: (value) => value > -10000 && value < 10000 },
  { uiKey: 'centerBoardCommon', id: 0x193E, validate: (value) => value > -10000 && value < 10000 }
];
const TEMPLATE_TOGGLE_FIELD_SPECS = [
  {
    key: 'refCount',
    id: 0x0032,
    validate: (value) => value === 0 || value === 1,
    mapValue: (value) => (value === 1 ? 3 : 2),
    toTemplateValue: (value) => (Number(value) === 3 ? 1 : 0)
  },
  {
    key: 'boardStopMode',
    id: 0x7613,
    validate: (value) => value === 0 || value === 1,
    mapValue: (value) => value,
    toTemplateValue: (value) => Number(value)
  },
  {
    key: 'boardSide',
    id: 0x765D,
    validate: (value) => value === 0 || value === 1,
    mapValue: (value) => value,
    toTemplateValue: (value) => Number(value)
  }
];
const DEFAULT_USER_SETTINGS = {
  paths: { ...DEFAULT_PATHS },
  pnpPaths: {
    localPath: '',
    dictXlsxPath: '',
    dictPath: '',
    importCsvPath: '',
    exportXlsxFolder: '',
    exportFolder: '',
    statePath: ''
  },
  showTooltips: true,
  autoUpdate: false,
  theme: 'dark'
};

let mainWindow = null;
let pnpStatsWindow = null;
let generatedFilesHistoryWindow = null;
// Пока true, закрытие всех окон (включая окно ввода пароля) не завершает
// приложение - см. комментарий у app.on('window-all-closed', ...) ниже.
let suppressWindowAllClosedQuit = true;
let userSettings = {
  ...DEFAULT_USER_SETTINGS,
  paths: { ...DEFAULT_PATHS },
  pnpPaths: { ...DEFAULT_USER_SETTINGS.pnpPaths }
};
let operationCancelRequested = false;
let generatedFilesHistoryDb = null;

function requestOperationCancel() {
  operationCancelRequested = true;
  return { cancelRequested: true };
}

function clearOperationCancel() {
  operationCancelRequested = false;
}

function normalizePnpErrorText(value) {
  const text = String(value === null || value === undefined ? '' : value).trim();

  if (!text) {
    return '';
  }

  return text
    .replace(/,\s*open\s+'[^']+'/ig, '')
    .replace(/\s*->\s*[^|]+$/g, '')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

function normalizePnpDictPathValue(value) {
  return String(value === null || value === undefined ? '' : value).trim();
}

function resolveAppPath(targetPath) {
  const normalizedPath = String(targetPath || '').trim();

  if (!normalizedPath) {
    return '';
  }

  // Для относительных путей опираемся на корень приложения, чтобы одинаково работало в dev и в сборке.
  return path.isAbsolute(normalizedPath)
    ? normalizedPath
    : path.resolve(app.getAppPath(), normalizedPath);
}

function normalizePnpImportCsvPathValue(value) {
  const text = String(value === null || value === undefined ? '' : value).trim();

  if (!text) {
    return '';
  }

  // Для P&P сохраняем именно папку-источник импорта, а не последний выбранный CSV-файл.
  if (path.extname(text).toLowerCase() === '.csv') {
    return path.dirname(text);
  }

  return text;
}

async function openFileInDefaultApp(filePath) {
  const resolvedPath = resolveAppPath(filePath);

  if (!resolvedPath) {
    throw new Error('Путь к файлу не задан.');
  }

  await fs.access(resolvedPath);

  const result = await shell.openPath(resolvedPath);

  if (result) {
    throw new Error(result);
  }

  return { path: resolvedPath, opened: true };
}

function buildPnpStatsWindowHtml(payload) {
  const themeMode = String(payload && payload.theme === 'light' ? 'light' : 'dark');
  const titleHtml = String(payload && payload.titleHtml ? payload.titleHtml : '<span style="color:var(--stats-title-main);">Итоги</span> <span style="color:var(--accent);">обработки компонентов</span>');
  const headerRightHtml = String(payload && payload.headerRightHtml ? payload.headerRightHtml : '');
  const bodyHtml = String(payload && payload.bodyHtml ? payload.bodyHtml : '');

  return `<!DOCTYPE html>
<html lang="ru"${themeMode === 'light' ? ' class="light"' : ''}>
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Итоги обработки компонентов</title>
<style>
  :root{
    --bg:#0A0E18;
    --panel:#121A2C;
    --text:#F2F5FA;
    --muted:#9AA6BD;
    --accent:#38bdf8;
    --success:#86efac;
    --danger:#fca5a5;
    --stats-title-main:#f8fafc;
    --stats-panel-border:rgba(56,189,248,.18);
    --stats-surface-a:rgba(255,255,255,.04);
    --stats-surface-b:rgba(255,255,255,.01);
    --stats-border-soft:rgba(255,255,255,.08);
    --stats-card-text:#ffffff;
    --stats-note-text:rgba(255,255,255,.92);
  }


  html.light{
    --bg:#E5DCCB;
    --panel:#F2EADF;
    --text:#17120D;
    --muted:#554A3F;
    --accent:#0EA5C4;
    --success:#1E9B53;
    --danger:#C84945;
    --stats-title-main:#17120D;
    --stats-panel-border:rgba(14,165,196,.18);
    --stats-surface-a:rgba(15,23,42,.045);
    --stats-surface-b:rgba(15,23,42,.015);
    --stats-border-soft:rgba(15,23,42,.10);
    --stats-card-text:#17120D;
    --stats-note-text:#334155;
  }
  html,body{height:100%;margin:0;background:var(--bg);color:var(--text);font-family:Inter,Segoe UI,Arial,sans-serif;}
  body{overflow:auto;}
  .stats-shell{min-height:100%;box-sizing:border-box;padding:18px;}
  .stats-header{display:flex;align-items:center;justify-content:space-between;gap:16px;margin:0 auto 16px;padding:18px 18px 10px;box-sizing:border-box;border-radius:18px;background:linear-gradient(180deg, var(--panel), color-mix(in srgb, var(--panel) 88%, black));border:1px solid var(--stats-panel-border);box-shadow:0 18px 40px rgba(0,0,0,.35);width:932px;max-width:100%;}
  /* Держим пробел между частями заголовка даже при flex-раскладке. */
  .stats-title{display:flex;align-items:center;gap:10px;font-size:30px;font-weight:900;line-height:1;margin:0;transform:translateY(-2px);white-space:nowrap;}
  .stats-meta{font-size:13px;font-weight:800;color:var(--text);white-space:nowrap;text-align:right;padding-top:0;}
  .stats-body{padding:0;}
  /* Кнопку выравниваем вправо, чтобы она читалась как завершение диалога. */
  .stats-actions{display:flex;justify-content:flex-end;margin-top:14px;}
  .stats-ok-btn{
    min-width:120px;
    padding:11px 22px;
    border:0;
    border-radius:12px;
    background:rgb(51, 204, 204);
    color:#04141c;
    font-size:16px;
    font-weight:900;
    cursor:pointer;
    box-shadow:0 10px 24px rgba(51,204,204,.24);
  }
</style>
</head>
<body>
  <div class="stats-shell">
    <div class="stats-header">
      <div class="stats-title">${titleHtml}</div>
      <div class="stats-meta">${headerRightHtml}</div>
    </div>
    <div class="stats-body">${bodyHtml}</div>
    <div class="stats-actions">
      <!-- Кнопка закрывает окно статистики без влияния на основной поток P&P. -->
      <button type="button" class="stats-ok-btn" onclick="window.close()">Ок</button>
    </div>
  </div>
</body>
</html>`;
}

function buildGeneratedFilesHistoryWindowHtml(payload) {
  const initialSortBy = normalizeHistorySortBy(payload && payload.sortBy);
  const initialSortDirection = normalizeHistorySortDirection(payload && payload.sortDirection).toLowerCase();
  const initialLimit = Math.max(1, Math.min(500, Number(payload && payload.limit) || 200));
  const initialTheme = String(payload && payload.theme === 'light' ? 'light' : 'dark');

  return `<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>История файлов</title>
<style>
  :root{
    --bg:#0A0E18;
    --panel:#121A2C;
    --surface:#161F34;
    --text:#F2F5FA;
    --muted:#9AA6BD;
    --accent:#38bdf8;
    --border:rgba(148,178,220,.16);
  }
  html,body{height:100%;margin:0;background:var(--bg);color:var(--text);font-family:Inter,Segoe UI,Arial,sans-serif;overflow:hidden;}
  body.light{
    --bg:#E5DCCB;
    --panel:#F5EFE2;
    --surface:#FBF7EE;
    --text:#1A1A1A;
    --muted:#5D5D5D;
    --accent:#0EA5E9;
    --border:rgba(90,90,90,.18);
  }
  body{display:flex;flex-direction:column;}
  .history-shell{flex:1;display:flex;flex-direction:column;min-height:0;padding:16px;box-sizing:border-box;}
  .history-window{
    flex:1;
    min-height:0;
    display:flex;
    flex-direction:column;
    border:1px solid var(--border);
    border-radius:18px;
    overflow:hidden;
    background:var(--panel);
    box-shadow:0 18px 40px rgba(0,0,0,.35);
  }
  .history-header{
    display:flex;
    align-items:center;
    justify-content:space-between;
    gap:16px;
    padding:14px 16px;
    border-bottom:1px solid var(--border);
    background:linear-gradient(180deg, var(--panel), color-mix(in srgb, var(--panel) 88%, black));
    cursor:move;
    -webkit-app-region:drag;
  }
  .history-header *{ -webkit-app-region:no-drag; }
  .history-title{ font-size:22px; font-weight:900; white-space:nowrap; }
  .history-meta{ color:var(--muted); font-size:13px; white-space:nowrap; }
  .history-toolbar{ display:flex; flex-wrap:wrap; gap:8px; padding:14px 16px 10px; }
  .history-footer{
    display:flex;
    justify-content:flex-end;
    padding:0 16px 16px;
    margin-top:auto;
  }
  .history-modal-backdrop{
    position:fixed;
    inset:0;
    z-index:20;
    display:flex;
    align-items:center;
    justify-content:center;
    padding:18px;
    background:rgba(7,10,18,.62);
    backdrop-filter:blur(6px);
  }
  .history-modal-backdrop[hidden]{ display:none; }
  .history-modal{
    width:min(620px, 100%);
    border:1px solid var(--border);
    border-radius:18px;
    background:var(--panel);
    box-shadow:0 20px 60px rgba(0,0,0,.4);
    overflow:hidden;
  }
  .history-modal-head{
    display:flex;
    align-items:flex-start;
    gap:14px;
    padding:18px 20px 12px;
    border-bottom:1px solid var(--border);
    background:linear-gradient(180deg, var(--panel), color-mix(in srgb, var(--panel) 88%, black));
  }
  .history-modal-icon{
    width:34px;
    height:34px;
    flex:0 0 34px;
    border-radius:50%;
    display:grid;
    place-items:center;
    background:color-mix(in srgb, #f59e0b 20%, var(--surface));
    color:#f59e0b;
    font-size:18px;
    font-weight:900;
  }
  .history-modal-title{
    font-size:20px;
    font-weight:900;
    line-height:1.15;
    margin:1px 0 0;
  }
  .history-modal-body{
    padding:16px 20px 18px;
    color:var(--text);
    line-height:1.5;
  }
  .history-modal-text{
    font-size:15px;
    margin:0;
  }
  .history-modal-subtext{
    margin:10px 0 0;
    color:var(--muted);
    font-size:13px;
  }
  .history-modal-actions{
    display:flex;
    flex-wrap:wrap;
    gap:10px;
    justify-content:flex-end;
    padding:0 20px 20px;
  }
  .history-modal-actions .btn{
    min-width:0;
    padding:9px 14px;
  }
  .btn{ border:1px solid var(--border); border-radius:12px; padding:8px 12px; font-size:13px; font-weight:800; color:var(--text); background:var(--surface); cursor:pointer; }
  .btn.primary{background:color-mix(in srgb, var(--accent) 22%, var(--surface));}
  .btn.danger{background:rgba(224,85,79,.18);}
  .btn.warning{background:rgba(245,158,11,.16);}
  .btn.active{box-shadow:inset 0 0 0 1px color-mix(in srgb, var(--accent) 60%, transparent);}
  .btn.filter.active{background:color-mix(in srgb, var(--accent) 24%, var(--surface));}
  .history-note{ padding:0 16px 12px; color:var(--muted); font-size:13px; }
  .history-table-wrap{ flex:1; min-height:0; margin:0 16px 16px; border:1px solid var(--border); border-radius:14px; overflow:auto; background:var(--surface); }
  .history-table{ width:100%; border-collapse:collapse; font-size:13px; }
  .history-table th,
  .history-table td{ padding:8px 10px; border-bottom:1px solid var(--border); vertical-align:top; text-align:left; }
  .history-table th{ position:sticky; top:0; z-index:1; background:var(--panel); color:var(--muted); font-size:12px; text-transform:uppercase; letter-spacing:.08em; }
  .history-table td:nth-child(1),
  .history-table td:nth-child(3),
  .history-table td:nth-child(4){ white-space:nowrap; }
  .history-table td:nth-child(2),
  .history-table td:nth-child(5){ word-break:break-word; }
  .open-btn{ min-width:88px; padding:7px 12px; }
  .empty{ padding:18px; color:var(--muted); }
  .history-search-input{
    min-width:220px;
    padding:8px 12px;
    border:1px solid var(--border);
    border-radius:12px;
    background:var(--surface);
    color:var(--text);
    font-size:13px;
    font-weight:600;
  }
  .history-search-input::placeholder{ color:var(--muted); font-weight:400; }
</style>
</head>
<body class="${initialTheme}">
  <div class="history-shell">
    <div class="history-window">
      <div class="history-header">
        <div class="history-title">История файлов</div>
        <div class="history-meta" id="historyMeta">Загрузка...</div>
      </div>
      <div class="history-toolbar">
        <input type="text" id="historySearchInput" class="history-search-input" placeholder="Поиск по имени файла..." autocomplete="off" />
        <button type="button" class="btn" id="sortDateBtn">По дате</button>
        <button type="button" class="btn" id="sortNameBtn">По имени</button>
        <button type="button" class="btn" id="directionBtn">Порядок</button>
        <button type="button" class="btn filter active" data-section="P&P" id="sectionPnpBtn">P&P</button>
        <button type="button" class="btn filter active" data-section="ASM" id="sectionAsmBtn">ASM</button>
        <button type="button" class="btn filter active" data-section="АОИ" id="sectionAoiBtn">АОИ</button>
        <button type="button" class="btn primary" id="refreshBtn">Обновить</button>
        <button type="button" class="btn primary" id="saveBtn">Сохранить историю</button>
        <button type="button" class="btn" id="openHistoryBtn">Открыть историю</button>
        <button type="button" class="btn danger" id="clearBtn">Очистить историю</button>
      </div>
      <div class="history-note" id="historyNote"></div>
      <div class="history-table-wrap">
        <table class="history-table">
          <thead>
            <tr>
              <th>Дата и время</th>
              <th>Файл</th>
              <th>Раздел</th>
              <th>Тип</th>
              <th>Путь</th>
              <th>Действие</th>
            </tr>
          </thead>
          <tbody id="historyBody"></tbody>
        </table>
      </div>
      <div class="history-footer">
        <!-- Кнопка закрывает отдельное окно истории без влияния на основное окно программы. -->
        <button type="button" class="btn primary" id="closeBtn">Закрыть</button>
      </div>
    </div>
    <div class="history-modal-backdrop" id="clearModal" hidden>
      <div class="history-modal" role="dialog" aria-modal="true" aria-labelledby="clearModalTitle">
        <div class="history-modal-head">
          <div class="history-modal-icon">!</div>
          <div>
            <div class="history-modal-title" id="clearModalTitle">Очистить историю</div>
            <div class="history-modal-subtext">Перед удалением можно сохранить текущую историю в CSV-файл.</div>
          </div>
        </div>
        <div class="history-modal-body">
          <p class="history-modal-text">Полностью очистить историю созданных файлов?</p>
          <p class="history-modal-subtext">Если нажать «Сохранить и очистить», история сначала будет выгружена в файл, а потом удалена из окна.</p>
        </div>
        <div class="history-modal-actions">
          <button type="button" class="btn warning" id="modalSaveClearBtn">Сохранить и очистить</button>
          <button type="button" class="btn danger" id="modalClearBtn">Очистить без сохранения</button>
          <button type="button" class="btn" id="modalCancelBtn">Отмена</button>
        </div>
      </div>
    </div>
  </div>
<script>
(() => {
  const state = {
    sortBy: ${JSON.stringify(initialSortBy)},
    sortDirection: ${JSON.stringify(initialSortDirection)},
    limit: ${initialLimit},
    theme: ${JSON.stringify(initialTheme)},
    sections: {
      'P&P': true,
      'ASM': true,
      'АОИ': true
    },
    searchText: '',
    totalCount: 0,
    items: []
  };
  const api = window.asmApi || {};

  function esc(value){
    return String(value === null || value === undefined ? '' : value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function formatDate(value){
    const date = new Date(value);
    return Number.isNaN(date.getTime()) ? String(value || '') : date.toLocaleString('ru-RU');
  }

  function getSelectedSections(){
    return Object.keys(state.sections).filter((section) => Boolean(state.sections[section]));
  }

  function updateButtons(){
    document.getElementById('sortDateBtn').className = state.sortBy === 'createdAt' ? 'btn primary active' : 'btn';
    document.getElementById('sortNameBtn').className = state.sortBy === 'fileName' ? 'btn primary active' : 'btn';
    document.getElementById('directionBtn').textContent = state.sortDirection === 'asc' ? 'Сначала старые' : 'Сначала новые';
    document.getElementById('sectionPnpBtn').className = state.sections['P&P'] ? 'btn filter active' : 'btn filter';
    document.getElementById('sectionAsmBtn').className = state.sections['ASM'] ? 'btn filter active' : 'btn filter';
    document.getElementById('sectionAoiBtn').className = state.sections['АОИ'] ? 'btn filter active' : 'btn filter';
    document.getElementById('historyMeta').textContent = 'Записей: ' + state.totalCount;
    const activeSections = getSelectedSections();
    const searchNote = state.searchText ? ' · Поиск: "' + state.searchText + '"' : '';
    document.getElementById('historyNote').textContent = 'Сортировка: ' + (state.sortBy === 'fileName' ? 'имя файла' : 'дата') + ', ' + (state.sortDirection === 'asc' ? 'по возрастанию' : 'по убыванию') + ' · Разделы: ' + (activeSections.length ? activeSections.join(', ') : 'нет') + searchNote;
  }

  function applyTheme() {
    document.body.className = state.theme === 'light' ? 'light' : 'dark';
  }

  function openClearModal(){
    document.getElementById('clearModal').hidden = false;
  }

  function closeClearModal(){
    document.getElementById('clearModal').hidden = true;
  }

  function renderRows(items){
    const body = document.getElementById('historyBody');
    if (!items.length) {
      body.innerHTML = '<tr><td class="empty" colspan="6">Журнал пока пуст.</td></tr>';
      return;
    }

    body.innerHTML = items.map((item) => {
      const filePath = String(item && item.filePath ? item.filePath : '');
      const fileName = String(item && item.fileName ? item.fileName : '');
      const section = String(item && item.section ? item.section : '—');
      const fileType = String(item && item.fileType ? item.fileType : '—');
      const createdAt = formatDate(item && item.createdAt ? item.createdAt : '');
      return [
        '<tr>',
        '<td>' + esc(createdAt) + '</td>',
        '<td title="' + esc(filePath) + '">' + esc(fileName) + '</td>',
        '<td>' + esc(section) + '</td>',
        '<td>' + esc(fileType) + '</td>',
        '<td title="' + esc(filePath) + '">' + esc(filePath) + '</td>',
        '<td><button type="button" class="btn open-btn" data-open-path="' + esc(filePath) + '">Открыть</button></td>',
        '</tr>'
      ].join('');
    }).join('');

    body.querySelectorAll('[data-open-path]').forEach((button) => {
      button.addEventListener('click', async (event) => {
        event.preventDefault();
        const filePath = String(button.getAttribute('data-open-path') || '').trim();
        if (!filePath || !api.openFile) {
          return;
        }
        await api.openFile(filePath);
      });
    });
  }

  async function loadHistory(){
    if (!api.getGeneratedFilesHistory) {
      document.getElementById('historyBody').innerHTML = '<tr><td class="empty" colspan="6">История доступна только в Electron.</td></tr>';
      return;
    }

    const response = await api.getGeneratedFilesHistory({
      sortBy: state.sortBy,
      sortDirection: state.sortDirection,
      limit: state.limit,
      sections: getSelectedSections(),
      searchText: state.searchText
    });
    state.totalCount = Number(response && response.totalCount ? response.totalCount : 0);
    state.items = Array.isArray(response && response.items) ? response.items : [];
    state.sortBy = response && response.sortBy === 'fileName' ? 'fileName' : 'createdAt';
    state.sortDirection = String(response && response.sortDirection || state.sortDirection).toLowerCase() === 'asc' ? 'asc' : 'desc';
    state.theme = String(response && response.theme === 'light' ? 'light' : state.theme);
    applyTheme();
    updateButtons();
    renderRows(state.items);
  }

  async function saveHistory(){
    if (!api.saveGeneratedFilesHistory) {
      return;
    }

    await api.saveGeneratedFilesHistory({
      sortBy: state.sortBy,
      sortDirection: state.sortDirection,
      sections: getSelectedSections()
    });
  }

  async function openHistoryFile(){
    if (!api.openGeneratedFilesHistoryFile) {
      return;
    }

    await api.openGeneratedFilesHistoryFile({});
  }

  async function clearHistory(){
    if (!api.clearGeneratedFilesHistory) {
      return;
    }

    const result = await api.clearGeneratedFilesHistory({ skipConfirm: true });
    if (result && result.cleared) {
      await loadHistory();
    }
  }

  async function saveAndClearHistory(){
    if (!api.saveGeneratedFilesHistory) {
      return;
    }

    const saveResult = await api.saveGeneratedFilesHistory({
      all: true
    });

    if (!saveResult || !saveResult.saved) {
      return;
    }

    await clearHistory();
  }

  document.getElementById('sortDateBtn').addEventListener('click', () => {
    state.sortBy = 'createdAt';
    loadHistory();
  });
  document.getElementById('sortNameBtn').addEventListener('click', () => {
    state.sortBy = 'fileName';
    loadHistory();
  });
  document.getElementById('directionBtn').addEventListener('click', () => {
    state.sortDirection = state.sortDirection === 'asc' ? 'desc' : 'asc';
    loadHistory();
  });
  document.getElementById('sectionPnpBtn').addEventListener('click', () => {
    state.sections['P&P'] = !state.sections['P&P'];
    loadHistory();
  });
  document.getElementById('sectionAsmBtn').addEventListener('click', () => {
    state.sections['ASM'] = !state.sections['ASM'];
    loadHistory();
  });
  document.getElementById('sectionAoiBtn').addEventListener('click', () => {
    state.sections['АОИ'] = !state.sections['АОИ'];
    loadHistory();
  });
  // Живой поиск по имени файла с небольшой задержкой (debounce), чтобы не
  // слать запрос в SQLite на каждое нажатие клавиши.
  let searchDebounceTimer = null;
  document.getElementById('historySearchInput').addEventListener('input', (event) => {
    state.searchText = String(event.target.value || '').trim();
    if (searchDebounceTimer) {
      clearTimeout(searchDebounceTimer);
    }
    searchDebounceTimer = setTimeout(() => {
      searchDebounceTimer = null;
      loadHistory();
    }, 250);
  });
  document.getElementById('refreshBtn').addEventListener('click', loadHistory);
  document.getElementById('saveBtn').addEventListener('click', saveHistory);
  document.getElementById('openHistoryBtn').addEventListener('click', openHistoryFile);
  document.getElementById('clearBtn').addEventListener('click', openClearModal);
  document.getElementById('modalSaveClearBtn').addEventListener('click', async () => {
    closeClearModal();
    await saveAndClearHistory();
  });
  document.getElementById('modalClearBtn').addEventListener('click', async () => {
    closeClearModal();
    await clearHistory();
  });
  document.getElementById('modalCancelBtn').addEventListener('click', closeClearModal);
  document.getElementById('clearModal').addEventListener('click', (event) => {
    if (event.target === document.getElementById('clearModal')) {
      closeClearModal();
    }
  });
  document.getElementById('closeBtn').addEventListener('click', () => window.close());

  if (api.onGeneratedFilesHistoryThemeChanged) {
    api.onGeneratedFilesHistoryThemeChanged((payload) => {
      state.theme = String(payload && payload.theme === 'light' ? 'light' : 'dark');
      applyTheme();
    });
  }

  loadHistory().catch((error) => {
    document.getElementById('historyBody').innerHTML = '<tr><td class="empty" colspan="6">Не удалось загрузить историю: ' + esc(error && error.message ? error.message : String(error || 'ошибка')) + '</td></tr>';
  });
})();
</script>
</body>
</html>`;
}

function focusPnpStatsWindow() {
  if (!pnpStatsWindow || pnpStatsWindow.isDestroyed()) {
    return;
  }

  if (pnpStatsWindow.isMinimized()) {
    pnpStatsWindow.restore();
  }

  pnpStatsWindow.show();
  pnpStatsWindow.focus();
}

async function openPnpStatsWindow(payload, toggleMode = false) {
  const windowExists = pnpStatsWindow && !pnpStatsWindow.isDestroyed();
  const windowTheme = String(payload && payload.theme === 'light' ? 'light' : 'dark');

  // Кнопка работает как переключатель, а экспорт обновляет уже открытое окно без лишнего дубля.
  if (toggleMode && windowExists) {
    pnpStatsWindow.close();
    return { opened: false, closed: true };
  }

  const windowHtml = buildPnpStatsWindowHtml(payload || {});
  const windowUrl = `data:text/html;charset=utf-8,${encodeURIComponent(windowHtml)}`;

  if (windowExists) {
    await pnpStatsWindow.loadURL(windowUrl);
    focusPnpStatsWindow();
    return { opened: true, updated: true };
  }

  pnpStatsWindow = new BrowserWindow({
    width: 992,
    height: 1120,
    minWidth: 992,
    minHeight: 860,
    autoHideMenuBar: true,
    title: 'Итоги обработки компонентов',
    icon: path.join(__dirname, 'assets', 'stats-icon.png'),
    backgroundColor: windowTheme === 'light' ? '#E5DCCB' : '#0A0E18',
    show: false,
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  pnpStatsWindow.on('closed', () => {
    if (pnpStatsWindow) {
      pnpStatsWindow = null;
    }
  });

  await pnpStatsWindow.loadURL(windowUrl);
  focusPnpStatsWindow();

  return { opened: true, created: true };
}

function focusGeneratedFilesHistoryWindow() {
  if (!generatedFilesHistoryWindow || generatedFilesHistoryWindow.isDestroyed()) {
    return;
  }

  if (generatedFilesHistoryWindow.isMinimized()) {
    generatedFilesHistoryWindow.restore();
  }

  generatedFilesHistoryWindow.show();
  generatedFilesHistoryWindow.focus();
}

async function openGeneratedFilesHistoryWindow(payload = {}) {
  const windowExists = generatedFilesHistoryWindow && !generatedFilesHistoryWindow.isDestroyed();
  const windowHtml = buildGeneratedFilesHistoryWindowHtml(payload || {});
  const windowUrl = `data:text/html;charset=utf-8,${encodeURIComponent(windowHtml)}`;
  const windowTheme = String(payload && payload.theme === 'light' ? 'light' : 'dark');

  if (windowExists) {
    if (typeof generatedFilesHistoryWindow.setBackgroundColor === 'function') {
      generatedFilesHistoryWindow.setBackgroundColor(windowTheme === 'light' ? '#E5DCCB' : '#0A0E18');
    }
    await generatedFilesHistoryWindow.loadURL(windowUrl);
    focusGeneratedFilesHistoryWindow();
    return {
      opened: true,
      focused: true
    };
  }

  generatedFilesHistoryWindow = new BrowserWindow({
    width: 1400,
    height: 900,
    minWidth: 1120,
    minHeight: 680,
    maxHeight: 980,
    resizable: true,
    movable: true,
    autoHideMenuBar: true,
    frame: false,
    title: 'История файлов',
    icon: path.join(__dirname, 'assets', 'asm-icon.ico'),
    backgroundColor: windowTheme === 'light' ? '#E5DCCB' : '#0A0E18',
    show: false,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  generatedFilesHistoryWindow.on('closed', () => {
    if (generatedFilesHistoryWindow) {
      generatedFilesHistoryWindow = null;
    }
  });

  await generatedFilesHistoryWindow.loadURL(windowUrl);
  focusGeneratedFilesHistoryWindow();

  return {
    opened: true,
    created: true
  };
}

async function clearGeneratedFilesHistory(payload = {}, senderWindow = null) {
  if (payload && payload.skipConfirm) {
    const db = getGeneratedFilesHistoryDb();
    db.exec('DELETE FROM generated_files_history;');

    return {
      cleared: true,
      totalCount: 0
    };
  }

  const parentWindow = senderWindow && !senderWindow.isDestroyed()
    ? senderWindow
    : (generatedFilesHistoryWindow && !generatedFilesHistoryWindow.isDestroyed() ? generatedFilesHistoryWindow : mainWindow);
  const result = await dialog.showMessageBox(parentWindow || undefined, {
    type: 'warning',
   buttons: ['Сохранить и очистить', 'Очистить без сохранения', 'Отмена'],
    defaultId: 1,
   cancelId: 2,
    noLinkButtons: true,
    title: 'Очистить историю',
    message: 'Полностью очистить историю созданных файлов?',
   detail: 'Можно сначала сохранить историю в CSV-файл, чтобы не потерять записи.'
  });

  if (result.response === 2) {
    return {
      cleared: false,
      cancelled: true
    };
  }

  if (result.response === 0) {
   const savedResult = await exportGeneratedFilesHistoryCsv({
     all: true,
     sortBy: 'createdAt',
     sortDirection: 'desc'
   });

   if (!savedResult || !savedResult.saved) {
     return {
       cleared: false,
       cancelled: true,
       saveCancelled: true
     };
   }
  }

  const db = getGeneratedFilesHistoryDb();
  db.exec('DELETE FROM generated_files_history;');

  return {
   cleared: true,
    totalCount: 0
  };
}

function refreshPnpStatsWindow(payload) {
  const windowExists = pnpStatsWindow && !pnpStatsWindow.isDestroyed();
  const windowTheme = String(payload && payload.theme === 'light' ? 'light' : 'dark');

  // Обновляем только уже открытое окно, чтобы отмена не открывала статистику сама.
  if (!windowExists) {
    return { opened: false, updated: false, skipped: true };
  }

  const windowHtml = buildPnpStatsWindowHtml(payload || {});
  const windowUrl = `data:text/html;charset=utf-8,${encodeURIComponent(windowHtml)}`;
  if (typeof pnpStatsWindow.setBackgroundColor === 'function') {
    pnpStatsWindow.setBackgroundColor(windowTheme === 'light' ? '#E5DCCB' : '#0A0E18');
  }

  return pnpStatsWindow.loadURL(windowUrl).then(() => {
    focusPnpStatsWindow();
    return { opened: true, updated: true };
  });
}

function assertOperationNotCancelled() {
  if (!operationCancelRequested) {
    return;
  }

  const error = new Error('Операция отменена пользователем.');
  error.code = 'ERR_OPERATION_CANCELLED';
  throw error;
}

function getUserSettingsPath() {
  return path.join(app.getPath('userData'), USER_SETTINGS_FILE);
}

function getUserSnapshotDir() {
  return path.join(app.getPath('userData'), USER_SNAPSHOT_DIR);
}
function focusPnpStatsWindow() {
  if (!pnpStatsWindow || pnpStatsWindow.isDestroyed()) {
    return;
  }

  if (pnpStatsWindow.isMinimized()) {
    pnpStatsWindow.restore();
  }

  pnpStatsWindow.show();
  pnpStatsWindow.focus();
}

async function openPnpStatsWindow(payload, toggleMode = false) {
  const windowExists = pnpStatsWindow && !pnpStatsWindow.isDestroyed();
  const windowTheme = String(payload && payload.theme === 'light' ? 'light' : 'dark');

  // Кнопка работает как переключатель, а экспорт обновляет уже открытое окно без лишнего дубля.
  if (toggleMode && windowExists) {
    pnpStatsWindow.close();
    return { opened: false, closed: true };
  }


  const windowHtml = buildPnpStatsWindowHtml(payload || {});
  const windowUrl = `data:text/html;charset=utf-8,${encodeURIComponent(windowHtml)}`;

  if (windowExists) {
    await pnpStatsWindow.loadURL(windowUrl);
    focusPnpStatsWindow();
    return { opened: true, updated: true };
  }

  pnpStatsWindow = new BrowserWindow({
    width: 992,
    height: 1120,
    minWidth: 992,
    minHeight: 860,
    autoHideMenuBar: true,
    title: 'Итоги обработки компонентов',
    icon: path.join(__dirname, 'assets', 'stats-icon.png'),
    backgroundColor: windowTheme === 'light' ? '#E5DCCB' : '#0A0E18',
    show: false,
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  pnpStatsWindow.on('closed', () => {
    if (pnpStatsWindow) {
      pnpStatsWindow = null;
    }
  });

  await pnpStatsWindow.loadURL(windowUrl);
  focusPnpStatsWindow();

  return { opened: true, created: true };
}

async function refreshPnpStatsWindow(payload) {
  const windowExists = pnpStatsWindow && !pnpStatsWindow.isDestroyed();
  const windowTheme = String(payload && payload.theme === 'light' ? 'light' : 'dark');

  // Обновляем только уже открытое окно, чтобы отмена не открывала статистику сама.
  if (!windowExists) {
    return { opened: false, updated: false, skipped: true };
  }

  const windowHtml = buildPnpStatsWindowHtml(payload || {});
  const windowUrl = `data:text/html;charset=utf-8,${encodeURIComponent(windowHtml)}`;
  if (typeof pnpStatsWindow.setBackgroundColor === 'function') {
    pnpStatsWindow.setBackgroundColor(windowTheme === 'light' ? '#E5DCCB' : '#0A0E18');
  }

  await pnpStatsWindow.loadURL(windowUrl);
  focusPnpStatsWindow();
  return { opened: true, updated: true };
}

function assertOperationNotCancelled() {
  if (!operationCancelRequested) {
    return;
  }

  const error = new Error('Операция отменена пользователем.');
  error.code = 'ERR_OPERATION_CANCELLED';
  throw error;
}

function getUserSettingsPath() {
  return path.join(app.getPath('userData'), USER_SETTINGS_FILE);
}

function getUserSnapshotDir() {
  return path.join(app.getPath('userData'), USER_SNAPSHOT_DIR);
}

function normalizeUserSettings(rawSettings) {
  const incomingPaths = rawSettings && rawSettings.paths ? rawSettings.paths : {};
  const incomingPnpPaths = rawSettings && rawSettings.pnpPaths ? rawSettings.pnpPaths : {};

  return {
    paths: {
      local: String(incomingPaths.local || DEFAULT_PATHS.local),
      aoiLocal: String(incomingPaths.aoiLocal || DEFAULT_PATHS.aoiLocal),
      printer: String(incomingPaths.printer || DEFAULT_PATHS.printer),
      aoi: String(incomingPaths.aoi || DEFAULT_PATHS.aoi),
      placer: String(incomingPaths.placer || DEFAULT_PATHS.placer)
    },
    pnpPaths: {
      dictXlsxPath: normalizePnpDictPathValue(incomingPnpPaths.dictXlsxPath || ''),
      // Путь к словарю хранится только от пользователя; встроенного дефолта больше нет.
      dictPath: normalizePnpDictPathValue(incomingPnpPaths.dictPath || incomingPnpPaths.dictXlsxPath || ''),
      importCsvPath: normalizePnpImportCsvPathValue(incomingPnpPaths.importCsvPath || ''),
      exportXlsxFolder: String(incomingPnpPaths.exportXlsxFolder || ''),
      exportFolder: String(incomingPnpPaths.exportFolder || getPnpDefaultExportFolder()),
      statePath: String(incomingPnpPaths.statePath || getPnpDefaultStatePath())
    },
    showTooltips: rawSettings && typeof rawSettings.showTooltips === 'boolean'
      ? rawSettings.showTooltips
      : DEFAULT_USER_SETTINGS.showTooltips,
    autoUpdate: rawSettings && typeof rawSettings.autoUpdate === 'boolean'
      ? rawSettings.autoUpdate
      : DEFAULT_USER_SETTINGS.autoUpdate,
    theme: rawSettings && typeof rawSettings.theme === 'string'
      ? rawSettings.theme
      : DEFAULT_USER_SETTINGS.theme
  };
}

async function loadUserSettings() {
  try {
    const raw = await fs.readFile(getUserSettingsPath(), 'utf8');
    userSettings = normalizeUserSettings(JSON.parse(raw));
  } catch {
    userSettings = {
      ...DEFAULT_USER_SETTINGS,
      paths: { ...DEFAULT_PATHS },
      pnpPaths: { ...DEFAULT_USER_SETTINGS.pnpPaths }
    };
  }

  return userSettings;
}

async function saveUserSettings(nextSettings) {
  userSettings = normalizeUserSettings({
    ...userSettings,
    ...nextSettings,
    paths: {
      ...userSettings.paths,
      ...(nextSettings && nextSettings.paths ? nextSettings.paths : {})
    }
  });

  await fs.mkdir(app.getPath('userData'), { recursive: true });
  await fs.writeFile(getUserSettingsPath(), JSON.stringify(userSettings, null, 2), 'utf8');
  return userSettings;
}

function getAppDataSnapshotPath(fileName) {
  return path.join(getUserSnapshotDir(), fileName);
}

// Нормализуем путь один раз, чтобы и окно, и операции с файлами работали одинаково.
function normalizeFolderPath(folderPath) {
  return path.resolve(folderPath || DEFAULT_PATHS.local);
}

function detectPlacementTxtMode(fileName) {
  const match = String(fileName || '').match(PNP_LAYER_MARKER_PATTERN);

  if (!match) {
    throw new Error('В имени файла не найден маркер слоя _T_, _B_ или _R_.');
  }

  return match[1].toUpperCase();
}

function getPlacementTxtRows(sourceContent) {
  const allLines = String(sourceContent || '').split(/\r?\n/);

  if (allLines.length < 3) {
    throw new Error('Файл расстановщика должен содержать минимум 3 строки.');
  }

  // Пропускаем первые две служебные строки, а пустые строки внутри данных игнорируем.
  return allLines
    .slice(2)
    .map((line, index) => ({
      line,
      lineNumber: index + 3
    }))
    .filter((entry) => {
      const trimmed = entry.line.trim();

      if (trimmed === '') {
        return false;
      }

      // Третья строка часто является заголовком таблицы и не считается компонентом.
      if (trimmed.toUpperCase().startsWith('DESIGNATOR ')) {
        return false;
      }

      return true;
    });
}

function isPlacementRefRow(line) {
  // Реперные строки начинаются с REF и не должны попадать в итоговые файлы.
  return /^REF/i.test(String(line || '').trim());
}

function parsePlacementTxtRow(rowEntry) {
  const columns = String(rowEntry.line || '').trim().split(/\s+/);

  if (columns.length !== 7) {
    throw new Error(`Строка ${rowEntry.lineNumber}: ожидалось 7 столбцов, найдено ${columns.length}.`);
  }

  return {
    designator: columns[0],
    footprint: columns[1],
    centerX: columns[2],
    centerY: columns[3],
    layer: columns[4],
    rotation: columns[5],
    comment: columns[6]
  };
}

function formatPlacementTxtRow(row) {
  return [
    row.designator,
    `${row.comment}_${row.footprint}`,
    row.layer,
    row.rotation,
    row.centerX,
    row.centerY
  ].join(';');
}

function flipPlacementXValue(value) {
  // Для нижнего слоя X отражаем относительно нуля, но сохраняем исходный формат числа.
  const text = String(value || '');

  if (!text) {
    return text;
  }

  if (text.charAt(0) === '-') {
    return text.slice(1);
  }

  if (text.charAt(0) === '+') {
    return `-${text.slice(1)}`;
  }

  return `-${text}`;
}

function rotatePlacementBottomRow(row) {
  // Для нижнего слоя меняем только X, угол оставляем как в исходнике.
  return {
    ...row,
    centerX: flipPlacementXValue(row.centerX)
  };
}

function replacePlacementTxtLayerMarker(fileName, nextMarker) {
  const baseName = path.basename(String(fileName || ''));

  if (PNP_LAYER_MARKER_PATTERN.test(baseName)) {
    return baseName.replace(PNP_LAYER_MARKER_PATTERN, nextMarker);
  }

  return baseName;
}

function buildPlacementTxtOutputs(sourceContent, sourceFileName) {
  const mode = detectPlacementTxtMode(sourceFileName);
  const sourceRows = getPlacementTxtRows(sourceContent);
  const refRows = sourceRows.filter((entry) => isPlacementRefRow(entry.line));
  const dataRows = sourceRows
    .filter((entry) => !isPlacementRefRow(entry.line))
    .map(parsePlacementTxtRow);
  const sourceCount = sourceRows.length;
  const refCount = refRows.length;

  if (mode === 'R') {
    // Для смешанного файла сначала делим уже очищенные строки по физическим слоям.
    const topRows = dataRows.filter((row) => row.layer === 'TopLayer');
    const bottomRows = dataRows
      .filter((row) => row.layer === 'BottomLayer')
      .map(rotatePlacementBottomRow);
    const accountedCount = topRows.length + bottomRows.length + refCount;

    return {
      sourceCount,
      refCount,
      topCount: topRows.length,
      bottomCount: bottomRows.length,
      accountedCount,
      outputs: [
        {
          fileName: replacePlacementTxtLayerMarker(sourceFileName, '_T_'),
          layer: 'TopLayer',
          componentCount: topRows.length,
          content: topRows.map(formatPlacementTxtRow).join('\r\n')
        },
        {
          fileName: replacePlacementTxtLayerMarker(sourceFileName, '_B_'),
          layer: 'BottomLayer',
          componentCount: bottomRows.length,
          content: bottomRows.map(formatPlacementTxtRow).join('\r\n')
        }
      ]
    };
  }

  const singleLayerRows = dataRows;
  const singleLayerCount = singleLayerRows.length;
  const outputRows = mode === 'B'
    ? singleLayerRows.map(rotatePlacementBottomRow)
    : singleLayerRows;

  return {
    sourceCount,
    refCount,
    topCount: mode === 'T' ? singleLayerCount : 0,
    bottomCount: mode === 'B' ? singleLayerCount : 0,
    accountedCount: singleLayerCount + refCount,
    outputs: [
      {
        fileName: path.basename(String(sourceFileName || 'project.txt')),
        layer: mode === 'T' ? 'TopLayer' : 'BottomLayer',
        componentCount: singleLayerCount,
        content: outputRows.map(formatPlacementTxtRow).join('\r\n')
      }
    ]
  };
}

async function savePlacementTxtOutputs(targetFolders, outputs, sourcePath) {
  const saved = [];

  for (const targetFolder of targetFolders) {
    await ensureTargetFolder(targetFolder);

    const savedFiles = [];

    for (const output of outputs) {
      const targetPath = path.join(targetFolder, output.fileName);

      // Не перезаписываем исходный файл расстановщика, если он случайно лежит в папке назначения.
      if (path.resolve(targetPath) === path.resolve(sourcePath)) {
        throw new Error(`Отказ от записи в исходный файл: ${targetPath}`);
      }

      await fs.writeFile(targetPath, output.content, 'utf8');
      savedFiles.push({
        fileName: output.fileName,
        path: targetPath,
        layer: output.layer,
        componentCount: output.componentCount
      });
    }

    saved.push({
      folder: targetFolder,
      files: savedFiles
    });
  }

  safeRecordGeneratedFilesHistory(
    saved.flatMap((folderInfo) => folderInfo.files),
    {
      section: 'АОИ',
      action: 'savePlacementTxtOutputs'
    }
  );

  return saved;
}

async function createAoiProjectFromTxt(payload) {
  const sourceFolder = normalizeFolderPath(payload && payload.sourceFolder);
  const aoiTargetFolder = normalizeFolderPath(payload && payload.targetFolder);
  const localTargetFolder = normalizeFolderPath(payload && payload.localTargetFolder);
  const selection = await dialog.showOpenDialog(mainWindow, {
    title: 'Выберите txt файл расстановщика',
    defaultPath: sourceFolder,
    properties: ['openFile'],
    filters: [{ name: 'Текстовые файлы', extensions: ['txt'] }]
  });

  if (selection.canceled || !selection.filePaths.length) {
    return { canceled: true };
  }

  const sourcePath = selection.filePaths[0];
  const sourceContent = await fs.readFile(sourcePath, 'utf8');
  const outputBundle = buildPlacementTxtOutputs(sourceContent, sourcePath);
  const targetFolders = dedupeFolderPaths([aoiTargetFolder, localTargetFolder]);
  const saved = await savePlacementTxtOutputs(targetFolders, outputBundle.outputs, sourcePath);

  return {
    canceled: false,
    sourcePath,
    sourceCount: outputBundle.sourceCount,
    refCount: outputBundle.refCount,
    topCount: outputBundle.topCount,
    bottomCount: outputBundle.bottomCount,
    accountedCount: outputBundle.accountedCount,
    outputs: outputBundle.outputs,
    saved
  };
}

function getTemplateAssetsFolder() {
  return app.isPackaged
    ? path.join(process.resourcesPath, TEMPLATE_ASSETS_DIR)
    : path.join(app.getAppPath(), TEMPLATE_ASSETS_DIR);
}

function getHelpPdfPath() {
  // Help PDF лежит рядом с приложением в dev-режиме и в resources после сборки.
  return app.isPackaged
    ? path.join(process.resourcesPath, 'Help', 'Help.pdf')
    : path.join(app.getAppPath(), 'Help', 'Help.pdf');
}

function sendUpdateEvent(payload) {
  if (mainWindow && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send('asm:update-event', payload);
  }
}

function configureAutoUpdater() {
  autoUpdater.autoDownload = false;
  autoUpdater.autoInstallOnAppQuit = false;

  autoUpdater.on('update-available', (info) => {
    sendUpdateEvent({
      type: 'available',
      currentVersion: APP_META.version,
      latestVersion: info && info.version ? info.version : '',
      info
    });
  });

  autoUpdater.on('update-not-available', (info) => {
    sendUpdateEvent({
      type: 'not-available',
      currentVersion: APP_META.version,
      latestVersion: info && info.version ? info.version : APP_META.version,
      info
    });
  });

  autoUpdater.on('download-progress', (progress) => {
    sendUpdateEvent({
      type: 'download-progress',
      progress
    });
  });

  autoUpdater.on('update-downloaded', (info) => {
    sendUpdateEvent({
      type: 'downloaded',
      currentVersion: APP_META.version,
      latestVersion: info && info.version ? info.version : '',
      info
    });
  });

  autoUpdater.on('error', (error) => {
    sendUpdateEvent({
      type: 'error',
      message: error && error.message ? error.message : 'Не удалось проверить обновления.'
    });
  });
}

async function checkForUpdates(autoDownload = false) {
  if (!app.isPackaged) {
    return {
      currentVersion: APP_META.version,
      latestVersion: APP_META.version,
      updateAvailable: false,
      skipped: true,
      message: 'Проверка обновлений доступна в собранной версии приложения.'
    };
  }

  const updateCheckResult = await autoUpdater.checkForUpdates();
  const updateInfo = updateCheckResult && updateCheckResult.updateInfo ? updateCheckResult.updateInfo : null;
  const latestVersion = updateInfo && updateInfo.version ? String(updateInfo.version) : APP_META.version;
  const updateAvailable = Boolean(updateInfo && updateInfo.version && updateInfo.version !== APP_META.version);

  if (updateAvailable && autoDownload) {
    await autoUpdater.downloadUpdate();
  }

  return {
    currentVersion: APP_META.version,
    latestVersion,
    updateAvailable,
    releaseName: updateInfo && updateInfo.releaseName ? updateInfo.releaseName : '',
    releaseNotes: updateInfo && updateInfo.releaseNotes ? updateInfo.releaseNotes : ''
  };
}

async function inspectFolder(folderPath) {
  const resolvedPath = normalizeFolderPath(folderPath);

  try {
    const stat = await fs.stat(resolvedPath);

    if (!stat.isDirectory()) {
      throw new Error('Указанный путь существует, но это не папка.');
    }

    const dirEntries = await fs.readdir(resolvedPath, { withFileTypes: true });
    const fileNames = dirEntries
      .filter((entry) => entry.isFile())
      .map((entry) => entry.name)
      .sort((left, right) => left.localeCompare(right, 'ru'));

    const presentRequiredFiles = REQUIRED_TEMPLATE_FILES.filter((fileName) => fileNames.includes(fileName));
    const missingRequiredFiles = REQUIRED_TEMPLATE_FILES.filter((fileName) => !fileNames.includes(fileName));

    return {
      path: resolvedPath,
      exists: true,
      files: fileNames,
      presentRequiredFiles,
      missingRequiredFiles
    };
  } catch (error) {
    return {
      path: resolvedPath,
      exists: false,
      files: [],
      presentRequiredFiles: [],
      missingRequiredFiles: [...REQUIRED_TEMPLATE_FILES],
      errorCode: error && error.code ? error.code : 'UNKNOWN',
      errorMessage: error && error.message ? error.message : 'Папка недоступна.'
    };
  }
}

function extractProjectNames(fileNames) {
  const projectNames = new Set();

  fileNames.forEach((fileName) => {
    const lowerName = fileName.toLowerCase();

    if (REQUIRED_TEMPLATE_FILES.some((requiredName) => requiredName.toLowerCase() === lowerName)) {
      return;
    }

    if (lowerName.endsWith(SNAPSHOT_SUFFIX)) {
      projectNames.add(fileName.slice(0, -SNAPSHOT_SUFFIX.length));
      return;
    }

    if (/\.(pr1|isd|pxf)$/i.test(fileName) && !/^template\./i.test(fileName)) {
      projectNames.add(fileName.replace(/\.(pr1|isd|pxf)$/i, ''));
    }
  });

  return Array.from(projectNames).sort((left, right) => left.localeCompare(right, 'ru'));
}

async function readKnownMapSummary(folderPath, fileNames) {
  if (!fileNames.includes('pr1_known_map.json')) {
    return {
      exists: false,
      totalEntries: 0,
      namedEntries: 0,
      groupCount: 0
    };
  }

  const knownMapPath = path.join(folderPath, 'pr1_known_map.json');
  const raw = await fs.readFile(knownMapPath, 'utf8');
  const parsed = JSON.parse(raw);
  const entries = Object.values(parsed);
  const namedEntries = entries.filter((entry) => entry && String(entry.name || '').trim() !== '').length;
  const groupCount = new Set(
    entries
      .map((entry) => String((entry && entry.group) || '').trim())
      .filter((groupName) => groupName !== '')
  ).size;

  return {
    exists: true,
    totalEntries: entries.length,
    namedEntries,
    groupCount
  };
}

function normalizeProjectFileStem(boardName) {
  const normalized = String(boardName || '').trim().replace(/[<>:"/\\|?*]+/g, '_');
  return normalized;
}

function findNumericCandidates(buffer, id) {
  const pattern = Buffer.from([id & 0xff, id >> 8, 0x08, 0x00]);
  const candidates = [];
  let offset = 0;

  while ((offset = buffer.indexOf(pattern, offset)) !== -1) {
    if (offset + 12 <= buffer.length) {
      const value = buffer.readDoubleLE(offset + 4);

      if (Number.isFinite(value)) {
        candidates.push({ offset, value });
      }
    }

    offset += 1;
  }

  return candidates;
}

function chooseNumericRecord(candidates, validate) {
  const plausible = candidates.find((candidate) => validate(candidate.value));

  if (plausible) {
    return plausible;
  }

  const nonTiny = candidates.find((candidate) => candidate.value === 0 || Math.abs(candidate.value) > 1e-9);
  return nonTiny || candidates[0] || null;
}

function chooseNumericCandidate(candidates, validate) {
  const candidate = chooseNumericRecord(candidates, validate);
  return candidate ? candidate.value : null;
}

function parseNumericInput(rawValue) {
  if (rawValue === null || rawValue === undefined) {
    return null;
  }

  const normalized = String(rawValue).trim().replace(',', '.');

  if (normalized === '') {
    return null;
  }

  const numericValue = Number(normalized);
  return Number.isFinite(numericValue) ? numericValue : null;
}

function readTemplateComment(buffer) {
  const offset = buffer.indexOf(PR1_COMMENT_RECORD_PATTERN);

  if (offset === -1) {
    return '';
  }

  const raw = buffer.subarray(offset + 4, Math.min(buffer.length, offset + 68));
  return raw.toString('latin1').split('\u0000')[0].trim();
}

function readPr1TemplateDefaultsFromBuffer(buffer) {
  const values = {};
  const toggles = {};

  TEMPLATE_NUMERIC_FIELD_SPECS.forEach((fieldSpec) => {
    const value = chooseNumericCandidate(findNumericCandidates(buffer, fieldSpec.id), fieldSpec.validate);

    if (value !== null) {
      values[fieldSpec.uiKey] = String(value);
    }
  });

  TEMPLATE_TOGGLE_FIELD_SPECS.forEach((fieldSpec) => {
    const value = chooseNumericCandidate(findNumericCandidates(buffer, fieldSpec.id), fieldSpec.validate);

    if (value !== null) {
      toggles[fieldSpec.key] = fieldSpec.mapValue(value);
    }
  });

  toggles.printDirection = readPrintDirectionTemplateData(buffer).direction;

  return {
    exists: true,
    values,
    toggles,
    comment: readTemplateComment(buffer)
  };
}

function sanitizeCommentValue(commentValue) {
  return String(commentValue || '')
    .replace(/[^\x20-\x7E]/g, ' ')
    .slice(0, PR1_COMMENT_MAX_LENGTH);
}

async function ensureTargetFolder(targetFolder) {
  if (!String(targetFolder || '').trim()) {
    throw new Error('Путь не заполнен.');
  }

  await fs.mkdir(targetFolder, { recursive: true });
  return targetFolder;
}

async function checkFolderWritable(folderPath) {
  const resolvedPath = normalizeFolderPath(folderPath);

  try {
    await fs.access(resolvedPath, fsConstants.W_OK);

    return {
      path: resolvedPath,
      writable: true
    };
  } catch (error) {
    return {
      path: resolvedPath,
      writable: false,
      errorMessage: error && error.message ? error.message : 'Папка недоступна для записи.'
    };
  }
}

function dedupeFolderPaths(folderPaths) {
  const uniquePaths = [];
  const seenPaths = new Set();

  folderPaths.forEach((folderPath) => {
    const normalizedPath = normalizeFolderPath(folderPath);

    if (!seenPaths.has(normalizedPath)) {
      seenPaths.add(normalizedPath);
      uniquePaths.push(normalizedPath);
    }
  });

  return uniquePaths;
}

function getFolderRoleLabel(folderPath, localTargetFolder, printerTargetFolder) {
  if (folderPath === localTargetFolder) {
    return 'Локальная папка';
  }

  if (folderPath === printerTargetFolder) {
    return 'Сетевая папка';
  }

  return 'Дополнительная папка';
}

function hasRequiredTemplates(fileNames) {
  return TEMPLATE_GENERATION_FILES.every((item) => fileNames.includes(item.templateName));
}

async function resolveTemplateSourceFolder(localTargetFolder, printerTargetFolder) {
  // Шаблоны берём из папки приложения, а старые пути оставляем только как запасной вариант для dev-режима.
  const sourceCandidates = dedupeFolderPaths([getTemplateAssetsFolder(), localTargetFolder, printerTargetFolder]);
  const inspectedCandidates = [];

  for (const candidateFolder of sourceCandidates) {
    const folderInfo = await inspectFolder(candidateFolder);
    inspectedCandidates.push(folderInfo);

    if (folderInfo.exists && hasRequiredTemplates(folderInfo.files)) {
      return {
        sourceFolder: candidateFolder,
        inspectedCandidates
      };
    }
  }

  const details = inspectedCandidates.map((item) => {
    const missingTemplates = TEMPLATE_GENERATION_FILES
      .map((template) => template.templateName)
      .filter((templateName) => !item.files.includes(templateName));
    const reason = item.exists
      ? `нет шаблонов: ${missingTemplates.join(', ')}`
      : item.errorMessage || 'папка недоступна';

    return `${item.path} — ${reason}`;
  });

  throw new Error(`Не найден доступный источник шаблонов.\n${details.join('\n')}`);
}

async function buildGeneratedArtifacts(sourceFolder, boardName, formValues, options = {}) {
  const generatedArtifacts = [];
  let pr1PatchSummary = {
    patchedFields: [],
    skippedFields: []
  };
  const pr1SourcePath = options && options.pr1SourcePath ? options.pr1SourcePath : '';

  for (const templateFile of TEMPLATE_GENERATION_FILES) {
    const outputFileName = `${boardName}${templateFile.outputExtension}`;
    const sourcePath = templateFile.outputExtension === '.PR1' && pr1SourcePath
      ? pr1SourcePath
      : path.join(sourceFolder, templateFile.templateName);
    const fileBuffer = await fs.readFile(sourcePath);
    let patchSummary = null;

    // Для PR1 правим бинарник в памяти один раз, а потом раскладываем его по доступным адресам.
    if (templateFile.outputExtension === '.PR1') {
      patchSummary = patchPr1FieldValues(fileBuffer, formValues);
      pr1PatchSummary = patchSummary;
    }

    generatedArtifacts.push({
      template: templateFile.templateName,
      fileName: outputFileName,
      content: fileBuffer,
      patchSummary
    });
  }

  return {
    generatedArtifacts,
    pr1PatchSummary
  };
}

async function saveProjectSnapshotData(payload) {
  // Snapshot предназначен только для локальной папки, чтобы не размножать служебный JSON на принтере.
  const targetFolders = dedupeFolderPaths([payload && payload.targetFolder]);
  const boardName = String((payload && payload.boardName) || 'project').trim() || 'project';
  const safeBoardName = boardName.replace(/[<>:"/\\|?*]+/g, '_');
  const fileName = `${safeBoardName}_project_snapshot.json`;
  const saved = [];
  const failed = [];
  const content = JSON.stringify(payload, null, 2);

  for (const targetFolder of targetFolders) {
    const targetPath = path.join(targetFolder, fileName);

    try {
      // Каждую папку проверяем отдельно, чтобы недоступный адрес не ломал сохранение в рабочий адрес.
      await fs.mkdir(targetFolder, { recursive: true });
      await fs.writeFile(targetPath, content, 'utf8');
      saved.push({
        folder: targetFolder,
        path: targetPath
      });
    } catch (error) {
      failed.push({
        folder: targetFolder,
        errorMessage: error && error.message ? error.message : 'Не удалось сохранить JSON.'
      });
    }
  }

  try {
    // Дублируем снимок в AppData, чтобы пользовательские данные не лежали рядом с программой.
    const snapshotDir = getUserSnapshotDir();
    const snapshotPath = getAppDataSnapshotPath(fileName);
    await fs.mkdir(snapshotDir, { recursive: true });
    await fs.writeFile(snapshotPath, content, 'utf8');
  } catch (error) {
    failed.push({
      folder: getUserSnapshotDir(),
      errorMessage: error && error.message ? error.message : 'Не удалось сохранить JSON в AppData.'
    });
  }

  if (!saved.length) {
    throw new Error(
      `Не удалось сохранить JSON ни в одну папку.\n${failed.map((item) => `${item.folder} — ${item.errorMessage}`).join('\n')}`
    );
  }

  safeRecordGeneratedFilesHistory(
    saved.map((item) => ({
      fileName,
      path: item.path
    })),
    {
      section: 'ASM',
      action: 'saveProjectSnapshotData'
    }
  );

  return {
    path: saved[0].path,
    fileName,
    saved,
    failed
  };
}

async function saveGeneratedProjectFiles(payload) {
  const targetFolder = normalizeFolderPath(payload && payload.targetFolder);
  const printerTargetFolder = normalizeFolderPath(payload && payload.printerTargetFolder);
  const boardName = normalizeProjectFileStem(payload && payload.boardName);
  const formValues = (payload && (payload.formValues || payload.values)) || {};
  const saveMode = String((payload && payload.mode) || 'create').toLowerCase();
  const pr1SourcePath = saveMode === 'edit' && payload && payload.pr1SourcePath
    ? String(payload.pr1SourcePath)
    : '';

  if (!boardName) {
    throw new Error('Нужно заполнить поле "Название платы".');
  }

  const sourceResolution = await resolveTemplateSourceFolder(targetFolder, printerTargetFolder);
  const destinationFolders = dedupeFolderPaths([targetFolder, printerTargetFolder]);
  const generatedArtifactsResult = await buildGeneratedArtifacts(
    sourceResolution.sourceFolder,
    boardName,
    formValues,
    { pr1SourcePath }
  );
  const saveReports = [];

  for (const destinationFolder of destinationFolders) {
    const savedFiles = [];

    try {
      await ensureTargetFolder(destinationFolder);

      for (const artifact of generatedArtifactsResult.generatedArtifacts) {
        const targetPath = path.join(destinationFolder, artifact.fileName);
        await fs.writeFile(targetPath, artifact.content);
        savedFiles.push({
          template: artifact.template,
          fileName: artifact.fileName,
          path: targetPath,
          patchSummary: artifact.patchSummary
        });
      }

      saveReports.push({
        folder: destinationFolder,
        label: getFolderRoleLabel(destinationFolder, targetFolder, printerTargetFolder),
        status: 'saved',
        files: savedFiles
      });
    } catch (error) {
      saveReports.push({
        folder: destinationFolder,
        label: getFolderRoleLabel(destinationFolder, targetFolder, printerTargetFolder),
        status: 'failed',
        files: [],
        errorMessage: error && error.message ? error.message : 'Не удалось сохранить файлы проекта.'
      });
    }
  }

  if (!saveReports.some((item) => item.status === 'saved')) {
    throw new Error(
      `Не удалось сохранить файлы проекта ни в одну папку.\n${saveReports
        .map((item) => `${item.label}: ${item.folder} — ${item.errorMessage || 'неизвестная ошибка'}`)
        .join('\n')}`
    );
  }

  safeRecordGeneratedFilesHistory(
    saveReports.flatMap((item) => item.files),
    {
      section: 'ASM',
      action: 'saveGeneratedProjectFiles'
    }
  );

  return {
    sourceFolder: sourceResolution.sourceFolder,
    targetFolder,
    printerTargetFolder,
    boardName,
    generatedFiles: saveReports.flatMap((item) => item.files),
    saveReports,
    pr1PatchSummary: generatedArtifactsResult.pr1PatchSummary
  };
}

async function saveProjectState(payload) {
  const snapshotResult = await saveProjectSnapshotData(payload);
  const generatedResult = await saveGeneratedProjectFiles(payload);

  return {
    mode: String((payload && payload.mode) || 'create').toLowerCase(),
    snapshotResult,
    generatedResult
  };
}

function getPnpRootDictPath() {
  // Источник словаря задает пользователь, встроенного файла больше нет.
  return '';
}

function getPnpRootDictXlsxPath() {
  // Источник словаря задает пользователь, встроенного файла больше нет.
  return '';
}

function getPnpDefaultStatePath() {
  return path.join(app.getPath('userData'), PNP_DEFAULT_STATE_FILE_NAME);
}

function getPnpDefaultExportFolder() {
  return path.join(app.getPath('userData'), PNP_DEFAULT_EXPORT_FOLDER_NAME);
}

function getErrorsLogPath() {
  try {
    return path.join(app.getPath('userData'), PNP_ERRORS_LOG_FILE_NAME);
  } catch {
    return path.join(__dirname, PNP_ERRORS_LOG_FILE_NAME);
  }
}

function getGeneratedFilesHistoryDbPath() {
  return path.join(app.getPath('userData'), GENERATED_FILES_HISTORY_DB_FILE);
}

function getGeneratedFilesHistoryDb() {
  if (generatedFilesHistoryDb) {
    return generatedFilesHistoryDb;
  }

  const dbPath = getGeneratedFilesHistoryDbPath();
  const db = new DatabaseSync(dbPath);

  // Журнал истории держим в одной локальной SQLite-базе, чтобы сортировка и выборка не зависели от файловой системы.
  db.exec(`
    PRAGMA journal_mode = WAL;
    PRAGMA synchronous = NORMAL;
    CREATE TABLE IF NOT EXISTS generated_files_history (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      section TEXT NOT NULL,
      action TEXT NOT NULL,
      file_name TEXT NOT NULL,
      file_path TEXT NOT NULL,
      file_type TEXT NOT NULL,
      created_at TEXT NOT NULL
    );
    CREATE INDEX IF NOT EXISTS idx_generated_files_history_created_at
      ON generated_files_history(created_at DESC, id DESC);
    CREATE INDEX IF NOT EXISTS idx_generated_files_history_file_name
      ON generated_files_history(file_name COLLATE NOCASE, id DESC);
  `);

  generatedFilesHistoryDb = db;
  return generatedFilesHistoryDb;
}

function closeGeneratedFilesHistoryDb() {
  if (!generatedFilesHistoryDb) {
    return;
  }

  try {
    generatedFilesHistoryDb.close();
  } finally {
    generatedFilesHistoryDb = null;
  }
}

function normalizeHistorySortBy(sortBy) {
  return String(sortBy || 'createdAt').toLowerCase() === 'filename' ? 'fileName' : 'createdAt';
}

function normalizeHistorySortDirection(sortDirection) {
  return String(sortDirection || 'desc').toLowerCase() === 'asc' ? 'ASC' : 'DESC';
}

function normalizeHistorySection(section) {
  const text = String(section || '').trim();

  if (!text) {
    return 'Общее';
  }

  return text === 'Проект ASM' ? 'ASM' : text;
}

function normalizeHistorySections(sections) {
  const rawSections = Array.isArray(sections)
    ? sections
    : (typeof sections === 'string'
        ? sections.split(',')
        : []);
  const normalized = rawSections
    .map((section) => normalizeHistorySection(section))
    .filter((section) => HISTORY_SECTION_KEYS.includes(section));

  return Array.from(new Set(normalized));
}

function getGeneratedFileType(fileName, fallbackKind) {
  const ext = path.extname(String(fileName || '')).replace(/^\./, '').trim().toLowerCase();
  return ext || String(fallbackKind || '').trim().toLowerCase() || 'file';
}

function buildGeneratedFileHistoryRecords(files, metadata = {}) {
  const createdAt = String(metadata.createdAt || new Date().toISOString());
  const section = normalizeHistorySection(metadata.section);
  const action = String(metadata.action || 'save').trim() || 'save';
  const rows = [];

  Array.isArray(files) && files.forEach((fileInfo) => {
    const filePath = String(fileInfo && fileInfo.path ? fileInfo.path : '').trim();
    const fileName = String(fileInfo && fileInfo.fileName ? fileInfo.fileName : path.basename(filePath)).trim();

    if (!filePath || !fileName) {
      return;
    }

    rows.push({
      section,
      action,
      fileName,
      filePath,
      fileType: getGeneratedFileType(fileName, fileInfo && fileInfo.kind ? fileInfo.kind : '')
    });
  });

  return rows;
}

function recordGeneratedFilesHistory(files, metadata = {}) {
  const rows = buildGeneratedFileHistoryRecords(files, metadata);
  const createdAt = String(metadata.createdAt || new Date().toISOString());

  if (!rows.length) {
    return {
      recordedCount: 0
    };
  }

  const db = getGeneratedFilesHistoryDb();
  const insertStmt = db.prepare(`
    INSERT INTO generated_files_history (section, action, file_name, file_path, file_type, created_at)
    VALUES (?, ?, ?, ?, ?, ?)
  `);

  try {
    db.exec('BEGIN IMMEDIATE');
    rows.forEach((row) => {
      insertStmt.run(row.section, row.action, row.fileName, row.filePath, row.fileType, createdAt);
    });
    db.exec('COMMIT');
  } catch (error) {
    try {
      db.exec('ROLLBACK');
    } catch {
      // Если откат не удался, дальше нам уже некуда безопасно падать.
    }
    throw error;
  }

  return {
    recordedCount: rows.length
  };
}

function safeRecordGeneratedFilesHistory(files, metadata = {}) {
  try {
    return recordGeneratedFilesHistory(files, metadata);
  } catch (error) {
    void appendErrorsLog('generated-files-history', error);
    return {
      recordedCount: 0,
      errorMessage: error && error.message ? error.message : 'Не удалось записать историю файлов.'
    };
  }
}

// Экранирует спецсимволы LIKE (% и _), чтобы поиск по названию файла
// воспринимал их как обычные символы, а не как шаблонные маски SQLite.
function escapeSqlLikeValue(value) {
  return String(value || '').replace(/[\\%_]/g, (char) => `\\${char}`);
}

function queryGeneratedFilesHistory(payload = {}) {
  const db = getGeneratedFilesHistoryDb();
  const sortBy = normalizeHistorySortBy(payload.sortBy);
  const sortDirection = normalizeHistorySortDirection(payload.sortDirection);
  const limit = payload && payload.all ? null : Math.max(1, Math.min(1000, Number(payload.limit) || 200));
  const selectedSections = normalizeHistorySections(payload.sections);
  const searchText = String(payload && payload.searchText ? payload.searchText : '').trim();
  const whereClauses = [];
  const whereParams = [];

  if (selectedSections.length) {
    whereClauses.push(`section IN (${selectedSections.map(() => '?').join(', ')})`);
    whereParams.push(...selectedSections);
  }

  if (searchText) {
    whereClauses.push(`fileName LIKE ? ESCAPE '\\'`);
    whereParams.push(`%${escapeSqlLikeValue(searchText)}%`);
  }

  const sectionWhere = whereClauses.length ? `WHERE ${whereClauses.join(' AND ')}` : '';
  const orderClause = sortBy === 'fileName'
    ? `fileName COLLATE NOCASE ${sortDirection}, createdAt DESC, id DESC`
    : `createdAt ${sortDirection}, fileName COLLATE NOCASE ASC, id DESC`;
  const normalizedQuery = `
    WITH normalized AS (
      SELECT
        id,
        CASE WHEN section = 'Проект ASM' THEN 'ASM' ELSE section END AS section,
        action,
        file_name AS fileName,
        file_path AS filePath,
        file_type AS fileType,
        created_at AS createdAt
      FROM generated_files_history
    )
    SELECT id, section, action, fileName, filePath, fileType, createdAt
    FROM normalized
    ${sectionWhere}
    ORDER BY ${orderClause}
    ${limit ? 'LIMIT ?' : ''}
  `;
  const totalCountRow = db.prepare(`
    WITH normalized AS (
      SELECT
        CASE WHEN section = 'Проект ASM' THEN 'ASM' ELSE section END AS section,
        file_name AS fileName
      FROM generated_files_history
    )
    SELECT COUNT(*) AS totalCount
    FROM normalized
    ${sectionWhere}
  `).get(...whereParams);
  const rows = limit
    ? db.prepare(normalizedQuery).all(...whereParams, limit)
    : db.prepare(normalizedQuery).all(...whereParams);

  return {
    totalCount: Number(totalCountRow && totalCountRow.totalCount ? totalCountRow.totalCount : 0),
    items: rows,
    sortBy,
    sortDirection,
    limit,
    searchText
  };
}

function escapeCsvValue(value) {
  const text = String(value === null || value === undefined ? '' : value);
  return /[;\r\n"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

function buildGeneratedFilesHistoryCsv(rows) {
  const header = ['Дата и время', 'Файл', 'Раздел', 'Тип', 'Путь', 'Действие'];
  const lines = [header.map(escapeCsvValue).join(';')];

  rows.forEach((row) => {
    lines.push([
      row.createdAt,
      row.fileName,
      row.section,
      row.fileType,
      row.filePath,
      row.action
    ].map(escapeCsvValue).join(';'));
  });

  return `\uFEFF${lines.join('\r\n')}`;
}

function formatLocalTimestampForFileName(date = new Date()) {
  const year = String(date.getFullYear());
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  const hours = String(date.getHours()).padStart(2, '0');
  const minutes = String(date.getMinutes()).padStart(2, '0');
  const seconds = String(date.getSeconds()).padStart(2, '0');
  const millis = String(date.getMilliseconds()).padStart(3, '0');

  // Имя файла делаем по локальному времени, чтобы оно совпадало с часами пользователя.
  return `${year}-${month}-${day}T${hours}-${minutes}-${seconds}-${millis}`;
}

async function exportGeneratedFilesHistoryCsv(payload = {}) {
  const saveAll = Boolean(payload.all);
  const queryResult = queryGeneratedFilesHistory({
    sortBy: payload.sortBy,
    sortDirection: payload.sortDirection,
    limit: saveAll ? null : payload.limit,
    all: saveAll,
    sections: saveAll ? [] : payload.sections
  });
  const rows = Array.isArray(queryResult.items) ? queryResult.items : [];
  const defaultFileName = `generated-files-history-${formatLocalTimestampForFileName()}.csv`;
  const suggestedPath = String(payload.filePath || '').trim() || path.join(app.getPath('documents'), defaultFileName);
  const dialogParent = generatedFilesHistoryWindow && !generatedFilesHistoryWindow.isDestroyed()
    ? generatedFilesHistoryWindow
    : mainWindow;
  const selection = payload.filePath
    ? { canceled: false, filePath: suggestedPath }
    : await dialog.showSaveDialog(dialogParent || undefined, {
        title: 'Сохранить историю',
        defaultPath: suggestedPath,
        filters: [{ name: 'CSV files', extensions: ['csv'] }]
      });

  if (selection.canceled || !selection.filePath) {
    return {
      saved: false,
      cancelled: true
    };
  }

  const targetPath = selection.filePath.toLowerCase().endsWith('.csv')
    ? selection.filePath
    : `${selection.filePath}.csv`;
  await fs.writeFile(targetPath, buildGeneratedFilesHistoryCsv(rows), 'utf8');

  return {
    saved: true,
    filePath: targetPath,
    rowCount: rows.length
  };
}

async function openGeneratedFilesHistoryCsv(payload = {}) {
  const dialogParent = generatedFilesHistoryWindow && !generatedFilesHistoryWindow.isDestroyed()
    ? generatedFilesHistoryWindow
    : mainWindow;
  const selection = await dialog.showOpenDialog(dialogParent || undefined, {
    title: 'Открыть историю',
    properties: ['openFile'],
    filters: [{ name: 'CSV files', extensions: ['csv'] }, { name: 'All files', extensions: ['*'] }]
  });

  if (selection.canceled || !selection.filePaths.length) {
    return {
      opened: false,
      cancelled: true
    };
  }

  const filePath = selection.filePaths[0];
  const openResult = await shell.openPath(filePath);

  if (openResult) {
    throw new Error(openResult);
  }

  return {
    opened: true,
    filePath
  };
}

function serializeErrorForLog(context, error, details = {}) {
  const safeError = error instanceof Error ? error : new Error(String(error || 'Неизвестная ошибка'));
  const timestamp = new Date().toISOString();
  const detailText = details && Object.keys(details).length ? `\nDetails: ${JSON.stringify(details)}` : '';
  const codeText = safeError.code ? `\nCode: ${safeError.code}` : '';

  return [
    `[${timestamp}] ${context}`,
    `Message: ${safeError.message || 'Неизвестная ошибка'}`,
    codeText ? codeText.slice(1) : null,
    detailText ? detailText.slice(1) : null,
    safeError.stack ? `Stack:\n${safeError.stack}` : null,
    ''
  ].filter(Boolean).join('\n');
}

async function appendErrorsLog(context, error, details = {}) {
  try {
    await fs.mkdir(path.dirname(getErrorsLogPath()), { recursive: true });
    await fs.appendFile(getErrorsLogPath(), `${serializeErrorForLog(context, error, details)}\n`, 'utf8');
  } catch (logError) {
    console.error('Не удалось записать Errors.log:', logError);
  }
}

function withLoggedErrors(context, handler, detailsProvider) {
  return async function loggedHandler(...args) {
    try {
      return await handler.apply(this, args);
    } catch (error) {
      const details = typeof detailsProvider === 'function'
        ? detailsProvider.apply(this, args)
        : (detailsProvider || {});
      await appendErrorsLog(context, error, details);
      throw error;
    }
  };
}

function getPnpErrorDetails(_event, payload) {
  if (!payload || typeof payload !== 'object') {
    return {};
  }

  return {
    payloadKeys: Object.keys(payload),
    filePath: String(payload.filePath || ''),
    sourcePath: String(payload.sourcePath || ''),
    targetFolder: String(payload.targetFolder || ''),
    mode: String(payload.mode || '')
  };
}

function getPnpStatePathValue(source, key, fallback = '') {
  const sourcePaths = source && source.paths ? source.paths : {};
  const flatValue = source && Object.prototype.hasOwnProperty.call(source, key) ? source[key] : '';
  const nestedValue = sourcePaths && Object.prototype.hasOwnProperty.call(sourcePaths, key) ? sourcePaths[key] : '';
  return String(flatValue || nestedValue || fallback || '');
}

function buildPnpState(dict, overrides = {}) {
  const importCsvPath = normalizePnpImportCsvPathValue(getPnpStatePathValue(overrides, 'importCsvPath'));
  const exportXlsxFolder = getPnpStatePathValue(overrides, 'exportXlsxFolder');
  const exportFolder = getPnpStatePathValue(overrides, 'exportFolder', getPnpDefaultExportFolder());
  const dictXlsxPath = getPnpStatePathValue(overrides, 'dictXlsxPath', getPnpRootDictXlsxPath());
  const dictPath = getPnpStatePathValue(overrides, 'dictPath', getPnpRootDictXlsxPath());
  const statePath = getPnpStatePathValue(overrides, 'statePath');
  const infoD3 = getPnpStatePathValue(overrides, 'infoD3');
  const infoD7 = getPnpStatePathValue(overrides, 'infoD7');
  const importInfo = overrides && overrides.importInfo ? overrides.importInfo : null;
  const activeSheet = String(overrides && overrides.activeSheet ? overrides.activeSheet : 'Info');

  return {
    description: 'Состояние Pick and Place',
    version: '3.8.1',
    author: 'Новожилов Артем',
    savedAt: new Date().toISOString(),
    mode: String(overrides.mode || 'dict'),
    activeSheet,
    infoD3,
    infoD7,
    localPath,
    importCsvPath,
    exportXlsxFolder,
    exportFolder,
    dictXlsxPath,
    dictPath,
    statePath,
    importInfo,
    paths: {
      localPath,
      importCsvPath,
      exportXlsxFolder,
      exportFolder,
      dictXlsxPath,
      dictPath,
      statePath,
      infoD3,
      infoD7
    },
    dict
  };
}

async function loadPnpDict(payload) {
  clearOperationCancel();
  assertOperationNotCancelled();
  const rawPath = String(payload && payload.filePath ? payload.filePath : '').trim();
  const sourcePath = rawPath ? path.resolve(rawPath) : '';

  if (!sourcePath) {
    throw new Error('Не задан путь к словарю P&P.');
  }

  const dict = await pnpPipeline.loadDictFile(sourcePath);
  assertOperationNotCancelled();

  return {
    exists: true,
    filePath: sourcePath,
    dict,
    stats: pnpPipeline.getStats(dict),
    previewHtml: pnpPipeline.buildPreviewHtml(dict)
  };
}

async function importPnpCsv(payload) {
  clearOperationCancel();
  assertOperationNotCancelled();
  const rawPath = String(payload && payload.filePath ? payload.filePath : '').trim();
  const exportXlsxFolder = String(payload && payload.exportXlsxFolder ? payload.exportXlsxFolder : '').trim();
  const saveXlsxOnImport = Boolean(payload && payload.saveXlsxOnImport);
  const defaultPath = String(payload && payload.defaultPath ? payload.defaultPath : '').trim();
  let sourcePath = rawPath;

  if (!sourcePath) {
    const selection = await dialog.showOpenDialog(mainWindow, {
      title: 'Выберите CSV-файл Pick and Place',
      // Берём последний сохранённый путь, чтобы кнопка открывала нужный каталог, а не тестовый дефолт.
      defaultPath: defaultPath || pnpPipeline.DEFAULT_IMPORT_START_DIR,
      properties: ['openFile'],
      filters: [{ name: 'CSV files', extensions: ['csv'] }]
    });

    if (selection.canceled || !selection.filePaths.length) {
      return { canceled: true };
    }

    sourcePath = selection.filePaths[0];
  }

  sourcePath = path.resolve(sourcePath);
  assertOperationNotCancelled();
  const dict = await pnpPipeline.importCsvFile(sourcePath);
  assertOperationNotCancelled();
  let xlsxResult = null;
  const infoD3 = String(payload && payload.infoD3 ? payload.infoD3 : (dict && dict.importInfo && dict.importInfo.infoD3 ? dict.importInfo.infoD3 : '')).trim();
  const dictXlsxPath = String(payload && payload.dictXlsxPath ? payload.dictXlsxPath : getPnpRootDictXlsxPath()).trim();

  if (dict && dict.importInfo) {
    dict.importInfo.infoD3 = infoD3;
    dict.importInfo.dictXlsxPath = dictXlsxPath;
  }

  // XLSX на этапе импорта сохраняем только по явному флагу, чтобы не плодить промежуточный файл.
  if (saveXlsxOnImport && exportXlsxFolder) {
    xlsxResult = await pnpPipeline.savePnpXlsxFile(
      path.resolve(exportXlsxFolder),
      dict && dict.importInfo && dict.importInfo.baseName ? dict.importInfo.baseName : path.basename(sourcePath, path.extname(sourcePath)),
      dict.importInfo || null,
      sourcePath,
      {
        dictXlsxPath: dictXlsxPath
      }
    );

    if (xlsxResult && xlsxResult.path) {
      safeRecordGeneratedFilesHistory([xlsxResult], {
        section: 'P&P',
        action: 'savePnpXlsxFile'
      });
    }
  }

  return {
    exists: true,
    filePath: sourcePath,
    dict,
    importInfo: dict.importInfo || null,
    stats: pnpPipeline.getStats(dict),
    previewHtml: pnpPipeline.buildPreviewHtml(dict),
    xlsx: xlsxResult
  };
}

async function exportPnpFiles(payload) {
  clearOperationCancel();
  assertOperationNotCancelled();
  const dict = payload && payload.dict ? payload.dict : null;
  const stateDict = dict || (payload && payload.state && payload.state.dict ? payload.state.dict : null);

  if (!stateDict) {
    throw new Error('Сначала загрузите словарь или импортируйте CSV.');
  }

  const targetFolder = path.resolve(String(payload && payload.targetFolder) || getPnpDefaultExportFolder());
  const exportStem = String((payload && payload.exportStem) || 'pnp_export_v300').trim() || 'pnp_export_v300';
  const txtFolders = dedupeFolderPaths([
    payload && payload.exportFolder ? payload.exportFolder : '',
    payload && payload.placerPath ? payload.placerPath : ''
  ]);

  const result = await pnpPipeline.exportFiles(stateDict, targetFolder, {
    exportStem,
    exportXlsxFolder: payload && payload.exportXlsxFolder ? payload.exportXlsxFolder : '',
    txtFolders,
    importInfo: payload && payload.importInfo ? payload.importInfo : null,
    sourcePath: payload && payload.sourcePath ? payload.sourcePath : '',
    sourceFile: payload && payload.sourceFile ? payload.sourceFile : '',
    infoD3: payload && payload.infoD3 ? payload.infoD3 : '',
    exportTxtStem: payload && payload.importInfo && payload.importInfo.infoD7 ? payload.importInfo.infoD7 : exportStem
  });
  assertOperationNotCancelled();

  if (Array.isArray(result.files) && result.files.length) {
    safeRecordGeneratedFilesHistory(result.files, {
      section: 'P&P',
      action: 'exportFiles'
    });
  }

  return result;
}

async function exportPnpTxtFiles(payload) {
  clearOperationCancel();
  assertOperationNotCancelled();

  const importInfo = payload && payload.importInfo ? payload.importInfo : (payload && payload.state && payload.state.importInfo ? payload.state.importInfo : null);
  const dataExitTable = importInfo && importInfo.dataExitTable ? importInfo.dataExitTable : null;

  if (!dataExitTable) {
    throw new Error('Сначала соберите DataExit, чтобы экспортировать TXT.');
  }

  const exportFolder = String(payload && payload.exportFolder ? payload.exportFolder : '').trim();
  const placerPath = String(payload && payload.placerPath ? payload.placerPath : '').trim();
  const targetEntries = [];
  const seenFolders = new Set();

  [
    { label: 'Экспорт P&P', folder: exportFolder },
    { label: 'Адрес расстановщика', folder: placerPath }
  ].forEach((entry) => {
    const normalizedFolder = String(entry.folder || '').trim();
    if (!normalizedFolder || seenFolders.has(normalizedFolder)) {
      return;
    }
    seenFolders.add(normalizedFolder);
    targetEntries.push({
      label: entry.label,
      folder: normalizedFolder
    });
  });

  if (!targetEntries.length) {
    throw new Error('Не заданы пути для TXT-экспорта.');
  }

  const txtStem = payload && payload.exportTxtStem ? payload.exportTxtStem : (importInfo.infoD7 || importInfo.baseName || 'pnp_export_v300');
  const txtResult = await pnpPipeline.saveDataExitTxtOutputs(
    targetEntries.map((entry) => entry.folder),
    dataExitTable,
    txtStem,
    payload && payload.sourcePath ? payload.sourcePath : ''
  );

  safeRecordGeneratedFilesHistory(txtResult.saved, {
    section: 'P&P',
    action: 'saveDataExitTxtOutputs'
  });

  assertOperationNotCancelled();
  const statsSource = payload && payload.pnp && payload.pnp.stats ? payload.pnp.stats : (payload && payload.stats ? payload.stats : null);
  const exportXlsxFolder = String(payload && payload.exportXlsxFolder ? payload.exportXlsxFolder : '').trim();
  const xlsxPath = String(payload && payload.xlsxPath ? payload.xlsxPath : '').trim();
  const isXlsxFilePath = /\.xlsx$/i.test(xlsxPath);
  const xlsxTargetFolder = isXlsxFilePath
    ? path.dirname(path.resolve(xlsxPath))
    : exportXlsxFolder;
  const xlsxBaseName = isXlsxFilePath
    ? path.basename(xlsxPath, path.extname(xlsxPath))
    : txtStem;
  const xlsxPreviewResult = xlsxTargetFolder
    ? {
        path: path.join(path.resolve(xlsxTargetFolder), `${xlsxBaseName}.xlsx`),
        fileName: `${xlsxBaseName}.xlsx`
      }
    : null;
  const statsSnapshot = pnpPipeline.buildPnpStatsSnapshot({
    ...importInfo,
    stats: statsSource && statsSource.stats ? statsSource.stats : (statsSource || importInfo.stats || {})
  }, {
    saved: txtResult.saved.map((item) => {
      const matchedEntry = targetEntries.find((targetEntry) => targetEntry.folder === item.folder);
      return {
        ...item,
        label: matchedEntry ? matchedEntry.label : item.folder
      };
    }),
    errors: txtResult.errors.map((item) => {
      const matchedEntry = targetEntries.find((targetEntry) => targetEntry.folder === item.folder);
      return {
        ...item,
        label: matchedEntry ? matchedEntry.label : item.folder
      };
    })
  }, xlsxPreviewResult);

  let xlsxResult = null;
  let xlsxErrorMessage = '';

  if (xlsxTargetFolder) {
    try {
      xlsxResult = await pnpPipeline.savePnpXlsxFile(
        path.resolve(xlsxTargetFolder),
        xlsxBaseName,
        importInfo,
        payload && payload.sourcePath ? payload.sourcePath : '',
        {
          dictXlsxPath: payload && payload.dictXlsxPath ? payload.dictXlsxPath : '',
          statsRows: statsSnapshot.sheetRows
        }
      );

      if (xlsxResult && xlsxResult.path) {
        safeRecordGeneratedFilesHistory([xlsxResult], {
          section: 'P&P',
          action: 'savePnpXlsxFile'
        });
      }
    } catch (error) {
      xlsxErrorMessage = normalizePnpErrorText(error && error.message ? error.message : String(error || 'Неизвестная ошибка сохранения XLSX.'));
    }
  }

  // Если отдельный XLSX здесь не сохраняли, но файл уже существует по ожидаемому пути,
  // считаем его сохранённым — так же, как TXT-сводка опирается на фактический target path.
  if (!xlsxResult && !xlsxErrorMessage && xlsxPath) {
    try {
      const probePath = isXlsxFilePath
        ? path.resolve(xlsxPath)
        : path.join(path.resolve(xlsxTargetFolder || exportXlsxFolder), `${txtStem}.xlsx`);
      await fs.access(probePath);
      xlsxResult = {
        path: probePath,
        fileName: path.basename(probePath)
      };
    } catch (error) {
      xlsxErrorMessage = normalizePnpErrorText(error && error.message ? error.message : String(error || 'Неизвестная ошибка проверки XLSX.'));
    }
  }

  const finalStats = pnpPipeline.buildPnpStatsSnapshot({
    ...importInfo,
    stats: statsSource && statsSource.stats ? statsSource.stats : (statsSource || importInfo.stats || {})
  }, {
    saved: txtResult.saved.map((item) => {
      const matchedEntry = targetEntries.find((targetEntry) => targetEntry.folder === item.folder);
      return {
        ...item,
        label: matchedEntry ? matchedEntry.label : item.folder
      };
    }),
    errors: txtResult.errors.map((item) => {
      const matchedEntry = targetEntries.find((targetEntry) => targetEntry.folder === item.folder);
      return {
        ...item,
        label: matchedEntry ? matchedEntry.label : item.folder
      };
    })
  }, xlsxResult || (xlsxErrorMessage ? { errorMessage: xlsxErrorMessage } : null));

  return {
    fileName: txtResult.fileName,
    saved: txtResult.saved.map((item) => {
      const matchedEntry = targetEntries.find((targetEntry) => targetEntry.folder === item.folder);
      return {
        ...item,
        label: matchedEntry ? matchedEntry.label : item.folder
      };
    }),
    errors: txtResult.errors.map((item) => {
      const matchedEntry = targetEntries.find((targetEntry) => targetEntry.folder === item.folder);
      return {
        ...item,
        label: matchedEntry ? matchedEntry.label : item.folder
      };
    }),
    targetFolders: targetEntries,
    xlsx: xlsxResult,
    xlsxErrorMessage,
    stats: finalStats
  };
}

async function fillPnpSetColumn(payload) {
  clearOperationCancel();
  assertOperationNotCancelled();

  const importInfo = payload && payload.importInfo ? payload.importInfo : null;
  if (!importInfo || !importInfo.rawTable) {
    throw new Error('Сначала импортируйте CSV.');
  }

  const infoD3 = String(payload && payload.infoD3 ? payload.infoD3 : importInfo.infoD3 || '').trim();
  const applyFill = Boolean(payload && payload.applyFill);
  const dictXlsxPath = normalizePnpDictPathValue(payload && payload.dictXlsxPath ? payload.dictXlsxPath : '');

  if (!dictXlsxPath) {
    throw new Error('Не задан путь к словарю P&P.');
  }

  const nextState = applyFill
   ? pnpPipeline.applySetColumnFill(importInfo, infoD3, '1')
   : {
       importInfo: (() => {
         const setColumnState = pnpPipeline.getSetColumnState(importInfo.rawTable, infoD3);
         const dataSetState = pnpPipeline.buildDataSetTableState({
           ...importInfo,
           infoD3: infoD3
         }, {
           infoD3: infoD3
         });
         const dataSet2State = pnpPipeline.buildDataSet2TableState(dataSetState);
         const dataResistState = pnpPipeline.buildDataResistTableState(dataSet2State);

         return {
           ...importInfo,
           infoD3: infoD3,
           setColumnState: setColumnState,
           dataSetTable: {
             rawHeaders: Array.isArray(dataSetState.rawHeaders) ? dataSetState.rawHeaders.slice() : [],
             rows: dataSetState.rows,
             worksheetRows: dataSetState.worksheetRows
           },
           dataSet2Table: {
             rawHeaders: Array.isArray(dataSet2State.rawHeaders) ? dataSet2State.rawHeaders.slice() : [],
             rows: dataSet2State.rows,
             worksheetRows: dataSet2State.worksheetRows
           },
           dataResistTable: {
             rawHeaders: Array.isArray(dataResistState.rawHeaders) ? dataResistState.rawHeaders.slice() : [],
             rows: dataResistState.rows,
             worksheetRows: dataResistState.worksheetRows
           },
           activeSheet: 'DataSet2',
           copyRowsState: dataSetState.copyRowsState,
           filterSetState: dataSetState.setColumnState,
           filteredSetState: dataSetState.filteredSetState,
           deleteNotFittedState: dataSetState.deleteNotFittedState,
           rReplacementState: dataSetState.rReplacementState
         };
       })(),
       setColumnState: pnpPipeline.getSetColumnState(importInfo.rawTable, infoD3),
       filledRowCount: 0
     };
  if (nextState && nextState.importInfo && nextState.importInfo.dataSet2Table) {
    nextState.importInfo.dictXlsxPath = dictXlsxPath;
    const resistorDict = await pnpPipeline.loadResistDictXlsxFile(dictXlsxPath);
    assertOperationNotCancelled();
    const resistorState = pnpPipeline.buildResistorMatchState(nextState.importInfo.dataSet2Table, resistorDict);

    nextState.importInfo.dataResistTable = {
     rawHeaders: Array.isArray(resistorState.rawHeaders) ? resistorState.rawHeaders.slice() : [],
     rows: resistorState.rows,
     worksheetRows: resistorState.worksheetRows
    };
    nextState.importInfo.noMatchResistors = resistorState.noMatchResistors;
    nextState.importInfo.resistorStats = resistorState.resistorStats;
    nextState.importInfo.dictXlsxPath = dictXlsxPath;
    nextState.importInfo.dictWorkbook = resistorDict.workbook;

    const rotationState = pnpPipeline.buildResistorRotationState(nextState.importInfo.dataResistTable, resistorDict);
    nextState.importInfo.dataResistTable = {
     rawHeaders: Array.isArray(rotationState.rawHeaders) ? rotationState.rawHeaders.slice() : [],
     rows: rotationState.rows,
     worksheetRows: rotationState.worksheetRows
    };
    nextState.importInfo.rotationStats = rotationState.rotationStats;

    const capacitorDict = await pnpPipeline.loadCapacitorDictXlsxFile(dictXlsxPath);
    assertOperationNotCancelled();
    const capacitorSourceTable = nextState.importInfo.dataResistTable;
    const capacitorMatchState = pnpPipeline.buildCapacitorMatchState(capacitorSourceTable, capacitorDict);
    nextState.importInfo.dataCapacitorTable = {
     rawHeaders: Array.isArray(capacitorMatchState.rawHeaders) ? capacitorMatchState.rawHeaders.slice() : [],
     rows: capacitorMatchState.rows,
     worksheetRows: capacitorMatchState.worksheetRows
    };
    nextState.importInfo.noMatchCapacitors = capacitorMatchState.noMatchCapacitors;
    nextState.importInfo.capacitorStats = capacitorMatchState.capacitorStats;

    const capacitorRotationState = pnpPipeline.buildCapacitorRotationState(nextState.importInfo.dataCapacitorTable, capacitorDict);
    nextState.importInfo.dataCapacitorTable = {
     rawHeaders: Array.isArray(capacitorRotationState.rawHeaders) ? capacitorRotationState.rawHeaders.slice() : [],
     rows: capacitorRotationState.rows,
     worksheetRows: capacitorRotationState.worksheetRows
    };
    nextState.importInfo.rotationCapacitorStats = capacitorRotationState.rotationStats;
    nextState.importInfo.rotationCStats = capacitorRotationState.rotationStats;
    nextState.importInfo.rotationC = capacitorRotationState.rotationStats.Stats_Rotation_Changed || 0;

    // Переход к следующей ступени цепочки: DataCapacitor становится основой для DataOther.
    nextState.importInfo.dataOtherTable = {
     rawHeaders: Array.isArray(nextState.importInfo.dataCapacitorTable.rawHeaders) ? nextState.importInfo.dataCapacitorTable.rawHeaders.slice() : [],
     rows: Array.isArray(nextState.importInfo.dataCapacitorTable.rows)
       ? nextState.importInfo.dataCapacitorTable.rows.map((row) => (
           Array.isArray(row)
             ? row.map((cell) => (cell && typeof cell === 'object' ? { ...cell } : cell))
             : row
         ))
       : [],
     worksheetRows: Array.isArray(nextState.importInfo.dataCapacitorTable.worksheetRows)
       ? nextState.importInfo.dataCapacitorTable.worksheetRows.map((row) => ({
           values: Array.isArray(row && row.values) ? row.values.map((cell) => (cell && typeof cell === 'object' ? { ...cell } : cell)) : [],
           hidden: Boolean(row && row.hidden)
         }))
       : []
    };
    const otherDict = await pnpPipeline.loadOtherDictXlsxFile(dictXlsxPath);
    assertOperationNotCancelled();
    const otherSourceTable = nextState.importInfo.dataOtherTable;
    const otherMatchState = pnpPipeline.buildOtherMatchState(otherSourceTable, otherDict);
    nextState.importInfo.dataOtherTable = {
     rawHeaders: Array.isArray(otherMatchState.rawHeaders) ? otherMatchState.rawHeaders.slice() : [],
     rows: otherMatchState.rows,
     worksheetRows: otherMatchState.worksheetRows
    };
    nextState.importInfo.noMatchOthers = otherMatchState.noMatchOthers;
    nextState.importInfo.otherStats = otherMatchState.otherStats;

    const otherRotationState = pnpPipeline.buildOtherRotationState(nextState.importInfo.dataOtherTable, otherDict);
    nextState.importInfo.dataOtherTable = {
     rawHeaders: Array.isArray(otherRotationState.rawHeaders) ? otherRotationState.rawHeaders.slice() : [],
     rows: otherRotationState.rows,
     worksheetRows: otherRotationState.worksheetRows
    };
    nextState.importInfo.rotationOtherStats = otherRotationState.rotationStats;
    nextState.importInfo.rotationOStats = otherRotationState.rotationStats;
    nextState.importInfo.rotationO = otherRotationState.rotationStats.Stats_Rotation_Changed || 0;

    // Имя файла окончательно собираем уже после DataOther, как в макросе GenerateFileNameFromVariant.
    nextState.importInfo.infoD7 = pnpPipeline.generateFileNameFromVariant(
     nextState.importInfo.infoD5 || '',
     nextState.importInfo.infoD6 || '',
     infoD3,
     nextState.importInfo,
     nextState.importInfo.baseName || 'pnp_export_v300'
    );

    nextState.importInfo.dataPredExitTable = pnpPipeline.buildDataPredExitTableState(nextState.importInfo.dataOtherTable);

    // Проверка листа DataPredExit против вкладки "Warning" словаря Dict.xlsx -
    // выполняется после всех алгоритмов сопоставления (Resist/Capacitor/Other),
    // ничего не меняет и не прерывает выполнение. Если вкладки Warning нет в
    // используемом словаре (старые Dict.xlsx без неё) - просто считаем, что
    // предупреждений нет, не ломая остальной импорт.
    try {
      const warningDict = await pnpPipeline.loadWarningDictXlsxFile(dictXlsxPath);
      assertOperationNotCancelled();
      nextState.importInfo.warningCheckState = pnpPipeline.buildPredExitWarningCheckState(
        nextState.importInfo.dataPredExitTable,
        warningDict
      );
    } catch (warningCheckError) {
      assertOperationNotCancelled();
      nextState.importInfo.warningCheckState = { hasIssues: false, matches: [] };
    }

    nextState.importInfo.dataExitTable = pnpPipeline.buildDataExitTableState(nextState.importInfo.dataPredExitTable, nextState.importInfo);
    nextState.importInfo.sheetNames = ['Info', 'ImportedCSVTable', 'DataSet', 'DataSet2', 'DataResist', 'DataCapacitor', 'DataOther', 'DataPredExit', 'DataExit'];
    nextState.importInfo.activeSheet = 'DataExit';
  }
  // Мягкая проверка SETxx/VARIATION на исходной импортированной таблице (аналог
  // макросной CheckSetAndVariationValues) - выполняется всегда, независимо от
  // ветки applyFill, чтобы предупреждение показывалось и когда пользователь не
  // менял столбец SET вручную.
  nextState.importInfo.setVariationCheckState = pnpPipeline.getSetVariationValidationState(
    nextState.importInfo.rawTable,
    nextState.setColumnState && nextState.setColumnState.setColumnName
  );
  const exportXlsxFolder = String(payload && payload.exportXlsxFolder ? payload.exportXlsxFolder : '').trim();
  const xlsxPath = String(payload && payload.xlsxPath ? payload.xlsxPath : '').trim();
  const saveXlsxOnFill = Boolean(payload && payload.saveXlsxOnFill);
  const sourcePath = String(payload && payload.sourcePath ? payload.sourcePath : importInfo.sourcePath || '').trim();
  const baseName = String(
    payload && payload.baseName
      ? payload.baseName
      : (importInfo && (importInfo.infoD7 || importInfo.baseName))
  ).trim() || 'pnp_export_v300';
  let xlsxResult = null;
  let targetFolder = exportXlsxFolder;

  if (xlsxPath) {
    targetFolder = path.dirname(path.resolve(xlsxPath));
  }

  // XLSX на этапе заполнения SET сохраняем только по явному флагу, чтобы не плодить промежуточный файл.
  if (saveXlsxOnFill && targetFolder) {
    xlsxResult = await pnpPipeline.savePnpXlsxFile(targetFolder, baseName, nextState.importInfo, sourcePath, {
      dictXlsxPath: dictXlsxPath
    });

    if (xlsxResult && xlsxResult.path) {
      safeRecordGeneratedFilesHistory([xlsxResult], {
        section: 'P&P',
        action: 'savePnpXlsxFile'
      });
    }
  }

  assertOperationNotCancelled();
  return {
    exists: true,
    filePath: sourcePath,
    importInfo: nextState.importInfo,
    setColumnState: nextState.setColumnState,
    filledRowCount: nextState.filledRowCount,
    xlsx: xlsxResult,
    dict: payload && payload.dict ? payload.dict : null,
    stats: payload && payload.stats ? payload.stats : null
  };
}

async function savePnpState(payload) {
  clearOperationCancel();
  assertOperationNotCancelled();
  const state = payload && payload.state ? payload.state : payload || {};
  const filePath = path.resolve(String(payload && payload.filePath) || getPnpDefaultStatePath());
  const dict = state && state.dict
    ? pnpPipeline.normalizeDict(state.dict, {
        sourcePath: state.dictXlsxPath || getPnpRootDictXlsxPath(),
        sourceFile: path.basename(String(state.dictXlsxPath || getPnpRootDictXlsxPath())),
        mode: 'state'
      })
    : pnpPipeline.createEmptyDict({
        sourcePath: state.dictXlsxPath || getPnpRootDictXlsxPath(),
        sourceFile: path.basename(String(state.dictXlsxPath || getPnpRootDictXlsxPath())),
        mode: 'state'
      });
  assertOperationNotCancelled();
  const nextState = buildPnpState(dict, {
    mode: state.mode || 'dict',
    activeSheet: state.activeSheet || (state.pnp && state.pnp.activeSheet ? state.pnp.activeSheet : 'Info'),
    infoD3: state.infoD3 || (state.importInfo && state.importInfo.infoD3 ? state.importInfo.infoD3 : ''),
    infoD7: state.infoD7 || (state.importInfo && state.importInfo.infoD7 ? state.importInfo.infoD7 : ''),
    importCsvPath: normalizePnpImportCsvPathValue(state.importCsvPath || ''),
    exportXlsxFolder: state.exportXlsxFolder || '',
    exportFolder: state.exportFolder || getPnpDefaultExportFolder(),
    dictXlsxPath: normalizePnpDictPathValue(state.dictXlsxPath || ''),
    dictPath: normalizePnpDictPathValue(state.dictPath || state.dictXlsxPath || ''),
    statePath: filePath,
    importInfo: state.importInfo || (state.pnp && state.pnp.importInfo ? state.pnp.importInfo : null)
  });

  await pnpPipeline.saveStateFile(filePath, nextState);
  safeRecordGeneratedFilesHistory([{
    fileName: path.basename(filePath),
    path: filePath
  }], {
    section: 'P&P',
    action: 'savePnpState'
  });
  assertOperationNotCancelled();
  return {
    filePath,
    state: nextState,
    stats: pnpPipeline.getStats(dict)
  };
}

async function loadPnpState(payload) {
  clearOperationCancel();
  assertOperationNotCancelled();
  const filePath = path.resolve(String(payload && payload.filePath) || getPnpDefaultStatePath());
  const loadedState = await pnpPipeline.loadStateFile(filePath);
  assertOperationNotCancelled();

  if (loadedState) {
    const loadedDict = loadedState.dict
      ? pnpPipeline.normalizeDict(loadedState.dict, {
          sourcePath: loadedState.dictXlsxPath || getPnpRootDictXlsxPath(),
          sourceFile: path.basename(String(loadedState.dictXlsxPath || getPnpRootDictXlsxPath())),
          mode: 'state'
        })
      : pnpPipeline.createEmptyDict({
          sourcePath: loadedState.dictXlsxPath || getPnpRootDictXlsxPath(),
          sourceFile: path.basename(String(loadedState.dictXlsxPath || getPnpRootDictXlsxPath())),
          mode: 'state'
        });
    assertOperationNotCancelled();
    const nextState = buildPnpState(loadedDict, {
      mode: loadedState.mode || 'dict',
      activeSheet: loadedState.activeSheet || (loadedState.pnp && loadedState.pnp.activeSheet ? loadedState.pnp.activeSheet : 'Info'),
      infoD3: loadedState.infoD3 || (loadedState.importInfo && loadedState.importInfo.infoD3 ? loadedState.importInfo.infoD3 : ''),
      infoD7: loadedState.infoD7 || (loadedState.importInfo && loadedState.importInfo.infoD7 ? loadedState.importInfo.infoD7 : ''),
      importCsvPath: normalizePnpImportCsvPathValue(loadedState.importCsvPath || ''),
      exportXlsxFolder: loadedState.exportXlsxFolder || '',
      exportFolder: loadedState.exportFolder || getPnpDefaultExportFolder(),
      dictXlsxPath: normalizePnpDictPathValue(loadedState.dictXlsxPath || ''),
      dictPath: normalizePnpDictPathValue(loadedState.dictPath || loadedState.dictXlsxPath || ''),
      statePath: loadedState.statePath || filePath,
      importInfo: loadedState.importInfo || (loadedState.pnp && loadedState.pnp.importInfo ? loadedState.pnp.importInfo : null)
    });

    return {
      exists: true,
      filePath,
      state: nextState,
      dict: loadedDict,
      stats: pnpPipeline.getStats(loadedDict)
    };
  }

  const fallbackDict = pnpPipeline.createEmptyDict({
    sourcePath: '',
    sourceFile: '',
    mode: 'dict'
  });
  const fallbackState = buildPnpState(fallbackDict, {});

  return {
    exists: false,
    filePath,
    state: fallbackState,
    dict: fallbackDict,
    stats: pnpPipeline.getStats(fallbackDict)
  };
}

function readPrintDirectionTemplateData(buffer) {
  const pairs = PRINT_DIRECTION_PAIR_SPECS.map((pairSpec) => {
    const aRecord = chooseNumericRecord(findNumericCandidates(buffer, pairSpec.aId), pairSpec.validate);
    const bRecord = chooseNumericRecord(findNumericCandidates(buffer, pairSpec.bId), pairSpec.validate);

    return {
      pairName: pairSpec.pairName,
      aId: pairSpec.aId,
      bId: pairSpec.bId,
      aRecord,
      bRecord,
      aValue: aRecord ? aRecord.value : 0,
      bValue: bRecord ? bRecord.value : 0
    };
  });

  const totalA = pairs.reduce((sum, pair) => sum + Math.abs(pair.aValue || 0), 0);
  const totalB = pairs.reduce((sum, pair) => sum + Math.abs(pair.bValue || 0), 0);

  return {
    direction: totalA >= totalB ? 'A' : 'B',
    pairs
  };
}

function patchPrintDirectionSwapGroup(buffer, directionValue) {
  const templateDirection = readPrintDirectionTemplateData(buffer);
  const targetDirection = directionValue === 'A' ? 'A' : 'B';
  const patchedPairs = [];
  const skippedPairs = [];

  templateDirection.pairs.forEach((pair) => {
    if (!pair.aRecord || !pair.bRecord) {
      skippedPairs.push(pair.pairName);
      return;
    }

    const nextAValue = targetDirection === 'A' ? pair.aValue : pair.bValue;
    const nextBValue = targetDirection === 'A' ? pair.bValue : pair.aValue;

    buffer.writeDoubleLE(nextAValue, pair.aRecord.offset + 4);
    buffer.writeDoubleLE(nextBValue, pair.bRecord.offset + 4);
    patchedPairs.push(pair.pairName);
  });

  return {
    patchedPairs,
    skippedPairs,
    direction: targetDirection
  };
}

function patchPr1FieldValues(buffer, formValues) {
  const patchedFields = [];
  const skippedFields = [];

  TEMPLATE_NUMERIC_FIELD_SPECS.forEach((fieldSpec) => {
    const nextValue = parseNumericInput(formValues && formValues[fieldSpec.uiKey]);

    if (nextValue === null) {
      return;
    }

    const record = chooseNumericRecord(findNumericCandidates(buffer, fieldSpec.id), fieldSpec.validate);

    if (!record) {
      skippedFields.push(fieldSpec.uiKey);
      return;
    }

    buffer.writeDoubleLE(nextValue, record.offset + 4);
    patchedFields.push(fieldSpec.uiKey);
  });

  TEMPLATE_TOGGLE_FIELD_SPECS.forEach((fieldSpec) => {
    const templateValue = fieldSpec.toTemplateValue(formValues && formValues[fieldSpec.key]);

    if (!Number.isFinite(templateValue)) {
      return;
    }

    const record = chooseNumericRecord(findNumericCandidates(buffer, fieldSpec.id), fieldSpec.validate);

    if (!record) {
      skippedFields.push(fieldSpec.key);
      return;
    }

    buffer.writeDoubleLE(templateValue, record.offset + 4);
    patchedFields.push(fieldSpec.key);
  });

  if (formValues && Object.prototype.hasOwnProperty.call(formValues, 'comment')) {
    const commentOffset = buffer.indexOf(PR1_COMMENT_RECORD_PATTERN);

    if (commentOffset !== -1) {
      const commentBuffer = Buffer.alloc(PR1_COMMENT_MAX_LENGTH, 0x00);
      commentBuffer.write(sanitizeCommentValue(formValues.comment), 'ascii');
      commentBuffer.copy(buffer, commentOffset + 4);
      patchedFields.push('comment');
    } else {
      skippedFields.push('comment');
    }
  }

  if (formValues && Object.prototype.hasOwnProperty.call(formValues, 'printDirection')) {
    const printDirectionSummary = patchPrintDirectionSwapGroup(buffer, formValues.printDirection);

    if (printDirectionSummary.patchedPairs.length) {
      patchedFields.push('printDirection');
    }

    if (printDirectionSummary.skippedPairs.length) {
      skippedFields.push('printDirection');
    }
  }

  return {
    patchedFields,
    skippedFields
  };
}

async function readTemplateDefaults(folderPath, fileNames) {
  if (!fileNames.includes('template.PR1')) {
    return {
      exists: false,
      values: {},
      toggles: {},
      comment: ''
    };
  }

  const templatePath = path.join(folderPath, 'template.PR1');
  const buffer = await fs.readFile(templatePath);
  return readPr1TemplateDefaultsFromBuffer(buffer);
}

async function readPr1ProjectDefaults(filePath) {
  const buffer = await fs.readFile(filePath);
  const templateDefaults = readPr1TemplateDefaultsFromBuffer(buffer);
  const boardName = path.basename(filePath).replace(/\.(pr1)$/i, '');

  return {
    sourcePath: filePath,
    folderPath: path.dirname(filePath),
    boardName,
    templateDefaults
  };
}

if (ipcMain && typeof ipcMain.handle === 'function') {
  ipcMain.handle('asm:inspect-folder', async (_event, folderPath) => {
    return inspectFolder(folderPath);
  });

  ipcMain.handle('asm:check-folder-writable', async (_event, folderPath) => {
    return checkFolderWritable(folderPath);
  });

  ipcMain.handle('asm:get-app-meta', async () => {
    return APP_META;
  });

  ipcMain.handle('asm:get-generated-files-history', async (_event, payload) => {
    return queryGeneratedFilesHistory(payload || {});
  });

  ipcMain.handle('asm:save-generated-files-history', async (_event, payload) => {
    return exportGeneratedFilesHistoryCsv(payload || {});
  });

  ipcMain.handle('asm:open-generated-files-history-file', async (_event, payload) => {
    return openGeneratedFilesHistoryCsv(payload || {});
  });

  ipcMain.handle('asm:open-generated-files-history', async (_event, payload) => {
    return openGeneratedFilesHistoryWindow(payload || {});
  });

  ipcMain.handle('asm:clear-generated-files-history', async (event, payload) => {
    const senderWindow = event && event.sender ? BrowserWindow.fromWebContents(event.sender) : null;
    return clearGeneratedFilesHistory(payload || {}, senderWindow);
  });

  ipcMain.handle('asm:update-generated-files-history-theme', async (_event, payload) => {
    if (!generatedFilesHistoryWindow || generatedFilesHistoryWindow.isDestroyed()) {
      return { updated: false, skipped: true };
    }

    const theme = String(payload && payload.theme === 'light' ? 'light' : 'dark');
    generatedFilesHistoryWindow.webContents.send('asm:generated-files-history-theme-changed', { theme });
    return { updated: true, theme };
  });

  ipcMain.handle('asm:get-user-settings', async () => {
    return loadUserSettings();
  });

  ipcMain.handle('asm:save-user-settings', async (_event, payload) => {
    return saveUserSettings(payload || {});
  });

  ipcMain.handle('asm:request-operation-cancel', async () => {
    return requestOperationCancel();
  });

  ipcMain.handle('asm:check-for-updates', async (_event, payload) => {
    return checkForUpdates(Boolean(payload && payload.autoDownload));
  });

  ipcMain.handle('asm:download-update', async () => {
    if (!app.isPackaged) {
      return {
        skipped: true,
        message: 'Загрузка обновлений доступна только в собранной версии приложения.'
      };
    }

    await autoUpdater.downloadUpdate();
    return {
      started: true
    };
  });

  ipcMain.handle('asm:install-update', async () => {
    if (!app.isPackaged) {
      return {
        skipped: true,
        message: 'Установка обновления доступна только в собранной версии приложения.'
      };
    }

    autoUpdater.quitAndInstall();
    return {
      started: true
    };
  });

  ipcMain.handle('asm:open-folder', async (_event, folderPath) => {
    const resolvedPath = normalizeFolderPath(folderPath);
    const result = await shell.openPath(resolvedPath);

    if (result) {
      throw new Error(result);
    }

    return { path: resolvedPath, opened: true };
  });

  ipcMain.handle('asm:open-file', async (_event, filePath) => {
    return openFileInDefaultApp(filePath);
  });

  ipcMain.handle('asm:open-help-pdf', async () => {
    return openFileInDefaultApp(getHelpPdfPath());
  });

  ipcMain.handle('asm:save-project-json', async (_event, payload) => {
    return saveProjectSnapshotData(payload || {});
  });

  ipcMain.handle('asm:save-aoi-file', async (_event, payload) => {
    const targetFolder = normalizeFolderPath(payload && payload.targetFolder);
    const boardName = normalizeProjectFileStem(payload && payload.boardName);
    const content = String((payload && payload.content) || '');

    if (!boardName) {
      throw new Error('Нужно заполнить поле "Название платы".');
    }

    await ensureTargetFolder(targetFolder);

    // Для AOI-описания всегда добавляем суффикс, чтобы файл было легко отличить от других TXT.
    const fileName = `${boardName}_описание.txt`;
    const targetPath = path.join(targetFolder, fileName);
    await fs.writeFile(targetPath, content, 'utf8');

    safeRecordGeneratedFilesHistory([{
      fileName,
      path: targetPath
    }], {
      section: 'АОИ',
      action: 'saveAoiFile'
    });

    return {
      fileName,
      path: targetPath
    };
  });

  ipcMain.handle('asm:create-aoi-project-from-txt', async (_event, payload) => {
    return createAoiProjectFromTxt(payload || {});
  });

  ipcMain.handle('asm:load-pr1-project', async (_event, payload) => {
    const sourceFolder = normalizeFolderPath(payload && payload.sourceFolder);
    const selection = await dialog.showOpenDialog(mainWindow, {
      title: 'Выберите PR1 файл проекта',
      defaultPath: sourceFolder,
      properties: ['openFile'],
      filters: [{ name: 'PR1 files', extensions: ['pr1'] }]
    });

    if (selection.canceled || !selection.filePaths.length) {
      return { canceled: true };
    }

    return readPr1ProjectDefaults(selection.filePaths[0]);
  });

  ipcMain.handle('asm:load-workspace-data', async (_event, folderPath) => {
    const folder = await inspectFolder(folderPath);
    const projectNames = extractProjectNames(folder.files);
    const templateFolder = await inspectFolder(getTemplateAssetsFolder());
    const knownMapSummary = templateFolder.exists
      ? await readKnownMapSummary(templateFolder.path, templateFolder.files)
      : {
          exists: false,
          totalEntries: 0,
          namedEntries: 0,
          groupCount: 0
        };
    const templateDefaults = templateFolder.exists
      ? await readTemplateDefaults(templateFolder.path, templateFolder.files)
      : {
          exists: false,
          values: {},
          toggles: {},
          comment: ''
        };

    return {
      folder,
      projectNames,
      knownMapSummary,
      templateDefaults,
      templateFolder
    };
  });

  ipcMain.handle('asm:generate-project-files', async (_event, payload) => {
    return saveGeneratedProjectFiles(payload || {});
  });

  ipcMain.handle('asm:pnp-import-csv', async (_event, payload) => {
    return withLoggedErrors('asm:pnp-import-csv', () => importPnpCsv(payload || {}), getPnpErrorDetails)(_event, payload);
  });

  ipcMain.handle('asm:pnp-load-dict', async (_event, payload) => {
    return withLoggedErrors('asm:pnp-load-dict', () => loadPnpDict(payload || {}), getPnpErrorDetails)(_event, payload);
  });

  ipcMain.handle('asm:pnp-export-files', async (_event, payload) => {
    return withLoggedErrors('asm:pnp-export-files', () => exportPnpFiles(payload || {}), getPnpErrorDetails)(_event, payload);
  });

  ipcMain.handle('asm:pnp-show-stats-window', async (_event, payload) => {
    return withLoggedErrors('asm:pnp-show-stats-window', () => openPnpStatsWindow(payload || {}, false), getPnpErrorDetails)(_event, payload);
  });

  ipcMain.handle('asm:pnp-toggle-stats-window', async (_event, payload) => {
    return withLoggedErrors('asm:pnp-toggle-stats-window', () => openPnpStatsWindow(payload || {}, true), getPnpErrorDetails)(_event, payload);
  });

  ipcMain.handle('asm:pnp-refresh-stats-window', async (_event, payload) => {
    return withLoggedErrors('asm:pnp-refresh-stats-window', () => refreshPnpStatsWindow(payload || {}), getPnpErrorDetails)(_event, payload);
  });

  ipcMain.handle('asm:pnp-export-txt-files', async (_event, payload) => {
    return withLoggedErrors('asm:pnp-export-txt-files', () => exportPnpTxtFiles(payload || {}), getPnpErrorDetails)(_event, payload);
  });

  ipcMain.handle('asm:pnp-fill-set-column', async (_event, payload) => {
    return withLoggedErrors('asm:pnp-fill-set-column', () => fillPnpSetColumn(payload || {}), getPnpErrorDetails)(_event, payload);
  });

  ipcMain.handle('asm:pnp-save-state', async (_event, payload) => {
    return withLoggedErrors('asm:pnp-save-state', () => savePnpState(payload || {}), getPnpErrorDetails)(_event, payload);
  });

  ipcMain.handle('asm:pnp-load-state', async (_event, payload) => {
    return withLoggedErrors('asm:pnp-load-state', () => loadPnpState(payload || {}), getPnpErrorDetails)(_event, payload);
  });

  ipcMain.handle('asm:save-project-state', async (_event, payload) => {
    return withLoggedErrors('asm:save-project-state', () => saveProjectState(payload || {}), getPnpErrorDetails)(_event, payload);
  });
}

// --- Парольная защита запуска (license.dat) --------------------------------
// Подробности логики - в licenseGate.js. Здесь только интеграция с Electron:
// окно ввода пароля и диалог отказа. Программа НИКОГДА не предлагает создать
// или сбросить пароль сама - это намеренное решение (см. license-tools/README.md).

function getLicenseFilePath() {
  return path.join(app.getPath('userData'), LICENSE_FILE_NAME);
}

async function loadLicenseRecord() {
  try {
    const raw = await fs.readFile(getLicenseFilePath(), 'utf8');
    return JSON.parse(raw);
  } catch (error) {
    return null;
  }
}

function showLicenseBlockedDialog(message) {
  dialog.showMessageBoxSync({
    type: 'error',
    title: 'SMT PRO GEN',
    message: 'Доступ к программе ограничен.',
    detail: message,
    buttons: ['Закрыть']
  });
}

function createLicenseLockWindow() {
  return new BrowserWindow({
    width: 420,
    height: 300,
    resizable: false,
    minimizable: false,
    maximizable: false,
    fullscreenable: false,
    autoHideMenuBar: true,
    title: 'SMT PRO GEN',
    icon: path.join(__dirname, 'assets', 'asm-icon.ico'),
    backgroundColor: '#0A0E18',
    show: false,
    webPreferences: {
      preload: path.join(__dirname, 'license-preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });
}

// Показывает окно ввода пароля и ждет либо успешного ввода, либо закрытия
// окна пользователем (тогда программа не запускается).
function promptForPassword(record) {
  return new Promise((resolve) => {
    const lockWindow = createLicenseLockWindow();
    let unlocked = false;

    const handlePasswordAttempt = async (_event, password) => {
      const result = licenseGate.verifyPassword(record, password);
      if (result.ok) {
        unlocked = true;
        ipcMain.removeHandler('license:verify-password');
        lockWindow.close();
        resolve(true);
      }
      return result;
    };

    ipcMain.handle('license:verify-password', handlePasswordAttempt);

    lockWindow.on('closed', () => {
      if (!unlocked) {
        try {
          ipcMain.removeHandler('license:verify-password');
        } catch (_error) {
          // Обработчик уже снят - ничего не делаем.
        }
        resolve(false);
      }
    });

    lockWindow.loadFile(path.join(__dirname, 'license-lock.html'));
    lockWindow.once('ready-to-show', () => {
      lockWindow.show();
    });
  });
}

// Главная точка входа проверки доступа. Возвращает true, если можно
// продолжать запуск программы, иначе false (программа должна завершиться).
async function runLicenseGate() {
  const record = await loadLicenseRecord();

  if (!record || !licenseGate.isRecordSignatureValid(record)) {
    showLicenseBlockedDialog('Обратитесь к администратору программы.');
    return false;
  }

  if (licenseGate.isExpired(record)) {
    showLicenseBlockedDialog('Срок действия доступа истёк. Обратитесь к администратору программы.');
    return false;
  }

  return promptForPassword(record);
}

// Создаем главное окно и загружаем в него текущую HTML-страницу формы.
function createWindow() {
  // Главное окно реально создается - дальше закрытие всех окон должно
  // завершать приложение как обычно.
  suppressWindowAllClosedQuit = false;

  const windowRef = new BrowserWindow({
    width: 1600,
    height: 980,
    minWidth: 1080,
    minHeight: 800,
    autoHideMenuBar: true,
    title: 'SMT PRO GEN',
    icon: path.join(__dirname, 'assets', 'asm-icon.ico'),
    backgroundColor: '#0A0E18',
    show: false,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  mainWindow = windowRef;
  mainWindow.setTitle('SMT PRO GEN');
  mainWindow.webContents.on('page-title-updated', (event) => {
    // Не даем заголовку страницы перезаписать имя окна приложения.
    event.preventDefault();
    mainWindow.setTitle('SMT PRO GEN');
  });
  mainWindow.loadFile(path.join(__dirname, 'asm_generator_form_v9.html'));
  mainWindow.webContents.once('did-finish-load', () => {
    mainWindow.setTitle('SMT PRO GEN');
  });
  mainWindow.once('ready-to-show', () => {
    mainWindow.show();
  });
  mainWindow.on('closed', () => {
    if (pnpStatsWindow && !pnpStatsWindow.isDestroyed()) {
      pnpStatsWindow.close();
    }
    if (generatedFilesHistoryWindow && !generatedFilesHistoryWindow.isDestroyed()) {
      generatedFilesHistoryWindow.close();
    }
    if (mainWindow === windowRef) {
      mainWindow = null;
    }
  });
}

if (app && typeof app.whenReady === 'function') {
  process.on('uncaughtException', (error) => {
    void appendErrorsLog('process:uncaughtException', error);
  });

  process.on('unhandledRejection', (reason) => {
    const error = reason instanceof Error ? reason : new Error(String(reason || 'Неизвестная причина отклонения'));
    void appendErrorsLog('process:unhandledRejection', error);
  });

  app.whenReady().then(async () => {
    const licenseGranted = licenseGateEnabled ? await runLicenseGate() : true;
    if (!licenseGranted) {
      app.quit();
      return;
    }

    configureAutoUpdater();
    loadUserSettings().finally(() => {
      createWindow();
      if (mainWindow) {
        mainWindow.webContents.once('did-finish-load', () => {
          if (userSettings.autoUpdate) {
            checkForUpdates(true).catch((error) => {
              sendUpdateEvent({
                type: 'error',
                message: error && error.message ? error.message : 'Не удалось проверить обновления.'
              });
            });
          }
        });
      }
    });

    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) {
        createWindow();
      }
    });
  });

  app.on('window-all-closed', () => {
    // Пока идет проверка пароля (нет ни одного "настоящего" окна), закрытие
    // окна ввода пароля не должно завершать приложение раньше времени -
    // см. suppressWindowAllClosedQuit и createWindow().
    if (suppressWindowAllClosedQuit) {
      return;
    }
    if (process.platform !== 'darwin') {
      app.quit();
    }
  });

  app.on('before-quit', () => {
    if (generatedFilesHistoryWindow && !generatedFilesHistoryWindow.isDestroyed()) {
      generatedFilesHistoryWindow.close();
    }
    closeGeneratedFilesHistoryDb();
  });
}

module.exports = {
  findNumericCandidates,
  chooseNumericRecord,
  readTemplateComment,
  patchPr1FieldValues,
  sanitizeCommentValue,
  ensureTargetFolder
};
