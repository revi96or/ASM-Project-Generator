/**
 * Описание: Разовая сборка инсталлятора БЕЗ парольной защиты запуска.
 * Версия: 3.8.1
 * Автор: Новожилов Артем
 *
 * Зачем этот файл: основная ветка/рабочая копия проекта всегда хранит
 * license-gate-config.json с enabled:true (пароль включен "по умолчанию").
 * Вместо того чтобы вести отдельную git-ветку без пароля (риск разъехаться
 * с основной веткой со временем), этот скрипт временно:
 *   1) ставит enabled:false в license-gate-config.json,
 *   2) пересобирает обфусцированную копию licenseGate.obfuscated.js
 *      (npm run build:license) - она все равно нужна main.js при
 *      app.isPackaged, даже если сама проверка потом не вызывается,
 *   3) запускает electron-builder (nsis, x64),
 *   4) в любом случае (успех или ошибка) возвращает enabled обратно в true,
 *      чтобы рабочая копия осталась "защищенной версией по умолчанию".
 *
 * Запуск: npm run dist:installer:nopass
 * Результат: dist/SMT_Pro_Gen-<version>-setup.exe без запроса пароля при
 * запуске программы. Обычный "защищенный" инсталлятор по-прежнему собирается
 * через npm run dist:installer.
 */

const fs = require('fs');
const path = require('path');
const { spawnSync } = require('child_process');

const rootDir = path.join(__dirname, '..');
const configPath = path.join(rootDir, 'license-gate-config.json');

function readConfig() {
  return JSON.parse(fs.readFileSync(configPath, 'utf8'));
}

function writeConfig(config) {
  fs.writeFileSync(configPath, JSON.stringify(config, null, 2) + '\n', 'utf8');
}

function run(command, args) {
  const result = spawnSync(command, args, { cwd: rootDir, stdio: 'inherit', shell: true });
  if (result.status !== 0) {
    throw new Error(`Команда "${command} ${args.join(' ')}" завершилась с ошибкой (код ${result.status}).`);
  }
}

const originalConfig = readConfig();

try {
  console.log('[build-installer-nopass] Временно отключаю парольную защиту (license-gate-config.json)...');
  writeConfig({ ...originalConfig, enabled: false });

  console.log('[build-installer-nopass] Пересобираю licenseGate.obfuscated.js...');
  run('node', ['scripts/build-license-dist.js']);

  console.log('[build-installer-nopass] Собираю инсталлятор (electron-builder --win nsis --x64)...');
  run('npx', ['electron-builder', '--win', 'nsis', '--x64']);

  console.log('[build-installer-nopass] Готово: инсталлятор собран БЕЗ парольной защиты.');
} finally {
  console.log('[build-installer-nopass] Возвращаю парольную защиту обратно (enabled:true)...');
  writeConfig(originalConfig);
}
