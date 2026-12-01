/**
 * Описание: Собирает автономный generate-license.exe (Windows) - утилиту
 *           для создания/смены пароля license.dat, которая НЕ требует
 *           установленного Node.js на целевом компьютере.
 * Версия: 3.8.1
 * Автор: Новожилов Артем
 *
 * Использует встроенный в Node.js механизм Single Executable Application
 * (node --experimental-sea-config) + postject. Шаги:
 *   1. esbuild собирает license-tools/generate-license.js и его зависимость
 *      licenseGate.js в один файл (generate-license.bundle.cjs).
 *   2. node --experimental-sea-config создает "blob" (generate-license.blob)
 *      из этого файла.
 *   3. Локальный node.exe копируется в license-tools/generate-license.exe.
 *   4. postject "вшивает" blob внутрь скопированного node.exe.
 *
 * Результат - license-tools/generate-license.exe - хранится в git (см.
 * .gitignore, там есть исключение из общего правила "*.exe"), чтобы ключ
 * можно было сгенерировать на ЛЮБОМ Windows-компьютере без установки Node.js
 * (см. license-tools/README.md, раздел "забыл пароль").
 *
 * Запуск: npm run build:license-exe
 */

const fs = require('fs');
const path = require('path');
const os = require('os');
const { execFileSync } = require('child_process');

const rootDir = path.join(__dirname, '..');
const toolsDir = path.join(rootDir, 'license-tools');

const bundlePath = path.join(toolsDir, 'generate-license.bundle.cjs');
const blobPath = path.join(toolsDir, 'generate-license.blob');
const seaConfigPath = path.join(toolsDir, 'sea-config.json');
const exePath = path.join(toolsDir, 'generate-license.exe');

function run(command, args) {
  console.log('> ' + command + ' ' + args.join(' '));
  execFileSync(command, args, { stdio: 'inherit', cwd: rootDir });
}

// 1. Собираем generate-license.js и licenseGate.js в один файл без require().
run(process.execPath, [
  path.join(rootDir, 'node_modules', 'esbuild', 'bin', 'esbuild'),
  'license-tools/generate-license.js',
  '--bundle',
  '--platform=node',
  '--outfile=' + bundlePath
]);

// 2. sea-config.json должен лежать рядом с bundle (пути в нем относительные).
fs.writeFileSync(
  seaConfigPath,
  JSON.stringify(
    {
      main: 'generate-license.bundle.cjs',
      output: 'generate-license.blob',
      disableExperimentalSEAWarning: true
    },
    null,
    2
  ) + '\n',
  'utf8'
);

// Пути в sea-config.json заданы относительно текущей папки запуска, а не
// расположения самого файла - поэтому запускаем именно из license-tools/.
console.log('> node --experimental-sea-config sea-config.json  (cwd=license-tools)');
execFileSync(process.execPath, ['--experimental-sea-config', 'sea-config.json'], {
  stdio: 'inherit',
  cwd: toolsDir
});

// 3. Копируем локальный node.exe как основу будущего generate-license.exe.
fs.copyFileSync(process.execPath, exePath);

// 4. Внедряем blob в скопированный node.exe через postject.
run(process.execPath, [
  path.join(rootDir, 'node_modules', 'postject', 'dist', 'cli.js'),
  path.join('license-tools', 'generate-license.exe'),
  'NODE_SEA_BLOB',
  path.join('license-tools', 'generate-license.blob'),
  '--sentinel-fuse',
  'NODE_SEA_FUSE_fce680ab2cc467b6e072b8b5df1996b2',
  '--overwrite'
]);

// Промежуточные файлы больше не нужны - в git идет только сам .exe.
fs.rmSync(bundlePath, { force: true });
fs.rmSync(blobPath, { force: true });
fs.rmSync(seaConfigPath, { force: true });

console.log('');
console.log('license-tools/generate-license.exe собран (' + fs.statSync(exePath).size + ' байт).');
console.log('Используется локальный Node.js (' + process.version + ', ' + os.platform() + '-' + os.arch() + ').');
