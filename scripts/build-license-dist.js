/**
 * Описание: Генерирует обфусцированную версию licenseGate.js для установщика.
 * Версия: 3.8.1
 * Автор: Новожилов Артем
 *
 * Читает исходный licenseGate.js (понятный, читаемый код в git) и создаёт
 * licenseGate.obfuscated.js - именно этот файл подключается внутри собранной
 * программы (main.js выбирает файл по app.isPackaged). licenseGate.obfuscated.js
 * не хранится в git (см. .gitignore) - он всегда пересобирается перед
 * упаковкой установщика через npm run build:license.
 */

const fs = require('fs');
const path = require('path');
const JavaScriptObfuscator = require('javascript-obfuscator');

const sourcePath = path.join(__dirname, '..', 'licenseGate.js');
const outputPath = path.join(__dirname, '..', 'licenseGate.obfuscated.js');

const sourceCode = fs.readFileSync(sourcePath, 'utf8');

const obfuscationResult = JavaScriptObfuscator.obfuscate(sourceCode, {
  compact: true,
  controlFlowFlattening: true,
  controlFlowFlatteningThreshold: 1,
  deadCodeInjection: true,
  deadCodeInjectionThreshold: 0.4,
  stringArray: true,
  stringArrayEncoding: ['rc4'],
  stringArrayThreshold: 1,
  splitStrings: true,
  splitStringsChunkLength: 5,
  identifierNamesGenerator: 'hexadecimal',
  renameGlobals: false,
  selfDefending: true
  // disableConsoleOutput намеренно НЕ включен: эта опция обфускатора патчит
  // глобальный console на уровне всего процесса, а не только этого модуля -
  // в Electron main.js это отключило бы всё логирование приложения.
});

const obfuscatedCode = obfuscationResult.getObfuscatedCode();
fs.writeFileSync(outputPath, obfuscatedCode, 'utf8');

console.log('licenseGate.obfuscated.js создан (' + obfuscatedCode.length + ' байт).');
