/**
 * Описание: Служебный генератор файла лицензии (license.dat) для SMT Pro Gen.
 * Версия: 3.8.1
 * Автор: Новожилов Артем
 *
 * ЭТОТ СКРИПТ НЕ ВХОДИТ В УСТАНОВЩИК (исключен из package.json -> build.files).
 * Им вы сами создаёте и меняете пароль доступа и (необязательно) срок
 * действия программы. Подробная инструкция - в license-tools/README.md.
 *
 * Запуск (из корня проекта, где лежит package.json):
 *   node license-tools/generate-license.js
 *
 * Можно сразу указать параметры, не отвечая на вопросы в консоли:
 *   node license-tools/generate-license.js --password=МойПароль123
 *   node license-tools/generate-license.js --password=МойПароль123 --expires=2027-12-31
 *   node license-tools/generate-license.js --password=МойПароль123 --expires=
 *   node license-tools/generate-license.js --password=МойПароль123 --out="D:\license.dat"
 *
 * По умолчанию файл сохраняется туда, где его ищет установленная программа:
 *   %APPDATA%\asm_project_generator\license.dat
 * (то есть обычно C:\Users\<Имя>\AppData\Roaming\asm_project_generator\license.dat)
 *
 * Перезапуск скрипта с новым паролем просто перезаписывает license.dat -
 * удалять старый файл не нужно (и не поможет: без этого скрипта доступ не
 * восстановить, см. license-tools/README.md).
 */

const fs = require('fs');
const path = require('path');
const os = require('os');
const readline = require('readline');
const licenseGate = require('../licenseGate');

function parseArgs(argv) {
  const args = {};
  argv.forEach((item) => {
    const match = /^--([^=]+)=(.*)$/.exec(item);
    if (match) {
      args[match[1]] = match[2];
    }
  });
  return args;
}

function ask(question) {
  const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
  return new Promise((resolve) => {
    rl.question(question, (answer) => {
      rl.close();
      resolve(answer);
    });
  });
}

// Путь по умолчанию совпадает с app.getPath('userData') для имени пакета
// "asm_project_generator" (см. package.json -> "name" и main.js).
function getDefaultLicensePath() {
  return path.join(os.homedir(), 'AppData', 'Roaming', 'asm_project_generator', 'license.dat');
}

async function main() {
  const args = parseArgs(process.argv.slice(2));

  let password = args.password;
  if (password === undefined) {
    password = await ask('Новый пароль доступа: ');
  }
  if (!password) {
    console.error('Ошибка: пароль не может быть пустым.');
    process.exitCode = 1;
    return;
  }

  let expiresAtRaw = args.expires;
  if (expiresAtRaw === undefined) {
    expiresAtRaw = await ask('Срок действия в формате ГГГГ-ММ-ДД (Enter - без срока): ');
  }
  const expiresAt = String(expiresAtRaw || '').trim();
  if (expiresAt && !/^\d{4}-\d{2}-\d{2}$/.test(expiresAt)) {
    console.error('Ошибка: неверный формат даты. Используйте ГГГГ-ММ-ДД, например 2027-12-31.');
    process.exitCode = 1;
    return;
  }

  const outPath = args.out ? path.resolve(args.out) : getDefaultLicensePath();
  const record = licenseGate.createLicenseRecord(password, expiresAt || null);

  fs.mkdirSync(path.dirname(outPath), { recursive: true });
  fs.writeFileSync(outPath, JSON.stringify(record, null, 2), 'utf8');

  console.log('');
  console.log('Готово! Файл лицензии сохранён:');
  console.log('  ' + outPath);
  console.log(expiresAt ? ('Срок действия до: ' + expiresAt + ' включительно.') : 'Без срока действия.');
  console.log('');
  console.log('Запустите SMT Pro Gen и введите новый пароль.');
}

main();
