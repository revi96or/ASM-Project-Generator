/**
 * Описание: Проверка доступа к программе (пароль при запуске + срок действия).
 * Версия: 3.8.1
 * Автор: Новожилов Артем
 *
 * Файл лицензии (license.dat, хранится в папке профиля пользователя) содержит
 * ТОЛЬКО:
 *  - случайную соль и PBKDF2-хэш пароля (сам пароль нигде не сохраняется);
 *  - необязательную дату окончания действия (expiresAt, формат ГГГГ-ММ-ДД);
 *  - подпись (HMAC-SHA256) всех полей на секретном ключе APP_SECRET, который
 *    "вшит" в программу.
 *
 * Подпись защищает от ручного редактирования файла: если кто-то откроет
 * license.dat и поправит, например, дату expiresAt или hashHex, подпись
 * перестанет совпадать и файл будет считаться недействительным - то есть
 * подделать файл без знания APP_SECRET нельзя.
 *
 * В собранной программе (установщике) этот файл заменяется обфусцированной
 * версией licenseGate.obfuscated.js (см. scripts/build-license-dist.js) -
 * main.js сам выбирает, какой из двух подключать (app.isPackaged). Это
 * усложняет чтение APP_SECRET из установленной программы, но не делает
 * это невозможным - подробности см. license-tools/README.md.
 *
 * ВАЖНО: этот модуль и главный процесс (main.js) НЕ предоставляют никакого
 * способа создать или сбросить пароль из самой программы. Если license.dat
 * отсутствует, повреждён, подделан или просрочен - приложение должно просто
 * отказать в запуске с общим сообщением. Единственный способ создать или
 * сменить пароль/срок действия - отдельный скрипт
 * license-tools/generate-license.js, который не входит в установщик и
 * доступен только тому, у кого есть эта копия репозитория.
 */

const crypto = require('crypto');

// Секретный ключ для подписи файла лицензии. Общий для programm (licenseGate.js
// / licenseGate.obfuscated.js) и генератора (license-tools/generate-license.js),
// поэтому созданный генератором файл всегда проходит проверку подписи.
const APP_SECRET = '4959f51b36075996f877e4e8072c256242b2baaa14586fc1fd6c75171ea76940';

const PBKDF2_ITERATIONS = 310000;
const PBKDF2_KEYLEN = 32;
const PBKDF2_DIGEST = 'sha256';

// Считаем PBKDF2-хэш пароля на заданной соли (соль передается в hex-виде).
function pbkdf2Hash(password, saltHex) {
  return crypto
    .pbkdf2Sync(String(password == null ? '' : password), Buffer.from(String(saltHex || ''), 'hex'), PBKDF2_ITERATIONS, PBKDF2_KEYLEN, PBKDF2_DIGEST)
    .toString('hex');
}

// Подпись считается только по значимым полям - порядок ключей фиксирован,
// чтобы подпись не зависела от порядка свойств в JSON-файле.
function computeSignature(record) {
  const payload = JSON.stringify({
    saltHex: String((record && record.saltHex) || ''),
    hashHex: String((record && record.hashHex) || ''),
    expiresAt: (record && record.expiresAt) || null
  });
  return crypto.createHmac('sha256', APP_SECRET).update(payload).digest('hex');
}

// Сравнение в постоянное время, чтобы не утекало через тайминг совпадение байт.
function timingSafeEqualHex(expectedHex, actualHex) {
  const expectedBuffer = Buffer.from(String(expectedHex || ''), 'hex');
  const actualBuffer = Buffer.from(String(actualHex || ''), 'hex');
  if (expectedBuffer.length === 0 || expectedBuffer.length !== actualBuffer.length) {
    return false;
  }
  return crypto.timingSafeEqual(expectedBuffer, actualBuffer);
}

// Создает новую запись лицензии: соль, хэш пароля и подпись. Используется
// только генератором (license-tools/generate-license.js), никогда - самим
// приложением.
function createLicenseRecord(password, expiresAt) {
  const saltHex = crypto.randomBytes(16).toString('hex');
  const hashHex = pbkdf2Hash(password, saltHex);
  const record = {
    saltHex,
    hashHex,
    expiresAt: expiresAt || null
  };
  record.signatureHex = computeSignature(record);
  return record;
}

// Проверяет, что запись не была подделана/повреждена (подпись совпадает).
function isRecordSignatureValid(record) {
  if (!record || typeof record !== 'object') {
    return false;
  }
  if (!record.saltHex || !record.hashHex || !record.signatureHex) {
    return false;
  }
  return timingSafeEqualHex(computeSignature(record), record.signatureHex);
}

// Проверяет срок действия. Запись без expiresAt считается бессрочной.
// Некорректная дата трактуется как просроченная (на случай порчи файла).
function isExpired(record) {
  if (!record || !record.expiresAt) {
    return false;
  }
  const expiresAtMs = Date.parse(`${record.expiresAt}T23:59:59`);
  if (Number.isNaN(expiresAtMs)) {
    return true;
  }
  return Date.now() > expiresAtMs;
}

// Главная проверка пароля: подпись -> срок действия -> сам пароль.
function verifyPassword(record, password) {
  if (!isRecordSignatureValid(record)) {
    return { ok: false, reason: 'invalid' };
  }
  if (isExpired(record)) {
    return { ok: false, reason: 'expired' };
  }
  const candidateHashHex = pbkdf2Hash(password, record.saltHex);
  if (!timingSafeEqualHex(record.hashHex, candidateHashHex)) {
    return { ok: false, reason: 'wrong-password' };
  }
  return { ok: true, reason: 'ok', expiresAt: record.expiresAt || null };
}

module.exports = {
  createLicenseRecord,
  isRecordSignatureValid,
  isExpired,
  verifyPassword
};
