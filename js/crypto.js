(function (global) {
  'use strict';

  var PatientApp = global.PatientApp = global.PatientApp || {};

  var ENVELOPE_FORMAT = 'patient-registry-e2ee-v1';
  var DEFAULT_ITERATIONS = 250000;

  function isSupported() {
    return Boolean(
      global.crypto &&
      global.crypto.subtle &&
      typeof global.TextEncoder === 'function' &&
      typeof global.TextDecoder === 'function'
    );
  }

  function bytesToBase64(bytes) {
    var arr = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    var chunkSize = 8192;
    var binary = '';
    for (var i = 0; i < arr.length; i += chunkSize) {
      var chunk = arr.subarray(i, Math.min(i + chunkSize, arr.length));
      binary += String.fromCharCode.apply(null, chunk);
    }
    return global.btoa(binary);
  }

  function base64ToBytes(b64) {
    var binary = global.atob(String(b64 || ''));
    var bytes = new Uint8Array(binary.length);
    for (var i = 0; i < binary.length; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    return bytes;
  }

  function toUrlSafeBase64(bytes) {
    return bytesToBase64(bytes)
      .replace(/\+/g, '-')
      .replace(/\//g, '_')
      .replace(/=+$/g, '');
  }

  function fromUrlSafeBase64(str) {
    var s = String(str || '').trim().replace(/-/g, '+').replace(/_/g, '/');
    while (s.length % 4 !== 0) {
      s += '=';
    }
    return base64ToBytes(s);
  }

  async function deriveKey(passphrase, saltBytes, iterations) {
    var iter = iterations || DEFAULT_ITERATIONS;
    var enc = new global.TextEncoder();
    var baseKey = await global.crypto.subtle.importKey(
      'raw',
      enc.encode(passphrase),
      { name: 'PBKDF2' },
      false,
      ['deriveKey']
    );

    return global.crypto.subtle.deriveKey(
      {
        name: 'PBKDF2',
        salt: saltBytes,
        iterations: iter,
        hash: 'SHA-256'
      },
      baseKey,
      { name: 'AES-GCM', length: 256 },
      false,
      ['encrypt', 'decrypt']
    );
  }

  async function encryptState(stateObj, passphrase) {
    if (!isSupported()) {
      throw new Error('Браузер не підтримує Web Crypto API (потрібен HTTPS або сучасний браузер).');
    }
    if (!passphrase || String(passphrase).length < 4) {
      throw new Error('Вкажіть пароль шифрування (щонайменше 4 символи).');
    }

    var enc = new global.TextEncoder();
    var salt = global.crypto.getRandomValues(new Uint8Array(16));
    var iv = global.crypto.getRandomValues(new Uint8Array(12));
    var key = await deriveKey(String(passphrase), salt, DEFAULT_ITERATIONS);

    var plaintextBytes = enc.encode(JSON.stringify(stateObj));
    var cipherBuf = await global.crypto.subtle.encrypt(
      { name: 'AES-GCM', iv: iv },
      key,
      plaintextBytes
    );

    return {
      format: ENVELOPE_FORMAT,
      kdf: 'PBKDF2-SHA256',
      iterations: DEFAULT_ITERATIONS,
      alg: 'AES-256-GCM',
      salt: bytesToBase64(salt),
      iv: bytesToBase64(iv),
      ciphertext: bytesToBase64(new Uint8Array(cipherBuf)),
      revision: (stateObj && typeof stateObj.revision === 'number') ? stateObj.revision : 0,
      updatedAt: (stateObj && stateObj.updatedAt) || new Date().toISOString()
    };
  }

  async function decryptState(envelope, passphrase) {
    if (!isSupported()) {
      throw new Error('Браузер не підтримує Web Crypto API (потрібен HTTPS або сучасний браузер).');
    }
    if (!envelope || envelope.format !== ENVELOPE_FORMAT) {
      throw new Error('Невідомий формат зашифрованого файлу.');
    }
    if (!passphrase) {
      throw new Error('Вкажіть пароль шифрування.');
    }

    try {
      var salt = base64ToBytes(envelope.salt);
      var iv = base64ToBytes(envelope.iv);
      var ciphertext = base64ToBytes(envelope.ciphertext);
      var iterations = envelope.iterations || DEFAULT_ITERATIONS;

      var key = await deriveKey(String(passphrase), salt, iterations);
      var plainBuf = await global.crypto.subtle.decrypt(
        { name: 'AES-GCM', iv: iv },
        key,
        ciphertext
      );

      var dec = new global.TextDecoder();
      var jsonStr = dec.decode(plainBuf);
      return JSON.parse(jsonStr);
    } catch (err) {
      throw new Error('Невірний пароль шифрування або пошкоджені дані');
    }
  }

  function encodeSetupCode(config) {
    var payload = {
      v: 1,
      token: String((config && config.token) || '').trim(),
      gistId: String((config && config.gistId) || '').trim(),
      passphrase: String((config && config.passphrase) || '')
    };
    var enc = new global.TextEncoder();
    return 'PATSYNC1:' + toUrlSafeBase64(enc.encode(JSON.stringify(payload)));
  }

  function decodeSetupCode(codeStr) {
    var raw = String(codeStr || '').trim();
    if (!raw) {
      throw new Error('Вставте код підключення.');
    }
    if (raw.indexOf('PATSYNC1:') === 0) {
      raw = raw.slice('PATSYNC1:'.length);
    }
    try {
      var bytes = fromUrlSafeBase64(raw);
      var dec = new global.TextDecoder();
      var obj = JSON.parse(dec.decode(bytes));
      if (!obj || typeof obj !== 'object' || !obj.token) {
        throw new Error('invalid');
      }
      return {
        token: String(obj.token || '').trim(),
        gistId: String(obj.gistId || '').trim(),
        passphrase: String(obj.passphrase || '')
      };
    } catch (err) {
      throw new Error('Невірний код підключення. Скопіюйте його повністю ще раз.');
    }
  }

  PatientApp.crypto = {
    ENVELOPE_FORMAT: ENVELOPE_FORMAT,
    isSupported: isSupported,
    bytesToBase64: bytesToBase64,
    base64ToBytes: base64ToBytes,
    deriveKey: deriveKey,
    encryptState: encryptState,
    decryptState: decryptState,
    encodeSetupCode: encodeSetupCode,
    decodeSetupCode: decodeSetupCode
  };
})(window);
