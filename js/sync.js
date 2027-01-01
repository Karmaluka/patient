(function (global) {
  'use strict';

  var PatientApp = global.PatientApp = global.PatientApp || {};
  var utils = PatientApp.utils;
  var crypto = PatientApp.crypto;

  var GIST_FILENAME = 'patients-registry.enc.json';
  var GIST_DESCRIPTION = 'Encrypted Patient Registry (ОПВ / РХП)';
  var API_BASE = 'https://api.github.com';

  function buildHeaders(token) {
    return {
      'Accept': 'application/vnd.github+json',
      'Authorization': 'Bearer ' + token.trim(),
      'X-GitHub-Api-Version': '2022-11-28',
      'Content-Type': 'application/json'
    };
  }

  async function parseApiError(res) {
    var msg = '';
    try {
      var data = await res.json();
      if (data && data.message) msg = data.message;
    } catch (err) {
      // ignore
    }
    if (res.status === 401) {
      return new Error('Помилка авторизації (401): невірний або прострочений GitHub токен.');
    }
    if (res.status === 403) {
      return new Error('Доступ заборонено (403): перевірте право «gist» у налаштуваннях токена або ліміт запитів GitHub.');
    }
    if (res.status === 404) {
      return new Error('Gist не знайдено (404). Очистіть поле Gist ID, щоб створити новий або знайти існуючий.');
    }
    return new Error('Помилка GitHub API (' + res.status + ')' + (msg ? ': ' + msg : ''));
  }

  async function readGistContent(gist, token) {
    var file = gist && gist.files ? gist.files[GIST_FILENAME] : null;
    if (!file) return null;
    if (file.truncated && file.raw_url) {
      var rawRes = await fetch(file.raw_url, {
        headers: { 'Authorization': 'Bearer ' + token.trim() }
      });
      if (!rawRes.ok) throw await parseApiError(rawRes);
      return await rawRes.text();
    }
    return file.content || '';
  }

  async function findOrFetchGist(token, gistId) {
    var headers = buildHeaders(token);
    var cleanId = String(gistId || '').trim();

    if (cleanId) {
      var byIdRes = await fetch(API_BASE + '/gists/' + encodeURIComponent(cleanId), { headers: headers });
      if (!byIdRes.ok) throw await parseApiError(byIdRes);
      return await byIdRes.json();
    }

    var listRes = await fetch(API_BASE + '/gists?per_page=100', { headers: headers });
    if (!listRes.ok) throw await parseApiError(listRes);
    var gists = await listRes.json();
    if (!Array.isArray(gists)) return null;

    var found = null;
    for (var i = 0; i < gists.length; i++) {
      if (gists[i] && gists[i].files && gists[i].files[GIST_FILENAME]) {
        found = gists[i];
        break;
      }
    }
    if (!found) return null;

    var fullRes = await fetch(API_BASE + '/gists/' + encodeURIComponent(found.id), { headers: headers });
    if (!fullRes.ok) throw await parseApiError(fullRes);
    return await fullRes.json();
  }

  async function createGist(token, envelope) {
    var files = {};
    files[GIST_FILENAME] = { content: JSON.stringify(envelope) };

    var res = await fetch(API_BASE + '/gists', {
      method: 'POST',
      headers: buildHeaders(token),
      body: JSON.stringify({
        description: GIST_DESCRIPTION,
        public: false,
        files: files
      })
    });
    if (!res.ok) throw await parseApiError(res);
    return await res.json();
  }

  async function updateGist(token, gistId, envelope) {
    var files = {};
    files[GIST_FILENAME] = { content: JSON.stringify(envelope) };

    var res = await fetch(API_BASE + '/gists/' + encodeURIComponent(gistId), {
      method: 'PATCH',
      headers: buildHeaders(token),
      body: JSON.stringify({
        description: GIST_DESCRIPTION,
        files: files
      })
    });
    if (!res.ok) throw await parseApiError(res);
    return await res.json();
  }

  async function syncNow(localStateRaw, config) {
    if (!crypto.isSupported()) {
      throw new Error('Шифрування недоступне в цьому контексті браузера (відкрийте сайт через HTTPS / GitHub Pages).');
    }
    if (!config || !config.token || !String(config.token).trim()) {
      throw new Error('Вкажіть GitHub Personal Access Token.');
    }
    if (!config.passphrase || String(config.passphrase).length < 4) {
      throw new Error('Вкажіть пароль шифрування (щонайменше 4 символи).');
    }

    var token = String(config.token).trim();
    var passphrase = String(config.passphrase);
    var localState = utils.ensureStateShape(localStateRaw);

    var gist;
    try {
      gist = await findOrFetchGist(token, config.gistId);
    } catch (err) {
      if (err && err.message && err.message.indexOf('Failed to fetch') !== -1) {
        throw new Error('Немає зʼєднання з інтернетом або GitHub недоступний.');
      }
      throw err;
    }

    // Якщо Gist ще не існує — створюємо новий приватний
    if (!gist) {
      if (!localState.updatedAt) {
        localState.updatedAt = new Date().toISOString();
      }
      var newEnv = await crypto.encryptState(localState, passphrase);
      var created = await createGist(token, newEnv);
      return {
        state: localState,
        gistId: created.id,
        direction: 'created'
      };
    }

    var contentStr = await readGistContent(gist, token);
    if (!contentStr || !contentStr.trim()) {
      var initEnv = await crypto.encryptState(localState, passphrase);
      await updateGist(token, gist.id, initEnv);
      return {
        state: localState,
        gistId: gist.id,
        direction: 'pushed'
      };
    }

    var remoteEnvelope;
    try {
      remoteEnvelope = JSON.parse(contentStr);
    } catch (err) {
      throw new Error('Файл синхронізації у Gist має пошкоджений JSON.');
    }

    var remoteState = utils.ensureStateShape(await crypto.decryptState(remoteEnvelope, passphrase));

    var localRev = localState.revision || 0;
    var remoteRev = remoteState.revision || 0;
    var localTs = utils.timestampMs(localState.updatedAt);
    var remoteTs = utils.timestampMs(remoteState.updatedAt);

    // Уже синхронізовано
    if (localRev === remoteRev && localTs === remoteTs && utils.hasAnyData(localState) === utils.hasAnyData(remoteState)) {
      return {
        state: localState,
        gistId: gist.id,
        direction: 'up-to-date'
      };
    }

    // Локальний стан порожній — просто приймаємо дані з хмари
    if (!utils.hasAnyData(localState) && utils.hasAnyData(remoteState)) {
      return {
        state: remoteState,
        gistId: gist.id,
        direction: 'pulled'
      };
    }

    // Віддалений стан порожній — вивантажуємо локальний
    if (utils.hasAnyData(localState) && !utils.hasAnyData(remoteState)) {
      var pushEnv = await crypto.encryptState(localState, passphrase);
      await updateGist(token, gist.id, pushEnv);
      return {
        state: localState,
        gistId: gist.id,
        direction: 'pushed'
      };
    }

    // Обидві сторони мають дані — зливаємо без втрати змін
    var merged = utils.mergeStates(localState, remoteState);
    var mergedEnv = await crypto.encryptState(merged, passphrase);
    await updateGist(token, gist.id, mergedEnv);

    var direction = 'merged';
    if (remoteRev > localRev && localTs <= remoteTs) {
      direction = 'pulled';
    } else if (localRev > remoteRev && remoteTs <= localTs) {
      direction = 'pushed';
    }

    return {
      state: merged,
      gistId: gist.id,
      direction: direction
    };
  }

  PatientApp.sync = {
    GIST_FILENAME: GIST_FILENAME,
    findOrFetchGist: findOrFetchGist,
    syncNow: syncNow
  };
})(window);
