(function () {
  'use strict';

  var App = window.PatientApp;
  var utils = App.utils;
  var crypto = App.crypto;
  var excel = App.excel;
  var sync = App.sync;

  var PREFS_KEY = 'patient_registry_prefs_v1';

  // Стан інтерфейсу
  var state = loadState();
  var syncConfig = loadSyncConfig();
  var prefs = loadPrefs();
  var ui = {
    department: 'ALL',
    doctorFilter: null,
    bedDaysFilter: null,
    statusFilter: 'active',
    search: '',
    sort: 'admission_desc',
    referenceDate: utils.todayISO(),
    periodFrom: '',
    periodTo: '',
    editingPatientId: null,
    dischargePatientId: null,
    pendingGrid: null,
    pendingGridDept: 'РХП',
    pendingPatients: null,
    isSyncing: false,
    syncTimer: null,
    syncStatus: 'idle',
    syncLabel: 'Не налаштовано'
  };

  function el(id) {
    return document.getElementById(id);
  }

  function loadState() {
    try {
      var raw = localStorage.getItem(utils.STORAGE_KEY);
      if (raw) return utils.ensureStateShape(JSON.parse(raw));
    } catch (err) {
      console.warn('Не вдалося завантажити локальний стан:', err);
    }
    return utils.createEmptyState();
  }

  function saveState(triggerSync) {
    try {
      localStorage.setItem(utils.STORAGE_KEY, JSON.stringify(state));
    } catch (err) {
      showToast('Не вдалося зберегти дані у памʼяті браузера (можливо переповнено localStorage).', 'error');
    }
    renderAll();
    if (triggerSync && syncConfig.autoSync && isSyncConfigured()) {
      scheduleAutoSync();
    }
  }

  function loadSyncConfig() {
    var def = { token: '', gistId: '', passphrase: '', autoSync: true, lastSyncAt: null };
    try {
      var raw = localStorage.getItem(utils.SYNC_CONFIG_KEY);
      if (raw) {
        var parsed = JSON.parse(raw);
        return Object.assign(def, parsed || {});
      }
    } catch (err) {
      // ignore
    }
    return def;
  }

  function saveSyncConfig() {
    try {
      localStorage.setItem(utils.SYNC_CONFIG_KEY, JSON.stringify(syncConfig));
    } catch (err) {
      // ignore
    }
    updateSyncPill();
  }

  function isSyncConfigured() {
    return Boolean(syncConfig.token && syncConfig.passphrase && syncConfig.passphrase.length >= 4);
  }

  function showToast(message, type) {
    var container = el('toastContainer');
    var node = document.createElement('div');
    node.className = 'toast' + (type ? ' toast--' + type : '');
    node.textContent = message;
    container.appendChild(node);
    setTimeout(function () {
      node.style.opacity = '0';
      node.style.transition = 'opacity 0.25s';
      setTimeout(function () {
        if (node.parentNode) node.parentNode.removeChild(node);
      }, 280);
    }, 3800);
  }

  function openModal(id) {
    var m = el(id);
    if (m) m.classList.remove('hidden');
  }

  function closeModal(id) {
    var m = el(id);
    if (m) m.classList.add('hidden');
  }

  function updateSyncPill() {
    var btn = el('syncStatusBtn');
    var text = el('syncStatusText');
    var dot = el('menuAlertDot');
    if (!btn || !text) return;

    var statusClass = 'sync-banner--warn';
    var icon = '⚠';
    var label = 'Синхронізація вимкнена, записи є лише на цьому пристрої. Торкніться, щоб увімкнути.';
    var showAlert = true;

    if (ui.isSyncing) {
      statusClass = 'sync-banner--syncing';
      icon = '⏳';
      label = 'Синхронізація з GitHub Gist…';
      showAlert = false;
    } else if (ui.syncStatus === 'error') {
      statusClass = 'sync-banner--error';
      icon = '✕';
      label = ui.syncLabel || 'Помилка синхронізації. Натисніть для перевірки.';
      showAlert = true;
    } else if (isSyncConfigured()) {
      statusClass = 'sync-banner--ok';
      icon = '✓';
      showAlert = false;
      if (ui.syncStatus === 'ok' && ui.syncLabel) {
        label = ui.syncLabel;
      } else if (syncConfig.lastSyncAt) {
        var d = new Date(syncConfig.lastSyncAt);
        var hh = d.getHours() < 10 ? '0' + d.getHours() : d.getHours();
        var mm = d.getMinutes() < 10 ? '0' + d.getMinutes() : d.getMinutes();
        label = 'Синхронізовано ' + hh + ':' + mm + ' · натисніть для оновлення';
      } else {
        label = 'Синхронізація готова · натисніть для оновлення';
      }
    }

    btn.className = 'sync-banner ' + statusClass;
    var iconEl = btn.querySelector('.sync-banner-icon');
    if (iconEl) iconEl.textContent = icon;
    text.textContent = label;
    if (dot) dot.classList.toggle('hidden', !showAlert);
  }

  function scheduleAutoSync() {
    if (ui.syncTimer) clearTimeout(ui.syncTimer);
    ui.syncTimer = setTimeout(function () {
      runSync({ silent: true });
    }, 1500);
  }

  async function runSync(options) {
    var opts = options || {};
    if (ui.isSyncing) return;
    if (!isSyncConfigured()) {
      if (!opts.silent) {
        showSyncFeedback('Вкажіть GitHub Token і пароль шифрування (мін. 4 символи).', 'error');
      }
      return;
    }

    ui.isSyncing = true;
    updateSyncPill();
    if (!opts.silent) {
      showSyncFeedback('Зʼєднання з приватним GitHub Gist…', 'info');
    }

    try {
      var res = await sync.syncNow(state, syncConfig);
      state = res.state;
      syncConfig.gistId = res.gistId || syncConfig.gistId;
      syncConfig.lastSyncAt = new Date().toISOString();
      saveSyncConfig();
      saveState(false);

      var dirLabel = {
        created: 'Створено зашифрований Gist',
        pulled: 'Отримано зміни з хмари',
        pushed: 'Зміни відправлено у хмару',
        merged: 'Дані обʼєднано та збережено',
        'up-to-date': 'Усе актуально'
      }[res.direction] || 'Синхронізовано';

      ui.syncStatus = 'ok';
      ui.syncLabel = '';
      updateSyncPill();

      if (!opts.silent) {
        el('syncGistIdInput').value = syncConfig.gistId || '';
        showSyncFeedback(dirLabel + ' · рев. ' + (state.revision || 0), 'ok');
        showToast(dirLabel, 'success');
      }
    } catch (err) {
      ui.syncStatus = 'error';
      ui.syncLabel = 'Помилка синхр.';
      updateSyncPill();
      var msg = (err && err.message) ? err.message : 'Помилка синхронізації';
      if (!opts.silent) {
        showSyncFeedback(msg, 'error');
      }
      showToast(msg, 'error');
    } finally {
      ui.isSyncing = false;
      updateSyncPill();
    }
  }

  function showSyncFeedback(text, kind) {
    var box = el('syncFeedback');
    if (!box) return;
    box.textContent = text;
    box.className = 'sync-feedback sync-feedback--' + (kind || 'info');
  }

  // ===== Рендеринг =====
  function renderAll() {
    var stats = utils.computeStats(state.patients, {
      department: ui.department,
      referenceDate: ui.referenceDate,
      periodFrom: ui.periodFrom,
      periodTo: ui.periodTo
    });

    // Вкладки відділень
    el('badgeAll').textContent = stats.allActive;
    el('badgeOPV').textContent = stats.opvActive;
    el('badgeRHP').textContent = stats.rhpActive;
    document.querySelectorAll('.dept-tab').forEach(function (tab) {
      var active = tab.getAttribute('data-dept') === ui.department;
      tab.classList.toggle('is-active', active);
      tab.setAttribute('aria-selected', active ? 'true' : 'false');
    });
    document.documentElement.setAttribute('data-palette', resolveEffectivePalette());
    var metaTheme = el('themeColorMeta');
    if (metaTheme) {
      var effTheme = resolveEffectiveTheme();
      var effPalette = resolveEffectivePalette();
      metaTheme.setAttribute('content', (THEME_META_COLORS[effTheme] || THEME_META_COLORS.dark)[effPalette] || '#0F2A21');
    }
    requestAnimationFrame(positionDeptThumb);

    // Останній імпорт
    var opvImp = state.lastImports['ОПВ'] ? utils.formatDateTimeUA(state.lastImports['ОПВ']) : '—';
    var rhpImp = state.lastImports['РХП'] ? utils.formatDateTimeUA(state.lastImports['РХП']) : '—';
    el('lastImportInfo').textContent = 'Імпорт Grid — ОПВ: ' + opvImp + ' · РХП: ' + rhpImp;

    // На лікуванні (активні) + всередині ОПВ / РХП + розподіл ліжко-днів
    el('kpiActive').textContent = stats.activeCount;
    el('kpiOpvCount').textContent = stats.opvActive;
    el('kpiRhpCount').textContent = stats.rhpActive;
    var buckets = stats.bedDaysBuckets || { under14: 0, mid14to21: 0, over21: 0 };
    el('kpiBdUnder14').textContent = buckets.under14;
    el('kpiBd14to21').textContent = buckets.mid14to21;
    el('kpiBdOver21').textContent = buckets.over21;

    document.querySelectorAll('.hero-bd-bucket[data-bd-bucket]').forEach(function (btn) {
      var isActive = btn.getAttribute('data-bd-bucket') === ui.bedDaysFilter;
      btn.classList.toggle('is-active', isActive);
      btn.setAttribute('aria-pressed', isActive ? 'true' : 'false');
    });

    var bdChipBtn = el('clearBedDaysFilterBtn');
    if (bdChipBtn) {
      if (ui.bedDaysFilter) {
        var bdLabels = { under14: 'до 14 дн.', mid14to21: '14–21 дн.', over21: '> 21 дн.' };
        bdChipBtn.classList.remove('hidden');
        el('activeBedDaysChipName').textContent = bdLabels[ui.bedDaysFilter] || ui.bedDaysFilter;
      } else {
        bdChipBtn.classList.add('hidden');
      }
    }

    // Текст пігулки періоду
    var pVal = 'весь час';
    if (ui.periodFrom || ui.periodTo) {
      var f = ui.periodFrom ? utils.formatDateUA(ui.periodFrom).slice(0, 5) : '…';
      var t = ui.periodTo ? utils.formatDateUA(ui.periodTo).slice(0, 5) : '…';
      pVal = f + ' — ' + t;
    }
    el('periodPillValue').textContent = pVal;

    // Активний фільтр лікаря
    var chipBtn = el('clearDoctorFilterBtn');
    if (ui.doctorFilter) {
      chipBtn.classList.remove('hidden');
      el('activeDoctorChipName').textContent = ui.doctorFilter;
    } else {
      chipBtn.classList.add('hidden');
    }

    renderDoctorTable(stats.doctors);
    renderPatients(stats.filteredPatients);
    updateAutocompleteLists();
    updateSyncPill();
  }

  function updateAutocompleteLists() {
    var docSet = {};
    var nameSet = {};
    var patients = state.patients || {};
    Object.keys(patients).forEach(function (id) {
      var p = patients[id];
      if (!p) return;
      var doc = p.doctor ? String(p.doctor).trim() : '';
      var name = p.fullName ? String(p.fullName).trim() : '';
      if (doc) docSet[doc] = true;
      if (name) nameSet[name] = true;
    });

    var docList = el('doctorSuggestions');
    if (docList) {
      docList.innerHTML = Object.keys(docSet)
        .sort(function (a, b) { return a.localeCompare(b, 'uk'); })
        .map(function (d) { return '<option value="' + utils.escapeHtml(d) + '"></option>'; })
        .join('');
    }

    var nameList = el('patientNameSuggestions');
    if (nameList) {
      nameList.innerHTML = Object.keys(nameSet)
        .sort(function (a, b) { return a.localeCompare(b, 'uk'); })
        .map(function (n) { return '<option value="' + utils.escapeHtml(n) + '"></option>'; })
        .join('');
    }
  }

  function closeMainMenu() {
    var menu = el('mainMenuDropdown');
    var btn = el('menuToggleBtn');
    if (menu) menu.classList.add('hidden');
    if (btn) btn.setAttribute('aria-expanded', 'false');
  }

  function renderDoctorTable(doctors) {
    var tbody = el('doctorTableBody');
    var activeDoctors = (doctors || []).filter(function (doc) {
      return doc && doc.active > 0;
    });
    if (activeDoctors.length === 0) {
      tbody.innerHTML = '<tr><td colspan="6" class="empty-cell">Немає активних пацієнтів. Імпортуйте файл Grid.xlsx або додайте пацієнта.</td></tr>';
      return;
    }

    var maxActive = 1;
    activeDoctors.forEach(function (d) {
      if (d.active > maxActive) maxActive = d.active;
    });

    var html = '';
    activeDoctors.forEach(function (doc) {
      var isSelected = ui.doctorFilter === doc.doctor;
      var pct = Math.max(8, Math.round((doc.active / maxActive) * 100));
      html += '<tr class="' + (isSelected ? 'is-selected' : '') + '" data-doc="' + utils.escapeHtml(doc.doctor) + '">' +
        '<td>' +
          '<div class="doc-name-cell">' +
            '<span class="doc-name">' + utils.escapeHtml(doc.doctor) + '</span>' +
            '<div class="load-bar-track" aria-hidden="true"><div class="load-bar-fill" style="width:' + pct + '%"></div></div>' +
          '</div>' +
        '</td>' +
        '<td class="num" data-col="ratio"><span class="ratio-pill"><span class="ratio-opv">' + doc.opvActive + '</span><span class="ratio-sep">/</span><span class="ratio-rhp">' + doc.rhpActive + '</span></span></td>' +
        '<td class="num" data-col="active"><strong class="active-num">' + doc.active + '</strong></td>' +
        '<td class="num muted-num" data-col="discharged">' + doc.discharged + '</td>' +
        '<td class="num" data-col="beddays">' + doc.totalBedDays + '</td>' +
        '<td class="num" data-col="avg">' + doc.avgBedDays + '</td>' +
      '</tr>';
    });
    tbody.innerHTML = html;
  }

  function getFilteredAndSortedPatients(basePatients) {
    var q = ui.search.trim().toLowerCase();
    var list = basePatients.filter(function (p) {
      if (ui.statusFilter === 'active' && p.status === 'discharged') return false;
      if (ui.statusFilter === 'discharged' && p.status !== 'discharged') return false;

      if (ui.doctorFilter) {
        var docName = (p.doctor && p.doctor.trim()) ? p.doctor.trim() : 'Не вказано';
        if (docName !== ui.doctorFilter) return false;
      }

      if (ui.bedDaysFilter) {
        var pBd = utils.calculateBedDays(p, ui.referenceDate);
        if (pBd === null) return false;
        if (ui.bedDaysFilter === 'under14' && pBd >= 14) return false;
        if (ui.bedDaysFilter === 'mid14to21' && (pBd < 14 || pBd > 21)) return false;
        if (ui.bedDaysFilter === 'over21' && pBd <= 21) return false;
      }

      if (q) {
        var hay = [
          p.historyNo, p.historyNorm, p.fullName, p.doctor,
          p.diagnosisMain, p.diagnosisSecondary, p.rank, p.unit, p.department
        ].join(' ').toLowerCase();
        if (hay.indexOf(q) === -1) return false;
      }
      return true;
    });

    list.sort(function (a, b) {
      if (ui.sort === 'admission_desc') {
        return (b.admissionDate || '').localeCompare(a.admissionDate || '') ||
          (a.fullName || '').localeCompare(b.fullName || '', 'uk');
      }
      if (ui.sort === 'admission_asc') {
        return (a.admissionDate || '').localeCompare(b.admissionDate || '') ||
          (a.fullName || '').localeCompare(b.fullName || '', 'uk');
      }
      if (ui.sort === 'beddays_desc') {
        var bda = utils.calculateBedDays(a, ui.referenceDate);
        var bdb = utils.calculateBedDays(b, ui.referenceDate);
        return (bdb === null ? -1 : bdb) - (bda === null ? -1 : bda);
      }
      if (ui.sort === 'doctor_asc') {
        return (a.doctor || 'яяя').localeCompare(b.doctor || 'яяя', 'uk') ||
          (a.fullName || '').localeCompare(b.fullName || '', 'uk');
      }
      return (a.fullName || '').localeCompare(b.fullName || '', 'uk');
    });

    return list;
  }

  function renderPatients(basePatients) {
    var list = getFilteredAndSortedPatients(basePatients);
    el('patientsCountHint').textContent = 'Показано: ' + list.length;

    var tbody = el('patientTableBody');

    if (list.length === 0) {
      var msg = basePatients.length === 0
        ? 'Пацієнтів ще немає. Натисніть «Імпорт Grid.xlsx».'
        : 'За обраними фільтрами нічого не знайдено.';
      tbody.innerHTML = '<tr><td colspan="11" class="empty-cell">' + msg + '</td></tr>';
      return;
    }

    var tableHtml = '';

    list.forEach(function (p) {
      var bd = utils.calculateBedDays(p, ui.referenceDate);
      var bdDisplay = bd === null ? '—' : bd;
      var bdClass = 'beddays-pill';
      if (bd !== null && bd > 21) bdClass = 'beddays-pill beddays-pill--long';
      else if (bd !== null && bd >= 14) bdClass = 'beddays-pill beddays-pill--mid';
      var injDays = utils.calculateDaysSinceInjury(p, ui.referenceDate);
      var injHtml = injDays !== null
        ? '<span class="beddays-pill" title="Дата поранення: ' + utils.escapeHtml(utils.formatDateUA(p.injuryDate)) + '">' + injDays + ' дн.</span>'
        : '—';
      var isDischarged = p.status === 'discharged';
      var deptBadgeClass = p.department === 'ОПВ' ? 'badge--opv' : 'badge--rhp';
      var statusBadge = isDischarged
        ? '<span class="badge badge--discharged">Виписаний</span>'
        : '<span class="badge badge--active">Активний</span>';
      var rankUnit = [p.rank, p.unit].filter(Boolean).join(' · ');
      var opsCount = Array.isArray(p.operations) ? p.operations.length : 0;
      var subMeta = rankUnit + (opsCount ? (rankUnit ? ' · ' : '') + 'Операцій: ' + opsCount : '');
      var safeId = utils.escapeHtml(p.id);

      tableHtml += '<tr>' +
        '<td data-col="history"><strong>' + utils.escapeHtml(p.historyNo || '—') + '</strong></td>' +
        '<td><div class="pt-name">' + utils.escapeHtml(p.fullName || '—') + '</div>' +
          (subMeta ? '<div class="pt-meta">' + utils.escapeHtml(subMeta) + '</div>' : '') + '</td>' +
        '<td data-col="dept"><span class="badge ' + deptBadgeClass + '">' + utils.escapeHtml(p.department) + '</span></td>' +
        '<td data-col="doctor">' + utils.escapeHtml(p.doctor || '—') + '</td>' +
        '<td data-col="admission">' + utils.escapeHtml(utils.formatDateUA(p.admissionDate) || '—') +
          (p.deptAdmissionDate && p.deptAdmissionDate !== p.admissionDate
            ? '<div class="pt-meta">відд.: ' + utils.escapeHtml(utils.formatDateUA(p.deptAdmissionDate)) + '</div>'
            : '') + '</td>' +
        '<td data-col="discharge">' + utils.escapeHtml(isDischarged ? (utils.formatDateUA(p.dischargeDate) || '—') : '—') + '</td>' +
        '<td class="num" data-col="beddays"><span class="' + bdClass + '">' + bdDisplay + '</span></td>' +
        '<td class="num" data-col="injury">' + injHtml + '</td>' +
        '<td data-col="diagnosis"><div class="diag-cell" title="' + utils.escapeHtml(p.diagnosisMain || '') + '">' + utils.escapeHtml(p.diagnosisMain || '—') + '</div></td>' +
        '<td data-col="status">' + statusBadge + '</td>' +
        '<td class="actions-col" data-col="actions"><div class="row-actions">' +
          (!isDischarged
            ? '<button type="button" class="btn btn-secondary btn-sm" data-action="discharge" data-id="' + safeId + '">Виписати</button>'
            : '') +
          '<button type="button" class="btn btn-ghost btn-sm" data-action="edit" data-id="' + safeId + '">Редагувати</button>' +
        '</div></td>' +
      '</tr>';
    });

    tbody.innerHTML = tableHtml;
  }

  // ===== Імпорт Grid.xlsx =====
  function handleGridFile(file) {
    if (!file) return;
    var reader = new FileReader();
    reader.onload = function (ev) {
      try {
        var parsed = excel.parseGridWorkbook(ev.target.result);
        if (parsed.totalRows === 0) {
          showToast('У файлі Grid.xlsx не знайдено пацієнтів.', 'warning');
          return;
        }
        ui.pendingGrid = parsed;
        ui.pendingGridDept = parsed.detectedDepartment || (ui.department !== 'ALL' ? ui.department : 'РХП');
        renderGridImportPreview();
        openModal('gridImportModal');
      } catch (err) {
        showToast(err.message || 'Помилка читання Grid.xlsx', 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function renderGridImportPreview() {
    var parsed = ui.pendingGrid;
    if (!parsed) return;
    var dept = ui.pendingGridDept;
    var diff = excel.diffGridImport(state, parsed.rows, dept);
    var body = el('gridImportBody');

    var detectedNote = parsed.detectedDepartment
      ? ('Автоматично визначено: <strong>' + parsed.detectedDepartment + '</strong>')
      : 'Не вдалося визначити автоматично — оберіть відділення вручну';

    var html = '';
    html += '<div class="dept-selector-row">' +
      '<label for="gridDeptSelect"><strong>Відділення:</strong></label>' +
      '<select id="gridDeptSelect" class="input select-sm">' +
        '<option value="ОПВ"' + (dept === 'ОПВ' ? ' selected' : '') + '>ОПВ</option>' +
        '<option value="РХП"' + (dept === 'РХП' ? ' selected' : '') + '>РХП</option>' +
      '</select>' +
      '<span class="section-hint">' + detectedNote + '</span>' +
    '</div>';

    if (parsed.vcMappedToRank) {
      html += '<div class="info-banner">Колонка <strong>В\\Ч</strong> у цьому Grid.xlsx містить військові звання — її автоматично буде перенесено в поле <strong>Звання</strong> (поле в/ч залишиться для ручного вводу).</div>';
    }

    var dischargedInFile = (diff.dischargedByFile ? diff.dischargedByFile.length : 0) +
      diff.added.filter(function (r) { return r.isDischarged; }).length;

    html += '<div class="preview-stats">' +
      '<div class="preview-stat preview-stat--add"><strong>' + diff.added.length + '</strong><span>Нові пацієнти</span></div>' +
      '<div class="preview-stat"><strong>' + diff.updated.length + '</strong><span>Оновляться (вже активні)</span></div>' +
      (dischargedInFile > 0
        ? '<div class="preview-stat"><strong>' + dischargedInFile + '</strong><span>Виписані з файлу</span></div>'
        : '<div class="preview-stat"><strong>' + diff.reactivated.length + '</strong><span>Повернулись</span></div>') +
      '<div class="preview-stat preview-stat--miss"><strong>' + diff.missingActive.length + '</strong><span>Зникли зі списку</span></div>' +
    '</div>';

    html += '<label class="checkbox-row">' +
      '<input type="checkbox" id="gridUpdateExistingChk" checked>' +
      '<span>Оновлювати дані з МІС (лікар, діагноз, дати, звання) у вже існуючих активних пацієнтів — <strong>ручні поля (операції, дата поранення, примітки) збережуться</strong></span>' +
    '</label>';

    if (diff.added.length > 0) {
      html += '<div class="preview-box"><h4>Нові пацієнти (' + diff.added.length + '):</h4><ul class="mini-list">';
      diff.added.slice(0, 15).forEach(function (r) {
        var extraStatus = '';
        if (r.dischargeDate) {
          extraStatus = ' · виписка ' + utils.formatDateUA(r.dischargeDate);
        } else if (r.isDischarged && r.dischargeReason) {
          extraStatus = ' · ' + r.dischargeReason;
        }
        html += '<li><strong>' + utils.escapeHtml(r.historyNo || '—') + '</strong> · ' +
          utils.escapeHtml(r.fullName) + ' · ' + utils.escapeHtml(r.doctor || 'лікар не вказаний') +
          (r.rank ? ' (' + utils.escapeHtml(r.rank) + ')' : '') +
          (extraStatus ? utils.escapeHtml(extraStatus) : '') + '</li>';
      });
      if (diff.added.length > 15) {
        html += '<li>…та ще ' + (diff.added.length - 15) + ' пацієнтів</li>';
      }
      html += '</ul></div>';
    }

    if (diff.missingActive.length > 0) {
      html += '<div class="preview-box preview-box--warn">' +
        '<h4>Зникли зі свіжого Grid.xlsx (' + diff.missingActive.length + ') — позначити як виписаних?</h4>' +
        '<div class="form-grid">' +
          '<div class="form-field"><label for="gridDischargeDate">Дата виписки</label>' +
            '<input type="date" id="gridDischargeDate" class="input" value="' + utils.escapeHtml(utils.todayISO()) + '"></div>' +
          '<div class="form-field"><label for="gridDischargeReason">Причина / куди</label>' +
            '<input type="text" id="gridDischargeReason" class="input" placeholder="напр. Виписано / ВЛК / Перевід"></div>' +
        '</div>' +
        '<div style="margin-top:8px"><button type="button" class="btn btn-ghost btn-sm" id="toggleAllMissingBtn">Зняти/обрати всі</button></div>' +
        '<div class="missing-list">';
      diff.missingActive.forEach(function (pt) {
        html += '<label class="missing-item">' +
          '<input type="checkbox" class="missing-chk" value="' + utils.escapeHtml(pt.id) + '" checked>' +
          '<span><strong>' + utils.escapeHtml(pt.historyNo || '—') + '</strong> · ' +
          utils.escapeHtml(pt.fullName) + ' · ' + utils.escapeHtml(pt.doctor || '—') + '</span>' +
        '</label>';
      });
      html += '</div></div>';
    }

    body.innerHTML = html;

    var deptSelect = el('gridDeptSelect');
    if (deptSelect) {
      deptSelect.addEventListener('change', function () {
        ui.pendingGridDept = deptSelect.value;
        renderGridImportPreview();
      });
    }

    var toggleBtn = el('toggleAllMissingBtn');
    if (toggleBtn) {
      toggleBtn.addEventListener('click', function () {
        var chks = body.querySelectorAll('.missing-chk');
        var anyUnchecked = false;
        chks.forEach(function (c) { if (!c.checked) anyUnchecked = true; });
        chks.forEach(function (c) { c.checked = anyUnchecked; });
      });
    }
  }

  function confirmGridImport() {
    if (!ui.pendingGrid) return;
    var dept = ui.pendingGridDept;
    var diff = excel.diffGridImport(state, ui.pendingGrid.rows, dept);
    var updateExistingChk = el('gridUpdateExistingChk');
    var updateExisting = updateExistingChk ? updateExistingChk.checked : true;

    var markMissingIds = [];
    document.querySelectorAll('#gridImportBody .missing-chk:checked').forEach(function (c) {
      markMissingIds.push(c.value);
    });
    var dDateEl = el('gridDischargeDate');
    var dReasonEl = el('gridDischargeReason');

    var result = excel.applyGridImport(state, diff, {
      targetDepartment: dept,
      updateExisting: updateExisting,
      reactivate: true,
      markMissingIds: markMissingIds,
      dischargeDate: dDateEl ? dDateEl.value : utils.todayISO(),
      dischargeReason: dReasonEl ? dReasonEl.value.trim() : ''
    });

    state = result.state;
    ui.pendingGrid = null;
    closeModal('gridImportModal');
    saveState(true);

    var s = result.summary;
    showToast(
      dept + ': додано ' + s.added + ', оновлено ' + s.updated +
      (s.reactivated ? ', повернуто ' + s.reactivated : '') +
      (s.discharged ? ', виписано ' + s.discharged : ''),
      'success'
    );
  }

  // ===== Імпорт Пацієнти.xlsx =====
  function handlePatientsFile(file) {
    if (!file) return;
    var reader = new FileReader();
    reader.onload = function (ev) {
      try {
        var parsed = excel.parsePatientsWorkbook(ev.target.result);
        ui.pendingPatients = parsed;
        renderPatientsImportPreview();
        openModal('patientsImportModal');
      } catch (err) {
        showToast(err.message || 'Помилка читання Пацієнти.xlsx', 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function renderPatientsImportPreview() {
    var parsed = ui.pendingPatients;
    if (!parsed) return;
    var body = el('patientsImportBody');

    if (parsed.totalRows === 0) {
      body.innerHTML = '<div class="info-banner">Файл має заголовки, але не містить рядків із пацієнтами (0 записів).</div>';
      el('confirmPatientsImportBtn').disabled = true;
      return;
    }

    el('confirmPatientsImportBtn').disabled = false;
    var defaultDept = ui.department !== 'ALL' ? ui.department : 'РХП';
    var html = '<p class="modal-lead">Знайдено записів: <strong>' + parsed.totalRows + '</strong></p>';

    if (parsed.hasDeptSheets) {
      html += '<div class="info-banner">У файлі виявлено аркуші <strong>ОПВ / РХП</strong> — відділення буде визначено автоматично по назві аркуша.</div>';
    } else {
      html += '<div class="form-field">' +
        '<label for="patientsFallbackDept">До якого відділення імпортувати записи?</label>' +
        '<select id="patientsFallbackDept" class="input">' +
          '<option value="ОПВ"' + (defaultDept === 'ОПВ' ? ' selected' : '') + '>ОПВ</option>' +
          '<option value="РХП"' + (defaultDept === 'РХП' ? ' selected' : '') + '>РХП</option>' +
        '</select>' +
      '</div>';
    }
    html += '<p class="section-hint">Існуючі пацієнти з таким самим ІХ № будуть обʼєднані (ручні поля та операції збережуться і доповняться).</p>';
    body.innerHTML = html;
  }

  function confirmPatientsImport() {
    if (!ui.pendingPatients || ui.pendingPatients.totalRows === 0) return;
    var sel = el('patientsFallbackDept');
    var dept = sel ? sel.value : 'РХП';
    var res = excel.applyPatientsImport(state, ui.pendingPatients, dept);
    state = res.state;
    ui.pendingPatients = null;
    closeModal('patientsImportModal');
    saveState(true);
    showToast('Імпорт завершено: додано ' + res.summary.added + ', оновлено ' + res.summary.updated, 'success');
  }

  // ===== Додавання / редагування пацієнта =====
  function openPatientEditor(patientId) {
    ui.editingPatientId = patientId || null;
    var p = patientId ? state.patients[patientId] : null;
    el('patientEditTitle').textContent = p ? ('Редагувати: ' + p.fullName) : 'Новий пацієнт';
    el('deletePatientBtn').classList.toggle('hidden', !p);

    el('ptDepartment').value = p ? p.department : (ui.department !== 'ALL' ? ui.department : 'РХП');
    el('ptHistoryNo').value = p ? (p.historyNo || '') : '';
    el('ptFullName').value = p ? (p.fullName || '') : '';
    el('ptDoctor').value = p ? (p.doctor || '') : '';
    el('ptRank').value = p ? (p.rank || '') : '';
    el('ptUnit').value = p ? (p.unit || '') : '';
    el('ptBirthDate').value = p ? (p.birthDate || '') : '';
    el('ptAdmissionDate').value = p ? (p.admissionDate || '') : utils.todayISO();
    el('ptDeptAdmissionDate').value = p ? (p.deptAdmissionDate || '') : '';
    el('ptStatus').value = p ? (p.status || 'active') : 'active';
    el('ptDischargeDate').value = p ? (p.dischargeDate || '') : '';
    el('ptInjuryDate').value = p ? (p.injuryDate || '') : '';
    el('ptDischargeReason').value = p ? (p.dischargeReason || '') : '';
    el('ptDiagnosisMain').value = p ? (p.diagnosisMain || '') : '';
    el('ptDiagnosisSecondary').value = p ? (p.diagnosisSecondary || '') : '';
    el('ptComplications').value = p ? (p.complications || '') : '';
    el('ptNotes').value = p ? (p.notes || '') : '';

    var opsContainer = el('operationsList');
    opsContainer.innerHTML = '';
    var ops = (p && Array.isArray(p.operations)) ? p.operations : [];
    ops.forEach(function (op) { appendOperationRow(op); });

    updateAutocompleteLists();
    openModal('patientEditModal');
  }

  function appendOperationRow(op) {
    var container = el('operationsList');
    if (container.children.length >= 10) {
      showToast('Максимум 10 операцій на пацієнта (згідно з шаблоном Пацієнти.xlsx).', 'warning');
      return;
    }
    var data = op || { date: '', time: '', name: '', duration: '' };
    var row = document.createElement('div');
    row.className = 'op-row';
    row.innerHTML =
      '<div class="form-field"><label>Дата</label><input type="date" class="input op-date" value="' + utils.escapeHtml(data.date || '') + '"></div>' +
      '<div class="form-field"><label>Час</label><input type="time" class="input op-time" value="' + utils.escapeHtml(data.time || '') + '"></div>' +
      '<div class="form-field"><label>Назва операції</label><input type="text" class="input op-name" placeholder="Опис" value="' + utils.escapeHtml(data.name || '') + '"></div>' +
      '<div class="form-field"><label>Тривалість</label><input type="text" class="input op-duration" placeholder="хв" value="' + utils.escapeHtml(data.duration || '') + '"></div>' +
      '<button type="button" class="btn btn-danger-outline btn-sm op-remove" title="Видалити">×</button>';
    row.querySelector('.op-remove').addEventListener('click', function () {
      container.removeChild(row);
    });
    container.appendChild(row);
  }

  function handleSavePatient(ev) {
    ev.preventDefault();
    var dept = el('ptDepartment').value;
    var historyNo = el('ptHistoryNo').value.trim();
    var fullName = el('ptFullName').value.trim();
    var birthDate = el('ptBirthDate').value;
    if (!fullName || !historyNo) {
      showToast('Заповніть обовʼязкові поля: ІХ № та ПІП.', 'error');
      return;
    }

    var ops = [];
    document.querySelectorAll('#operationsList .op-row').forEach(function (row) {
      var op = {
        date: row.querySelector('.op-date').value,
        time: row.querySelector('.op-time').value,
        name: row.querySelector('.op-name').value.trim(),
        duration: row.querySelector('.op-duration').value.trim()
      };
      if (op.date || op.time || op.name || op.duration) ops.push(op);
    });

    var status = el('ptStatus').value;
    var dischargeDate = el('ptDischargeDate').value;
    if (status === 'discharged' && !dischargeDate) {
      dischargeDate = utils.todayISO();
    }
    if (status === 'active') {
      dischargeDate = '';
    }

    var nowIso = new Date().toISOString();
    var newId = utils.makePatientId(dept, historyNo, fullName, birthDate);
    var oldId = ui.editingPatientId;
    var prev = oldId ? state.patients[oldId] : null;

    var record = {
      id: newId,
      department: dept,
      historyNo: historyNo,
      historyNorm: utils.normalizeHistoryNo(historyNo),
      fullName: fullName,
      sex: prev ? (prev.sex || '') : '',
      birthDate: birthDate,
      address: prev ? (prev.address || '') : '',
      place: prev ? (prev.place || '') : '',
      doctor: el('ptDoctor').value.trim(),
      misStatus: prev ? (prev.misStatus || '') : '',
      admissionDate: el('ptAdmissionDate').value,
      admissionTime: prev ? (prev.admissionTime || '') : '',
      deptAdmissionDate: el('ptDeptAdmissionDate').value,
      dischargeDate: dischargeDate,
      dischargeReason: el('ptDischargeReason').value.trim(),
      status: status,
      unit: el('ptUnit').value.trim(),
      rank: el('ptRank').value.trim(),
      diagnosisMain: el('ptDiagnosisMain').value.trim(),
      diagnosisSecondary: el('ptDiagnosisSecondary').value.trim(),
      complications: el('ptComplications').value.trim(),
      injuryDate: el('ptInjuryDate').value,
      operations: ops,
      notes: el('ptNotes').value.trim(),
      source: prev ? prev.source : 'manual',
      createdAt: prev ? (prev.createdAt || nowIso) : nowIso,
      updatedAt: nowIso
    };

    if (oldId && oldId !== newId) {
      delete state.patients[oldId];
      state.deletedIds[oldId] = nowIso;
    }
    if (state.deletedIds[newId]) delete state.deletedIds[newId];
    state.patients[newId] = record;
    state.revision = (state.revision || 0) + 1;
    state.updatedAt = nowIso;

    closeModal('patientEditModal');
    saveState(true);
    showToast('Збережено: ' + fullName, 'success');
  }

  function handleDeletePatient() {
    var id = ui.editingPatientId;
    if (!id || !state.patients[id]) return;
    var name = state.patients[id].fullName;
    if (!window.confirm('Видалити пацієнта «' + name + '» з обліку?')) return;

    var nowIso = new Date().toISOString();
    delete state.patients[id];
    state.deletedIds[id] = nowIso;
    state.revision = (state.revision || 0) + 1;
    state.updatedAt = nowIso;

    closeModal('patientEditModal');
    saveState(true);
    showToast('Видалено: ' + name, 'warning');
  }

  // ===== Швидка виписка =====
  function openDischargeModal(patientId) {
    var p = state.patients[patientId];
    if (!p) return;
    ui.dischargePatientId = patientId;
    el('dischargePatientName').textContent = p.fullName + ' (ІХ № ' + (p.historyNo || '—') + ')';
    el('quickDischargeDate').value = utils.todayISO();
    el('quickDischargeReason').value = p.dischargeReason || '';
    openModal('dischargeModal');
  }

  function handleQuickDischarge(ev) {
    ev.preventDefault();
    var p = state.patients[ui.dischargePatientId];
    if (!p) return;
    var dDate = el('quickDischargeDate').value || utils.todayISO();
    var nowIso = new Date().toISOString();
    p.status = 'discharged';
    p.dischargeDate = dDate;
    p.dischargeReason = el('quickDischargeReason').value.trim();
    p.updatedAt = nowIso;
    state.revision = (state.revision || 0) + 1;
    state.updatedAt = nowIso;

    closeModal('dischargeModal');
    saveState(true);
    showToast('Виписано: ' + p.fullName, 'success');
  }

  // ===== Налаштування та резервні копії =====
  function openSettingsModal() {
    el('syncTokenInput').value = syncConfig.token || '';
    el('syncPassphraseInput').value = syncConfig.passphrase || '';
    el('syncGistIdInput').value = syncConfig.gistId || '';
    el('syncAutoCheckbox').checked = syncConfig.autoSync !== false;
    el('syncFeedback').classList.add('hidden');
    el('pasteSetupArea').classList.add('hidden');

    var count = Object.keys(state.patients || {}).length;
    el('storageStatsHint').textContent =
      'Локально записів: ' + count + ' · Ревізія: ' + (state.revision || 0) +
      (state.updatedAt ? (' · Оновлено: ' + utils.formatDateTimeUA(state.updatedAt)) : '');
    openModal('settingsModal');
  }

  function readSyncFormIntoConfig() {
    syncConfig.token = el('syncTokenInput').value.trim();
    syncConfig.passphrase = el('syncPassphraseInput').value;
    syncConfig.gistId = el('syncGistIdInput').value.trim();
    syncConfig.autoSync = el('syncAutoCheckbox').checked;
    saveSyncConfig();
  }

  function copySetupCode() {
    readSyncFormIntoConfig();
    if (!syncConfig.token || !syncConfig.passphrase) {
      showSyncFeedback('Спочатку вкажіть GitHub Token і пароль шифрування.', 'error');
      return;
    }
    var code = crypto.encodeSetupCode(syncConfig);
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(code).then(function () {
        showToast('Код підключення скопійовано! Передайте його на телефон.', 'success');
        showSyncFeedback('Код скопійовано у буфер обміну. На телефоні натисніть «Вставити код підключення».', 'ok');
      }).catch(function () {
        window.prompt('Скопіюйте цей код підключення:', code);
      });
    } else {
      window.prompt('Скопіюйте цей код підключення:', code);
    }
  }

  function applySetupCode() {
    try {
      var decoded = crypto.decodeSetupCode(el('pasteSetupInput').value);
      el('syncTokenInput').value = decoded.token;
      el('syncPassphraseInput').value = decoded.passphrase;
      el('syncGistIdInput').value = decoded.gistId;
      readSyncFormIntoConfig();
      el('pasteSetupArea').classList.add('hidden');
      el('pasteSetupInput').value = '';
      showSyncFeedback('Код застосовано! Запускаю синхронізацію…', 'info');
      runSync({ silent: false });
    } catch (err) {
      showSyncFeedback(err.message, 'error');
    }
  }

  function exportJsonBackup() {
    var blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = 'patients-backup-' + utils.todayISO() + '.json';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showToast('JSON-копію збережено.', 'success');
  }

  function importJsonBackup(file) {
    if (!file) return;
    var reader = new FileReader();
    reader.onload = function (ev) {
      try {
        var parsed = JSON.parse(ev.target.result);
        state = utils.mergeStates(state, parsed);
        saveState(true);
        showToast('Резервну копію відновлено та обʼєднано.', 'success');
        closeModal('settingsModal');
      } catch (err) {
        showToast('Помилка: файл резервної копії має невірний формат JSON.', 'error');
      }
    };
    reader.readAsText(file);
  }

  var DOCTOR_COLUMNS = [
    { key: 'ratio', label: 'ОПВ / РХП' },
    { key: 'active', label: 'Активні' },
    { key: 'discharged', label: 'Виписані' },
    { key: 'beddays', label: 'Ліжко-дні' },
    { key: 'avg', label: 'Сер. л/д' }
  ];

  var PATIENT_COLUMNS = [
    { key: 'history', label: 'ІХ №' },
    { key: 'dept', label: 'Відд.' },
    { key: 'doctor', label: 'Лікар' },
    { key: 'admission', label: 'Поступлення' },
    { key: 'discharge', label: 'Виписка' },
    { key: 'beddays', label: 'Л/д' },
    { key: 'injury', label: 'Після пор.' },
    { key: 'diagnosis', label: 'Діагноз' },
    { key: 'status', label: 'Статус' },
    { key: 'actions', label: 'Дії' }
  ];

  function loadPrefs() {
    var def = {
      theme: 'dark',
      hue: 'auto',
      customColor: '#1b686a',
      fontSize: 'md',
      density: 'normal',
      hiddenDoctorCols: [],
      hiddenPatientCols: []
    };
    try {
      var raw = localStorage.getItem(PREFS_KEY);
      if (raw) {
        var parsed = JSON.parse(raw) || {};
        def = Object.assign(def, parsed);
        if (!Array.isArray(def.hiddenDoctorCols)) def.hiddenDoctorCols = [];
        if (!Array.isArray(def.hiddenPatientCols)) def.hiddenPatientCols = [];
      }
    } catch (err) {
      // ignore
    }
    return def;
  }

  var CUSTOM_VAR_NAMES = [
    '--bg', '--hero-bg', '--surface', '--raised', '--sub', '--selected',
    '--line', '--line2', '--accent-bg', '--accent-text', '--cta-bg', '--cta-text', '--bar-fill'
  ];

  function hexToHsl(hex) {
    var clean = String(hex || '#1b686a').replace('#', '').trim();
    if (clean.length === 3) {
      clean = clean[0] + clean[0] + clean[1] + clean[1] + clean[2] + clean[2];
    }
    if (!/^[0-9a-fA-F]{6}$/.test(clean)) clean = '1b686a';
    var r = parseInt(clean.slice(0, 2), 16) / 255;
    var g = parseInt(clean.slice(2, 4), 16) / 255;
    var b = parseInt(clean.slice(4, 6), 16) / 255;
    var max = Math.max(r, g, b);
    var min = Math.min(r, g, b);
    var h = 0;
    var s = 0;
    var l = (max + min) / 2;
    if (max !== min) {
      var d = max - min;
      s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
      if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
      else if (max === g) h = (b - r) / d + 2;
      else h = (r - g) / d + 4;
      h /= 6;
    }
    return {
      h: Math.round(h * 360),
      s: Math.round(s * 100),
      l: Math.round(l * 100)
    };
  }

  function hslStr(h, s, l, a) {
    var sc = Math.max(0, Math.min(100, Math.round(s)));
    var lc = Math.max(0, Math.min(100, Math.round(l)));
    if (a !== undefined) {
      return 'hsla(' + h + ', ' + sc + '%, ' + lc + '%, ' + a + ')';
    }
    return 'hsl(' + h + ', ' + sc + '%, ' + lc + '%)';
  }

  function applyCustomPaletteVars(hex, effTheme) {
    var rootStyle = document.documentElement.style;
    var dot = el('customHueDot');
    var input = el('customColorInput');
    var hexLabel = el('customColorHex');
    var row = el('customColorRow');

    var safeHex = /^#[0-9a-fA-F]{6}$/.test(String(hex || '')) ? String(hex).toLowerCase() : '#1b686a';
    if (dot) dot.style.background = safeHex;
    if (input && input.value.toLowerCase() !== safeHex) input.value = safeHex;
    if (hexLabel) hexLabel.textContent = safeHex.toUpperCase();
    if (row) row.classList.toggle('hidden', prefs.hue !== 'custom');

    if (prefs.hue !== 'custom') {
      CUSTOM_VAR_NAMES.forEach(function (v) { rootStyle.removeProperty(v); });
      return null;
    }

    var hsl = hexToHsl(safeHex);
    var h = hsl.h;
    var k = Math.min(1, hsl.s / 40);
    var baseS = Math.max(12, Math.min(82, hsl.s));
    var baseL = Math.max(24, Math.min(48, hsl.l));

    if (effTheme === 'light') {
      var cover0 = hslStr(h, baseS, Math.max(20, baseL * 0.72));
      var cover1 = hslStr(h, baseS * 0.96, Math.max(28, baseL * 0.95));
      var cover2 = hslStr(h, baseS * 0.85, Math.min(58, baseL * 1.2));
      rootStyle.setProperty('--bg', 'linear-gradient(180deg, ' + hslStr(h, 48 * k, 91) + ' 0%, ' + hslStr(h, 52 * k, 94) + ' 48%, ' + hslStr(h, 48 * k, 92) + ' 100%)');
      rootStyle.setProperty('--hero-bg', 'linear-gradient(135deg, ' + cover0 + ' 0%, ' + cover1 + ' 52%, ' + cover2 + ' 100%)');
      rootStyle.setProperty('--surface', hslStr(h, 45 * k, 98));
      rootStyle.setProperty('--raised', '#FFFFFF');
      rootStyle.setProperty('--sub', hslStr(h, 45 * k, 93));
      rootStyle.setProperty('--selected', hslStr(h, 48 * k, 89));
      rootStyle.setProperty('--line', hslStr(h, 40 * k, 28, 0.12));
      rootStyle.setProperty('--line2', hslStr(h, 40 * k, 28, 0.22));
      rootStyle.setProperty('--accent-bg', cover0);
      rootStyle.setProperty('--accent-text', cover0);
      rootStyle.setProperty('--cta-bg', hslStr(h, 45 * k, 97));
      rootStyle.setProperty('--cta-text', cover0);
      rootStyle.setProperty('--bar-fill', 'linear-gradient(90deg, ' + cover0 + ' 0%, ' + cover2 + ' 100%)');
      return cover0;
    }

    var dc0 = hslStr(h, baseS, Math.max(11, baseL * 0.42));
    var dc1 = hslStr(h, baseS, Math.max(18, baseL * 0.65));
    var dc2 = hslStr(h, baseS * 0.94, Math.min(44, baseL * 0.92));
    rootStyle.setProperty('--bg', 'linear-gradient(180deg, ' + hslStr(h, 28 * k, 8) + ' 0%, ' + hslStr(h, 22 * k, 9) + ' 48%, ' + hslStr(h, 28 * k, 6) + ' 100%)');
    rootStyle.setProperty('--hero-bg', 'linear-gradient(135deg, ' + dc0 + ' 0%, ' + dc1 + ' 52%, ' + dc2 + ' 100%)');
    rootStyle.setProperty('--surface', hslStr(h, 30 * k, 13));
    rootStyle.setProperty('--raised', hslStr(h, 27 * k, 20));
    rootStyle.setProperty('--sub', hslStr(h, 28 * k, 17));
    rootStyle.setProperty('--selected', hslStr(h, 38 * k, 22));
    rootStyle.setProperty('--line', hslStr(h, 55 * k, 78, 0.11));
    rootStyle.setProperty('--line2', hslStr(h, 55 * k, 78, 0.21));
    rootStyle.setProperty('--accent-bg', hslStr(h, Math.min(75, baseS), 39));
    rootStyle.setProperty('--accent-text', hslStr(h, Math.min(82, baseS + 15), 74));
    rootStyle.setProperty('--cta-bg', hslStr(h, 50 * k, 90));
    rootStyle.setProperty('--cta-text', hslStr(h, 55 * k, 17));
    rootStyle.setProperty('--bar-fill', 'linear-gradient(90deg, ' + hslStr(h, baseS, 40) + ' 0%, ' + hslStr(h, Math.min(82, baseS + 15), 72) + ' 100%)');
    return dc0;
  }

  function resolveEffectiveTheme() {
    if (prefs.theme === 'auto') {
      return (window.matchMedia && window.matchMedia('(prefers-color-scheme: light)').matches)
        ? 'light'
        : 'dark';
    }
    return prefs.theme === 'light' ? 'light' : 'dark';
  }

  function resolveEffectivePalette() {
    if (prefs.hue && prefs.hue !== 'auto') return prefs.hue;
    if (ui.department === 'ОПВ') return 'green';
    if (ui.department === 'РХП') return 'blue';
    return 'mix';
  }

  var THEME_META_COLORS = {
    dark: {
      mix: '#0F2A21', green: '#0F2A21', blue: '#132F47',
      teal: '#0B2D2E', gold: '#33240C', violet: '#1F1836',
      wine: '#331420', graphite: '#1A2029'
    },
    light: {
      mix: '#173D31', green: '#173D31', blue: '#24557D',
      teal: '#125052', gold: '#6E4C12', violet: '#433172',
      wine: '#69243B', graphite: '#3A4452'
    }
  };

  function savePrefs() {
    try {
      localStorage.setItem(PREFS_KEY, JSON.stringify(prefs));
    } catch (err) {
      // ignore
    }
    applyPrefs();
  }

  function applyPrefs() {
    var root = document.documentElement;
    var effTheme = resolveEffectiveTheme();
    var effPalette = resolveEffectivePalette();

    root.setAttribute('data-theme', effTheme);
    root.setAttribute('data-palette', effPalette);
    root.setAttribute('data-font-size', prefs.fontSize || 'md');
    root.setAttribute('data-density', prefs.density || 'normal');

    var customMetaColor = applyCustomPaletteVars(prefs.customColor, effTheme);

    var toggleBtn = el('themeToggleBtn');
    if (toggleBtn) {
      var isDark = effTheme === 'dark';
      toggleBtn.innerHTML =
        '<span class="menu-item-icon" aria-hidden="true">' + (isDark ? '☀️' : '🌙') + '</span>' +
        '<span>' + (isDark ? 'Світла тема (День)' : 'Темна тема (Ніч)') + '</span>';
    }

    var metaTheme = el('themeColorMeta');
    if (metaTheme) {
      var paletteColors = THEME_META_COLORS[effTheme] || THEME_META_COLORS.dark;
      metaTheme.setAttribute('content', customMetaColor || paletteColors[effPalette] || paletteColors.mix);
    }

    document.querySelectorAll('[data-pref-group]').forEach(function (grp) {
      var key = grp.getAttribute('data-pref-group');
      grp.querySelectorAll('[data-pref-value]').forEach(function (btn) {
        btn.classList.toggle('is-active', btn.getAttribute('data-pref-value') === prefs[key]);
      });
    });

    applyColumnVisibility();
  }

  function positionDeptThumb() {
    var thumb = el('deptGlassThumb');
    if (!thumb) return;
    var activeTab = document.querySelector('.dept-tabs .dept-tab.is-active');
    if (!activeTab) return;
    thumb.style.width = activeTab.offsetWidth + 'px';
    thumb.style.transform = 'translateX(' + activeTab.offsetLeft + 'px)';
  }

  function applyColumnVisibility() {
    var styleEl = el('colVisibilityStyle');
    if (!styleEl) {
      styleEl = document.createElement('style');
      styleEl.id = 'colVisibilityStyle';
      document.head.appendChild(styleEl);
    }
    var rules = [];
    (prefs.hiddenDoctorCols || []).forEach(function (col) {
      rules.push('#doctorTable [data-col="' + col + '"] { display: none !important; }');
    });
    (prefs.hiddenPatientCols || []).forEach(function (col) {
      rules.push('#patientTable [data-col="' + col + '"] { display: none !important; }');
    });
    styleEl.textContent = rules.join('\n');
  }

  function renderColumnMenu(menuId, columns, prefKey) {
    var menu = el(menuId);
    if (!menu) return;
    var hiddenList = prefs[prefKey] || [];
    var html = '<div class="col-picker-title">Видимі стовпці</div>';
    columns.forEach(function (c) {
      var checked = hiddenList.indexOf(c.key) === -1;
      html += '<label class="col-picker-item">' +
        '<input type="checkbox" data-col-key="' + c.key + '" data-pref-key="' + prefKey + '"' + (checked ? ' checked' : '') + '>' +
        '<span>' + utils.escapeHtml(c.label) + '</span>' +
      '</label>';
    });
    html += '<div class="col-picker-reset">' +
      '<button type="button" class="btn btn-ghost btn-sm" style="width:100%" data-reset-cols="' + prefKey + '">Показати всі</button>' +
    '</div>';
    menu.innerHTML = html;
  }

  function renderColumnMenus() {
    renderColumnMenu('doctorColsMenu', DOCTOR_COLUMNS, 'hiddenDoctorCols');
    renderColumnMenu('patientColsMenu', PATIENT_COLUMNS, 'hiddenPatientCols');
  }

  function closeColumnMenus() {
    ['doctorColsMenu', 'patientColsMenu'].forEach(function (id) {
      var m = el(id);
      if (m) m.classList.add('hidden');
    });
    ['doctorColsBtn', 'patientColsBtn'].forEach(function (id) {
      var b = el(id);
      if (b) b.setAttribute('aria-expanded', 'false');
    });
  }

  function openClearDbModal() {
    var allIds = Object.keys(state.patients || {});
    var opvCount = 0;
    var rhpCount = 0;
    allIds.forEach(function (id) {
      var p = state.patients[id];
      if (!p) return;
      if (p.department === 'ОПВ') opvCount++;
      else if (p.department === 'РХП') rhpCount++;
    });

    el('clearDbSummary').textContent =
      'Зараз у базі: ' + allIds.length + ' записів (ОПВ: ' + opvCount + ', РХП: ' + rhpCount + ').';

    var deptBtn = el('clearDeptBtn');
    if (ui.department !== 'ALL') {
      var dCount = ui.department === 'ОПВ' ? opvCount : rhpCount;
      deptBtn.textContent = 'Очистити лише ' + ui.department + ' (' + dCount + ')';
      deptBtn.classList.remove('hidden');
      deptBtn.disabled = dCount === 0;
    } else {
      deptBtn.classList.add('hidden');
    }

    el('clearAllDbConfirmBtn').disabled = allIds.length === 0;
    openModal('clearDbModal');
  }

  function clearDepartmentData(dept) {
    if (!dept || dept === 'ALL') return;
    if (!window.confirm('Видалити ВСІХ пацієнтів відділення ' + dept + '?')) return;

    var nowIso = new Date().toISOString();
    var removed = 0;
    Object.keys(state.patients || {}).forEach(function (id) {
      var p = state.patients[id];
      if (p && p.department === dept) {
        delete state.patients[id];
        state.deletedIds[id] = nowIso;
        removed++;
      }
    });
    state.lastImports[dept] = null;
    state.revision = (state.revision || 0) + 1;
    state.updatedAt = nowIso;

    closeModal('clearDbModal');
    saveState(true);
    showToast('Очищено ' + dept + ': видалено ' + removed + ' записів.', 'warning');
  }

  function clearAllData() {
    if (!window.confirm('Видалити ВСЮ базу пацієнтів (ОПВ + РХП) на цьому пристрої та у хмарі при синхронізації?')) return;

    var nowIso = new Date().toISOString();
    Object.keys(state.patients || {}).forEach(function (id) {
      state.deletedIds[id] = nowIso;
    });
    state.patients = {};
    state.clearedAt = nowIso;
    state.lastImports = { 'ОПВ': null, 'РХП': null };
    state.revision = (state.revision || 0) + 1;
    state.updatedAt = nowIso;

    closeModal('clearDbModal');
    closeModal('settingsModal');
    saveState(false);
    showToast('Базу повністю очищено.', 'warning');

    if (isSyncConfigured()) {
      runSync({ silent: false });
    }
  }

  // ===== Події =====
  function bindEvents() {
    // Вкладки відділень
    document.querySelectorAll('.dept-tab').forEach(function (tab) {
      tab.addEventListener('click', function () {
        ui.department = tab.getAttribute('data-dept');
        renderAll();
      });
    });

    // Основні кнопки
    el('importGridBtn').addEventListener('click', function () {
      el('gridFileInput').value = '';
      el('gridFileInput').click();
    });
    el('gridFileInput').addEventListener('change', function (e) {
      handleGridFile(e.target.files[0]);
    });

    el('importPatientsBtn').addEventListener('click', function () {
      el('patientsFileInput').value = '';
      el('patientsFileInput').click();
    });
    el('patientsFileInput').addEventListener('change', function (e) {
      handlePatientsFile(e.target.files[0]);
    });

    el('addPatientBtn').addEventListener('click', function () { openPatientEditor(null); });
    el('exportExcelBtn').addEventListener('click', function () {
      try {
        var name = excel.exportToExcel(state, {
          referenceDate: ui.referenceDate,
          periodFrom: ui.periodFrom,
          periodTo: ui.periodTo
        });
        showToast('Експортовано: ' + name, 'success');
      } catch (err) {
        showToast(err.message || 'Помилка експорту Excel', 'error');
      }
    });

    el('confirmGridImportBtn').addEventListener('click', confirmGridImport);
    el('confirmPatientsImportBtn').addEventListener('click', confirmPatientsImport);

    // Дати
    el('referenceDateInput').value = ui.referenceDate;
    el('referenceDateInput').addEventListener('change', function (e) {
      ui.referenceDate = e.target.value || utils.todayISO();
      renderAll();
    });
    el('periodFromInput').addEventListener('change', function (e) {
      ui.periodFrom = e.target.value || '';
      renderAll();
    });
    el('periodToInput').addEventListener('change', function (e) {
      ui.periodTo = e.target.value || '';
      renderAll();
    });
    el('resetDatesBtn').addEventListener('click', function () {
      ui.referenceDate = utils.todayISO();
      ui.periodFrom = '';
      ui.periodTo = '';
      el('referenceDateInput').value = ui.referenceDate;
      el('periodFromInput').value = '';
      el('periodToInput').value = '';
      renderAll();
    });

    // Фільтр лікаря
    el('doctorTableBody').addEventListener('click', function (e) {
      var tr = e.target.closest('tr[data-doc]');
      if (!tr) return;
      var doc = tr.getAttribute('data-doc');
      if (ui.doctorFilter === doc) {
        ui.doctorFilter = null;
      } else {
        ui.doctorFilter = doc;
      }
      renderAll();
    });
    el('clearDoctorFilterBtn').addEventListener('click', function () {
      ui.doctorFilter = null;
      renderAll();
    });

    // Інтерактивні картки розподілу ліжко-днів
    document.querySelectorAll('.hero-bd-bucket[data-bd-bucket]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var bucket = btn.getAttribute('data-bd-bucket');
        if (ui.bedDaysFilter === bucket) {
          ui.bedDaysFilter = null;
        } else {
          ui.bedDaysFilter = bucket;
          if (ui.statusFilter === 'discharged') {
            ui.statusFilter = 'active';
            document.querySelectorAll('.status-pill-btn[data-status]').forEach(function (b) {
              b.classList.toggle('is-active', b.getAttribute('data-status') === 'active');
            });
          }
        }
        renderAll();
      });
    });
    el('clearBedDaysFilterBtn').addEventListener('click', function () {
      ui.bedDaysFilter = null;
      renderAll();
    });

    // Пошук / статус / сортування
    el('searchInput').addEventListener('input', function (e) {
      ui.search = e.target.value || '';
      renderAll();
    });
    document.querySelectorAll('.status-pill-btn[data-status]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        ui.statusFilter = btn.getAttribute('data-status');
        document.querySelectorAll('.status-pill-btn[data-status]').forEach(function (b) {
          b.classList.toggle('is-active', b === btn);
        });
        renderAll();
      });
    });
    el('sortSelect').addEventListener('change', function (e) {
      ui.sort = e.target.value;
      renderAll();
    });

    // Розкриття блоку періоду/дат
    var periodBtn = el('periodPillBtn');
    var dateDrawer = el('dateControlsDrawer');
    periodBtn.addEventListener('click', function () {
      var willOpen = dateDrawer.classList.contains('hidden');
      dateDrawer.classList.toggle('hidden', !willOpen);
      periodBtn.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
    });

    // Дії у таблиці пацієнтів
    function onPatientActionClick(e) {
      var btn = e.target.closest('button[data-action]');
      if (!btn) return;
      var action = btn.getAttribute('data-action');
      var id = btn.getAttribute('data-id');
      if (action === 'edit') openPatientEditor(id);
      else if (action === 'discharge') openDischargeModal(id);
    }
    el('patientTableBody').addEventListener('click', onPatientActionClick);

    // Редагування пацієнта
    el('patientEditForm').addEventListener('submit', handleSavePatient);
    el('addOperationBtn').addEventListener('click', function () { appendOperationRow(); });
    el('deletePatientBtn').addEventListener('click', handleDeletePatient);
    el('ptStatus').addEventListener('change', function () {
      if (el('ptStatus').value === 'discharged' && !el('ptDischargeDate').value) {
        el('ptDischargeDate').value = utils.todayISO();
      }
    });

    // Швидка виписка
    el('dischargeForm').addEventListener('submit', handleQuickDischarge);

    // Синхронізація та налаштування
    el('openSettingsBtn').addEventListener('click', openSettingsModal);
    el('syncStatusBtn').addEventListener('click', function () {
      if (isSyncConfigured()) {
        runSync({ silent: false });
      } else {
        openSettingsModal();
      }
    });
    el('saveAndSyncBtn').addEventListener('click', function () {
      readSyncFormIntoConfig();
      runSync({ silent: false });
    });
    el('saveSyncOnlyBtn').addEventListener('click', function () {
      readSyncFormIntoConfig();
      showSyncFeedback('Налаштування збережено локально на цьому пристрої.', 'ok');
      showToast('Налаштування синхронізації збережено.', 'success');
    });
    el('copySetupCodeBtn').addEventListener('click', copySetupCode);
    el('togglePasteCodeBtn').addEventListener('click', function () {
      el('pasteSetupArea').classList.toggle('hidden');
    });
    el('applySetupCodeBtn').addEventListener('click', applySetupCode);

    el('exportJsonBackupBtn').addEventListener('click', exportJsonBackup);
    el('importJsonBackupBtn').addEventListener('click', function () {
      el('backupFileInput').value = '';
      el('backupFileInput').click();
    });
    el('backupFileInput').addEventListener('change', function (e) {
      importJsonBackup(e.target.files[0]);
    });
    el('clearAllDataBtn').addEventListener('click', function () {
      closeModal('settingsModal');
      openClearDbModal();
    });
    el('openClearDbBtn').addEventListener('click', openClearDbModal);
    el('clearDeptBtn').addEventListener('click', function () {
      clearDepartmentData(ui.department);
    });
    el('clearAllDbConfirmBtn').addEventListener('click', clearAllData);

    // Тема та вигляд
    el('themeToggleBtn').addEventListener('click', function () {
      var eff = resolveEffectiveTheme();
      prefs.theme = eff === 'dark' ? 'light' : 'dark';
      savePrefs();
    });
    el('openAppearanceBtn').addEventListener('click', function () {
      applyPrefs();
      openModal('appearanceModal');
    });
    el('openAppearanceFromSettingsBtn').addEventListener('click', function () {
      closeModal('settingsModal');
      applyPrefs();
      openModal('appearanceModal');
    });
    el('customColorInput').addEventListener('input', function (e) {
      prefs.hue = 'custom';
      prefs.customColor = e.target.value;
      savePrefs();
    });
    document.querySelectorAll('[data-pref-group]').forEach(function (grp) {
      var key = grp.getAttribute('data-pref-group');
      grp.querySelectorAll('[data-pref-value]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          prefs[key] = btn.getAttribute('data-pref-value');
          savePrefs();
        });
      });
    });

    if (window.matchMedia) {
      var mq = window.matchMedia('(prefers-color-scheme: dark)');
      if (mq && mq.addEventListener) {
        mq.addEventListener('change', function () {
          if (prefs.theme === 'auto') applyPrefs();
        });
      }
    }
    window.addEventListener('resize', positionDeptThumb);

    // Підменю
    var menuBtn = el('menuToggleBtn');
    var menuDrop = el('mainMenuDropdown');
    menuBtn.addEventListener('click', function (e) {
      e.stopPropagation();
      closeColumnMenus();
      var willOpen = menuDrop.classList.contains('hidden');
      menuDrop.classList.toggle('hidden', !willOpen);
      menuBtn.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
    });
    menuDrop.addEventListener('click', function (e) {
      if (e.target.closest('button')) closeMainMenu();
    });

    // Перемикачі видимості стовпців
    function wireColPicker(btnId, menuId) {
      var b = el(btnId);
      var m = el(menuId);
      b.addEventListener('click', function (e) {
        e.stopPropagation();
        closeMainMenu();
        var willOpen = m.classList.contains('hidden');
        closeColumnMenus();
        m.classList.toggle('hidden', !willOpen);
        b.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
      });
      m.addEventListener('change', function (e) {
        var chk = e.target;
        if (!chk.matches('input[data-col-key]')) return;
        var key = chk.getAttribute('data-col-key');
        var prefKey = chk.getAttribute('data-pref-key');
        var list = (prefs[prefKey] || []).slice();
        var idx = list.indexOf(key);
        if (chk.checked && idx !== -1) list.splice(idx, 1);
        else if (!chk.checked && idx === -1) list.push(key);
        prefs[prefKey] = list;
        savePrefs();
      });
      m.addEventListener('click', function (e) {
        var rst = e.target.closest('button[data-reset-cols]');
        if (!rst) return;
        var prefKey = rst.getAttribute('data-reset-cols');
        prefs[prefKey] = [];
        savePrefs();
        renderColumnMenus();
      });
    }
    wireColPicker('doctorColsBtn', 'doctorColsMenu');
    wireColPicker('patientColsBtn', 'patientColsMenu');

    document.addEventListener('click', function (e) {
      if (!e.target.closest('.menu-wrap')) closeMainMenu();
      if (!e.target.closest('.col-picker-wrap')) closeColumnMenus();
    });

    // Закриття модалок
    document.querySelectorAll('[data-close-modal]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        closeModal(btn.getAttribute('data-close-modal'));
      });
    });
    document.querySelectorAll('.modal-backdrop').forEach(function (backdrop) {
      backdrop.addEventListener('click', function (e) {
        if (e.target === backdrop) backdrop.classList.add('hidden');
      });
    });
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') {
        closeMainMenu();
        closeColumnMenus();
        document.querySelectorAll('.modal-backdrop').forEach(function (m) {
          m.classList.add('hidden');
        });
      }
    });
  }

  function registerServiceWorker() {
    if (!('serviceWorker' in navigator)) return;
    var proto = window.location.protocol;
    var host = window.location.hostname;
    if (proto === 'https:' || host === 'localhost' || host === '127.0.0.1') {
      navigator.serviceWorker.register('./sw.js').catch(function (err) {
        console.warn('Service Worker не зареєстровано:', err);
      });
    }
  }

  function init() {
    applyPrefs();
    renderColumnMenus();
    bindEvents();
    renderAll();
    registerServiceWorker();

    // Мʼяка автосинхронізація при відкритті, якщо вже налаштовано
    if (isSyncConfigured() && syncConfig.autoSync) {
      runSync({ silent: true });
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
