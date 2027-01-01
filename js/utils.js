(function (global) {
  'use strict';

  var PatientApp = global.PatientApp = global.PatientApp || {};

  var DEPARTMENTS = ['ОПВ', 'РХП'];
  var STORAGE_KEY = 'patient_registry_state_v1';
  var SYNC_CONFIG_KEY = 'patient_registry_sync_cfg_v1';

  var RANK_KEYWORDS = [
    'солдат', 'матрос', 'сержант', 'старшина', 'прапорщик', 'мічман',
    'лейтенант', 'капітан', 'майор', 'підполковник', 'полковник', 'генерал',
    'штаб-сержант', 'майстер-сержант', 'головний сержант', 'рекрут', 'курсант',
    'працівник', 'цивільн'
  ];

  function pad2(n) {
    return n < 10 ? '0' + n : String(n);
  }

  function escapeHtml(str) {
    if (str === null || str === undefined) return '';
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function normalizeHistoryNo(raw) {
    if (raw === null || raw === undefined) return '';
    var s = String(raw).trim();
    if (!s) return '';
    s = s.replace(/\\+/g, '/').replace(/\s+/g, '').toUpperCase();
    // Латинська P після слеша -> кирилична Р (часта помилка при вводі в МІС)
    s = s.replace(/\/P$/g, '/Р');
    return s;
  }

  function makePatientId(department, historyNo, fullName, birthDate) {
    var dept = department || 'РХП';
    var norm = normalizeHistoryNo(historyNo);
    if (norm) {
      return dept + '::' + norm;
    }
    var cleanName = String(fullName || '').trim().replace(/\s+/g, ' ').toUpperCase();
    return dept + '::NAME::' + cleanName + '::' + (birthDate || '');
  }

  function detectDepartmentFromPlace(placeText) {
    if (!placeText) return null;
    var s = String(placeText).toLowerCase();
    if (s.indexOf('реабілітац') !== -1 || s.indexOf('рхп') !== -1) {
      return 'РХП';
    }
    if (s.indexOf('опв') !== -1 || s.indexOf('оператив') !== -1 || s.indexOf('перев') !== -1) {
      return 'ОПВ';
    }
    return null;
  }

  function looksLikeRank(value) {
    if (!value) return false;
    var s = String(value).trim().toLowerCase();
    if (!s) return false;
    for (var i = 0; i < RANK_KEYWORDS.length; i++) {
      if (s.indexOf(RANK_KEYWORDS[i]) !== -1) return true;
    }
    return false;
  }

  function isValidYMD(y, m, d) {
    if (!y || !m || !d) return false;
    if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return false;
    var dt = new Date(Date.UTC(y, m - 1, d));
    return dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d;
  }

  function parseExcelDate(val) {
    if (val === null || val === undefined || val === '') {
      return { date: '', time: '' };
    }

    // Числовий Excel serial date
    if (typeof val === 'number' && isFinite(val) && val > 0) {
      if (global.XLSX && global.XLSX.SSF && global.XLSX.SSF.parse_date_code) {
        var parsed = global.XLSX.SSF.parse_date_code(val);
        if (parsed && isValidYMD(parsed.y, parsed.m, parsed.d)) {
          var t = '';
          if (parsed.H || parsed.M || parsed.S) {
            t = pad2(parsed.H || 0) + ':' + pad2(parsed.M || 0);
          }
          return {
            date: parsed.y + '-' + pad2(parsed.m) + '-' + pad2(parsed.d),
            time: t
          };
        }
      }
      // Fallback: Excel epoch 1899-12-30
      var ms = Math.round((val - 25569) * 86400 * 1000);
      var dObj = new Date(ms);
      if (!isNaN(dObj.getTime())) {
        var hh = dObj.getUTCHours();
        var mm = dObj.getUTCMinutes();
        return {
          date: dObj.getUTCFullYear() + '-' + pad2(dObj.getUTCMonth() + 1) + '-' + pad2(dObj.getUTCDate()),
          time: (hh || mm) ? pad2(hh) + ':' + pad2(mm) : ''
        };
      }
    }

    if (val instanceof Date && !isNaN(val.getTime())) {
      var th = val.getHours();
      var tm = val.getMinutes();
      return {
        date: val.getFullYear() + '-' + pad2(val.getMonth() + 1) + '-' + pad2(val.getDate()),
        time: (th || tm) ? pad2(th) + ':' + pad2(tm) : ''
      };
    }

    var s = String(val).trim();
    if (!s) return { date: '', time: '' };

    // DD.MM.YYYY [HH:mm[:ss]] або DD/MM/YYYY [HH:mm[:ss]]
    var m1 = s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})(?:[T\s]+(\d{1,2}):(\d{2})(?::\d{2})?)?/);
    if (m1) {
      var d1 = parseInt(m1[1], 10);
      var mo1 = parseInt(m1[2], 10);
      var y1 = parseInt(m1[3], 10);
      if (isValidYMD(y1, mo1, d1)) {
        return {
          date: y1 + '-' + pad2(mo1) + '-' + pad2(d1),
          time: (m1[4] !== undefined && m1[5] !== undefined)
            ? pad2(parseInt(m1[4], 10)) + ':' + m1[5]
            : ''
        };
      }
    }

    // YYYY-MM-DD [HH:mm[:ss]]
    var m2 = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s]+(\d{1,2}):(\d{2})(?::\d{2})?)?/);
    if (m2) {
      var y2 = parseInt(m2[1], 10);
      var mo2 = parseInt(m2[2], 10);
      var d2 = parseInt(m2[3], 10);
      if (isValidYMD(y2, mo2, d2)) {
        return {
          date: y2 + '-' + pad2(mo2) + '-' + pad2(d2),
          time: (m2[4] !== undefined && m2[5] !== undefined)
            ? pad2(parseInt(m2[4], 10)) + ':' + m2[5]
            : ''
        };
      }
    }

    return { date: '', time: '' };
  }

  function formatDateUA(isoDate) {
    if (!isoDate) return '';
    var m = String(isoDate).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (!m) return String(isoDate);
    return m[3] + '.' + m[2] + '.' + m[1];
  }

  function formatDateTimeUA(isoTimestamp) {
    if (!isoTimestamp) return '—';
    var d = new Date(isoTimestamp);
    if (isNaN(d.getTime())) return String(isoTimestamp);
    return (
      pad2(d.getDate()) + '.' + pad2(d.getMonth() + 1) + '.' + d.getFullYear() +
      ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes())
    );
  }

  function todayISO() {
    var now = new Date();
    return now.getFullYear() + '-' + pad2(now.getMonth() + 1) + '-' + pad2(now.getDate());
  }

  function parseISODateUTC(iso) {
    if (!iso) return null;
    var m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (!m) return null;
    var y = parseInt(m[1], 10);
    var mo = parseInt(m[2], 10);
    var d = parseInt(m[3], 10);
    if (!isValidYMD(y, mo, d)) return null;
    return Date.UTC(y, mo - 1, d);
  }

  /**
   * Розрахунок ліжко-днів від дати поступлення в госпіталь (колонка A Grid.xlsx).
   * Формула: виписка (або дата розрахунку) − поступлення.
   */
  function calculateBedDays(patient, referenceDateISO) {
    if (!patient || !patient.admissionDate) return null;
    var startMs = parseISODateUTC(patient.admissionDate);
    if (startMs === null) return null;

    var endDate = (patient.status === 'discharged' && patient.dischargeDate)
      ? patient.dischargeDate
      : (referenceDateISO || todayISO());
    var endMs = parseISODateUTC(endDate);
    if (endMs === null) return null;

    return Math.max(0, Math.round((endMs - startMs) / 86400000));
  }

  /**
   * Розрахунок кількості днів після поранення.
   * Формула: виписка (або дата розрахунку) − дата поранення.
   */
  function calculateDaysSinceInjury(patient, referenceDateISO) {
    if (!patient || !patient.injuryDate) return null;
    var startMs = parseISODateUTC(patient.injuryDate);
    if (startMs === null) return null;

    var endDate = (patient.status === 'discharged' && patient.dischargeDate)
      ? patient.dischargeDate
      : (referenceDateISO || todayISO());
    var endMs = parseISODateUTC(endDate);
    if (endMs === null) return null;

    return Math.max(0, Math.round((endMs - startMs) / 86400000));
  }

  function patientMatchesPeriod(patient, periodFrom, periodTo) {
    if (!periodFrom && !periodTo) return true;
    var adm = patient.admissionDate || '';
    var dis = patient.status === 'discharged' ? (patient.dischargeDate || '') : '';

    if (periodTo && adm && adm > periodTo) {
      return false;
    }
    if (periodFrom && dis && dis < periodFrom) {
      return false;
    }
    if (periodFrom && periodTo && dis) {
      return (adm && adm <= periodTo && dis >= periodFrom) || (dis >= periodFrom && dis <= periodTo);
    }
    return true;
  }

  function computeStats(patientsMap, options) {
    var opts = options || {};
    var department = opts.department || 'ALL';
    var referenceDate = opts.referenceDate || todayISO();
    var periodFrom = opts.periodFrom || '';
    var periodTo = opts.periodTo || '';

    var allPatients = Array.isArray(patientsMap)
      ? patientsMap
      : Object.keys(patientsMap || {}).map(function (k) { return patientsMap[k]; });

    var opvActive = 0;
    var rhpActive = 0;
    var opvTotal = 0;
    var rhpTotal = 0;

    var filtered = [];
    for (var i = 0; i < allPatients.length; i++) {
      var p = allPatients[i];
      if (!p) continue;
      if (p.department === 'ОПВ') {
        opvTotal++;
        if (p.status !== 'discharged') opvActive++;
      } else if (p.department === 'РХП') {
        rhpTotal++;
        if (p.status !== 'discharged') rhpActive++;
      }

      if (department !== 'ALL' && p.department !== department) continue;
      if (!patientMatchesPeriod(p, periodFrom, periodTo)) continue;
      filtered.push(p);
    }

    var activeCount = 0;
    var dischargedCount = 0;
    var totalBedDays = 0;
    var countedForAvg = 0;
    var bedDaysBuckets = {
      under14: 0,
      mid14to21: 0,
      over21: 0
    };

    var doctorMap = {};
    var deptTotals = {
      'ОПВ': { department: 'ОПВ', active: 0, discharged: 0, total: 0, totalBedDays: 0, counted: 0, avgBedDays: 0 },
      'РХП': { department: 'РХП', active: 0, discharged: 0, total: 0, totalBedDays: 0, counted: 0, avgBedDays: 0 }
    };

    for (var j = 0; j < filtered.length; j++) {
      var pt = filtered[j];
      var isDischarged = pt.status === 'discharged';
      var bd = calculateBedDays(pt, referenceDate);

      if (isDischarged) {
        dischargedCount++;
      } else {
        activeCount++;
        if (bd !== null) {
          if (bd < 14) bedDaysBuckets.under14++;
          else if (bd <= 21) bedDaysBuckets.mid14to21++;
          else bedDaysBuckets.over21++;
        }
      }

      if (bd !== null) {
        totalBedDays += bd;
        countedForAvg++;
      }

      var dt = deptTotals[pt.department];
      if (dt) {
        dt.total++;
        if (isDischarged) dt.discharged++;
        else dt.active++;
        if (bd !== null) {
          dt.totalBedDays += bd;
          dt.counted++;
        }
      }

      var docName = (pt.doctor && String(pt.doctor).trim()) ? String(pt.doctor).trim() : 'Не вказано';
      var docKey = docName;
      if (!doctorMap[docKey]) {
        doctorMap[docKey] = {
          doctor: docName,
          opvActive: 0,
          rhpActive: 0,
          opvDischarged: 0,
          rhpDischarged: 0,
          active: 0,
          discharged: 0,
          total: 0,
          totalBedDays: 0,
          counted: 0,
          avgBedDays: 0
        };
      }
      var rec = doctorMap[docKey];
      rec.total++;
      if (isDischarged) {
        rec.discharged++;
        if (pt.department === 'ОПВ') rec.opvDischarged++;
        else if (pt.department === 'РХП') rec.rhpDischarged++;
      } else {
        rec.active++;
        if (pt.department === 'ОПВ') rec.opvActive++;
        else if (pt.department === 'РХП') rec.rhpActive++;
      }
      if (bd !== null) {
        rec.totalBedDays += bd;
        rec.counted++;
      }
    }

    var doctors = Object.keys(doctorMap).map(function (k) {
      var item = doctorMap[k];
      item.avgBedDays = item.counted > 0 ? round1(item.totalBedDays / item.counted) : 0;
      return item;
    });

    doctors.sort(function (a, b) {
      if (b.active !== a.active) return b.active - a.active;
      if (b.total !== a.total) return b.total - a.total;
      return a.doctor.localeCompare(b.doctor, 'uk');
    });

    DEPARTMENTS.forEach(function (d) {
      var item = deptTotals[d];
      item.avgBedDays = item.counted > 0 ? round1(item.totalBedDays / item.counted) : 0;
    });

    return {
      department: department,
      totalCount: filtered.length,
      activeCount: activeCount,
      dischargedCount: dischargedCount,
      totalBedDays: totalBedDays,
      avgBedDays: countedForAvg > 0 ? round1(totalBedDays / countedForAvg) : 0,
      opvActive: opvActive,
      rhpActive: rhpActive,
      opvTotal: opvTotal,
      rhpTotal: rhpTotal,
      allActive: opvActive + rhpActive,
      bedDaysBuckets: bedDaysBuckets,
      deptTotals: deptTotals,
      doctors: doctors,
      filteredPatients: filtered
    };
  }

  function round1(num) {
    return Math.round(num * 10) / 10;
  }

  function createEmptyState() {
    return {
      version: 1,
      revision: 0,
      updatedAt: null,
      clearedAt: null,
      patients: {},
      deletedIds: {},
      lastImports: {
        'ОПВ': null,
        'РХП': null
      }
    };
  }

  function ensureStateShape(raw) {
    var base = createEmptyState();
    if (!raw || typeof raw !== 'object') return base;
    base.version = 1;
    base.revision = typeof raw.revision === 'number' ? raw.revision : 0;
    base.updatedAt = raw.updatedAt || null;
    base.clearedAt = raw.clearedAt || null;
    base.patients = (raw.patients && typeof raw.patients === 'object') ? raw.patients : {};
    base.deletedIds = (raw.deletedIds && typeof raw.deletedIds === 'object') ? raw.deletedIds : {};
    base.lastImports = {
      'ОПВ': (raw.lastImports && raw.lastImports['ОПВ']) || null,
      'РХП': (raw.lastImports && raw.lastImports['РХП']) || null
    };
    return base;
  }

  function timestampMs(iso) {
    if (!iso) return 0;
    var t = Date.parse(iso);
    return isNaN(t) ? 0 : t;
  }

  function cloneObj(obj) {
    return JSON.parse(JSON.stringify(obj));
  }

  function mergeStates(localRaw, remoteRaw) {
    var local = ensureStateShape(localRaw);
    var remote = ensureStateShape(remoteRaw);

    var merged = createEmptyState();
    var allPatientIds = {};
    var allDeletedIds = {};

    Object.keys(local.patients).forEach(function (id) { allPatientIds[id] = true; });
    Object.keys(remote.patients).forEach(function (id) { allPatientIds[id] = true; });
    Object.keys(local.deletedIds).forEach(function (id) { allDeletedIds[id] = true; });
    Object.keys(remote.deletedIds).forEach(function (id) { allDeletedIds[id] = true; });

    Object.keys(allDeletedIds).forEach(function (id) {
      var lDel = timestampMs(local.deletedIds[id]);
      var rDel = timestampMs(remote.deletedIds[id]);
      if (lDel || rDel) {
        merged.deletedIds[id] = lDel >= rDel ? local.deletedIds[id] : remote.deletedIds[id];
      }
    });

    var lClear = timestampMs(local.clearedAt);
    var rClear = timestampMs(remote.clearedAt);
    var maxClearMs = Math.max(lClear, rClear);
    merged.clearedAt = maxClearMs ? (lClear >= rClear ? local.clearedAt : remote.clearedAt) : null;

    Object.keys(allPatientIds).forEach(function (id) {
      var lp = local.patients[id];
      var rp = remote.patients[id];
      var candidate;
      if (lp && !rp) {
        candidate = lp;
      } else if (!lp && rp) {
        candidate = rp;
      } else {
        candidate = timestampMs(lp.updatedAt) >= timestampMs(rp.updatedAt) ? lp : rp;
      }

      var candTs = timestampMs(candidate.updatedAt);
      if (maxClearMs && candTs <= maxClearMs) {
        // База була повністю очищена пізніше, ніж оновлено запис
        return;
      }

      var delTs = timestampMs(merged.deletedIds[id]);
      if (delTs && delTs >= candTs) {
        // Видалено пізніше, ніж оновлено запис
        return;
      }
      // Якщо запис оновлено пізніше за видалення — прибираємо мітку видалення
      if (merged.deletedIds[id] && candTs > delTs) {
        delete merged.deletedIds[id];
      }
      merged.patients[id] = cloneObj(candidate);
    });

    DEPARTMENTS.forEach(function (d) {
      var lImp = local.lastImports[d];
      var rImp = remote.lastImports[d];
      merged.lastImports[d] = timestampMs(lImp) >= timestampMs(rImp) ? lImp : rImp;
    });

    merged.revision = Math.max(local.revision || 0, remote.revision || 0) + 1;
    merged.updatedAt = new Date().toISOString();
    return merged;
  }

  function hasAnyData(state) {
    if (!state) return false;
    return Boolean(state.clearedAt) ||
      Object.keys(state.patients || {}).length > 0 ||
      Object.keys(state.deletedIds || {}).length > 0;
  }

  PatientApp.utils = {
    DEPARTMENTS: DEPARTMENTS,
    STORAGE_KEY: STORAGE_KEY,
    SYNC_CONFIG_KEY: SYNC_CONFIG_KEY,
    escapeHtml: escapeHtml,
    normalizeHistoryNo: normalizeHistoryNo,
    makePatientId: makePatientId,
    detectDepartmentFromPlace: detectDepartmentFromPlace,
    looksLikeRank: looksLikeRank,
    parseExcelDate: parseExcelDate,
    formatDateUA: formatDateUA,
    formatDateTimeUA: formatDateTimeUA,
    todayISO: todayISO,
    calculateBedDays: calculateBedDays,
    calculateDaysSinceInjury: calculateDaysSinceInjury,
    patientMatchesPeriod: patientMatchesPeriod,
    computeStats: computeStats,
    createEmptyState: createEmptyState,
    ensureStateShape: ensureStateShape,
    mergeStates: mergeStates,
    timestampMs: timestampMs,
    cloneObj: cloneObj,
    hasAnyData: hasAnyData
  };
})(window);
