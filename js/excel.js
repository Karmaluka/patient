(function (global) {
  'use strict';

  var PatientApp = global.PatientApp = global.PatientApp || {};
  var utils = PatientApp.utils;

  function ensureXLSX() {
    if (!global.XLSX) {
      throw new Error('Бібліотека SheetJS (XLSX) ще не завантажилась. Перевірте інтернет-зʼєднання та оновіть сторінку.');
    }
    return global.XLSX;
  }

  function normHeader(h) {
    return String(h === null || h === undefined ? '' : h)
      .replace(/\\+/g, '/')
      .replace(/\s+/g, ' ')
      .trim()
      .toLowerCase();
  }

  function cellText(v) {
    if (v === null || v === undefined) return '';
    return String(v).trim();
  }

  function findHeaderRow(rows) {
    var limit = Math.min(rows.length, 10);
    for (var i = 0; i < limit; i++) {
      var r = rows[i] || [];
      var joined = r.map(normHeader).join(' | ');
      if (
        joined.indexOf('№ історії') !== -1 ||
        joined.indexOf('іх №') !== -1 ||
        joined.indexOf('пацієнт') !== -1 ||
        joined.indexOf('піп') !== -1 ||
        joined.indexOf('піб') !== -1
      ) {
        return i;
      }
    }
    return 0;
  }

  function detectMajorityDepartment(rows) {
    var counts = { 'ОПВ': 0, 'РХП': 0 };
    var sample = '';
    for (var i = 0; i < rows.length; i++) {
      var place = rows[i].place || '';
      if (!sample && place) sample = place;
      var det = utils.detectDepartmentFromPlace(place);
      if (det && counts[det] !== undefined) {
        counts[det]++;
      }
    }
    var detected = null;
    if (counts['РХП'] > 0 || counts['ОПВ'] > 0) {
      detected = counts['РХП'] >= counts['ОПВ'] ? 'РХП' : 'ОПВ';
    }
    return { detectedDepartment: detected, counts: counts, placeSample: sample };
  }

  function parseGridWorkbook(arrayBuffer) {
    var XLSX = ensureXLSX();
    var wb = XLSX.read(arrayBuffer, { type: 'array', cellDates: false });
    if (!wb.SheetNames || wb.SheetNames.length === 0) {
      throw new Error('Файл Excel порожній.');
    }

    var sheet = wb.Sheets[wb.SheetNames[0]];
    var rawRows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    if (!rawRows.length) {
      throw new Error('У файлі Grid.xlsx немає рядків.');
    }

    var headerIdx = findHeaderRow(rawRows);
    var headers = (rawRows[headerIdx] || []).map(normHeader);

    var col = {
      admission: -1,
      deptAdmission: -1,
      discharge: -1,
      historyNo: -1,
      fullName: -1,
      sex: -1,
      birthDate: -1,
      address: -1,
      place: -1,
      doctor: -1,
      misStatus: -1,
      diagnosis: -1,
      vc: -1,
      unit: -1,
      rank: -1
    };

    for (var c = 0; c < headers.length; c++) {
      var h = headers[c];
      if (!h) continue;
      if (h.indexOf('дата поступлення') !== -1 && h.indexOf('відділен') !== -1) {
        col.deptAdmission = c;
      } else if (h === 'дата поступлення' || h === 'дата надходження' || (h.indexOf('дата поступлен') !== -1 && h.indexOf('відділен') === -1)) {
        if (col.admission === -1) col.admission = c;
      } else if (h.indexOf('дата виписки') !== -1 || h.indexOf('виписки/смерті') !== -1 || h === 'виписка') {
        if (col.discharge === -1) col.discharge = c;
      } else if (h.indexOf('№ історії') !== -1 || h === 'іх №' || h.indexOf('історії') !== -1) {
        col.historyNo = c;
      } else if (h === 'пацієнт' || h === 'піп' || h === 'піб') {
        col.fullName = c;
      } else if (h === 'стать') {
        col.sex = c;
      } else if (h.indexOf('народжен') !== -1) {
        col.birthDate = c;
      } else if (h.indexOf('адреса') !== -1) {
        col.address = c;
      } else if (h === 'місце' || h.indexOf('відділення') !== -1) {
        if (col.place === -1) col.place = c;
      } else if (h.indexOf('лікуючий') !== -1 || h.indexOf('лікар') !== -1) {
        col.doctor = c;
      } else if (h === 'статус') {
        col.misStatus = c;
      } else if (h.indexOf('діагноз') !== -1) {
        if (col.diagnosis === -1) col.diagnosis = c;
      } else if (h === 'звання' || h.indexOf('військове звання') !== -1) {
        col.rank = c;
      } else if (h.indexOf('військової частини') !== -1 || h.indexOf('місце роботи') !== -1) {
        if (col.unit === -1) col.unit = c;
      } else if (h === 'в/ч' || h.indexOf('в/ч') === 0) {
        col.vc = c;
      }
    }

    if (col.fullName === -1 && col.historyNo === -1) {
      throw new Error('Не вдалося розпізнати колонки Grid.xlsx (очікуються «№ історії» та «Пацієнт»).');
    }

    // У вивантаженні МІС Grid.xlsx колонка «В\Ч» зазвичай містить військові звання
    var vcValues = [];
    if (col.vc !== -1 && col.rank === -1) {
      for (var vr = headerIdx + 1; vr < rawRows.length; vr++) {
        var val = cellText((rawRows[vr] || [])[col.vc]);
        if (val) vcValues.push(val);
      }
    }
    var vcMatchesRank = 0;
    for (var k = 0; k < vcValues.length; k++) {
      if (utils.looksLikeRank(vcValues[k])) vcMatchesRank++;
    }
    var vcIsRank = col.rank === -1 && col.vc !== -1 && (vcValues.length === 0 || vcMatchesRank >= Math.ceil(vcValues.length * 0.4));

    var parsedRows = [];
    for (var r = headerIdx + 1; r < rawRows.length; r++) {
      var row = rawRows[r] || [];
      var fullName = col.fullName !== -1 ? cellText(row[col.fullName]) : '';
      var historyNo = col.historyNo !== -1 ? cellText(row[col.historyNo]) : '';
      if (!fullName && !historyNo) continue;

      var adm = col.admission !== -1 ? utils.parseExcelDate(row[col.admission]) : { date: '', time: '' };
      var deptAdm = col.deptAdmission !== -1 ? utils.parseExcelDate(row[col.deptAdmission]) : { date: '', time: '' };
      var dis = col.discharge !== -1 ? utils.parseExcelDate(row[col.discharge]) : { date: '', time: '' };
      var birth = col.birthDate !== -1 ? utils.parseExcelDate(row[col.birthDate]) : { date: '', time: '' };

      var vcRaw = col.vc !== -1 ? cellText(row[col.vc]) : '';
      var rankVal = col.rank !== -1 ? cellText(row[col.rank]) : (vcIsRank ? vcRaw : '');
      var unitVal = col.unit !== -1 ? cellText(row[col.unit]) : ((!vcIsRank && vcRaw) ? vcRaw : '');

      var misStatus = col.misStatus !== -1 ? cellText(row[col.misStatus]) : '';
      var stLower = misStatus.toLowerCase();
      var isTransferred = stLower.indexOf('перевед') !== -1;
      var isFinished = stLower.indexOf('завершен') !== -1 || stLower.indexOf('виписан') !== -1 || stLower.indexOf('помер') !== -1;
      var isDischarged = Boolean(dis.date) || isFinished || isTransferred;
      var dischargeReason = isTransferred ? 'Переведено' : ((dis.date || isFinished) ? 'Виписано' : '');

      var placeVal = col.place !== -1 ? cellText(row[col.place]) : '';
      parsedRows.push({
        historyNo: historyNo,
        historyNorm: utils.normalizeHistoryNo(historyNo),
        fullName: fullName.replace(/\s+/g, ' '),
        sex: col.sex !== -1 ? cellText(row[col.sex]) : '',
        birthDate: birth.date,
        address: col.address !== -1 ? cellText(row[col.address]).replace(/\s+/g, ' ') : '',
        place: placeVal,
        doctor: col.doctor !== -1 ? cellText(row[col.doctor]).replace(/\s+/g, ' ') : '',
        misStatus: misStatus,
        admissionDate: adm.date,
        admissionTime: adm.time,
        deptAdmissionDate: deptAdm.date,
        deptAdmissionTime: deptAdm.time,
        dischargeDate: dis.date,
        dischargeTime: dis.time,
        isDischarged: isDischarged,
        dischargeReason: dischargeReason,
        diagnosisMain: col.diagnosis !== -1 ? cellText(row[col.diagnosis]) : '',
        rank: rankVal,
        unit: unitVal
      });
    }

    var deptInfo = detectMajorityDepartment(parsedRows);
    return {
      rows: parsedRows,
      detectedDepartment: deptInfo.detectedDepartment,
      departmentCounts: deptInfo.counts,
      placeSample: deptInfo.placeSample,
      vcMappedToRank: vcIsRank,
      totalRows: parsedRows.length
    };
  }

  function findExistingMatch(deptPatients, row) {
    if (row.historyNorm) {
      for (var i = 0; i < deptPatients.length; i++) {
        var p = deptPatients[i];
        var pNorm = p.historyNorm || utils.normalizeHistoryNo(p.historyNo);
        if (pNorm && pNorm === row.historyNorm) return p;
      }
    }
    var rowName = String(row.fullName || '').trim().toUpperCase();
    if (rowName) {
      for (var j = 0; j < deptPatients.length; j++) {
        var pt = deptPatients[j];
        var ptName = String(pt.fullName || '').trim().toUpperCase();
        if (ptName === rowName && (!row.birthDate || !pt.birthDate || pt.birthDate === row.birthDate)) {
          return pt;
        }
      }
    }
    return null;
  }

  function rowPriority(r) {
    if (!r.isDischarged) return 3;
    if (r.dischargeDate && r.dischargeReason !== 'Переведено') return 2;
    if (r.dischargeDate) return 1;
    return 0;
  }

  function isBetterIncomingRow(candidate, current) {
    var pc = rowPriority(candidate);
    var pcur = rowPriority(current);
    if (pc !== pcur) return pc > pcur;
    var dc = candidate.deptAdmissionDate || '';
    var dcur = current.deptAdmissionDate || '';
    if (dc !== dcur) return dc > dcur;
    var disc = candidate.dischargeDate || '';
    var discur = current.dischargeDate || '';
    if (disc !== discur) return disc > discur;
    return true;
  }

  function diffGridImport(state, parsedRows, targetDepartment) {
    var dept = targetDepartment || 'РХП';
    var deptPatients = [];
    Object.keys(state.patients || {}).forEach(function (id) {
      var p = state.patients[id];
      if (p && p.department === dept) {
        deptPatients.push(p);
      }
    });

    // Дедуплікація записів переведення всередині одного файлу Grid.xlsx
    var bestByKey = {};
    var keyOrder = [];
    for (var i = 0; i < parsedRows.length; i++) {
      var row = parsedRows[i];
      var dedupKey = row.historyNorm || ('NAME::' + row.fullName.toUpperCase() + '::' + row.birthDate);
      if (!bestByKey[dedupKey]) {
        bestByKey[dedupKey] = row;
        keyOrder.push(dedupKey);
      } else if (isBetterIncomingRow(row, bestByKey[dedupKey])) {
        bestByKey[dedupKey] = row;
      }
    }

    var added = [];
    var updated = [];
    var reactivated = [];
    var dischargedByFile = [];
    var matchedIds = {};

    for (var k = 0; k < keyOrder.length; k++) {
      var inc = bestByKey[keyOrder[k]];
      var existing = findExistingMatch(deptPatients, inc);
      if (!existing) {
        added.push(inc);
      } else {
        matchedIds[existing.id] = true;
        if (inc.isDischarged) {
          if (existing.status !== 'discharged') {
            dischargedByFile.push({ existing: existing, incoming: inc });
          } else {
            updated.push({ existing: existing, incoming: inc });
          }
        } else {
          if (existing.status === 'discharged') {
            reactivated.push({ existing: existing, incoming: inc });
          } else {
            updated.push({ existing: existing, incoming: inc });
          }
        }
      }
    }

    var missingActive = [];
    for (var j = 0; j < deptPatients.length; j++) {
      var pt = deptPatients[j];
      if (pt.status !== 'discharged' && !matchedIds[pt.id]) {
        missingActive.push(pt);
      }
    }

    return {
      department: dept,
      added: added,
      updated: updated,
      reactivated: reactivated,
      dischargedByFile: dischargedByFile,
      missingActive: missingActive
    };
  }

  function buildNewPatient(row, department, nowIso) {
    var id = utils.makePatientId(department, row.historyNo, row.fullName, row.birthDate);
    return {
      id: id,
      department: department,
      historyNo: row.historyNo || '',
      historyNorm: utils.normalizeHistoryNo(row.historyNo),
      fullName: row.fullName || '',
      sex: row.sex || '',
      birthDate: row.birthDate || '',
      address: row.address || '',
      place: row.place || '',
      doctor: row.doctor || '',
      misStatus: row.misStatus || 'В ході',
      admissionDate: row.admissionDate || '',
      admissionTime: row.admissionTime || '',
      deptAdmissionDate: row.deptAdmissionDate || '',
      dischargeDate: row.dischargeDate || '',
      dischargeReason: row.dischargeReason || '',
      status: (row.isDischarged || row.dischargeDate) ? 'discharged' : 'active',
      unit: row.unit || '',
      rank: row.rank || '',
      diagnosisMain: row.diagnosisMain || '',
      diagnosisSecondary: row.diagnosisSecondary || '',
      complications: row.complications || '',
      injuryDate: row.injuryDate || '',
      operations: Array.isArray(row.operations) ? row.operations : [],
      notes: row.notes || '',
      source: 'grid',
      createdAt: nowIso,
      updatedAt: nowIso
    };
  }

  function applyGridImport(state, diff, options) {
    var opts = options || {};
    var next = utils.cloneObj(utils.ensureStateShape(state));
    var nowIso = new Date().toISOString();
    var dept = opts.targetDepartment || diff.department || 'РХП';
    var updateExisting = opts.updateExisting !== false;
    var reactivate = opts.reactivate !== false;
    var markMissingSet = {};
    (opts.markMissingIds || []).forEach(function (id) { markMissingSet[id] = true; });
    var dischargeDate = opts.dischargeDate || utils.todayISO();
    var dischargeReason = opts.dischargeReason || '';

    var addedCount = 0;
    var updatedCount = 0;
    var reactivatedCount = 0;
    var dischargedCount = 0;

    diff.added.forEach(function (row) {
      var pt = buildNewPatient(row, dept, nowIso);
      // Якщо такий ID раніше видалявся, прибираємо мітку видалення
      if (next.deletedIds[pt.id]) delete next.deletedIds[pt.id];
      next.patients[pt.id] = pt;
      addedCount++;
    });

    if (updateExisting) {
      diff.updated.forEach(function (pair) {
        var existing = next.patients[pair.existing.id];
        if (!existing) return;
        var inc = pair.incoming;
        if (inc.fullName) existing.fullName = inc.fullName;
        if (inc.historyNo) {
          existing.historyNo = inc.historyNo;
          existing.historyNorm = utils.normalizeHistoryNo(inc.historyNo);
        }
        if (inc.sex) existing.sex = inc.sex;
        if (inc.birthDate) existing.birthDate = inc.birthDate;
        if (inc.address) existing.address = inc.address;
        if (inc.place) existing.place = inc.place;
        if (inc.doctor) existing.doctor = inc.doctor;
        if (inc.misStatus) existing.misStatus = inc.misStatus;
        if (inc.admissionDate) existing.admissionDate = inc.admissionDate;
        if (inc.admissionTime) existing.admissionTime = inc.admissionTime;
        if (inc.deptAdmissionDate) existing.deptAdmissionDate = inc.deptAdmissionDate;
        if (inc.diagnosisMain) existing.diagnosisMain = inc.diagnosisMain;
        if (inc.rank) existing.rank = inc.rank;
        if (!existing.unit && inc.unit) existing.unit = inc.unit;
        if (inc.dischargeDate && !existing.dischargeDate) {
          existing.dischargeDate = inc.dischargeDate;
          existing.status = 'discharged';
        }
        if (inc.dischargeReason && !existing.dischargeReason) {
          existing.dischargeReason = inc.dischargeReason;
        }
        // Ручні поля (unit якщо вже заповнене, diagnosisSecondary, complications, injuryDate, operations, notes) НЕ перезаписуються!
        existing.updatedAt = nowIso;
        updatedCount++;
      });
    }

    (diff.dischargedByFile || []).forEach(function (pair) {
      var existing = next.patients[pair.existing.id];
      if (!existing) return;
      var inc = pair.incoming;
      existing.status = 'discharged';
      if (inc.dischargeDate) existing.dischargeDate = inc.dischargeDate;
      if (!existing.dischargeReason && inc.dischargeReason) existing.dischargeReason = inc.dischargeReason;
      if (inc.doctor) existing.doctor = inc.doctor;
      if (inc.diagnosisMain) existing.diagnosisMain = inc.diagnosisMain;
      if (inc.admissionDate) existing.admissionDate = inc.admissionDate;
      if (inc.deptAdmissionDate) existing.deptAdmissionDate = inc.deptAdmissionDate;
      if (inc.rank) existing.rank = inc.rank;
      if (!existing.unit && inc.unit) existing.unit = inc.unit;
      if (inc.misStatus) existing.misStatus = inc.misStatus;
      existing.updatedAt = nowIso;
      dischargedCount++;
    });

    if (reactivate) {
      diff.reactivated.forEach(function (pair) {
        var existing = next.patients[pair.existing.id];
        if (!existing) return;
        var inc = pair.incoming;
        existing.status = 'active';
        existing.dischargeDate = '';
        if (inc.doctor) existing.doctor = inc.doctor;
        if (inc.diagnosisMain) existing.diagnosisMain = inc.diagnosisMain;
        if (inc.admissionDate) existing.admissionDate = inc.admissionDate;
        if (inc.deptAdmissionDate) existing.deptAdmissionDate = inc.deptAdmissionDate;
        if (inc.rank) existing.rank = inc.rank;
        if (!existing.unit && inc.unit) existing.unit = inc.unit;
        if (inc.misStatus) existing.misStatus = inc.misStatus;
        existing.updatedAt = nowIso;
        reactivatedCount++;
      });
    }

    diff.missingActive.forEach(function (pt) {
      if (!markMissingSet[pt.id]) return;
      var target = next.patients[pt.id];
      if (!target) return;
      target.status = 'discharged';
      target.dischargeDate = dischargeDate;
      if (dischargeReason) target.dischargeReason = dischargeReason;
      target.updatedAt = nowIso;
      dischargedCount++;
    });

    next.lastImports[dept] = nowIso;
    next.revision = (next.revision || 0) + 1;
    next.updatedAt = nowIso;

    return {
      state: next,
      summary: {
        added: addedCount,
        updated: updatedCount,
        reactivated: reactivatedCount,
        discharged: dischargedCount
      }
    };
  }

  function parseSinglePatientsSheet(rawRows, sheetDepartment) {
    if (!rawRows || !rawRows.length) return [];
    var headerIdx = findHeaderRow(rawRows);
    var headers = (rawRows[headerIdx] || []).map(normHeader);

    var col = {
      historyNo: -1,
      doctor: -1,
      admission: -1,
      deptAdmission: -1,
      discharge: -1,
      fullName: -1,
      birthDate: -1,
      unit: -1,
      rank: -1,
      diagMain: -1,
      diagSec: -1,
      complications: -1,
      injuryDate: -1,
      dischargeReason: -1,
      notes: -1
    };
    var opCols = {};

    for (var c = 0; c < headers.length; c++) {
      var h = headers[c];
      if (!h) continue;

      var opMatch = h.match(/(дата|час|назва|тривалість)\s+операції\s*№?\s*(\d+)/);
      if (opMatch) {
        var idx = parseInt(opMatch[2], 10);
        if (!opCols[idx]) opCols[idx] = {};
        if (opMatch[1] === 'дата') opCols[idx].date = c;
        else if (opMatch[1] === 'час') opCols[idx].time = c;
        else if (opMatch[1] === 'назва') opCols[idx].name = c;
        else if (opMatch[1] === 'тривалість') opCols[idx].duration = c;
        continue;
      }

      if (h === 'іх №' || h.indexOf('№ історії') !== -1 || h.indexOf('історії') !== -1) col.historyNo = c;
      else if (h.indexOf('лікуючий') !== -1 || h.indexOf('лікар') !== -1) col.doctor = c;
      else if (h.indexOf('відділен') !== -1 && (h.indexOf('поступлен') !== -1 || h.indexOf('надходжен') !== -1)) col.deptAdmission = c;
      else if (h.indexOf('надходжен') !== -1 || h.indexOf('поступлен') !== -1) { if (col.admission === -1) col.admission = c; }
      else if (h.indexOf('дата виписки') !== -1) col.discharge = c;
      else if (h === 'піп' || h === 'піб' || h === 'пацієнт') col.fullName = c;
      else if (h.indexOf('народжен') !== -1) col.birthDate = c;
      else if (h.indexOf('в/ч') !== -1 || h.indexOf('місце роботи') !== -1) col.unit = c;
      else if (h === 'звання') col.rank = c;
      else if (h.indexOf('діагноз основний') !== -1 || h === 'діагноз') { if (col.diagMain === -1) col.diagMain = c; }
      else if (h.indexOf('супутн') !== -1) col.diagSec = c;
      else if (h.indexOf('ускладнен') !== -1) col.complications = c;
      else if (h.indexOf('поранен') !== -1) col.injuryDate = c;
      else if (h.indexOf('виписка (влк)') !== -1 || h.indexOf('перевід') !== -1 || h.indexOf('причина виписки') !== -1) col.dischargeReason = c;
      else if (h.indexOf('примітк') !== -1) col.notes = c;
    }

    var opIndices = Object.keys(opCols).map(Number).sort(function (a, b) { return a - b; });
    var result = [];

    for (var r = headerIdx + 1; r < rawRows.length; r++) {
      var row = rawRows[r] || [];
      var fullName = col.fullName !== -1 ? cellText(row[col.fullName]) : '';
      var historyNo = col.historyNo !== -1 ? cellText(row[col.historyNo]) : '';
      if (!fullName && !historyNo) continue;

      var adm = col.admission !== -1 ? utils.parseExcelDate(row[col.admission]) : { date: '', time: '' };
      var deptAdm = col.deptAdmission !== -1 ? utils.parseExcelDate(row[col.deptAdmission]) : { date: '', time: '' };
      var dis = col.discharge !== -1 ? utils.parseExcelDate(row[col.discharge]) : { date: '', time: '' };
      var birth = col.birthDate !== -1 ? utils.parseExcelDate(row[col.birthDate]) : { date: '', time: '' };
      var inj = col.injuryDate !== -1 ? utils.parseExcelDate(row[col.injuryDate]) : { date: '', time: '' };

      var ops = [];
      for (var oi = 0; oi < opIndices.length; oi++) {
        var oKey = opIndices[oi];
        var map = opCols[oKey];
        var opDate = map.date !== undefined ? utils.parseExcelDate(row[map.date]).date : '';
        var opTime = map.time !== undefined ? cellText(row[map.time]) : '';
        var opName = map.name !== undefined ? cellText(row[map.name]) : '';
        var opDur = map.duration !== undefined ? cellText(row[map.duration]) : '';
        if (opDate || opTime || opName || opDur) {
          ops.push({ date: opDate, time: opTime, name: opName, duration: opDur });
        }
      }

      result.push({
        department: sheetDepartment || '',
        historyNo: historyNo,
        historyNorm: utils.normalizeHistoryNo(historyNo),
        doctor: col.doctor !== -1 ? cellText(row[col.doctor]) : '',
        admissionDate: adm.date,
        admissionTime: adm.time,
        deptAdmissionDate: deptAdm.date,
        dischargeDate: dis.date,
        fullName: fullName.replace(/\s+/g, ' '),
        birthDate: birth.date,
        unit: col.unit !== -1 ? cellText(row[col.unit]) : '',
        rank: col.rank !== -1 ? cellText(row[col.rank]) : '',
        diagnosisMain: col.diagMain !== -1 ? cellText(row[col.diagMain]) : '',
        diagnosisSecondary: col.diagSec !== -1 ? cellText(row[col.diagSec]) : '',
        complications: col.complications !== -1 ? cellText(row[col.complications]) : '',
        injuryDate: inj.date,
        dischargeReason: col.dischargeReason !== -1 ? cellText(row[col.dischargeReason]) : '',
        notes: col.notes !== -1 ? cellText(row[col.notes]) : '',
        operations: ops
      });
    }

    return result;
  }

  function parsePatientsWorkbook(arrayBuffer) {
    var XLSX = ensureXLSX();
    var wb = XLSX.read(arrayBuffer, { type: 'array', cellDates: false });
    if (!wb.SheetNames || wb.SheetNames.length === 0) {
      throw new Error('Файл Excel порожній.');
    }

    var allRows = [];
    var hasDeptSheets = false;

    wb.SheetNames.forEach(function (sheetName) {
      var upper = sheetName.trim().toUpperCase();
      if (upper === 'ЗВЕДЕННЯ') return;
      var sheetDept = (upper === 'ОПВ' || upper === 'РХП') ? upper : '';
      if (sheetDept) hasDeptSheets = true;
      var sheet = wb.Sheets[sheetName];
      var rawRows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      var rows = parseSinglePatientsSheet(rawRows, sheetDept);
      allRows = allRows.concat(rows);
    });

    return {
      rows: allRows,
      hasDeptSheets: hasDeptSheets,
      totalRows: allRows.length
    };
  }

  function applyPatientsImport(state, parsed, fallbackDepartment) {
    var next = utils.cloneObj(utils.ensureStateShape(state));
    var nowIso = new Date().toISOString();
    var added = 0;
    var updated = 0;

    parsed.rows.forEach(function (row) {
      var dept = row.department || fallbackDepartment || 'РХП';
      var id = utils.makePatientId(dept, row.historyNo, row.fullName, row.birthDate);
      var existing = next.patients[id];

      if (!existing) {
        var pt = buildNewPatient(row, dept, nowIso);
        pt.source = 'patients_xlsx';
        if (next.deletedIds[pt.id]) delete next.deletedIds[pt.id];
        next.patients[pt.id] = pt;
        added++;
      } else {
        if (row.fullName) existing.fullName = row.fullName;
        if (row.doctor) existing.doctor = row.doctor;
        if (row.admissionDate) existing.admissionDate = row.admissionDate;
        if (row.deptAdmissionDate) existing.deptAdmissionDate = row.deptAdmissionDate;
        if (row.dischargeDate) {
          existing.dischargeDate = row.dischargeDate;
          existing.status = 'discharged';
        }
        if (row.birthDate) existing.birthDate = row.birthDate;
        if (row.unit) existing.unit = row.unit;
        if (row.rank) existing.rank = row.rank;
        if (row.diagnosisMain) existing.diagnosisMain = row.diagnosisMain;
        if (row.diagnosisSecondary) existing.diagnosisSecondary = row.diagnosisSecondary;
        if (row.complications) existing.complications = row.complications;
        if (row.injuryDate) existing.injuryDate = row.injuryDate;
        if (row.dischargeReason) existing.dischargeReason = row.dischargeReason;
        if (row.notes) existing.notes = row.notes;
        if (row.operations && row.operations.length > 0) existing.operations = row.operations;
        existing.updatedAt = nowIso;
        updated++;
      }
    });

    next.revision = (next.revision || 0) + 1;
    next.updatedAt = nowIso;

    return {
      state: next,
      summary: { added: added, updated: updated }
    };
  }

  function buildDepartmentHeaders() {
    var headers = [
      '№ ',
      'ІХ №',
      'Лікуючий лікар',
      'Дата надходження',
      'Дата поступлення у відділення',
      'Дата виписки',
      'Ліжко-дні',
      'ПІП',
      'Дата народження',
      'в\\ч (місце роботи)',
      'звання',
      'Діагноз основний',
      'Супутній',
      'Ускладнення',
      'Дата поранення',
      'Днів після поранення',
      'Виписка (влк) чи перевід'
    ];
    for (var i = 1; i <= 10; i++) {
      headers.push('Дата операції №' + i);
      headers.push('Час операції №' + i);
      headers.push('Назва операції №' + i);
      headers.push('Тривалість операції №' + i);
    }
    return headers;
  }

  function buildDepartmentSheet(patients, referenceDate) {
    var XLSX = ensureXLSX();
    var headers = buildDepartmentHeaders();
    var aoa = [headers];

    var sorted = patients.slice().sort(function (a, b) {
      if (a.status !== b.status) return a.status === 'active' ? -1 : 1;
      if ((a.admissionDate || '') !== (b.admissionDate || '')) {
        return (b.admissionDate || '').localeCompare(a.admissionDate || '');
      }
      return (a.fullName || '').localeCompare(b.fullName || '', 'uk');
    });

    for (var i = 0; i < sorted.length; i++) {
      var p = sorted[i];
      var bd = utils.calculateBedDays(p, referenceDate);
      var injDays = utils.calculateDaysSinceInjury(p, referenceDate);
      var row = [
        i + 1,
        p.historyNo || '',
        p.doctor || '',
        utils.formatDateUA(p.admissionDate),
        utils.formatDateUA(p.deptAdmissionDate),
        p.status === 'discharged' ? utils.formatDateUA(p.dischargeDate) : '',
        bd !== null ? bd : '',
        p.fullName || '',
        utils.formatDateUA(p.birthDate),
        p.unit || '',
        p.rank || '',
        p.diagnosisMain || '',
        p.diagnosisSecondary || '',
        p.complications || '',
        utils.formatDateUA(p.injuryDate),
        injDays !== null ? injDays : '',
        p.dischargeReason || ''
      ];

      var ops = Array.isArray(p.operations) ? p.operations : [];
      for (var opIdx = 0; opIdx < 10; opIdx++) {
        var op = ops[opIdx] || {};
        row.push(utils.formatDateUA(op.date || ''));
        row.push(op.time || '');
        row.push(op.name || '');
        row.push(op.duration || '');
      }
      aoa.push(row);
    }

    var ws = XLSX.utils.aoa_to_sheet(aoa);
    var cols = [
      { wch: 5 },  // №
      { wch: 11 }, // ІХ №
      { wch: 18 }, // Лікар
      { wch: 16 }, // Дата надходження
      { wch: 18 }, // Дата у відділення
      { wch: 14 }, // Дата виписки
      { wch: 11 }, // Ліжко-дні
      { wch: 34 }, // ПІП
      { wch: 15 }, // Дата народження
      { wch: 18 }, // в\ч
      { wch: 18 }, // звання
      { wch: 36 }, // Діагноз основний
      { wch: 24 }, // Супутній
      { wch: 22 }, // Ускладнення
      { wch: 15 }, // Дата поранення
      { wch: 16 }, // Днів після поранення
      { wch: 24 }  // Виписка (влк) чи перевід
    ];
    for (var k = 0; k < 10; k++) {
      cols.push({ wch: 14 }, { wch: 12 }, { wch: 28 }, { wch: 14 });
    }
    ws['!cols'] = cols;
    return ws;
  }

  function buildSummarySheet(state, referenceDate, periodFrom, periodTo) {
    var XLSX = ensureXLSX();
    var stats = utils.computeStats(state.patients, {
      department: 'ALL',
      referenceDate: referenceDate,
      periodFrom: periodFrom,
      periodTo: periodTo
    });

    var aoa = [
      ['Зведення обліку пацієнтів — ОПВ та РХП'],
      ['Дата формування звіту:', utils.formatDateUA(utils.todayISO())],
      ['Дата розрахунку ліжко-днів:', utils.formatDateUA(referenceDate)],
      ['Період фільтру:', (periodFrom || periodTo) ? (utils.formatDateUA(periodFrom) + ' — ' + utils.formatDateUA(periodTo)) : 'Весь час'],
      [],
      ['1. Підсумки по відділеннях'],
      ['Відділення', 'Активні', 'Виписані', 'Всього', 'Сума ліжко-днів', 'Середній ліжко-день']
    ];

    utils.DEPARTMENTS.forEach(function (d) {
      var dt = stats.deptTotals[d];
      aoa.push([d, dt.active, dt.discharged, dt.total, dt.totalBedDays, dt.avgBedDays]);
    });
    aoa.push(['Разом', stats.activeCount, stats.dischargedCount, stats.totalCount, stats.totalBedDays, stats.avgBedDays]);

    aoa.push([]);
    aoa.push(['2. Навантаження лікарів']);
    aoa.push(['Лікуючий лікар', 'ОПВ / РХП', 'Активні', 'Виписані', 'Всього', 'Сума ліжко-днів', 'Середній ліжко-день']);

    stats.doctors.filter(function (doc) {
      return doc.active > 0;
    }).forEach(function (doc) {
      aoa.push([
        doc.doctor,
        doc.opvActive + ' / ' + doc.rhpActive,
        doc.active,
        doc.discharged,
        doc.total,
        doc.totalBedDays,
        doc.avgBedDays
      ]);
    });

    var ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = [
      { wch: 28 },
      { wch: 14 },
      { wch: 12 },
      { wch: 12 },
      { wch: 12 },
      { wch: 18 },
      { wch: 20 }
    ];
    return ws;
  }

  function exportToExcel(state, options) {
    var XLSX = ensureXLSX();
    var opts = options || {};
    var referenceDate = opts.referenceDate || utils.todayISO();
    var periodFrom = opts.periodFrom || '';
    var periodTo = opts.periodTo || '';

    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, buildSummarySheet(state, referenceDate, periodFrom, periodTo), 'Зведення');

    utils.DEPARTMENTS.forEach(function (dept) {
      var deptPatients = Object.keys(state.patients || {})
        .map(function (id) { return state.patients[id]; })
        .filter(function (p) {
          return p && p.department === dept && utils.patientMatchesPeriod(p, periodFrom, periodTo);
        });
      XLSX.utils.book_append_sheet(wb, buildDepartmentSheet(deptPatients, referenceDate), dept);
    });

    var filename = 'Пацієнти_ОПВ_РХП_' + utils.todayISO() + '.xlsx';
    XLSX.writeFile(wb, filename);
    return filename;
  }

  PatientApp.excel = {
    parseGridWorkbook: parseGridWorkbook,
    diffGridImport: diffGridImport,
    applyGridImport: applyGridImport,
    parsePatientsWorkbook: parsePatientsWorkbook,
    applyPatientsImport: applyPatientsImport,
    exportToExcel: exportToExcel
  };
})(window);
