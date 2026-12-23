(function () {
  'use strict';

  const F22_PRESSURE = ['REGULATOR NUMBER', 'REGULATOR MAKE', 'FLOW CAPACITY(m3/hr OR scmh)', 'SET PRESSURE(MBAR)', 'SSV OPSO SET PRESSURE', 'SSV UPSO SET PRESSURE', 'CRV/VENT SET PRESSURE', 'INLET PRESSURE(MBAR)', 'OUTLET PRESSURE(MBAR)', 'GAUGE STATUS(OK/NOT OK)', 'STAINER IN UPSTREAM OF REGULATOR(OK/NOT OK)'];
  const F22_METER = ['METER NUMBER', 'METER MAKE', 'METER TYPE', 'G-RATING', 'Q (MINIMUM)', 'Q (MAXIMUM)', 'METER WORKING CONDITION(YES/NO)', 'MECHANICAL READING', 'AMR SERIAL NUMBER', 'SMS FACILITY WORKING(YES/NO)'];
  const F22_SEAL = ['METER', 'EVC', 'REGULATOR', 'BYPASS', 'IL/OL ISOLATION VALVE'];
  const F22_OTHER = ['ISOLATION VALVE OPERATION(OK/NOT OK)', 'LEAK TEST(OK/NOT OK)', 'CAGE/FENCING INSTALLED(YES/NO)', 'LOCKING OF SKID(YES/NO)', 'PAINT REQUIRED(YES/NO)', 'WARNING SIGN PLATE MARKER INSTALLED(YES/NO)', 'SAFETY/WARNING SIGN BOARD(YES/NO)', 'CLAMPING(OK/NOT OK)', 'PEDESTAL(OK/NOT OK)', 'CLEANLINESS(YES/NO)', 'AVAILABILITY OF FIRE EXTINGUISHER(YES/NO)', 'APPROACH/ACCESS(OK/NOT OK)', 'JUMPER INSTALLED(YES/NO)', "DO'S & DON'T BOARD(YES/NO)"];
  const F30_PRESSURE = ['REGULATOR', 'CRV', 'SSV OPSO', 'SSV UPSO'];
  const F30_ITEMS = [
    'CONDITION OF LOCK & SEAL (OK/NOT OK)', 'CONDITION OF METER SEAL (OK/NOT OK)', 'OPERATING SET PRESSURE (OK/NOT OK)', 'CONDITION OF SDV (1&2) (OK/NOT OK)',
    'INLET & OUTLET VALVES OPERATIONAL (OK/NOT OK)', 'METER IN WORKING CONDITION (YES/NO)', 'CONDITION OF REGULATOR/METER BODY (OK/NOT OK)', 'LEAK TEST JOINTS/VENT/DRAIN (DONE/NOT DONE)',
    'FILTER DIFFERENTIAL PRESSURE UNDER LIMIT (YES/NO)', 'PRESSURE/TEMP GAUGES IN WORKING (YES/NO)', 'LOCK UP PRESSURE UNDER LIMIT (YES/NO)', 'EVC PROPERLY WORKING (YES/NO)',
    'SMS FACILITY WORKING (YES/NO)', 'PAINTING REQUIRED (YES/NO)', 'METER OILING (DONE/NOT DONE)', 'GLYCERIN LEVEL OF THERMOWELL (OK/NOT OK)',
    'CONDITION/LOCATION OF SOLAR PANEL (OK/NOT OK)', 'CONDITION OF SKID COVER (OK/NOT OK)', 'CLEANLINESS AROUND & IN SKID (OK/NOT OK)', 'CONDITION OF DCP CYLINDER (OK/NOT OK)',
    "CAUTION BOARDS/DO'S & DON'TS (YES/NO)", 'MRS EARTHING STATUS (YES/NO)', 'EVC DATA DOWNLOAD (DONE/NOT DONE)', 'FILTER CLEANING/REFITTING (DONE/NOT DONE)',
    'OLD SEAL NUMBER', 'NEW SEAL NUMBER'
  ];

  let bridgeOrigin = '';
  let bridgeWindow = null;
  let bridgeReadyPromise = null;
  let bridgeReadyResolve = null;
  let bridgeReadyTimer = null;
  const pendingRequests = new Map();
  let requestSerial = 0;
  let initialized = false;
  let saving = false;
  let searchTimer = null;
  let reports = [];
  let drafts = [];
  let activeReportTab = 'form';
  let customerSearchTimer = null;
  let customerEditRecord = null;
  let customerResults = [];
  let currentReport = null;
  let currentDraftId = '';
  let currentCustomerId = '';
  let currentCustomerName = '';
  const DRAFT_STORAGE_KEY = 'bgl_f22_f30_drafts_v1';

  function byId(id) { return document.getElementById(id); }
  function esc(value) {
    return String(value == null ? '' : value).replace(/[&<>"']/g, function (c) {
      return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c];
    });
  }
  function value(id) { return String(byId(id) && byId(id).value || '').trim(); }
  function setValue(id, val) { const el = byId(id); if (el) el.value = val == null ? '' : String(val); }
  function setStatus(message, color) {
    const el = byId('f22f30Status');
    if (!el) return;
    el.textContent = message;
    el.className = 'text-[11px] ' + (color || 'text-slate-300');
  }
  function readDrafts() {
    try {
      const saved = JSON.parse(localStorage.getItem(DRAFT_STORAGE_KEY) || '[]');
      drafts = Array.isArray(saved) ? saved : [];
    } catch (error) { drafts = []; }
    return drafts;
  }
  function writeDrafts() {
    localStorage.setItem(DRAFT_STORAGE_KEY, JSON.stringify(drafts));
    const count = byId('f22f30DraftCount');
    if (count) count.textContent = String(drafts.length);
  }
  function indiaDateTime(withTime) {
    const date = new Date();
    const day = date.toLocaleDateString('en-GB', { timeZone: 'Asia/Kolkata' });
    return withTime ? day + ' ' + date.toLocaleTimeString('en-GB', { timeZone: 'Asia/Kolkata', hour: '2-digit', minute: '2-digit', hour12: false }) : day;
  }
  function isAppsScriptOrigin(origin) {
    try {
      const parsed = new URL(origin);
      return parsed.protocol === 'https:' && (
        parsed.hostname === 'script.google.com' ||
        parsed.hostname === 'script.googleusercontent.com' ||
        parsed.hostname.endsWith('-script.googleusercontent.com')
      );
    } catch (error) { return false; }
  }

  window.addEventListener('message', function (event) {
    if (!isAppsScriptOrigin(event.origin)) return;
    const message = event.data || {};
    if (message.type === 'bgl-maintenance-bridge-ready') {
      if (!event.source) return;
      bridgeOrigin = event.origin;
      bridgeWindow = event.source;
      // Ack the actual Apps Script inner window. Requests must target this
      // source too; frame.contentWindow is only the Google wrapper frame.
      event.source.postMessage({ type: 'bgl-maintenance-bridge-ack' }, event.origin);
      if (bridgeReadyTimer) clearTimeout(bridgeReadyTimer);
      if (bridgeReadyResolve) bridgeReadyResolve();
      bridgeReadyPromise = null;
      bridgeReadyResolve = null;
      setStatus('Connected to Google Sheets and Drive.', 'text-teal-300');
      return;
    }
    if (message.type !== 'bgl-maintenance-bridge-result' || !message.requestId) return;
    if (event.source !== bridgeWindow || event.origin !== bridgeOrigin) return;
    const pending = pendingRequests.get(message.requestId);
    if (!pending) return;
    pendingRequests.delete(message.requestId);
    clearTimeout(pending.timer);
    if (message.ok) pending.resolve(message.result);
    else pending.reject(new Error(message.error || 'The report backend returned an error.'));
  });
  function waitForBridge() {
    if (bridgeOrigin) return Promise.resolve();
    if (!bridgeReadyPromise) bridgeReadyPromise = new Promise(function (resolve, reject) {
      bridgeReadyResolve = resolve;
      bridgeReadyTimer = setTimeout(function () {
        bridgeReadyPromise = null;
        bridgeReadyResolve = null;
        reject(new Error('Apps Script bridge did not respond. Deploy apps-script/Code.gs and apps-script/Bridge.html, then reload this page.'));
      }, 18000);
    });
    return bridgeReadyPromise;
  }

  async function api(action, payload) {
    await waitForBridge();
    if (!bridgeWindow || !bridgeOrigin) throw new Error('The report bridge is not available.');
    const requestId = 'm' + Date.now() + '-' + (++requestSerial);
    return new Promise(function (resolve, reject) {
      const timer = setTimeout(function () {
        pendingRequests.delete(requestId);
        reject(new Error('The Apps Script request timed out. Try again.'));
      }, 45000);
      pendingRequests.set(requestId, { resolve: resolve, reject: reject, timer: timer });
      bridgeWindow.postMessage({ type: 'bgl-maintenance-bridge-request', requestId: requestId, action: action, payload: payload || {} }, bridgeOrigin);
    });
  }

  function field(label, id, val, extraClass, placeholder) {
    return '<label class="block text-[11px] text-slate-400 ' + (extraClass || '') + '">' + label +
      '<input id="' + id + '" value="' + esc(val || '') + '" placeholder="' + esc(placeholder || '') + '" class="mt-1 w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white">' +
      '</label>';
  }
  function choiceOptions(label) {
    const match = String(label).match(/\(([^()]*)\)\s*$/);
    return match && match[1].includes('/') ? match[1].split('/').map(function (item) { return item.trim(); }).filter(Boolean) : [];
  }
  function rowHtml(prefix, index, label, leftLabel, rightLabel) {
    const options = choiceOptions(label);
    const leftControl = options.length
      ? '<fieldset aria-label="' + esc(leftLabel) + '" class="mt-1 min-h-[34px] flex flex-wrap items-center gap-x-3 gap-y-1 rounded-lg border border-slate-700 bg-slate-950 px-2.5 py-1.5">' + options.map(function (option) {
        return '<label class="inline-flex items-center gap-1.5 text-[11px] text-slate-200"><input type="radio" name="' + prefix + '_left_' + index + '" value="' + esc(option) + '" class="h-4 w-4 accent-teal-400"><span>' + esc(option) + '</span></label>';
      }).join('') + '</fieldset>'
      : '<input id="' + prefix + '_left_' + index + '" class="mt-1 w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white">';
    return '<div class="grid grid-cols-1 md:grid-cols-[minmax(160px,0.8fr)_minmax(0,1fr)_minmax(0,1fr)] gap-2 rounded-lg border border-slate-800 bg-slate-950/60 p-2">' +
      '<div class="text-[11px] font-semibold text-slate-200 md:pt-2">' + esc(label) + '</div>' +
      '<div class="block text-[10px] text-slate-500">' + leftLabel + leftControl + '</div>' +
      '<label class="block text-[10px] text-slate-500">' + rightLabel + '<input id="' + prefix + '_right_' + index + '" class="mt-1 w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white"></label>' +
      '</div>';
  }
  function f30CheckRowHtml(index, label) {
    const options = choiceOptions(label);
    const condition = options.length
      ? '<fieldset aria-label="Condition" class="mt-1 min-h-[38px] flex flex-wrap items-center gap-x-3 gap-y-1 rounded-lg border border-slate-700 bg-slate-950 px-2.5 py-2">' + options.map(function (option) {
        return '<label class="inline-flex items-center gap-1.5 text-[11px] text-slate-200"><input type="radio" name="mf30_c_cond_' + index + '" value="' + esc(option) + '" class="h-4 w-4 accent-teal-400"><span>' + esc(option) + '</span></label>';
      }).join('') + '</fieldset>'
      : '<input id="mf30_c_left_' + index + '" placeholder="Enter value" class="mt-1 w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white">';
    return '<div class="grid grid-cols-1 md:grid-cols-[minmax(160px,0.8fr)_minmax(0,1fr)_minmax(0,1fr)] gap-2 rounded-lg border border-slate-800 bg-slate-950/60 p-2">' +
      '<div class="text-[11px] font-semibold text-slate-200 md:pt-2">' + esc(label) + '</div>' +
      '<div class="block text-[10px] text-slate-500">Condition' + condition + '</div>' +
      '<label class="block text-[10px] text-slate-500">Remark<input id="mf30_c_right_' + index + '" class="mt-1 w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white"></label></div>';
  }
  function section(title, rows) {
    return '<section class="space-y-2"><h4 class="font-bold text-teal-300 border-b border-slate-800 pb-1">' + title + '</h4>' + rows + '</section>';
  }
  function rowsFor(prefix, labels, left, right) {
    return labels.map(function (label, i) { return rowHtml(prefix, i, (i + 1) + '. ' + label, left, right); }).join('');
  }

  function buildF22() {
    const today = indiaDateTime(false);
    const tech = typeof currentUser !== 'undefined' && currentUser && currentUser.name || '';
    const html = '<div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2">' +
      field('Customer Name', 'mf22_name', currentCustomerName) +
      field('Date', 'mf22_date', today) +
      field('Address', 'mf22_addr', '') +
      field('Skid Make / Type', 'mf22_skid', '') +
      field('Flow Capacity', 'mf22_cap', '') +
      field('Industrial / Commercial', 'mf22_type', '') +
      '</div>' +
      section('PRESSURE CHECK POINTS', rowsFor('mf22_p', F22_PRESSURE, 'Observation', 'Action Taken')) +
      section('METER CHECK POINTS', rowsFor('mf22_m', F22_METER, 'Observation', 'Action Taken')) +
      section('SEAL NUMBER', rowsFor('mf22_s', F22_SEAL, 'Observation', 'Action Taken')) +
      section('OTHER CHECK POINTS', rowsFor('mf22_o', F22_OTHER, 'Observation', 'Action Taken')) +
      '<label class="block text-[11px] text-slate-400">Any Other Observation<textarea id="mf22_otherObs" rows="2" class="mt-1 w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white"></textarea></label>' +
      '<div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">' +
      field('Maintenance Tech Name', 'mf22_tname', tech) + field('Tech Designation', 'mf22_tdes', '') + field('Tech Signature', 'mf22_tsig', '') +
      field('Site In-Charge Name', 'mf22_sname', '') + field('Site In-Charge Designation', 'mf22_sdes', '') + field('Site In-Charge Signature', 'mf22_ssig', '') + '</div>';
    byId('f22f30FormBody').innerHTML = html;
  }

  function buildF30() {
    const today = indiaDateTime(false);
    const now = indiaDateTime(true);
    const tech = typeof currentUser !== 'undefined' && currentUser && currentUser.name || '';
    const pressureRows = F30_PRESSURE.map(function (label, i) {
      return '<div class="grid grid-cols-[minmax(90px,0.55fr)_minmax(0,1fr)_minmax(0,1fr)] gap-2 items-center rounded-lg border border-slate-800 bg-slate-950/60 p-2">' +
        '<b class="text-[11px] text-slate-200">' + label + '</b>' +
        '<label class="text-[10px] text-slate-500">Working<input id="mf30_pw_' + i + '" inputmode="decimal" placeholder="Pressure" class="mt-1 w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white"></label>' +
        '<label class="text-[10px] text-slate-500">Standby<input id="mf30_ps_' + i + '" inputmode="decimal" placeholder="Pressure" class="mt-1 w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white"></label></div>';
    }).join('');
    const checks = F30_ITEMS.map(function (label, i) { return f30CheckRowHtml(i, 'SN ' + (i + 1) + '. ' + label); }).join('');
    byId('f22f30FormBody').innerHTML =
      '<div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2">' +
      field('Site Location (Address)', 'mf30_loc', '') + field('Purpose of Opening Skid', 'mf30_purp', 'Maintenance') +
      field('Date & Time', 'mf30_dt', now) + field('Customer', 'mf30_cust', currentCustomerName) +
      field('Flow Capacity (SCMH)', 'mf30_cap', '') + field('Working Stream', 'mf30_ws', '') +
      field('Skid Make / No.', 'mf30_skid', '') + field('Meter No.', 'mf30_meter', '') + '</div>' +
      section('PRESSURE SETTING · WORKING / STANDBY', '<p class="text-[10px] text-slate-500">Enter each reading in its own cell. Component names are added by the sheet template.</p>' + pressureRows) +
      section('CHECK POINTS (SN 1–26)', checks) +
      '<div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">' +
      field('Maintenance By Name', 'mf30_mname', tech) + field('Maintenance Sign', 'mf30_msig', '') + field('Maintenance Date', 'mf30_mdate', today) +
      field('Verified By (O&M Executive)', 'mf30_ename', '') + field('Verified By Sign', 'mf30_esig', '') + field('Verified Date', 'mf30_edate', today) + '</div>';
  }

  function f22f30BuildForm() {
    if (!byId('f22f30FormBody')) return;
    if (byId('f22f30Format').value === 'F-30') buildF30(); else buildF22();
    if (currentReport) hydrate(currentReport);
  }

  function currentFormat() { return byId('f22f30Format').value; }
  function collectPair(prefix, labels, valueKey, actionKey) {
    return labels.map(function (label, i) {
      const row = { sn: i + 1, lbl: label };
      const selected = document.querySelector('input[name="' + prefix + '_left_' + i + '"]:checked');
      row[valueKey] = selected ? selected.value : value(prefix + '_left_' + i);
      row[actionKey] = value(prefix + '_right_' + i);
      return row;
    });
  }
  function collect() {
    const fmt = currentFormat();
    if (fmt === 'F-22') {
      const d = {
        name: value('mf22_name'), date: value('mf22_date'), addr: value('mf22_addr'), skid: value('mf22_skid'), cap: value('mf22_cap'), type: value('mf22_type'),
        otherObs: value('mf22_otherObs'), tname: value('mf22_tname'), tdes: value('mf22_tdes'), tsig: value('mf22_tsig'),
        sname: value('mf22_sname'), sdes: value('mf22_sdes'), ssig: value('mf22_ssig'),
        pressure: collectPair('mf22_p', F22_PRESSURE, 'obs', 'act'), meter: collectPair('mf22_m', F22_METER, 'obs', 'act'),
        seal: collectPair('mf22_s', F22_SEAL, 'obs', 'act'), other: collectPair('mf22_o', F22_OTHER, 'obs', 'act')
      };
      return { formatType: fmt, customerName: d.name, techName: d.tname, chargeName: d.sname, data: d };
    }
    const d = {
      loc: value('mf30_loc'), purp: value('mf30_purp'), dt: value('mf30_dt'), cust: value('mf30_cust'), cap: value('mf30_cap'),
      ws: value('mf30_ws'), skid: value('mf30_skid'), meter: value('mf30_meter'), mname: value('mf30_mname'), msig: value('mf30_msig'),
      mdate: value('mf30_mdate'), ename: value('mf30_ename'), esig: value('mf30_esig'), edate: value('mf30_edate'),
      ps: F30_PRESSURE.map(function (label, i) { return { sn: i + 1, lbl: label, w: value('mf30_pw_' + i), s: value('mf30_ps_' + i) }; }),
      checks: F30_ITEMS.map(function (label, i) { return { sn: i + 1, lbl: label, cond: readF30Condition(i), rem: value('mf30_c_right_' + i) }; })
    };
    return { formatType: fmt, customerName: d.cust, techName: d.mname, chargeName: d.ename, data: d };
  }

  function setPair(prefix, index, left, right) {
    const radios = document.querySelectorAll('input[name="' + prefix + '_left_' + index + '"]');
    if (radios.length) {
      const wanted = String(left == null ? '' : left).trim().toLowerCase();
      radios.forEach(function (radio) { radio.checked = radio.value.trim().toLowerCase() === wanted; });
    } else setValue(prefix + '_left_' + index, left);
    setValue(prefix + '_right_' + index, right);
  }
  function readF30Condition(index) {
    const selected = document.querySelector('input[name="mf30_c_cond_' + index + '"]:checked');
    return selected ? selected.value : value('mf30_c_left_' + index);
  }
  function setF30Condition(index, nextValue) {
    const radios = document.querySelectorAll('input[name="mf30_c_cond_' + index + '"]');
    if (radios.length) {
      const wanted = String(nextValue == null ? '' : nextValue).trim().toLowerCase();
      radios.forEach(function (radio) { radio.checked = radio.value.trim().toLowerCase() === wanted; });
    } else setValue('mf30_c_left_' + index, nextValue);
  }
  function hydrate(record) {
    const d = record.data || {};
    const pairs = function (prefix, list, leftKey, rightKey) {
      (list || []).forEach(function (item, index) {
        const left = item[leftKey] != null ? item[leftKey] : (item.v != null ? item.v : (item.obs || item.cond || item.condition || ''));
        const right = item[rightKey] != null ? item[rightKey] : (item.a != null ? item.a : (item.act || item.rem || item.remark || ''));
        setPair(prefix, index, left, right);
      });
    };
    if (record.formatType === 'F-22') {
      ['name', 'date', 'addr', 'skid', 'cap', 'type', 'otherObs', 'tname', 'tdes', 'tsig', 'sname', 'sdes', 'ssig'].forEach(function (key) { setValue('mf22_' + key, d[key]); });
      pairs('mf22_p', d.pressure, 'obs', 'act'); pairs('mf22_m', d.meter, 'obs', 'act');
      pairs('mf22_s', d.seal, 'obs', 'act'); pairs('mf22_o', d.other, 'obs', 'act');
    } else {
      ['loc', 'purp', 'dt', 'cust', 'cap', 'ws', 'skid', 'meter', 'mname', 'msig', 'mdate', 'ename', 'esig', 'edate'].forEach(function (key) { setValue('mf30_' + key, d[key]); });
      (d.ps || []).forEach(function (item, index) {
        setValue('mf30_pw_' + index, item.w != null ? item.w : (item.workingValue || item.workingPressure || ''));
        setValue('mf30_ps_' + index, item.s != null ? item.s : (item.standbyValue || item.standbyPressure || ''));
      });
      (d.checks || []).forEach(function (item, index) {
        const left = item.cond != null ? item.cond : (item.condition != null ? item.condition : (item.obs != null ? item.obs : item.v));
        const right = item.rem != null ? item.rem : (item.remark != null ? item.remark : (item.act != null ? item.act : item.a));
        setF30Condition(index, left || '');
        setValue('mf30_c_right_' + index, right || '');
      });
    }
  }

  function reportSearchText(record) {
    return [record.slNo, record.formatType, record.customerName, record.customerId, record.techName, record.savedAt, record.updatedAt].join(' ').toLowerCase();
  }
  function f22f30SetTab(tab) {
    activeReportTab = tab === 'drafts' || tab === 'submitted' ? tab : 'form';
    const editor = byId('f22f30EditorPanel');
    const listContent = byId('f22f30ListContent');
    if (editor) editor.classList.toggle('hidden', activeReportTab !== 'form');
    if (listContent) listContent.classList.toggle('hidden', activeReportTab === 'form');
    ['form', 'drafts', 'submitted'].forEach(function (name) {
      const button = byId('f22f30Tab' + (name === 'form' ? 'Form' : (name === 'drafts' ? 'Drafts' : 'Submitted')));
      if (!button) return;
      button.className = 'px-2.5 py-1.5 rounded-lg text-[11px] font-semibold ' + (activeReportTab === name ? 'bg-teal-600 text-white' : 'bg-slate-800 text-slate-300');
    });
    const hint = byId('f22f30ListHint');
    if (hint) hint.textContent = activeReportTab === 'form' ? 'Create a new report or choose a saved report tab' : (activeReportTab === 'drafts' ? 'Drafts are saved in this browser and can be edited' : 'Select a submitted report to edit it');
    renderSaved();
  }
  function renderSaved() {
    const box = byId('f22f30SavedList');
    if (!box) return;
    const q = String(byId('f22f30SearchSaved').value || '').trim().toLowerCase();
    const source = activeReportTab === 'drafts' ? readDrafts() : reports;
    const list = source.filter(function (r) { return !q || reportSearchText(r).includes(q); });
    const submittedCount = byId('f22f30SubmittedCount');
    if (submittedCount) submittedCount.textContent = String(reports.length);
    box.replaceChildren();
    if (!list.length) {
      const empty = document.createElement('p');
      empty.className = 'text-[11px] text-slate-500';
      empty.textContent = activeReportTab === 'drafts' ? 'No saved drafts yet. Start a report and choose Save Draft.' : 'No matching submitted F-22 / F-30 reports.';
      box.appendChild(empty);
      return;
    }
    list.forEach(function (record) {
      const row = document.createElement('div');
      row.className = 'flex items-center gap-2 rounded-lg border border-slate-800 bg-slate-900 p-2';
      const open = document.createElement('button');
      open.type = 'button';
      open.className = 'min-w-0 flex-1 text-left';
      open.innerHTML = '<b class="text-teal-300 font-mono">' + esc(activeReportTab === 'drafts' ? 'DRAFT' : record.slNo) + '</b> · <span class="text-white font-semibold">' + esc(record.customerName || 'Unnamed customer') + '</span> <span class="text-slate-400">(' + esc(record.formatType) + ')</span><div class="text-[10px] text-slate-500 mt-0.5">' + esc(record.updatedAt || record.savedAt || '') + '</div>';
      open.addEventListener('click', function () { f22f30Edit(record, activeReportTab === 'drafts'); });
      row.appendChild(open);
      if (activeReportTab === 'drafts') {
        const remove = document.createElement('button');
        remove.type = 'button'; remove.className = 'px-2 py-1 rounded bg-rose-950 text-rose-300 text-[10px]'; remove.textContent = 'Delete';
        remove.addEventListener('click', function (event) {
          event.stopPropagation();
          drafts = readDrafts().filter(function (draft) { return draft.draftId !== record.draftId; });
          writeDrafts(); renderSaved();
        });
        row.appendChild(remove);
      } else if (record.pdfUrl) {
        const link = document.createElement('a');
        link.href = record.pdfUrl;
        link.target = '_blank';
        link.rel = 'noopener noreferrer';
        link.title = 'Open saved PDF';
        link.className = 'px-2 py-1 rounded bg-slate-800 text-indigo-300 text-[10px]';
        link.innerHTML = '<i class="fa-solid fa-file-pdf"></i>';
        row.appendChild(link);
      }
      box.appendChild(row);
    });
  }

  async function f22f30LoadSaved(showStatus) {
    try {
      const query = String(byId('f22f30SearchSaved').value || '').trim();
      reports = await api('listSavedMaintenanceReports', { query: query });
      reports = Array.isArray(reports) ? reports : [];
      readDrafts();
      renderSaved();
      if (showStatus) setStatus('Saved reports refreshed from Google Sheets.', 'text-teal-300');
    } catch (error) {
      renderSaved();
      setStatus(error.message, 'text-rose-300');
    }
  }
  function f22f30ScheduleSearch() {
    clearTimeout(searchTimer);
    searchTimer = setTimeout(function () { f22f30LoadSaved(false); }, 350);
  }
  function f22f30ScheduleCustomerSearch() {
    clearTimeout(customerSearchTimer);
    const query = String(byId('f22f30SearchCustomer').value || '').trim();
    if (query.length < 2) {
      customerResults = [];
      renderCustomerResults('Enter at least 2 characters to search Sheet1.');
      return;
    }
    customerSearchTimer = setTimeout(function () { f22f30SearchCustomers(false); }, 350);
  }
  async function f22f30SearchCustomers(showStatus) {
    const query = String(byId('f22f30SearchCustomer').value || '').trim();
    if (query.length < 2) {
      renderCustomerResults('Enter at least 2 characters to search Sheet1.');
      if (showStatus) setStatus('Type at least 2 characters to search the Sheet1 customer list.', 'text-amber-300');
      return;
    }
    renderCustomerResults('Searching Sheet1…');
    try {
      const result = await api('searchCustomers', { query: query });
      customerResults = Array.isArray(result) ? result : [];
      renderCustomerResults(customerResults.length ? '' : 'No matching customer found in Sheet1.');
      if (showStatus) setStatus(customerResults.length + ' customer result(s) found in Sheet1.', 'text-teal-300');
    } catch (error) {
      customerResults = [];
      renderCustomerResults(error.message);
      if (showStatus) setStatus(error.message, 'text-rose-300');
    }
  }
  async function f22f30Init() {
    if (!initialized) {
      initialized = true;
      f22f30BuildForm();
      readDrafts(); writeDrafts(); f22f30SetTab('form');
      waitForBridge().then(function () { f22f30LoadSaved(false); }).catch(function (error) { setStatus(error.message, 'text-amber-300'); });
      f22f30StartNew();
    } else {
      await f22f30LoadSaved(false);
    }
  }
  async function f22f30StartNew() {
    currentReport = null;
    currentDraftId = '';
    currentCustomerId = '';
    currentCustomerName = '';
    byId('f22f30CustomerSummary').textContent = 'Search Sheet1 by customer name, ID, or contact, then choose Use in Report.';
    byId('f22f30ModeBadge').textContent = 'New Report';
    byId('f22f30Format').value = byId('f22f30Format').value || 'F-22';
    f22f30SetTab('form');
    f22f30BuildForm();
    byId('f22f30SlDisplay').textContent = 'SL. NO.: E03';
    setStatus('Starting a new report…', 'text-amber-300');
    try {
      const next = await api('getNextSlNo', {});
      byId('f22f30SlDisplay').textContent = 'SL. NO.: ' + next;
      setStatus('Ready. Report number is assigned again safely when saved.', 'text-teal-300');
    } catch (error) {
      setStatus(error.message, 'text-amber-300');
    }
  }
  function f22f30Edit(record, isDraft) {
    currentReport = isDraft ? null : record;
    currentDraftId = isDraft ? (record.draftId || '') : '';
    currentCustomerId = record.customerId || '';
    currentCustomerName = record.customerName || '';
    f22f30SetTab('form');
    byId('f22f30Format').value = record.formatType === 'F-30' ? 'F-30' : 'F-22';
    byId('f22f30SlDisplay').textContent = isDraft ? 'SL. NO.: assigned on submit' : ('SL. NO.: ' + (record.slNo || ''));
    byId('f22f30ModeBadge').textContent = isDraft ? 'Editing Draft' : ('Editing ' + (record.slNo || 'report'));
    f22f30BuildForm();
    hydrate(record);
    setStatus(isDraft ? 'Editing a saved draft. Submit to assign the next Sl. No.' : 'Editing the saved Google Sheets report. Saving keeps its Sl. No.', 'text-teal-300');
  }

  function customerField(record, pattern) {
    const fields = record && Array.isArray(record.fields) ? record.fields : [];
    const fieldRecord = fields.find(function (item) { return pattern.test(String(item.label || '')); });
    return fieldRecord ? String(fieldRecord.value || '').trim() : '';
  }
  function customerSummary(record) {
    const name = String(record.name || customerField(record, /customer.*name|name.*customer/i) || '').trim();
    const id = String(record.customerId || customerField(record, /^customer\s*id$/i) || '').trim();
    const contact = String(record.contact || customerField(record, /contact|mobile|phone/i) || '').trim();
    const location = customerField(record, /^location$/i);
    const address = customerField(record, /registered.*address|address/i);
    const type = customerField(record, /type.*customer|customer.*type/i);
    return { name: name, id: id, contact: contact, location: location, address: address, type: type };
  }
  function renderCustomerResults(message) {
    const box = byId('f22f30CustomerResults');
    if (!box) return;
    box.replaceChildren();
    if (message) {
      const hint = document.createElement('p'); hint.className = 'text-[11px] text-slate-500'; hint.textContent = message; box.appendChild(hint); return;
    }
    customerResults.forEach(function (record) {
      const details = customerSummary(record);
      const card = document.createElement('article');
      card.className = 'rounded-lg border border-slate-800 bg-slate-900 p-2.5 space-y-1.5';
      const title = document.createElement('h4'); title.className = 'text-xs font-bold text-white'; title.textContent = details.name || 'Unnamed customer';
      const meta = document.createElement('p'); meta.className = 'text-[10px] text-slate-400';
      meta.textContent = ['ID: ' + (details.id || '—'), details.location, details.address, details.contact ? 'Contact: ' + details.contact : '', details.type].filter(Boolean).join(' · ');
      const actions = document.createElement('div'); actions.className = 'flex flex-wrap gap-1.5 pt-1';
      const use = document.createElement('button'); use.type = 'button'; use.className = 'px-2.5 py-1.5 rounded-lg bg-teal-700 hover:bg-teal-600 text-white text-[10px] font-semibold'; use.textContent = 'Use in Report';
      use.addEventListener('click', function () { f22f30UseCustomer(record); });
      const edit = document.createElement('button'); edit.type = 'button'; edit.className = 'px-2.5 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-teal-300 text-[10px] font-semibold'; edit.textContent = 'Edit Customer';
      edit.addEventListener('click', function () { f22f30OpenCustomerEditor(record); });
      actions.append(use, edit); card.append(title, meta, actions); box.appendChild(card);
    });
  }
  function f22f30UseCustomer(record) {
    if (!record) return;
    const details = customerSummary(record);
    currentCustomerId = details.id;
    currentCustomerName = details.name;
    f22f30SetTab('form');
    if (currentFormat() === 'F-22') {
      setValue('mf22_name', details.name);
      setValue('mf22_addr', details.address || details.location);
      setValue('mf22_type', details.type);
      setValue('mf22_cap', customerField(record, /flow\s*capacity|capacity.*scmh/i));
      setValue('mf22_skid', customerField(record, /skid.*(?:make|type|no)|skid\s*number/i));
      const meter = customerField(record, /meter\s*(?:no|number|serial|id)/i);
      if (meter) setValue('mf22_m_left_0', meter);
    } else {
      setValue('mf30_cust', details.name);
      setValue('mf30_loc', details.address || details.location);
      setValue('mf30_cap', customerField(record, /flow\s*capacity|capacity.*scmh/i));
      setValue('mf30_skid', customerField(record, /skid.*(?:make|type|no)|skid\s*number/i));
      setValue('mf30_meter', customerField(record, /meter\s*(?:no|number|serial|id)/i));
    }
    byId('f22f30CustomerSummary').textContent = details.name + (details.id ? ' · ID: ' + details.id : '') + (details.location ? ' · ' + details.location : '');
    setStatus('Customer details linked to the report. Customer ID will be saved with the Maintenance_Reports row.', 'text-teal-300');
  }
  function f22f30OpenCustomerEditor(record) {
    customerEditRecord = record;
    const box = byId('f22f30CustomerEditFields');
    box.replaceChildren();
    byId('f22f30CustomerEditTitle').textContent = 'Update customer data · ' + customerSummary(record).name;
    (record.fields || []).forEach(function (item) {
      const label = document.createElement('label'); label.className = 'block min-w-0 text-[11px] text-slate-400';
      const caption = document.createElement('span'); caption.className = 'block mb-1 truncate'; caption.textContent = item.label;
      const input = document.createElement('input'); input.type = 'text'; input.value = item.value == null ? '' : String(item.value); input.dataset.colIndex = String(item.colIndex); input.maxLength = 5000;
      input.disabled = item.editable === false;
      if (input.disabled) input.title = 'Formula or report audit field is read-only';
      input.className = 'w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white';
      label.append(caption, input); box.appendChild(label);
    });
    byId('f22f30CustomerEditStatus').textContent = '';
    byId('f22f30CustomerEditModal').classList.remove('hidden');
  }
  function f22f30CloseCustomerEditor() {
    byId('f22f30CustomerEditModal').classList.add('hidden');
    customerEditRecord = null;
  }
  async function f22f30SaveCustomerEdits() {
    if (!customerEditRecord) return;
    const button = byId('f22f30CustomerEditSave');
    const status = byId('f22f30CustomerEditStatus');
    const updates = Array.from(byId('f22f30CustomerEditFields').querySelectorAll('[data-col-index]')).map(function (input) {
      return { colIndex: Number(input.dataset.colIndex), value: input.value };
    }).filter(function (item) {
      const original = (customerEditRecord.fields || []).find(function (field) { return Number(field.colIndex) === item.colIndex; });
      return original && String(original.value == null ? '' : original.value) !== String(item.value);
    });
    if (!updates.length) { status.textContent = 'No customer changes to save.'; return; }
    const wasSelected = (currentCustomerId && currentCustomerId === String(customerEditRecord.customerId || '')) || (!currentCustomerId && currentCustomerName === customerEditRecord.name);
    button.disabled = true; status.textContent = 'Saving customer fields and writing the OLD / NEW history rows…';
    try {
      const result = await api('updateMaintenanceCustomerDetails', {
        rowNum: customerEditRecord.rowNum,
        customerId: customerEditRecord.customerId || '',
        customerName: customerEditRecord.name || '',
        updates: updates
      });
      status.textContent = result.message;
      const changedId = updates.find(function (item) { return item.colIndex === 3; });
      const changedName = updates.find(function (item) { return item.colIndex === 2; });
      const query = String((changedId && changedId.value) || (changedName && changedName.value) || byId('f22f30SearchCustomer').value || '').trim();
      if (query) byId('f22f30SearchCustomer').value = query;
      await f22f30SearchCustomers(false);
      if (wasSelected) {
        const refreshed = customerResults.find(function (record) { return Number(record.rowNum) === Number(result.rowNum); });
        if (refreshed) f22f30UseCustomer(refreshed);
      }
      if (query) setStatus(result.message, 'text-teal-300');
      window.setTimeout(f22f30CloseCustomerEditor, 650);
    } catch (error) { status.textContent = error.message; }
    finally { button.disabled = false; }
  }
  function f22f30PullFromCustomer(record) {
    if (record) f22f30UseCustomer(record);
    else if (customerResults.length === 1) f22f30UseCustomer(customerResults[0]);
    else setStatus('Search Sheet1 and choose Use in Report beside the matching customer.', 'text-amber-300');
  }

  function f22f30SaveDraft() {
    let report;
    try { report = collect(); }
    catch (error) { setStatus(error.message || 'Could not read the report form.', 'text-rose-300'); return; }
    const now = indiaDateTime(true);
    const existing = currentDraftId ? readDrafts().find(function (draft) { return draft.draftId === currentDraftId; }) : null;
    const draft = {
      draftId: currentDraftId || ('draft-' + Date.now() + '-' + Math.random().toString(36).slice(2, 8)),
      formatType: report.formatType,
      customerName: report.customerName || currentCustomerName,
      customerId: currentCustomerId || (currentReport && currentReport.customerId) || '',
      techName: report.techName || '',
      chargeName: report.chargeName || '',
      data: report.data,
      createdAt: existing && existing.createdAt || now,
      updatedAt: now
    };
    drafts = readDrafts();
    const index = drafts.findIndex(function (item) { return item.draftId === draft.draftId; });
    if (index >= 0) drafts[index] = draft; else drafts.unshift(draft);
    writeDrafts();
    currentDraftId = draft.draftId;
    currentReport = null;
    currentCustomerId = draft.customerId;
    currentCustomerName = draft.customerName;
    byId('f22f30ModeBadge').textContent = 'Draft saved';
    byId('f22f30SlDisplay').textContent = 'SL. NO.: assigned on submit';
    f22f30SetTab('form');
    setStatus('Draft saved in this browser. Open Saved Drafts to continue later.', 'text-amber-300');
  }

  async function f22f30Save(generatePdf) {
    if (saving) return;
    saving = true;
    const saveButton = byId('f22f30SaveBtn');
    const pdfButton = byId('f22f30PdfBtn');
    saveButton.disabled = true; pdfButton.disabled = true;
    setStatus(generatePdf ? 'Saving report and generating the A4 PDF…' : 'Saving report to Google Sheets…', 'text-amber-300');
    try {
      const report = collect();
      const payload = {
        editSheetRow: currentReport ? currentReport.sheetRow : 0,
        slNo: currentReport ? currentReport.slNo : '',
        existingPdfUrl: currentReport ? currentReport.pdfUrl : '',
        formatType: report.formatType,
        customerName: report.customerName || currentCustomerName,
        customerId: currentCustomerId || (currentReport && currentReport.customerId) || '',
        techName: report.techName || '',
        chargeName: report.chargeName || '',
        data: report.data,
        generatePdf: !!generatePdf
      };
      const result = await api('saveOrUpdateMaintenanceReport', payload);
      currentReport = Object.assign({}, currentReport || {}, result, payload, {
        sheetRow: result.sheetRow,
        slNo: result.slNo,
        pdfUrl: result.pdfUrl || payload.existingPdfUrl,
        savedAt: result.time,
        customerName: payload.customerName,
        customerId: payload.customerId,
        data: payload.data
      });
      currentCustomerId = payload.customerId;
      currentCustomerName = payload.customerName;
      if (currentDraftId) {
        drafts = readDrafts().filter(function (draft) { return draft.draftId !== currentDraftId; });
        currentDraftId = '';
        writeDrafts();
      }
      byId('f22f30SlDisplay').textContent = 'SL. NO.: ' + result.slNo;
      byId('f22f30ModeBadge').textContent = 'Saved ' + result.slNo;
      setStatus(result.message + (result.pdfUrl ? ' · PDF saved to Drive.' : ''), 'text-teal-300');
      await f22f30LoadSaved(false);
      if (generatePdf && result.pdfUrl) window.open(result.pdfUrl, '_blank', 'noopener');
    } catch (error) {
      setStatus(error.message, 'text-rose-300');
    } finally {
      saving = false;
      saveButton.disabled = false; pdfButton.disabled = false;
    }
  }

  window.f22f30Init = f22f30Init;
  window.f22f30StartNew = f22f30StartNew;
  window.f22f30BuildForm = f22f30BuildForm;
  window.f22f30LoadSaved = f22f30LoadSaved;
  window.f22f30ScheduleSearch = f22f30ScheduleSearch;
  window.f22f30ScheduleCustomerSearch = f22f30ScheduleCustomerSearch;
  window.f22f30SearchCustomers = f22f30SearchCustomers;
  window.f22f30SetTab = f22f30SetTab;
  window.f22f30Edit = f22f30Edit;
  window.f22f30PullFromCustomer = f22f30PullFromCustomer;
  window.f22f30UseCustomer = f22f30UseCustomer;
  window.f22f30OpenCustomerEditor = f22f30OpenCustomerEditor;
  window.f22f30CloseCustomerEditor = f22f30CloseCustomerEditor;
  window.f22f30SaveCustomerEdits = f22f30SaveCustomerEdits;
  window.f22f30SaveDraft = f22f30SaveDraft;
  window.f22f30Save = f22f30Save;
})();
