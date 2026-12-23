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
  let bridgeReadyPromise = null;
  let bridgeReadyResolve = null;
  let bridgeReadyTimer = null;
  const pendingRequests = new Map();
  let requestSerial = 0;
  let initialized = false;
  let saving = false;
  let searchTimer = null;
  let reports = [];
  let currentReport = null;
  let currentCustomerId = '';
  let currentCustomerName = '';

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
  function indiaDateTime(withTime) {
    const date = new Date();
    const day = date.toLocaleDateString('en-GB', { timeZone: 'Asia/Kolkata' });
    return withTime ? day + ' ' + date.toLocaleTimeString('en-GB', { timeZone: 'Asia/Kolkata', hour: '2-digit', minute: '2-digit', hour12: false }) : day;
  }
  function pingBridge() {
    const frame = byId('f22f30BridgeFrame');
    if (frame && frame.contentWindow) frame.contentWindow.postMessage({ type: 'bgl-maintenance-bridge-ping' }, '*');
  }

  window.addEventListener('message', function (event) {
    const frame = byId('f22f30BridgeFrame');
    if (!frame || event.source !== frame.contentWindow) return;
    if (event.origin !== 'https://script.google.com' && event.origin !== 'https://script.googleusercontent.com') return;
    const message = event.data || {};
    if (message.type === 'bgl-maintenance-bridge-ready') {
      bridgeOrigin = event.origin;
      if (bridgeReadyTimer) clearTimeout(bridgeReadyTimer);
      if (bridgeReadyResolve) bridgeReadyResolve();
      bridgeReadyPromise = null;
      bridgeReadyResolve = null;
      setStatus('Connected to Google Sheets and Drive.', 'text-teal-300');
      return;
    }
    if (message.type !== 'bgl-maintenance-bridge-result' || !message.requestId) return;
    const pending = pendingRequests.get(message.requestId);
    if (!pending) return;
    pendingRequests.delete(message.requestId);
    clearTimeout(pending.timer);
    if (message.ok) pending.resolve(message.result);
    else pending.reject(new Error(message.error || 'The report backend returned an error.'));
  });
  const bridgeFrame = byId('f22f30BridgeFrame');
  if (bridgeFrame) {
    bridgeFrame.addEventListener('load', pingBridge);
    pingBridge();
  }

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
    const frame = byId('f22f30BridgeFrame');
    if (!frame || !bridgeOrigin) throw new Error('The report bridge is not available.');
    const requestId = 'm' + Date.now() + '-' + (++requestSerial);
    return new Promise(function (resolve, reject) {
      const timer = setTimeout(function () {
        pendingRequests.delete(requestId);
        reject(new Error('The Apps Script request timed out. Try again.'));
      }, 45000);
      pendingRequests.set(requestId, { resolve: resolve, reject: reject, timer: timer });
      frame.contentWindow.postMessage({ type: 'bgl-maintenance-bridge-request', requestId: requestId, action: action, payload: payload || {} }, bridgeOrigin);
    });
  }

  function field(label, id, val, extraClass, placeholder) {
    return '<label class="block text-[11px] text-slate-400 ' + (extraClass || '') + '">' + label +
      '<input id="' + id + '" value="' + esc(val || '') + '" placeholder="' + esc(placeholder || '') + '" class="mt-1 w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white">' +
      '</label>';
  }
  function rowHtml(prefix, index, label, leftLabel, rightLabel) {
    return '<div class="grid grid-cols-1 md:grid-cols-[minmax(160px,0.8fr)_minmax(0,1fr)_minmax(0,1fr)] gap-2 rounded-lg border border-slate-800 bg-slate-950/60 p-2">' +
      '<div class="text-[11px] font-semibold text-slate-200 md:pt-2">' + esc(label) + '</div>' +
      '<label class="block text-[10px] text-slate-500">' + leftLabel + '<input id="' + prefix + '_left_' + index + '" class="mt-1 w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white"></label>' +
      '<label class="block text-[10px] text-slate-500">' + rightLabel + '<input id="' + prefix + '_right_' + index + '" class="mt-1 w-full p-2 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white"></label>' +
      '</div>';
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
    const checks = F30_ITEMS.map(function (label, i) { return rowHtml('mf30_c', i, 'SN ' + (i + 1) + '. ' + label, 'Condition', 'Remark'); }).join('');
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
      row[valueKey] = value(prefix + '_left_' + i);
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
      checks: F30_ITEMS.map(function (label, i) { return { sn: i + 1, lbl: label, cond: value('mf30_c_left_' + i), rem: value('mf30_c_right_' + i) }; })
    };
    return { formatType: fmt, customerName: d.cust, techName: d.mname, chargeName: d.ename, data: d };
  }

  function setPair(prefix, index, left, right) {
    setValue(prefix + '_left_' + index, left);
    setValue(prefix + '_right_' + index, right);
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
        setPair('mf30_c', index, left || '', right || '');
      });
    }
  }

  function reportSearchText(record) {
    return [record.slNo, record.formatType, record.customerName, record.customerId, record.techName, record.savedAt].join(' ').toLowerCase();
  }
  function renderSaved() {
    const box = byId('f22f30SavedList');
    if (!box) return;
    const q = String(byId('f22f30SearchSaved').value || '').trim().toLowerCase();
    const list = reports.filter(function (r) { return !q || reportSearchText(r).includes(q); });
    box.replaceChildren();
    if (!list.length) {
      const empty = document.createElement('p');
      empty.className = 'text-[11px] text-slate-500';
      empty.textContent = 'No matching F-22 / F-30 reports.';
      box.appendChild(empty);
      return;
    }
    list.forEach(function (record) {
      const row = document.createElement('div');
      row.className = 'flex items-center gap-2 rounded-lg border border-slate-800 bg-slate-900 p-2';
      const open = document.createElement('button');
      open.type = 'button';
      open.className = 'min-w-0 flex-1 text-left';
      open.innerHTML = '<b class="text-teal-300 font-mono">' + esc(record.slNo) + '</b> · <span class="text-white font-semibold">' + esc(record.customerName || 'Unnamed customer') + '</span> <span class="text-slate-400">(' + esc(record.formatType) + ')</span><div class="text-[10px] text-slate-500 mt-0.5">' + esc(record.savedAt || '') + '</div>';
      open.addEventListener('click', function () { f22f30Edit(record); });
      row.appendChild(open);
      if (record.pdfUrl) {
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
  async function f22f30Init() {
    if (!initialized) {
      initialized = true;
      f22f30BuildForm();
      waitForBridge().then(function () { f22f30LoadSaved(false); }).catch(function (error) { setStatus(error.message, 'text-amber-300'); });
      f22f30StartNew();
    } else {
      await f22f30LoadSaved(false);
    }
  }
  async function f22f30StartNew() {
    currentReport = null;
    currentCustomerId = '';
    currentCustomerName = '';
    byId('f22f30CustomerSummary').textContent = 'Open a customer from the list below, then pull its details into the form.';
    byId('f22f30ModeBadge').textContent = 'New Report';
    byId('f22f30Format').value = byId('f22f30Format').value || 'F-22';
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
  function f22f30Edit(record) {
    currentReport = record;
    currentCustomerId = record.customerId || '';
    currentCustomerName = record.customerName || '';
    byId('f22f30Format').value = record.formatType === 'F-30' ? 'F-30' : 'F-22';
    byId('f22f30SlDisplay').textContent = 'SL. NO.: ' + (record.slNo || '');
    byId('f22f30ModeBadge').textContent = 'Editing ' + (record.slNo || 'report');
    f22f30BuildForm();
    hydrate(record);
    setStatus('Editing the saved Google Sheets report. Saving keeps its Sl. No.', 'text-teal-300');
  }

  function f22f30PullFromCustomer() {
    const record = selectedAdminAssetRecord;
    if (!record || selectedAdminDataset !== 'ipng_cpng') {
      if (typeof window.showToast === 'function') window.showToast('Customer Data lo IPNG / CPNG customer record open cheyyandi.');
      setStatus('Open an IPNG / CPNG customer from the list below, then pull it into the form.', 'text-amber-300');
      return;
    }
    const name = adminField(record, 'name_of_the_customer') || adminFieldByLabel(record, /customer.*name|name.*customer/i) || '';
    const id = adminField(record, 'customer_id') || adminFieldByLabel(record, /customer\s*id/i) || '';
    const addr = adminField(record, 'address_registered') || adminFieldByLabel(record, /registered.*address|address/i) || '';
    const meter = adminFieldByLabel(record, /meter\s*(?:no|number|serial|id)/i) || '';
    const cap = adminFieldByLabel(record, /flow\s*capacity|capacity.*scmh/i) || '';
    const skid = adminFieldByLabel(record, /skid.*(?:make|type|no)|skid\s*number/i) || '';
    const kind = adminFieldByLabel(record, /industrial|commercial|customer.*type/i) || '';
    currentCustomerId = id || getCustomerRegistrationNo(record) || '';
    currentCustomerName = name;
    if (currentFormat() === 'F-22') {
      setValue('mf22_name', name); setValue('mf22_addr', addr); setValue('mf22_cap', cap); setValue('mf22_skid', skid); setValue('mf22_type', kind);
      if (meter) setValue('mf22_m_left_0', meter);
    } else {
      setValue('mf30_cust', name); setValue('mf30_loc', addr); setValue('mf30_cap', cap); setValue('mf30_skid', skid); setValue('mf30_meter', meter);
    }
    byId('f22f30CustomerSummary').textContent = name + (currentCustomerId ? ' · ID: ' + currentCustomerId : '') + (addr ? ' · ' + addr : '');
    setStatus('Customer details pulled into the report.', 'text-teal-300');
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
  window.f22f30Edit = f22f30Edit;
  window.f22f30PullFromCustomer = f22f30PullFromCustomer;
  window.f22f30Save = f22f30Save;
})();
