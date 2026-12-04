import * as XLSX from 'xlsx';

(function () {
  'use strict';

  var STORAGE_KEY = 'dbb_raffle_v2';
  var LEGACY_STORAGE_KEY = 'dbb_raffle_v1';
  var SHEETS_SYNC_STORAGE_KEY = 'dbb_raffle_sheets_sync_v1';
  var VALID_GROUPS = ['A', 'B', 'C'];
  var MAX_DROPDOWN_OPTIONS = 250;
  var MAX_TABLE_RENDER_ROWS = 500;
  var SHEETS_IMPORT_BATCH_SIZE = 200;

  var SAMPLE_EMPLOYEES = [
    { name: 'Juan Dela Cruz', group: 'A' },
    { name: 'Maria Santos', group: 'A' },
    { name: 'Paolo Mendoza', group: 'A' },
    { name: 'Carlos Reyes', group: 'B' },
    { name: 'Angela Lim', group: 'B' },
    { name: 'Patricia Tan', group: 'B' },
    { name: 'Roberto Garcia', group: 'C' },
    { name: 'Elena Navarro', group: 'C' },
    { name: 'Mark Villanueva', group: 'C' }
  ];

  var GROUP_CONFETTI_COLORS = {
    A: ['#3b82f6', '#60a5fa', '#93c5fd', '#f8fafc', '#fbbf24'],
    B: ['#10b981', '#34d399', '#6ee7b7', '#f8fafc', '#fbbf24'],
    C: ['#f59e0b', '#fbbf24', '#fde68a', '#f8fafc', '#60a5fa']
  };

  var uiState = {
    activeGroup: 'A',
    selectedEmployeeId: null,
    dropdownOpen: false,
    dropdownHighlightIndex: -1,
    isDrawing: false,
    activeSettingsTab: 'employees',
    gmInspectGroup: 'A',
    pendingConfirmAction: null,
    pendingExcelImport: null,
    isReadingExcel: false,
    isSyncProcessing: false
  };

  var dom = {};
  var confettiAnimFrame = null;
  var sheetsRetryTimer = null;
  var activeSyncPromise = null;

  function createDefaultStore() {
    return {
      version: 2,
      settings: {
        poolSize: { A: 100, B: 100, C: 100 },
        animationDurationMs: 3800,
        confettiEnabled: true,
        selectedGroup: 'A'
      },
      employees: [],
      usedNumbers: { A: [], B: [], C: [] },
      history: []
    };
  }

  function generateUid(prefix) {
    return (
      (prefix || 'id') +
      '_' +
      Date.now().toString(36) +
      '_' +
      Math.random().toString(36).slice(2, 8)
    );
  }

  function normalizeGroup(value) {
    var s = String(value || '').trim().toUpperCase();
    if (s === 'A' || s === 'GROUP A') return 'A';
    if (s === 'B' || s === 'GROUP B') return 'B';
    if (s === 'C' || s === 'GROUP C') return 'C';
    return null;
  }

  function normalizeNameKey(name) {
    return String(name || '').trim().replace(/\s+/g, ' ').toLowerCase();
  }

  function formatRaffleNumber(group, num) {
    var padded = num < 1000 ? String(num).padStart(3, '0') : String(num);
    return group + '-' + padded;
  }

  function parseNumberFromRaffleCode(code) {
    if (typeof code !== 'string') return null;
    var match = code.trim().match(/^[ABC]-?(\d+)$/i);
    if (!match) return null;
    var val = parseInt(match[1], 10);
    return Number.isInteger(val) && val >= 1 ? val : null;
  }

  function sanitizeStore(raw) {
    var store = createDefaultStore();
    if (!raw || typeof raw !== 'object') return store;

    if (raw.settings && typeof raw.settings === 'object') {
      VALID_GROUPS.forEach(function (g) {
        var ps = raw.settings.poolSize && Number(raw.settings.poolSize[g]);
        if (Number.isInteger(ps) && ps >= 1 && ps <= 9999) {
          store.settings.poolSize[g] = ps;
        }
      });

      var dur = Number(raw.settings.animationDurationMs);
      if (Number.isFinite(dur) && dur >= 3000 && dur <= 5000) {
        store.settings.animationDurationMs = dur;
      }

      if (typeof raw.settings.confettiEnabled === 'boolean') {
        store.settings.confettiEnabled = raw.settings.confettiEnabled;
      }

      var sg = normalizeGroup(raw.settings.selectedGroup);
      if (sg) {
        store.settings.selectedGroup = sg;
      }
    }

    if (Array.isArray(raw.employees)) {
      store.employees = raw.employees
        .filter(function (emp) {
          return emp && typeof emp.name === 'string' && normalizeGroup(emp.group);
        })
        .map(function (emp) {
          var g = normalizeGroup(emp.group);
          var numVal =
            typeof emp.numberValue === 'number' && Number.isInteger(emp.numberValue)
              ? emp.numberValue
              : parseNumberFromRaffleCode(emp.raffleNumber);
          var raffleCode = numVal ? formatRaffleNumber(g, numVal) : null;

          return {
            id: typeof emp.id === 'string' && emp.id ? emp.id : generateUid('emp'),
            name: emp.name.trim(),
            group: g,
            raffleNumber: raffleCode,
            numberValue: numVal,
            assignedAt: typeof emp.assignedAt === 'string' ? emp.assignedAt : null,
            createdAt:
              typeof emp.createdAt === 'string' ? emp.createdAt : new Date().toISOString()
          };
        });
    }

    VALID_GROUPS.forEach(function (g) {
      var seen = Object.create(null);
      var merged = [];

      if (raw.usedNumbers && Array.isArray(raw.usedNumbers[g])) {
        raw.usedNumbers[g].forEach(function (n) {
          var num = Number(n);
          if (Number.isInteger(num) && num >= 1 && !seen[num]) {
            seen[num] = true;
            merged.push(num);
          }
        });
      }

      store.employees.forEach(function (emp) {
        if (emp.group === g && typeof emp.numberValue === 'number' && !seen[emp.numberValue]) {
          seen[emp.numberValue] = true;
          merged.push(emp.numberValue);
        }
      });

      store.usedNumbers[g] = merged;
    });

    if (Array.isArray(raw.history)) {
      store.history = raw.history
        .filter(function (item) {
          return item && typeof item.employeeName === 'string' && typeof item.raffleNumber === 'string';
        })
        .map(function (item) {
          var g = normalizeGroup(item.group) || 'A';
          return {
            id: typeof item.id === 'string' && item.id ? item.id : generateUid('hist'),
            employeeInternalId: item.employeeInternalId || '',
            employeeName: item.employeeName.trim(),
            group: g,
            raffleNumber: item.raffleNumber,
            assignedAt: item.assignedAt || new Date().toISOString()
          };
        });
    }

    return store;
  }

  function migrateLegacyV1IfPresent() {
    try {
      var currentRaw = window.localStorage.getItem(STORAGE_KEY);
      if (currentRaw) return;
      var legacyRaw = window.localStorage.getItem(LEGACY_STORAGE_KEY);
      if (!legacyRaw) return;

      var parsed = JSON.parse(legacyRaw);
      if (!parsed || !Array.isArray(parsed.employees)) return;

      var migrated = createDefaultStore();
      parsed.employees.forEach(function (emp) {
        var g = normalizeGroup(emp.group);
        if (!g || !emp.name) return;
        var numVal =
          typeof emp.sequenceNumber === 'number'
            ? emp.sequenceNumber
            : parseNumberFromRaffleCode(emp.raffleNumber);
        var formatted = numVal ? formatRaffleNumber(g, numVal) : null;

        var record = {
          id: emp.id || generateUid('emp'),
          name: String(emp.name).trim(),
          group: g,
          raffleNumber: formatted,
          numberValue: numVal,
          assignedAt: emp.assignedAt || null,
          createdAt: emp.createdAt || new Date().toISOString()
        };
        migrated.employees.push(record);
        if (numVal) {
          migrated.usedNumbers[g].push(numVal);
          migrated.history.push({
            id: generateUid('hist'),
            employeeInternalId: record.id,
            employeeName: record.name,
            group: g,
            raffleNumber: formatted,
            assignedAt: record.assignedAt || new Date().toISOString()
          });
        }
      });

      writeStore(migrated);
    } catch (err) {
      // Ignore malformed legacy storage
    }
  }

  function readStore() {
    try {
      var raw = window.localStorage.getItem(STORAGE_KEY);
      if (!raw) return createDefaultStore();
      return sanitizeStore(JSON.parse(raw));
    } catch (err) {
      return createDefaultStore();
    }
  }

  function writeStore(store) {
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(store));
  }

  // Google Sheets Real-Time Sync & Retry Queue
  function createDefaultSyncState() {
    return {
      webAppUrl: '',
      sharedSecret: '',
      spreadsheetUrl: '',
      lastSyncAt: null,
      lastSyncStatus: 'idle',
      lastError: '',
      queue: []
    };
  }

  function isValidHttpsUrl(url) {
    if (typeof url !== 'string' || !url.trim()) return false;
    try {
      var parsed = new URL(url.trim());
      return parsed.protocol === 'https:';
    } catch (err) {
      return false;
    }
  }

  function readSyncState() {
    try {
      var raw = window.localStorage.getItem(SHEETS_SYNC_STORAGE_KEY);
      if (!raw) return createDefaultSyncState();
      var parsed = JSON.parse(raw);
      var state = createDefaultSyncState();
      if (parsed && typeof parsed === 'object') {
        if (typeof parsed.webAppUrl === 'string' && isValidHttpsUrl(parsed.webAppUrl)) {
          state.webAppUrl = parsed.webAppUrl.trim();
        }
        if (typeof parsed.sharedSecret === 'string') {
          state.sharedSecret = parsed.sharedSecret;
        }
        if (typeof parsed.spreadsheetUrl === 'string' && isValidHttpsUrl(parsed.spreadsheetUrl)) {
          state.spreadsheetUrl = parsed.spreadsheetUrl.trim();
        }
        if (typeof parsed.lastSyncAt === 'string') {
          state.lastSyncAt = parsed.lastSyncAt;
        }
        if (typeof parsed.lastSyncStatus === 'string') {
          state.lastSyncStatus = parsed.lastSyncStatus;
        }
        if (typeof parsed.lastError === 'string') {
          state.lastError = parsed.lastError;
        }
        if (Array.isArray(parsed.queue)) {
          state.queue = parsed.queue.filter(function (item) {
            return item && typeof item.eventId === 'string' && typeof item.eventType === 'string';
          });
        }
      }
      return state;
    } catch (err) {
      return createDefaultSyncState();
    }
  }

  function writeSyncState(state) {
    try {
      window.localStorage.setItem(SHEETS_SYNC_STORAGE_KEY, JSON.stringify(state));
    } catch (err) {
      // Never break local raffle operation if sync metadata storage hits quota
    }
  }

  function isSheetsConfigured(syncState) {
    return isValidHttpsUrl(syncState.webAppUrl) && Boolean(String(syncState.sharedSecret || '').trim());
  }

  function serializeEmployeeForSync(emp) {
    return {
      id: emp.id,
      name: emp.name,
      group: emp.group,
      raffleNumber: emp.raffleNumber || null,
      numberValue: emp.numberValue || null,
      assignedAt: emp.assignedAt || null,
      createdAt: emp.createdAt || null
    };
  }

  function buildSnapshotPayload(store, reasonLabel) {
    var groups = { A: [], B: [], C: [] };
    var employees = store.employees.map(function (emp) {
      var serialized = serializeEmployeeForSync(emp);
      if (groups[emp.group]) {
        groups[emp.group].push({
          id: emp.id,
          name: emp.name,
          raffleNumber: emp.raffleNumber || null
        });
      }
      return serialized;
    });

    return {
      snapshotId: generateUid('snap'),
      timestamp: new Date().toISOString(),
      appVersion: store.version || 2,
      reason: reasonLabel || 'Automatic Snapshot',
      employees: employees,
      groupAssignments: groups,
      raffleResults: store.history.slice(),
      settings: {
        poolSize: store.settings.poolSize,
        animationDurationMs: store.settings.animationDurationMs,
        confettiEnabled: store.settings.confettiEnabled
      }
    };
  }

  function getSyncBadgeMeta(syncState) {
    if (!isValidHttpsUrl(syncState.webAppUrl)) {
      return { label: 'Not Configured', cls: '' };
    }
    if (uiState.isSyncProcessing || syncState.lastSyncStatus === 'syncing') {
      return { label: 'Syncing', cls: 'is-syncing' };
    }
    if (
      syncState.queue.length > 0 &&
      (syncState.lastSyncStatus === 'pending' ||
        (typeof navigator !== 'undefined' && navigator.onLine === false))
    ) {
      return { label: 'Pending Synchronization', cls: 'is-pending' };
    }
    if (syncState.lastSyncStatus === 'failed') {
      return { label: 'Sync Failed', cls: 'is-failed' };
    }
    if (syncState.queue.length > 0) {
      return { label: 'Pending Synchronization', cls: 'is-pending' };
    }
    if (syncState.lastSyncStatus === 'synced') {
      return { label: 'Synced', cls: 'is-synced' };
    }
    if (syncState.lastSyncStatus === 'connected') {
      return { label: 'Connected', cls: 'is-connected' };
    }
    return { label: 'Pending Synchronization', cls: 'is-pending' };
  }

  function applySyncBadge(el, meta) {
    if (!el) return;
    el.textContent = meta.label;
    el.className = 'sync-status-badge' + (meta.cls ? ' ' + meta.cls : '');
  }

  function renderSheetsSyncStatus() {
    if (!dom.sheetsSyncBadge) return;
    var syncState = readSyncState();
    var meta = getSyncBadgeMeta(syncState);

    applySyncBadge(dom.sheetsSyncBadge, meta);
    applySyncBadge(dom.settingsSyncPill, meta);

    dom.sheetsLastSync.textContent = syncState.lastSyncAt
      ? formatTimestamp(syncState.lastSyncAt)
      : 'Never';
    dom.sheetsPendingCount.textContent = String(syncState.queue.length);

    if (isValidHttpsUrl(syncState.spreadsheetUrl)) {
      dom.sheetsViewLink.href = syncState.spreadsheetUrl;
      dom.sheetsViewLink.hidden = false;
    } else {
      dom.sheetsViewLink.removeAttribute('href');
      dom.sheetsViewLink.hidden = true;
    }
  }

  function populateSheetsConfigInputs() {
    if (!dom.sheetsWebAppUrl) return;
    var syncState = readSyncState();
    dom.sheetsWebAppUrl.value = syncState.webAppUrl || '';
    dom.sheetsSharedSecret.value = syncState.sharedSecret || '';
    dom.sheetsSpreadsheetUrl.value = syncState.spreadsheetUrl || '';
    renderSheetsSyncStatus();
  }

  function scheduleSyncRetry(retryCount) {
    if (sheetsRetryTimer) {
      window.clearTimeout(sheetsRetryTimer);
      sheetsRetryTimer = null;
    }
    var delayMs = Math.min(120000, 5000 * Math.pow(2, Math.min(5, Math.max(0, retryCount - 1))));
    sheetsRetryTimer = window.setTimeout(function () {
      sheetsRetryTimer = null;
      processSyncQueue();
    }, delayMs);
  }

  async function postToAppsScript(webAppUrl, sharedSecret, payload) {
    var controller = typeof AbortController === 'function' ? new AbortController() : null;
    var timerId = controller
      ? window.setTimeout(function () {
          controller.abort();
        }, 20000)
      : null;

    try {
      var bodyPayload = Object.assign({}, payload, { secret: sharedSecret });
      var response = await window.fetch(webAppUrl, {
        method: 'POST',
        headers: {
          'Content-Type': 'text/plain;charset=utf-8'
        },
        body: JSON.stringify(bodyPayload),
        signal: controller ? controller.signal : undefined
      });

      if (!response.ok) {
        throw new Error('HTTP ' + String(response.status) + ' from Apps Script endpoint.');
      }

      var text = await response.text();
      var parsed;
      try {
        parsed = JSON.parse(text);
      } catch (e) {
        throw new Error('Apps Script returned a non-JSON response. Check Web App deployment permissions.');
      }

      if (!parsed || parsed.ok !== true) {
        throw new Error(
          parsed && parsed.error ? String(parsed.error) : 'Apps Script rejected sync request.'
        );
      }

      return parsed;
    } finally {
      if (timerId) {
        window.clearTimeout(timerId);
      }
    }
  }

  function enqueueSyncEvent(eventType, data) {
    var syncState = readSyncState();
    if (!isValidHttpsUrl(syncState.webAppUrl)) {
      return;
    }

    syncState.queue.push({
      eventId: generateUid('evt'),
      eventType: eventType,
      timestamp: new Date().toISOString(),
      data: data || {},
      retryCount: 0
    });

    if (typeof navigator !== 'undefined' && navigator.onLine === false) {
      syncState.lastSyncStatus = 'pending';
      syncState.lastError = 'Offline — queued locally for automatic retry.';
    } else if (!String(syncState.sharedSecret || '').trim()) {
      syncState.lastSyncStatus = 'pending';
      syncState.lastError = 'Shared verification secret is not configured.';
    }

    writeSyncState(syncState);
    renderSheetsSyncStatus();
    processSyncQueue();
  }

  async function processSyncQueue() {
    if (activeSyncPromise) return activeSyncPromise;

    var initialSyncState = readSyncState();
    if (!isSheetsConfigured(initialSyncState) || initialSyncState.queue.length === 0) {
      renderSheetsSyncStatus();
      return;
    }

    if (typeof navigator !== 'undefined' && navigator.onLine === false) {
      initialSyncState.lastSyncStatus = 'pending';
      initialSyncState.lastError = 'Offline — waiting for internet connection.';
      writeSyncState(initialSyncState);
      renderSheetsSyncStatus();
      return;
    }

    activeSyncPromise = (async function () {
      try {
        var syncState = readSyncState();
        if (!isSheetsConfigured(syncState) || syncState.queue.length === 0) {
          return;
        }

        if (typeof navigator !== 'undefined' && navigator.onLine === false) {
          syncState.lastSyncStatus = 'pending';
          syncState.lastError = 'Offline — waiting for internet connection.';
          writeSyncState(syncState);
          return;
        }

        if (sheetsRetryTimer) {
          window.clearTimeout(sheetsRetryTimer);
          sheetsRetryTimer = null;
        }

        uiState.isSyncProcessing = true;
        syncState.lastSyncStatus = 'syncing';
        writeSyncState(syncState);
        renderSheetsSyncStatus();

        while (true) {
          var freshState = readSyncState();
          if (!isSheetsConfigured(freshState) || freshState.queue.length === 0) {
            if (freshState.queue.length === 0 && freshState.lastSyncStatus === 'syncing') {
              freshState.lastSyncStatus = 'synced';
              writeSyncState(freshState);
            }
            break;
          }

          var currentEvent = freshState.queue[0];
          try {
            var result = await postToAppsScript(freshState.webAppUrl, freshState.sharedSecret, {
              eventId: currentEvent.eventId,
              eventType: currentEvent.eventType,
              timestamp: currentEvent.timestamp,
              data: currentEvent.data
            });

            var afterSuccess = readSyncState();
            if (afterSuccess.queue.length > 0 && afterSuccess.queue[0].eventId === currentEvent.eventId) {
              afterSuccess.queue.shift();
            }
            if (result.spreadsheetUrl && isValidHttpsUrl(result.spreadsheetUrl) && !afterSuccess.spreadsheetUrl) {
              afterSuccess.spreadsheetUrl = result.spreadsheetUrl;
              if (dom.sheetsSpreadsheetUrl && !dom.sheetsSpreadsheetUrl.value) {
                dom.sheetsSpreadsheetUrl.value = result.spreadsheetUrl;
              }
            }
            afterSuccess.lastSyncAt = new Date().toISOString();
            afterSuccess.lastError = '';
            afterSuccess.lastSyncStatus = afterSuccess.queue.length === 0 ? 'synced' : 'syncing';
            writeSyncState(afterSuccess);
            renderSheetsSyncStatus();
          } catch (err) {
            var afterFail = readSyncState();
            var isOffline = typeof navigator !== 'undefined' && navigator.onLine === false;
            if (afterFail.queue.length > 0 && afterFail.queue[0].eventId === currentEvent.eventId) {
              afterFail.queue[0].retryCount = (afterFail.queue[0].retryCount || 0) + 1;
            }
            afterFail.lastSyncStatus = isOffline ? 'pending' : 'failed';
            afterFail.lastError =
              err && err.name === 'AbortError'
                ? 'Request timed out waiting for Google Apps Script.'
                : err && err.message
                  ? String(err.message)
                  : 'Sync request failed.';
            writeSyncState(afterFail);
            renderSheetsSyncStatus();
            scheduleSyncRetry(afterFail.queue[0] ? afterFail.queue[0].retryCount : 1);
            break;
          }
        }
      } finally {
        uiState.isSyncProcessing = false;
        activeSyncPromise = null;
        renderSheetsSyncStatus();
      }
    })();

    return activeSyncPromise;
  }

  function getGroupStats(store, group) {
    var registered = 0;
    var assigned = 0;
    var usedSet = Object.create(null);

    (store.usedNumbers[group] || []).forEach(function (n) {
      usedSet[n] = true;
    });

    store.employees.forEach(function (emp) {
      if (emp.group === group) {
        registered += 1;
        if (emp.raffleNumber && emp.numberValue) {
          assigned += 1;
          usedSet[emp.numberValue] = true;
        }
      }
    });

    var poolMax = Math.max(1, store.settings.poolSize[group] || 100, registered);
    var usedInPool = 0;
    for (var i = 1; i <= poolMax; i += 1) {
      if (usedSet[i]) usedInPool += 1;
    }

    return {
      registered: registered,
      assigned: assigned,
      poolMax: poolMax,
      available: Math.max(0, poolMax - usedInPool),
      usedSet: usedSet
    };
  }

  function pickRandomUnusedNumber(store, group) {
    var stats = getGroupStats(store, group);
    var availablePool = [];

    for (var num = 1; num <= stats.poolMax; num += 1) {
      if (!stats.usedSet[num]) {
        availablePool.push(num);
      }
    }

    if (availablePool.length === 0) {
      // Expand beyond poolMax if all numbers in configured pool are exhausted
      var candidate = stats.poolMax + 1;
      while (stats.usedSet[candidate]) {
        candidate += 1;
      }
      return candidate;
    }

    var randomIndex;
    if (window.crypto && typeof window.crypto.getRandomValues === 'function') {
      var array = new Uint32Array(1);
      window.crypto.getRandomValues(array);
      randomIndex = array[0] % availablePool.length;
    } else {
      randomIndex = Math.floor(Math.random() * availablePool.length);
    }

    return availablePool[randomIndex];
  }

  function formatTimestamp(iso) {
    if (!iso) return '—';
    var d = new Date(iso);
    if (Number.isNaN(d.getTime())) return '—';
    return d.toLocaleString(undefined, {
      month: 'short',
      day: 'numeric',
      year: 'numeric',
      hour: 'numeric',
      minute: '2-digit'
    });
  }

  function showAlert(el, msg, type) {
    if (!el) return;
    el.textContent = msg;
    el.className = 'settings-alert';
    if (type === 'error') el.classList.add('is-error');
    if (type === 'success') el.classList.add('is-success');
    if (type === 'warning') el.classList.add('is-warning');
    el.hidden = false;
  }

  function hideAlert(el) {
    if (!el) return;
    el.textContent = '';
    el.hidden = true;
  }

  function getAllEmployees(store) {
    return store.employees.slice().sort(function (a, b) {
      var nameCmp = a.name.localeCompare(b.name);
      if (nameCmp !== 0) return nameCmp;
      return a.group.localeCompare(b.group);
    });
  }

  function getEmployeesInGroup(store, group) {
    return store.employees
      .filter(function (emp) {
        return emp.group === group;
      })
      .sort(function (a, b) {
        return a.name.localeCompare(b.name);
      });
  }

  function findEmployeeById(store, id) {
    for (var i = 0; i < store.employees.length; i += 1) {
      if (store.employees[i].id === id) return store.employees[i];
    }
    return null;
  }

  // Confetti Celebration Canvas
  function launchConfetti(group) {
    var store = readStore();
    if (!store.settings.confettiEnabled) return;
    if (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) {
      return;
    }

    var canvas = dom.confettiCanvas;
    var ctx = canvas.getContext('2d');
    if (!ctx) return;

    if (confettiAnimFrame) {
      cancelAnimationFrame(confettiAnimFrame);
      confettiAnimFrame = null;
    }

    var dpr = window.devicePixelRatio || 1;
    var width = window.innerWidth;
    var height = window.innerHeight;
    canvas.width = width * dpr;
    canvas.height = height * dpr;
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);

    var palette = GROUP_CONFETTI_COLORS[group] || GROUP_CONFETTI_COLORS.A;
    var particles = [];
    var count = 130;

    for (var i = 0; i < count; i += 1) {
      var fromLeft = i % 2 === 0;
      var originX = fromLeft ? width * 0.25 : width * 0.75;
      var originY = height * 0.48;
      var angle = fromLeft
        ? -Math.PI * 0.15 - Math.random() * Math.PI * 0.55
        : -Math.PI * 0.3 - Math.random() * Math.PI * 0.55;
      var speed = 7 + Math.random() * 11;

      particles.push({
        x: originX + (Math.random() - 0.5) * 60,
        y: originY + (Math.random() - 0.5) * 40,
        vx: Math.cos(angle) * speed,
        vy: Math.sin(angle) * speed - 3,
        size: 6 + Math.random() * 6,
        color: palette[i % palette.length],
        rotation: Math.random() * Math.PI * 2,
        rotSpeed: (Math.random() - 0.5) * 0.25,
        gravity: 0.26 + Math.random() * 0.1,
        alpha: 1
      });
    }

    var start = performance.now();
    var duration = 2600;

    function frame(now) {
      var elapsed = now - start;
      ctx.clearRect(0, 0, width, height);

      var alive = false;
      for (var j = 0; j < particles.length; j += 1) {
        var p = particles[j];
        p.x += p.vx;
        p.y += p.vy;
        p.vy += p.gravity;
        p.vx *= 0.99;
        p.rotation += p.rotSpeed;
        if (elapsed > duration * 0.65) {
          p.alpha = Math.max(0, 1 - (elapsed - duration * 0.65) / (duration * 0.35));
        }

        if (p.alpha > 0.01 && p.y < height + 40) {
          alive = true;
          ctx.save();
          ctx.globalAlpha = p.alpha;
          ctx.translate(p.x, p.y);
          ctx.rotate(p.rotation);
          ctx.fillStyle = p.color;
          ctx.fillRect(-p.size / 2, -p.size / 4, p.size, p.size * 0.55);
          ctx.restore();
        }
      }

      if (alive && elapsed < duration) {
        confettiAnimFrame = requestAnimationFrame(frame);
      } else {
        ctx.clearRect(0, 0, width, height);
        confettiAnimFrame = null;
      }
    }

    confettiAnimFrame = requestAnimationFrame(frame);
  }

  // Main Stage Rendering
  function renderStage() {
    var store = readStore();
    var selectedEmployee = uiState.selectedEmployeeId
      ? findEmployeeById(store, uiState.selectedEmployeeId)
      : null;

    if (!selectedEmployee && uiState.selectedEmployeeId) {
      uiState.selectedEmployeeId = null;
    }

    var group = selectedEmployee ? selectedEmployee.group : 'A';
    uiState.activeGroup = group;
    document.body.setAttribute('data-active-group', group);

    dom.clearSelectedEmployeeBtn.hidden = !selectedEmployee && !dom.employeeSearchInput.value;

    if (!uiState.isDrawing) {
      if (selectedEmployee) {
        dom.machineKicker.textContent = 'GROUP ' + group + ' POOL';
        dom.stageEmployeeName.textContent = selectedEmployee.name;

        if (selectedEmployee.raffleNumber) {
          dom.stageEmployeeMeta.textContent =
            'Group ' + group + ' · Already Assigned';
          dom.randomizerMachine.classList.remove('is-idle', 'is-spinning');
          dom.randomizerNumber.textContent = selectedEmployee.raffleNumber;
          dom.machineCaption.textContent =
            'Permanent number assigned on ' + formatTimestamp(selectedEmployee.assignedAt);
          dom.drawBtn.disabled = false;
          dom.drawBtn.textContent = 'GET MY RAFFLE NUMBER';
          dom.drawFeedback.textContent =
            'Assigned raffle number: ' + selectedEmployee.raffleNumber;
          dom.drawFeedback.className = 'draw-feedback is-highlight';
        } else {
          dom.stageEmployeeMeta.textContent =
            'Group ' + group + ' · Registered & Ready to Draw';
          dom.randomizerMachine.classList.add('is-idle');
          dom.randomizerMachine.classList.remove('is-spinning', 'is-revealed');
          dom.randomizerNumber.textContent = group + '-000';
          dom.machineCaption.textContent = 'Press GET MY RAFFLE NUMBER below to draw';
          dom.drawBtn.disabled = false;
          dom.drawBtn.textContent = 'GET MY RAFFLE NUMBER';
          dom.drawFeedback.textContent = '';
          dom.drawFeedback.className = 'draw-feedback';
        }
      } else {
        var totalEmployees = store.employees.length;
        dom.machineKicker.textContent = 'RAFFLE POOL';
        dom.stageEmployeeName.textContent =
          totalEmployees === 0 ? 'No Employees Registered' : 'Select Your Name';
        dom.stageEmployeeMeta.textContent =
          totalEmployees === 0
            ? 'Open SETTINGS in the top-right corner to add or import employees.'
            : String(totalEmployees) +
              ' registered employee' +
              (totalEmployees === 1 ? '' : 's') +
              ' · Group auto-detected on selection';
        dom.randomizerMachine.classList.add('is-idle');
        dom.randomizerMachine.classList.remove('is-spinning', 'is-revealed');
        dom.randomizerNumber.textContent = '---';
        dom.machineCaption.textContent =
          totalEmployees === 0 ? 'Add employees in Settings' : 'Ready for draw';
        dom.drawBtn.disabled = true;
        dom.drawBtn.textContent = 'GET MY RAFFLE NUMBER';
        dom.drawFeedback.textContent = '';
        dom.drawFeedback.className = 'draw-feedback';
      }
    }

    renderEmployeeDropdown(store);
  }

  function renderEmployeeDropdown(store) {
    var list = getAllEmployees(store);
    var query = dom.employeeSearchInput.value.trim().toLowerCase();

    // If an employee is already selected and input text matches their name exactly, show full list when opened
    var selectedEmp = uiState.selectedEmployeeId
      ? findEmployeeById(store, uiState.selectedEmployeeId)
      : null;

    var filterTerm =
      selectedEmp && dom.employeeSearchInput.value.trim() === selectedEmp.name ? '' : query;

    var filtered = list.filter(function (emp) {
      if (!filterTerm) return true;
      return emp.name.toLowerCase().indexOf(filterTerm) !== -1;
    });

    dom.employeeDropdownList.textContent = '';

    if (filtered.length === 0) {
      var emptyLi = document.createElement('li');
      emptyLi.className = 'combobox-empty';
      emptyLi.textContent =
        list.length === 0
          ? 'No registered employees yet. Open Settings to add.'
          : 'No matching employee found.';
      dom.employeeDropdownList.appendChild(emptyLi);
      return;
    }

    var visibleList =
      filtered.length > MAX_DROPDOWN_OPTIONS
        ? filtered.slice(0, MAX_DROPDOWN_OPTIONS)
        : filtered;

    if (uiState.dropdownHighlightIndex >= visibleList.length) {
      uiState.dropdownHighlightIndex = 0;
    }

    var fragment = document.createDocumentFragment();
    visibleList.forEach(function (emp, idx) {
      var li = document.createElement('li');
      li.className = 'combobox-option';
      li.setAttribute('role', 'option');
      li.setAttribute('data-emp-id', emp.id);
      if (emp.id === uiState.selectedEmployeeId) {
        li.classList.add('is-selected');
        li.setAttribute('aria-selected', 'true');
      }
      if (idx === uiState.dropdownHighlightIndex) {
        li.classList.add('is-highlighted');
      }

      var nameSpan = document.createElement('span');
      nameSpan.textContent = emp.name;

      var metaSpan = document.createElement('span');
      metaSpan.className = 'combobox-option-meta';
      if (emp.raffleNumber) {
        metaSpan.classList.add('is-assigned', 'accent-' + emp.group);
        metaSpan.textContent = emp.raffleNumber;
      } else {
        metaSpan.textContent = 'Group ' + emp.group;
      }

      li.appendChild(nameSpan);
      li.appendChild(metaSpan);
      fragment.appendChild(li);
    });

    if (filtered.length > MAX_DROPDOWN_OPTIONS) {
      var moreLi = document.createElement('li');
      moreLi.className = 'combobox-empty';
      moreLi.textContent =
        'Showing first ' +
        String(MAX_DROPDOWN_OPTIONS) +
        ' of ' +
        String(filtered.length) +
        ' matches. Type to narrow results.';
      fragment.appendChild(moreLi);
    }

    dom.employeeDropdownList.appendChild(fragment);
  }

  function openDropdown() {
    if (uiState.isDrawing) return;
    uiState.dropdownOpen = true;
    dom.employeeDropdownList.hidden = false;
    dom.employeeSearchInput.setAttribute('aria-expanded', 'true');
    renderEmployeeDropdown(readStore());
  }

  function closeDropdown() {
    uiState.dropdownOpen = false;
    uiState.dropdownHighlightIndex = -1;
    dom.employeeDropdownList.hidden = true;
    dom.employeeSearchInput.setAttribute('aria-expanded', 'false');
  }

  function selectEmployee(empId) {
    var store = readStore();
    var emp = findEmployeeById(store, empId);
    if (!emp) return;

    uiState.activeGroup = emp.group;
    uiState.selectedEmployeeId = emp.id;
    dom.employeeSearchInput.value = emp.name;
    closeDropdown();
    renderStage();
  }

  function clearSelectedEmployee() {
    if (uiState.isDrawing) return;
    uiState.selectedEmployeeId = null;
    dom.employeeSearchInput.value = '';
    renderStage();
    dom.employeeSearchInput.focus();
  }

  // Draw & Spin Animation
  function handleDrawClick() {
    if (uiState.isDrawing || !uiState.selectedEmployeeId) return;

    var store = readStore();
    var employee = findEmployeeById(store, uiState.selectedEmployeeId);

    // 1. Verify employee exists and has a valid assigned group
    if (!employee) {
      uiState.selectedEmployeeId = null;
      renderStage();
      dom.drawFeedback.textContent = 'Please select a registered employee first.';
      dom.drawFeedback.className = 'draw-feedback';
      return;
    }

    var empGroup = normalizeGroup(employee.group);
    if (!empGroup) {
      dom.drawFeedback.textContent =
        'Selected employee does not have a valid group assignment.';
      dom.drawFeedback.className = 'draw-feedback';
      return;
    }

    uiState.activeGroup = empGroup;
    document.body.setAttribute('data-active-group', empGroup);
    dom.machineKicker.textContent = 'GROUP ' + empGroup + ' POOL';

    // 2 & 3. Check if already assigned -> reveal existing number without generating another
    if (employee.raffleNumber) {
      dom.randomizerMachine.classList.remove('is-idle', 'is-spinning');
      dom.randomizerMachine.classList.remove('is-revealed');
      void dom.randomizerMachine.offsetWidth; // trigger pop animation cleanly
      dom.randomizerMachine.classList.add('is-revealed');
      dom.randomizerNumber.textContent = employee.raffleNumber;
      dom.machineCaption.textContent =
        'Already assigned on ' + formatTimestamp(employee.assignedAt);
      dom.drawFeedback.textContent =
        employee.name +
        ' already has permanent number ' +
        employee.raffleNumber +
        '. No new number was generated.';
      dom.drawFeedback.className = 'draw-feedback is-highlight';
      return;
    }

    // 4, 5, 6. Randomly select unused number from employee's group, assign permanently, and save immediately to LocalStorage
    var chosenNumber = pickRandomUnusedNumber(store, empGroup);
    var formattedCode = formatRaffleNumber(empGroup, chosenNumber);
    var nowIso = new Date().toISOString();

    employee.group = empGroup;
    employee.numberValue = chosenNumber;
    employee.raffleNumber = formattedCode;
    employee.assignedAt = nowIso;

    if (store.usedNumbers[empGroup].indexOf(chosenNumber) === -1) {
      store.usedNumbers[empGroup].push(chosenNumber);
    }

    var historyEntry = {
      id: generateUid('hist'),
      employeeInternalId: employee.id,
      employeeName: employee.name,
      group: empGroup,
      raffleNumber: formattedCode,
      assignedAt: nowIso
    };
    store.history.unshift(historyEntry);

    writeStore(store);

    enqueueSyncEvent('RAFFLE_DRAW_COMPLETED', {
      employee: serializeEmployeeForSync(employee),
      raffleResult: {
        drawId: historyEntry.id,
        employeeId: employee.id,
        employeeName: employee.name,
        group: empGroup,
        raffleNumber: formattedCode,
        assignedAt: nowIso
      },
      activity: {
        actionType: 'Raffle Draw Completed',
        employeeId: employee.id,
        employeeName: employee.name,
        previousValue: 'Unassigned',
        newValue: formattedCode,
        description:
          'Assigned raffle number ' + formattedCode + ' to ' + employee.name + ' (Group ' + empGroup + ')'
      }
    });

    // 7 & 8. Animate the randomizer for 3-5 seconds and reveal the assigned number
    runSpinAnimation(employee, store.settings.animationDurationMs || 3800, store.settings.poolSize[empGroup] || 100);
  }

  function runSpinAnimation(employee, totalDurationMs, poolMax) {
    uiState.isDrawing = true;
    closeDropdown();
    dom.drawBtn.disabled = true;
    dom.drawBtn.textContent = 'DRAWING NUMBER...';
    dom.employeeSearchInput.disabled = true;
    dom.clearSelectedEmployeeBtn.disabled = true;
    dom.toggleEmployeeListBtn.disabled = true;

    dom.randomizerMachine.classList.remove('is-idle', 'is-revealed');
    dom.randomizerMachine.classList.add('is-spinning');
    dom.machineCaption.textContent = 'Selecting a unique number from Group ' + employee.group + '...';
    dom.drawFeedback.textContent = 'Spinning raffle pool for ' + employee.name + '...';
    dom.drawFeedback.className = 'draw-feedback';

    var reduceMotion =
      window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    var duration = reduceMotion ? 450 : Math.min(5000, Math.max(3000, totalDurationMs));
    var startTime = performance.now();
    var displayMax = Math.max(poolMax, employee.numberValue || 100);
    var lastDisplay = '';

    function scheduleNextTick() {
      var elapsed = performance.now() - startTime;
      var progress = Math.min(1, elapsed / duration);

      if (progress >= 1) {
        finishDrawReveal(employee);
        return;
      }

      // Generate a realistic random display code different from previous tick
      var randNum;
      var candidate;
      for (var tries = 0; tries < 5; tries += 1) {
        randNum = 1 + Math.floor(Math.random() * displayMax);
        candidate = formatRaffleNumber(employee.group, randNum);
        if (candidate !== lastDisplay && candidate !== employee.raffleNumber) break;
      }
      lastDisplay = candidate;
      dom.randomizerNumber.textContent = candidate;
      dom.randomizerNumber.classList.toggle('is-tick');

      // Ease-out delay: rapid 40ms start -> smoothly decelerates to ~280ms near final stop
      var eased = Math.pow(progress, 2.4);
      var nextDelay = Math.round(40 + eased * 245);
      if (elapsed + nextDelay > duration) {
        nextDelay = Math.max(20, duration - elapsed);
      }

      window.setTimeout(scheduleNextTick, nextDelay);
    }

    scheduleNextTick();
  }

  function finishDrawReveal(employee) {
    uiState.isDrawing = false;

    dom.randomizerMachine.classList.remove('is-spinning', 'is-idle');
    dom.randomizerMachine.classList.add('is-revealed');
    dom.randomizerNumber.classList.remove('is-tick');
    dom.randomizerNumber.textContent = employee.raffleNumber;
    dom.machineCaption.textContent =
      'Permanently assigned to ' + employee.name + ' · ' + formatTimestamp(employee.assignedAt);

    dom.stageEmployeeName.textContent = employee.name;
    dom.stageEmployeeMeta.textContent = 'Group ' + employee.group + ' · Assigned';

    dom.drawBtn.disabled = false;
    dom.drawBtn.textContent = 'GET MY RAFFLE NUMBER';
    dom.drawFeedback.textContent =
      'Assigned raffle number: ' + employee.raffleNumber + ' (' + employee.name + ')';
    dom.drawFeedback.className = 'draw-feedback is-highlight';

    dom.employeeSearchInput.disabled = false;
    dom.clearSelectedEmployeeBtn.disabled = false;
    dom.toggleEmployeeListBtn.disabled = false;

    launchConfetti(employee.group);
    renderEmployeeDropdown(readStore());
  }

  // Settings Modal Controls & Rendering
  function openSettingsModal() {
    if (uiState.isDrawing) return;
    hideAlert(dom.settingsToast);
    dom.settingsModal.hidden = false;
    populateSheetsConfigInputs();
    renderSettingsAll();
    dom.closeSettingsBtn.focus();
  }

  function closeSettingsModal() {
    dom.settingsModal.hidden = true;
    renderStage();
  }

  function setSettingsTab(tabName) {
    uiState.activeSettingsTab = tabName;
    document.querySelectorAll('[data-settings-tab]').forEach(function (tab) {
      var active = tab.getAttribute('data-settings-tab') === tabName;
      tab.classList.toggle('is-active', active);
      tab.setAttribute('aria-selected', active ? 'true' : 'false');
    });

    dom.paneEmployees.hidden = tabName !== 'employees';
    dom.paneGroups.hidden = tabName !== 'groups';
    dom.paneRecords.hidden = tabName !== 'records';

    renderSettingsAll();
  }

  function renderSettingsAll() {
    var store = readStore();
    renderEmployeeDirectory(store);
    renderGroupManagement(store);
    renderRaffleRecords(store);
    renderSheetsSyncStatus();
  }

  function renderEmployeeDirectory(store) {
    var groupFilter = dom.filterGroupSelect.value;
    var statusFilter = dom.filterStatusSelect.value;
    var query = dom.directorySearchInput.value.trim().toLowerCase();

    var filtered = store.employees.filter(function (emp) {
      if (groupFilter !== 'ALL' && emp.group !== groupFilter) return false;
      if (statusFilter === 'ASSIGNED' && !emp.raffleNumber) return false;
      if (statusFilter === 'UNASSIGNED' && emp.raffleNumber) return false;
      if (query) {
        var nameMatch = emp.name.toLowerCase().indexOf(query) !== -1;
        var numMatch = (emp.raffleNumber || '').toLowerCase().indexOf(query) !== -1;
        if (!nameMatch && !numMatch) return false;
      }
      return true;
    });

    filtered.sort(function (a, b) {
      if (a.group !== b.group) return a.group.localeCompare(b.group);
      return a.name.localeCompare(b.name);
    });

    var visibleRows =
      filtered.length > MAX_TABLE_RENDER_ROWS
        ? filtered.slice(0, MAX_TABLE_RENDER_ROWS)
        : filtered;

    dom.directorySummary.textContent =
      String(store.employees.length) +
      ' employee' +
      (store.employees.length === 1 ? '' : 's') +
      ' registered · Showing ' +
      (filtered.length > MAX_TABLE_RENDER_ROWS
        ? 'first ' + String(MAX_TABLE_RENDER_ROWS) + ' of ' + String(filtered.length)
        : String(filtered.length));

    dom.employeeDirectoryTbody.textContent = '';

    if (filtered.length === 0) {
      dom.employeeDirectoryEmpty.hidden = false;
      dom.employeeDirectoryEmpty.textContent =
        store.employees.length === 0
          ? 'No employees registered yet. Add an employee, import Excel (.xlsx), or load sample employees.'
          : 'No employees match the current search or filter.';
      return;
    }

    dom.employeeDirectoryEmpty.hidden = true;
    var fragment = document.createDocumentFragment();

    visibleRows.forEach(function (emp) {
      var tr = document.createElement('tr');

      var tdName = document.createElement('td');
      tdName.textContent = emp.name;

      var tdGroup = document.createElement('td');
      tdGroup.className = 'accent-' + emp.group;
      tdGroup.textContent = 'Group ' + emp.group;

      var tdNum = document.createElement('td');
      if (emp.raffleNumber) {
        tdNum.className = 'mono accent-' + emp.group;
        tdNum.textContent = emp.raffleNumber;
      } else {
        tdNum.className = 'muted';
        tdNum.textContent = '—';
      }

      var tdStatus = document.createElement('td');
      tdStatus.textContent = emp.raffleNumber ? 'Assigned' : 'Unassigned';
      if (!emp.raffleNumber) tdStatus.className = 'muted';

      var tdActions = document.createElement('td');
      tdActions.className = 'text-right';
      var wrap = document.createElement('div');
      wrap.className = 'table-actions';

      var editBtn = document.createElement('button');
      editBtn.type = 'button';
      editBtn.className = 'action-btn action-btn-ghost action-btn-sm';
      editBtn.textContent = 'Edit';
      editBtn.setAttribute('data-action', 'edit');
      editBtn.setAttribute('data-id', emp.id);

      var removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'action-btn action-btn-danger-outline action-btn-sm';
      removeBtn.textContent = 'Remove';
      removeBtn.setAttribute('data-action', 'remove');
      removeBtn.setAttribute('data-id', emp.id);

      wrap.appendChild(editBtn);
      wrap.appendChild(removeBtn);
      tdActions.appendChild(wrap);

      tr.appendChild(tdName);
      tr.appendChild(tdGroup);
      tr.appendChild(tdNum);
      tr.appendChild(tdStatus);
      tr.appendChild(tdActions);
      fragment.appendChild(tr);
    });

    dom.employeeDirectoryTbody.appendChild(fragment);
  }

  function renderGroupManagement(store) {
    VALID_GROUPS.forEach(function (g) {
      var stats = getGroupStats(store, g);
      document.getElementById('gm-pool-' + g).textContent = 'Pool: ' + String(stats.poolMax);
      document.getElementById('gm-registered-' + g).textContent = String(stats.registered);
      document.getElementById('gm-assigned-' + g).textContent = String(stats.assigned);
      document.getElementById('gm-available-' + g).textContent = String(stats.available);
    });

    dom.poolSizeA.value = String(store.settings.poolSize.A);
    dom.poolSizeB.value = String(store.settings.poolSize.B);
    dom.poolSizeC.value = String(store.settings.poolSize.C);
    dom.drawDurationSec.value = String((store.settings.animationDurationMs / 1000).toFixed(1));
    dom.confettiToggle.checked = Boolean(store.settings.confettiEnabled);

    document.querySelectorAll('[data-gm-group]').forEach(function (tab) {
      var active = tab.getAttribute('data-gm-group') === uiState.gmInspectGroup;
      tab.classList.toggle('is-active', active);
      tab.setAttribute('aria-selected', active ? 'true' : 'false');
    });

    var list = getEmployeesInGroup(store, uiState.gmInspectGroup);
    dom.gmRosterTbody.textContent = '';

    if (list.length === 0) {
      dom.gmRosterEmpty.hidden = false;
      return;
    }

    dom.gmRosterEmpty.hidden = true;
    var fragment = document.createDocumentFragment();
    var visibleList =
      list.length > MAX_TABLE_RENDER_ROWS ? list.slice(0, MAX_TABLE_RENDER_ROWS) : list;

    visibleList.forEach(function (emp) {
      var tr = document.createElement('tr');

      var tdName = document.createElement('td');
      tdName.textContent = emp.name;

      var tdNum = document.createElement('td');
      if (emp.raffleNumber) {
        tdNum.className = 'mono accent-' + emp.group;
        tdNum.textContent = emp.raffleNumber;
      } else {
        tdNum.className = 'muted';
        tdNum.textContent = 'Unassigned';
      }

      var tdTime = document.createElement('td');
      tdTime.className = 'text-right muted';
      tdTime.textContent = formatTimestamp(emp.assignedAt);

      tr.appendChild(tdName);
      tr.appendChild(tdNum);
      tr.appendChild(tdTime);
      fragment.appendChild(tr);
    });

    dom.gmRosterTbody.appendChild(fragment);
  }

  function renderRaffleRecords(store) {
    var groupFilter = dom.recordsGroupFilter.value;
    var assigned = store.employees
      .filter(function (emp) {
        if (!emp.raffleNumber) return false;
        if (groupFilter !== 'ALL' && emp.group !== groupFilter) return false;
        return true;
      })
      .sort(function (a, b) {
        var tA = a.assignedAt ? new Date(a.assignedAt).getTime() : 0;
        var tB = b.assignedAt ? new Date(b.assignedAt).getTime() : 0;
        return tB - tA;
      });

    var totalAssigned = store.employees.filter(function (e) {
      return Boolean(e.raffleNumber);
    }).length;

    dom.recordsSummary.textContent =
      String(totalAssigned) +
      ' raffle number' +
      (totalAssigned === 1 ? '' : 's') +
      ' assigned · Showing ' +
      (assigned.length > MAX_TABLE_RENDER_ROWS
        ? 'first ' + String(MAX_TABLE_RENDER_ROWS) + ' of ' + String(assigned.length)
        : String(assigned.length));

    dom.recordsTbody.textContent = '';
    if (assigned.length === 0) {
      dom.recordsEmpty.hidden = false;
      return;
    }

    dom.recordsEmpty.hidden = true;
    var fragment = document.createDocumentFragment();
    var visibleAssigned =
      assigned.length > MAX_TABLE_RENDER_ROWS
        ? assigned.slice(0, MAX_TABLE_RENDER_ROWS)
        : assigned;
    visibleAssigned.forEach(function (emp) {
      var tr = document.createElement('tr');

      var tdNum = document.createElement('td');
      tdNum.className = 'mono accent-' + emp.group;
      tdNum.textContent = emp.raffleNumber;

      var tdName = document.createElement('td');
      tdName.textContent = emp.name;

      var tdGroup = document.createElement('td');
      tdGroup.className = 'accent-' + emp.group;
      tdGroup.textContent = 'Group ' + emp.group;

      var tdTime = document.createElement('td');
      tdTime.className = 'text-right muted';
      tdTime.textContent = formatTimestamp(emp.assignedAt);

      tr.appendChild(tdNum);
      tr.appendChild(tdName);
      tr.appendChild(tdGroup);
      tr.appendChild(tdTime);
      fragment.appendChild(tr);
    });

    dom.recordsTbody.appendChild(fragment);
  }

  // Employee CRUD & Excel (.xlsx) Import
  function handleAddEmployee(event) {
    event.preventDefault();
    hideAlert(dom.addEmpError);
    hideAlert(dom.settingsToast);

    var name = dom.addEmpName.value.trim().replace(/\s+/g, ' ');
    var group = normalizeGroup(dom.addEmpGroup.value);

    if (!name) {
      showAlert(dom.addEmpError, 'Please enter the employee name.', 'error');
      dom.addEmpName.focus();
      return;
    }

    if (!group) {
      showAlert(dom.addEmpError, 'Please select Group A, B, or C.', 'error');
      return;
    }

    var store = readStore();
    var targetKey = normalizeNameKey(name);
    var duplicate = store.employees.some(function (emp) {
      return emp.group === group && normalizeNameKey(emp.name) === targetKey;
    });

    if (duplicate) {
      showAlert(
        dom.addEmpError,
        '"' + name + '" is already registered in Group ' + group + '.',
        'error'
      );
      dom.addEmpName.focus();
      return;
    }

    var newEmployee = {
      id: generateUid('emp'),
      name: name,
      group: group,
      raffleNumber: null,
      numberValue: null,
      assignedAt: null,
      createdAt: new Date().toISOString()
    };

    store.employees.push(newEmployee);

    writeStore(store);

    enqueueSyncEvent('EMPLOYEE_ADDED', {
      employee: serializeEmployeeForSync(newEmployee),
      activity: {
        actionType: 'Employee Added',
        employeeId: newEmployee.id,
        employeeName: newEmployee.name,
        previousValue: '',
        newValue: 'Group ' + newEmployee.group,
        description: 'Added ' + newEmployee.name + ' to Group ' + newEmployee.group
      }
    });

    dom.addEmpName.value = '';
    renderSettingsAll();
    renderStage();
    showAlert(dom.settingsToast, 'Added ' + name + ' to Group ' + group + '.', 'success');
  }

  function formatExcelDateValue(dateVal) {
    if (!(dateVal instanceof Date) || Number.isNaN(dateVal.getTime())) return '';
    var yyyy = dateVal.getFullYear();
    var mm = String(dateVal.getMonth() + 1).padStart(2, '0');
    var dd = String(dateVal.getDate()).padStart(2, '0');
    var hh = String(dateVal.getHours()).padStart(2, '0');
    var mi = String(dateVal.getMinutes()).padStart(2, '0');
    var ss = String(dateVal.getSeconds()).padStart(2, '0');
    if (hh === '00' && mi === '00' && ss === '00') {
      return yyyy + '-' + mm + '-' + dd;
    }
    return yyyy + '-' + mm + '-' + dd + ' ' + hh + ':' + mi + ':' + ss;
  }

  function extractExcelCellText(cell) {
    if (!cell || cell.t === 'z') return '';

    if (cell.t === 's' || cell.t === 'str') {
      return String(cell.v !== undefined && cell.v !== null ? cell.v : '').trim();
    }

    if (cell.t === 'b') {
      return cell.v ? 'TRUE' : 'FALSE';
    }

    if (cell.t === 'd') {
      if (cell.w && !/^#+$/.test(String(cell.w).trim())) {
        return String(cell.w).trim();
      }
      return formatExcelDateValue(cell.v);
    }

    if (cell.t === 'n') {
      var fmt = typeof cell.z === 'string' ? cell.z : '';
      if (fmt && XLSX.SSF && typeof XLSX.SSF.is_date === 'function' && XLSX.SSF.is_date(fmt)) {
        if (cell.w && !/^#+$/.test(String(cell.w).trim())) {
          return String(cell.w).trim();
        }
        return String(XLSX.SSF.format(fmt, cell.v)).trim();
      }

      if (cell.w && !/^#+$/.test(String(cell.w).trim())) {
        var formatted = String(cell.w).trim();
        if (!/E[+-]\d+$/i.test(formatted) || (fmt && fmt !== 'General')) {
          return formatted;
        }
      }

      return String(cell.v !== undefined && cell.v !== null ? cell.v : '').trim();
    }

    if (cell.w !== undefined && cell.w !== null && !/^#+$/.test(String(cell.w).trim())) {
      return String(cell.w).trim();
    }
    return String(cell.v !== undefined && cell.v !== null ? cell.v : '').trim();
  }

  function extractWorksheetRows(ws) {
    if (!ws) return [];
    var rowMap = Object.create(null);
    var rowIndices = [];
    var keys = Object.keys(ws);

    for (var i = 0; i < keys.length; i += 1) {
      var key = keys[i];
      if (key.charCodeAt(0) === 33) continue;
      var text = extractExcelCellText(ws[key]);
      if (!text) continue;

      var pos = XLSX.utils.decode_cell(key);
      if (!rowMap[pos.r]) {
        rowMap[pos.r] = [];
        rowIndices.push(pos.r);
      }
      rowMap[pos.r][pos.c] = text;
    }

    rowIndices.sort(function (a, b) {
      return a - b;
    });

    var rows = [];
    for (var j = 0; j < rowIndices.length; j += 1) {
      var row = rowMap[rowIndices[j]];
      for (var c = 0; c < row.length; c += 1) {
        if (row[c] === undefined) row[c] = '';
      }
      rows.push(row);
    }

    return rows;
  }

  function handleExcelFileChange(event) {
    var file = event.target.files && event.target.files[0];
    uiState.pendingExcelImport = null;
    hideAlert(dom.excelImportReport);

    if (!file) return;

    if (!/\.xlsx$/i.test(file.name)) {
      dom.excelFileInput.value = '';
      showAlert(
        dom.excelImportReport,
        'Unsupported file type. Please select an Excel (.xlsx) workbook.',
        'error'
      );
      return;
    }

    uiState.isReadingExcel = true;
    dom.importExcelBtn.disabled = true;
    showAlert(dom.excelImportReport, 'Reading "' + file.name + '"...', 'warning');

    var reader = new FileReader();
    reader.onload = function (ev) {
      uiState.isReadingExcel = false;
      dom.importExcelBtn.disabled = false;

      try {
        var buffer = new Uint8Array(ev.target.result);
        var wb = XLSX.read(buffer, {
          type: 'array',
          cellDates: true,
          cellNF: true
        });

        if (!wb || !Array.isArray(wb.SheetNames) || wb.SheetNames.length === 0) {
          showAlert(
            dom.excelImportReport,
            'Excel workbook has no worksheets.',
            'error'
          );
          return;
        }

        var selectedSheet = wb.SheetNames[0];
        var rows = [];
        for (var s = 0; s < wb.SheetNames.length; s += 1) {
          var candidateName = wb.SheetNames[s];
          var candidateRows = extractWorksheetRows(wb.Sheets[candidateName]);
          if (candidateRows.length > 0) {
            selectedSheet = candidateName;
            rows = candidateRows;
            break;
          }
        }

        if (rows.length === 0) {
          showAlert(
            dom.excelImportReport,
            'No rows found in "' + file.name + '".',
            'error'
          );
          return;
        }

        uiState.pendingExcelImport = {
          fileName: file.name,
          sheetName: selectedSheet,
          rows: rows
        };

        showAlert(
          dom.excelImportReport,
          'Loaded "' +
            file.name +
            '" (Sheet: ' +
            selectedSheet +
            ', ' +
            String(rows.length) +
            ' row' +
            (rows.length === 1 ? '' : 's') +
            '). Click Import Excel to apply.',
          'warning'
        );
      } catch (err) {
        uiState.pendingExcelImport = null;
        showAlert(
          dom.excelImportReport,
          'Failed to parse "' + file.name + '". Ensure it is a valid .xlsx workbook.',
          'error'
        );
      }
    };

    reader.onerror = function () {
      uiState.isReadingExcel = false;
      dom.importExcelBtn.disabled = false;
      uiState.pendingExcelImport = null;
      showAlert(dom.excelImportReport, 'Failed to read the selected Excel file.', 'error');
    };

    reader.readAsArrayBuffer(file);
  }

  function handleExcelImport(event) {
    event.preventDefault();
    if (uiState.isReadingExcel) return;

    hideAlert(dom.excelImportReport);
    hideAlert(dom.settingsToast);

    var pending = uiState.pendingExcelImport;
    if (!pending || !Array.isArray(pending.rows) || pending.rows.length === 0) {
      showAlert(
        dom.excelImportReport,
        'Select an Excel (.xlsx) file first.',
        'error'
      );
      return;
    }

    var rows = pending.rows;

    // Support both Name,Group (2 cols) and Employee ID,Name,Group (3 cols)
    var firstLower = rows[0].map(function (c) {
      return String(c || '').trim().toLowerCase();
    });
    var hasHeader = firstLower.some(function (c) {
      return (
        c === 'name' ||
        c === 'employee name' ||
        c === 'full name' ||
        c === 'group' ||
        c === 'raffle group' ||
        c === 'employee id'
      );
    });

    var startIdx = hasHeader ? 1 : 0;
    var colName = 0;
    var colGroup = 1;

    if (hasHeader) {
      firstLower.forEach(function (h, idx) {
        if (h === 'name' || h === 'employee name' || h === 'full name') colName = idx;
        if (h === 'group' || h === 'raffle group') colGroup = idx;
      });
    } else if (rows[0].length >= 3 && normalizeGroup(rows[0][2])) {
      colName = 1;
      colGroup = 2;
    }

    if (startIdx >= rows.length) {
      showAlert(
        dom.excelImportReport,
        'Excel sheet contains a header row but no employee rows.',
        'error'
      );
      return;
    }

    var store = readStore();
    var prevTotal = store.employees.length;
    var existingMap = Object.create(null);
    store.employees.forEach(function (emp) {
      existingMap[emp.group + '|' + normalizeNameKey(emp.name)] = true;
    });

    var imported = 0;
    var duplicates = 0;
    var invalid = 0;
    var nowIso = new Date().toISOString();
    var newlyImported = [];

    for (var i = startIdx; i < rows.length; i += 1) {
      var row = rows[i];
      var name = String(row[colName] || '').trim().replace(/\s+/g, ' ');
      var group = normalizeGroup(row[colGroup]);

      if (!name || !group) {
        invalid += 1;
        continue;
      }

      var key = group + '|' + normalizeNameKey(name);
      if (existingMap[key]) {
        duplicates += 1;
        continue;
      }

      existingMap[key] = true;
      var importedEmp = {
        id: generateUid('emp'),
        name: name,
        group: group,
        raffleNumber: null,
        numberValue: null,
        assignedAt: null,
        createdAt: nowIso
      };
      store.employees.push(importedEmp);
      newlyImported.push(serializeEmployeeForSync(importedEmp));
      imported += 1;
    }

    if (imported > 0) {
      try {
        writeStore(store);
      } catch (err) {
        showAlert(
          dom.excelImportReport,
          'Import failed: browser storage limit exceeded for this dataset size.',
          'error'
        );
        return;
      }

      for (var b = 0; b < newlyImported.length; b += SHEETS_IMPORT_BATCH_SIZE) {
        var batch = newlyImported.slice(b, b + SHEETS_IMPORT_BATCH_SIZE);
        var isLastBatch = b + SHEETS_IMPORT_BATCH_SIZE >= newlyImported.length;
        enqueueSyncEvent('EMPLOYEES_IMPORTED', {
          employees: batch,
          activity: isLastBatch
            ? {
                actionType: 'Employees Imported',
                employeeId: '',
                employeeName: '',
                previousValue: String(prevTotal) + ' employees',
                newValue: String(store.employees.length) + ' employees',
                description:
                  'Imported ' + String(newlyImported.length) + ' employee(s) via Excel (.xlsx)'
              }
            : null,
          snapshot: isLastBatch ? buildSnapshotPayload(store, 'Excel Import') : null
        });
      }

      renderSettingsAll();
      renderStage();
    }

    dom.excelFileInput.value = '';
    uiState.pendingExcelImport = null;

    var msg = 'Imported ' + String(imported) + ' employee(s)';
    if (duplicates > 0) msg += ', skipped ' + String(duplicates) + ' duplicate(s)';
    if (invalid > 0) msg += ', rejected ' + String(invalid) + ' invalid row(s)';
    msg += '.';

    showAlert(
      dom.excelImportReport,
      msg,
      imported > 0 && invalid === 0 ? 'success' : imported > 0 ? 'warning' : 'error'
    );
  }

  function handleLoadSamples() {
    var store = readStore();
    var prevTotal = store.employees.length;
    var existingMap = Object.create(null);
    store.employees.forEach(function (emp) {
      existingMap[emp.group + '|' + normalizeNameKey(emp.name)] = true;
    });

    var added = 0;
    var addedList = [];
    SAMPLE_EMPLOYEES.forEach(function (item) {
      var key = item.group + '|' + normalizeNameKey(item.name);
      if (!existingMap[key]) {
        existingMap[key] = true;
        var sampleEmp = {
          id: generateUid('emp'),
          name: item.name,
          group: item.group,
          raffleNumber: null,
          numberValue: null,
          assignedAt: null,
          createdAt: new Date().toISOString()
        };
        store.employees.push(sampleEmp);
        addedList.push(serializeEmployeeForSync(sampleEmp));
        added += 1;
      }
    });

    if (added > 0) {
      writeStore(store);
      enqueueSyncEvent('EMPLOYEES_IMPORTED', {
        employees: addedList,
        activity: {
          actionType: 'Employees Imported',
          employeeId: '',
          employeeName: '',
          previousValue: String(prevTotal) + ' employees',
          newValue: String(store.employees.length) + ' employees',
          description: 'Loaded ' + String(added) + ' sample employee(s)'
        },
        snapshot: buildSnapshotPayload(store, 'Sample Employees Loaded')
      });
      renderSettingsAll();
      renderStage();
      showAlert(
        dom.settingsToast,
        'Loaded ' + String(added) + ' sample employees across Groups A, B, and C.',
        'success'
      );
    } else {
      showAlert(dom.settingsToast, 'Sample employees are already loaded.', 'warning');
    }
  }

  function downloadFile(filename, content, mimeType) {
    var blob = new Blob([content], { type: mimeType });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }

  var EXCEL_MIME_TYPE =
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

  function setTextCellFormat(ws, rowCount, colCount) {
    for (var r = 0; r < rowCount; r += 1) {
      for (var c = 0; c < colCount; c += 1) {
        var addr = XLSX.utils.encode_cell({ r: r, c: c });
        var cell = ws[addr];
        if (cell && cell.t !== 'd') {
          cell.t = 's';
          cell.z = '@';
        }
      }
    }
  }

  function handleDownloadTemplate() {
    var rows = [
      ['Name', 'Group'],
      ['Juan Dela Cruz', 'A'],
      ['Maria Santos', 'B'],
      ['Carlos Reyes', 'C']
    ];
    var wb = XLSX.utils.book_new();
    var ws = XLSX.utils.aoa_to_sheet(rows);
    setTextCellFormat(ws, rows.length, 2);
    ws['!cols'] = [{ wch: 26 }, { wch: 12 }];
    XLSX.utils.book_append_sheet(wb, ws, 'Employees');

    var wbOut = XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
    downloadFile('dbb-raffle-template.xlsx', wbOut, EXCEL_MIME_TYPE);
  }

  function handleExportRecordsExcel() {
    var store = readStore();
    var assigned = store.employees.filter(function (emp) {
      return Boolean(emp.raffleNumber);
    });

    if (assigned.length === 0) {
      showAlert(dom.settingsToast, 'No assigned raffle records to export yet.', 'warning');
      return;
    }

    var aoa = [['Employee Name', 'Group', 'Raffle Number', 'Assigned At']];
    for (var i = 0; i < assigned.length; i += 1) {
      var emp = assigned[i];
      var parsedDate = emp.assignedAt ? new Date(emp.assignedAt) : null;
      var validDate =
        parsedDate && !Number.isNaN(parsedDate.getTime()) ? parsedDate : '';

      aoa.push([
        String(emp.name || ''),
        String(emp.group || ''),
        String(emp.raffleNumber || ''),
        validDate
      ]);
    }

    var wb = XLSX.utils.book_new();
    var ws = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true });

    for (var r = 0; r < aoa.length; r += 1) {
      for (var c = 0; c < 3; c += 1) {
        var textAddr = XLSX.utils.encode_cell({ r: r, c: c });
        var textCell = ws[textAddr];
        if (textCell) {
          textCell.t = 's';
          textCell.z = '@';
        }
      }
      var dateAddr = XLSX.utils.encode_cell({ r: r, c: 3 });
      var dateCell = ws[dateAddr];
      if (dateCell) {
        if (r === 0 || dateCell.t !== 'd') {
          dateCell.t = 's';
          dateCell.z = '@';
        } else {
          dateCell.z = 'yyyy-mm-dd hh:mm:ss';
        }
      }
    }

    ws['!cols'] = [{ wch: 28 }, { wch: 10 }, { wch: 16 }, { wch: 22 }];
    XLSX.utils.book_append_sheet(wb, ws, 'Raffle Records');

    var wbOut = XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
    downloadFile('dbb-raffle-records.xlsx', wbOut, EXCEL_MIME_TYPE);
    showAlert(
      dom.settingsToast,
      'Exported ' + String(assigned.length) + ' raffle record(s) to Excel (.xlsx).',
      'success'
    );
  }

  function handleBackupJson() {
    var store = readStore();
    var json = JSON.stringify(store, null, 2);
    downloadFile('dbb-raffle-backup.json', json, 'application/json;charset=utf-8;');
    showAlert(dom.settingsToast, 'Downloaded full JSON backup.', 'success');
  }

  function handleRestoreJson(event) {
    var file = event.target.files && event.target.files[0];
    event.target.value = '';
    if (!file) return;

    var reader = new FileReader();
    reader.onload = function (ev) {
      try {
        var parsed = JSON.parse(String(ev.target.result || ''));
        if (!parsed || typeof parsed !== 'object' || !Array.isArray(parsed.employees)) {
          showAlert(dom.settingsToast, 'Invalid DBB RAFFLE backup JSON file.', 'error');
          return;
        }

        var restored = sanitizeStore(parsed);
        openConfirmModal({
          title: 'Restore JSON Backup',
          message:
            'Restore ' +
            String(restored.employees.length) +
            ' employee record(s) from "' +
            file.name +
            '"? Current LocalStorage data will be replaced.',
          confirmLabel: 'Restore Backup',
          requirePhrase: false,
          onConfirm: function () {
            writeStore(restored);
            enqueueSyncEvent('BACKUP_RESTORED', {
              employees: restored.employees.map(serializeEmployeeForSync),
              activity: {
                actionType: 'Backup Restored',
                employeeId: '',
                employeeName: '',
                previousValue: '',
                newValue: String(restored.employees.length) + ' employees',
                description: 'Restored JSON backup from "' + file.name + '"'
              },
              snapshot: buildSnapshotPayload(restored, 'JSON Backup Restored')
            });
            uiState.activeGroup = restored.settings.selectedGroup || 'A';
            uiState.selectedEmployeeId = null;
            dom.employeeSearchInput.value = '';
            closeConfirmModal();
            renderSettingsAll();
            renderStage();
            showAlert(dom.settingsToast, 'Backup restored successfully.', 'success');
          }
        });
      } catch (err) {
        showAlert(dom.settingsToast, 'Failed to parse JSON backup file.', 'error');
      }
    };
    reader.readAsText(file);
  }

  function handleSaveMachineSettings(event) {
    event.preventDefault();
    var store = readStore();
    var prevSummary =
      'Pools A:' +
      store.settings.poolSize.A +
      '/B:' +
      store.settings.poolSize.B +
      '/C:' +
      store.settings.poolSize.C +
      ', Duration:' +
      (store.settings.animationDurationMs / 1000).toFixed(1) +
      's, Confetti:' +
      String(store.settings.confettiEnabled);

    var pA = Math.min(9999, Math.max(1, parseInt(dom.poolSizeA.value, 10) || 100));
    var pB = Math.min(9999, Math.max(1, parseInt(dom.poolSizeB.value, 10) || 100));
    var pC = Math.min(9999, Math.max(1, parseInt(dom.poolSizeC.value, 10) || 100));
    var durSec = Math.min(5, Math.max(3, parseFloat(dom.drawDurationSec.value) || 3.8));

    store.settings.poolSize = { A: pA, B: pB, C: pC };
    store.settings.animationDurationMs = Math.round(durSec * 1000);
    store.settings.confettiEnabled = Boolean(dom.confettiToggle.checked);

    var nextSummary =
      'Pools A:' +
      pA +
      '/B:' +
      pB +
      '/C:' +
      pC +
      ', Duration:' +
      (store.settings.animationDurationMs / 1000).toFixed(1) +
      's, Confetti:' +
      String(store.settings.confettiEnabled);

    writeStore(store);

    enqueueSyncEvent('SETTINGS_CHANGED', {
      activity: {
        actionType: 'Settings Changed',
        employeeId: '',
        employeeName: '',
        previousValue: prevSummary,
        newValue: nextSummary,
        description: 'Updated number pool sizes and raffle machine settings'
      },
      snapshot: buildSnapshotPayload(store, 'Settings Changed')
    });

    renderGroupManagement(store);
    showAlert(dom.settingsToast, 'Pool and machine settings saved.', 'success');
  }

  // Google Sheets UI Configuration & Manual Actions
  function readSheetsFormInputs() {
    return {
      webAppUrl: dom.sheetsWebAppUrl.value.trim(),
      sharedSecret: dom.sheetsSharedSecret.value.trim(),
      spreadsheetUrl: dom.sheetsSpreadsheetUrl.value.trim()
    };
  }

  function saveSheetsConfigFromForm() {
    hideAlert(dom.sheetsSyncAlert);
    var inputs = readSheetsFormInputs();

    if (inputs.webAppUrl && !isValidHttpsUrl(inputs.webAppUrl)) {
      showAlert(
        dom.sheetsSyncAlert,
        'Web App URL must start with https:// (e.g. https://script.google.com/macros/s/.../exec).',
        'error'
      );
      dom.sheetsWebAppUrl.focus();
      return null;
    }

    if (inputs.spreadsheetUrl && !isValidHttpsUrl(inputs.spreadsheetUrl)) {
      showAlert(
        dom.sheetsSyncAlert,
        'Spreadsheet URL must start with https://.',
        'error'
      );
      dom.sheetsSpreadsheetUrl.focus();
      return null;
    }

    if (inputs.webAppUrl && !inputs.sharedSecret) {
      showAlert(
        dom.sheetsSyncAlert,
        'Enter the Shared Verification Secret configured in Apps Script (DBB_SYNC_SECRET).',
        'error'
      );
      dom.sheetsSharedSecret.focus();
      return null;
    }

    var syncState = readSyncState();
    syncState.webAppUrl = inputs.webAppUrl;
    syncState.sharedSecret = inputs.sharedSecret;
    syncState.spreadsheetUrl = inputs.spreadsheetUrl;
    if (!inputs.webAppUrl) {
      syncState.lastSyncStatus = 'idle';
      syncState.lastError = '';
    } else if (syncState.lastSyncStatus === 'idle') {
      syncState.lastSyncStatus = 'pending';
    }
    writeSyncState(syncState);
    renderSheetsSyncStatus();
    return syncState;
  }

  function handleSaveSheetsConfig(event) {
    event.preventDefault();
    var saved = saveSheetsConfigFromForm();
    if (!saved) return;

    if (!saved.webAppUrl) {
      showAlert(dom.sheetsSyncAlert, 'Google Sheets synchronization cleared.', 'warning');
      return;
    }

    showAlert(
      dom.sheetsSyncAlert,
      'Google Sheets configuration saved. Click Test Connection to verify and initialize sheets.',
      'success'
    );
  }

  async function handleTestSheetsConnection() {
    var saved = saveSheetsConfigFromForm();
    if (!saved) return;

    if (!isSheetsConfigured(saved)) {
      showAlert(
        dom.sheetsSyncAlert,
        'Enter both the Google Apps Script Web App URL and Shared Verification Secret first.',
        'error'
      );
      return;
    }

    dom.sheetsTestBtn.disabled = true;
    showAlert(dom.sheetsSyncAlert, 'Testing connection and initializing sheets...', 'warning');

    try {
      var res = await postToAppsScript(saved.webAppUrl, saved.sharedSecret, {
        eventId: generateUid('ping'),
        eventType: 'PING',
        timestamp: new Date().toISOString()
      });

      var fresh = readSyncState();
      if (res.spreadsheetUrl && isValidHttpsUrl(res.spreadsheetUrl) && !fresh.spreadsheetUrl) {
        fresh.spreadsheetUrl = res.spreadsheetUrl;
        dom.sheetsSpreadsheetUrl.value = res.spreadsheetUrl;
      }
      fresh.lastError = '';
      if (fresh.queue.length === 0 && fresh.lastSyncStatus !== 'synced') {
        fresh.lastSyncStatus = 'connected';
      }
      writeSyncState(fresh);
      renderSheetsSyncStatus();

      showAlert(
        dom.sheetsSyncAlert,
        res.message || 'Connected to Google Apps Script and verified worksheets.',
        'success'
      );

      if (fresh.queue.length > 0) {
        processSyncQueue();
      }
    } catch (err) {
      var failedState = readSyncState();
      failedState.lastSyncStatus = 'failed';
      failedState.lastError = err && err.message ? String(err.message) : 'Connection failed.';
      writeSyncState(failedState);
      renderSheetsSyncStatus();
      showAlert(dom.sheetsSyncAlert, failedState.lastError, 'error');
    } finally {
      dom.sheetsTestBtn.disabled = false;
    }
  }

  async function handleManualSyncNow() {
    var saved = saveSheetsConfigFromForm();
    if (!saved) return;

    if (!isSheetsConfigured(saved)) {
      showAlert(
        dom.sheetsSyncAlert,
        'Configure the Web App URL and Shared Verification Secret first.',
        'error'
      );
      return;
    }

    if (saved.queue.length === 0) {
      handleManualBackupNow();
      return;
    }

    dom.sheetsSyncNowBtn.disabled = true;
    showAlert(
      dom.sheetsSyncAlert,
      'Synchronizing ' + String(saved.queue.length) + ' pending event(s)...',
      'warning'
    );

    await processSyncQueue();
    dom.sheetsSyncNowBtn.disabled = false;

    var after = readSyncState();
    if (after.queue.length === 0) {
      showAlert(dom.sheetsSyncAlert, 'All pending events synchronized to Google Sheets.', 'success');
    } else {
      showAlert(
        dom.sheetsSyncAlert,
        after.lastError || 'Sync incomplete. Pending events remain queued safely.',
        'error'
      );
    }
  }

  async function handleManualBackupNow() {
    var saved = saveSheetsConfigFromForm();
    if (!saved) return;

    if (!isSheetsConfigured(saved)) {
      showAlert(
        dom.sheetsSyncAlert,
        'Configure the Web App URL and Shared Verification Secret first.',
        'error'
      );
      return;
    }

    var store = readStore();
    var raffleResults = store.history.map(function (item) {
      return {
        drawId: item.id,
        employeeId: item.employeeInternalId,
        employeeName: item.employeeName,
        group: item.group,
        raffleNumber: item.raffleNumber,
        assignedAt: item.assignedAt
      };
    });

    dom.sheetsBackupNowBtn.disabled = true;
    showAlert(dom.sheetsSyncAlert, 'Creating full Google Sheets backup snapshot...', 'warning');

    enqueueSyncEvent('BACKUP_SNAPSHOT', {
      employees: store.employees.map(serializeEmployeeForSync),
      raffleResults: raffleResults,
      snapshot: buildSnapshotPayload(store, 'Manual Backup Now'),
      activity: {
        actionType: 'Backup Snapshot Created',
        employeeId: '',
        employeeName: '',
        previousValue: '',
        newValue:
          String(store.employees.length) +
          ' employees, ' +
          String(raffleResults.length) +
          ' raffle results',
        description: 'Manual full backup snapshot triggered from Settings'
      }
    });

    await processSyncQueue();
    dom.sheetsBackupNowBtn.disabled = false;

    var after = readSyncState();
    if (after.queue.length === 0) {
      showAlert(dom.sheetsSyncAlert, 'Google Sheets backup snapshot completed.', 'success');
    } else {
      showAlert(
        dom.sheetsSyncAlert,
        after.lastError || 'Backup queued locally and will retry automatically.',
        'error'
      );
    }
  }

  // Edit & Confirm Sub-modals
  function openEditModal(empId) {
    var store = readStore();
    var emp = findEmployeeById(store, empId);
    if (!emp) return;

    hideAlert(dom.editModalError);
    dom.editEmpInternalId.value = emp.id;
    dom.editEmpName.value = emp.name;
    dom.editEmpGroup.value = emp.group;

    if (emp.raffleNumber) {
      dom.editEmpGroup.disabled = true;
      dom.editGroupLockNote.textContent =
        'Group locked: Employee already holds permanent number ' +
        emp.raffleNumber +
        '. Group cannot be changed after assignment.';
      dom.editGroupLockNote.hidden = false;
    } else {
      dom.editEmpGroup.disabled = false;
      dom.editGroupLockNote.textContent = '';
      dom.editGroupLockNote.hidden = true;
    }

    dom.editModal.hidden = false;
    dom.editEmpName.focus();
  }

  function closeEditModal() {
    dom.editModal.hidden = true;
    hideAlert(dom.editModalError);
  }

  function handleEditSubmit(event) {
    event.preventDefault();
    hideAlert(dom.editModalError);

    var id = dom.editEmpInternalId.value;
    var nextName = dom.editEmpName.value.trim().replace(/\s+/g, ' ');
    var requestedGroup = normalizeGroup(dom.editEmpGroup.value);

    if (!nextName) {
      showAlert(dom.editModalError, 'Employee name is required.', 'error');
      dom.editEmpName.focus();
      return;
    }

    var store = readStore();
    var emp = findEmployeeById(store, id);
    if (!emp) {
      closeEditModal();
      return;
    }

    var finalGroup = !emp.raffleNumber && requestedGroup ? requestedGroup : emp.group;
    var key = normalizeNameKey(nextName);
    var duplicate = store.employees.some(function (other) {
      return (
        other.id !== id &&
        other.group === finalGroup &&
        normalizeNameKey(other.name) === key
      );
    });

    if (duplicate) {
      showAlert(
        dom.editModalError,
        '"' + nextName + '" already exists in Group ' + finalGroup + '.',
        'error'
      );
      dom.editEmpName.focus();
      return;
    }

    var prevName = emp.name;
    var prevGroup = emp.group;

    emp.name = nextName;
    emp.group = finalGroup;

    // Update history display name if assigned
    store.history.forEach(function (h) {
      if (h.employeeInternalId === id) {
        h.employeeName = nextName;
      }
    });

    writeStore(store);

    var activities = [];
    if (prevGroup !== finalGroup) {
      activities.push({
        actionType: 'Group Assignment Changed',
        employeeId: emp.id,
        employeeName: emp.name,
        previousValue: 'Group ' + prevGroup,
        newValue: 'Group ' + finalGroup,
        description:
          'Changed ' + emp.name + ' group assignment from Group ' + prevGroup + ' to Group ' + finalGroup
      });
    }
    if (prevName !== nextName) {
      activities.push({
        actionType: 'Employee Updated',
        employeeId: emp.id,
        employeeName: emp.name,
        previousValue: prevName,
        newValue: nextName,
        description: 'Renamed employee from "' + prevName + '" to "' + nextName + '"'
      });
    }
    if (activities.length === 0) {
      activities.push({
        actionType: 'Employee Updated',
        employeeId: emp.id,
        employeeName: emp.name,
        previousValue: prevName + ' (Group ' + prevGroup + ')',
        newValue: nextName + ' (Group ' + finalGroup + ')',
        description: 'Saved employee record for ' + emp.name
      });
    }

    enqueueSyncEvent(
      prevGroup !== finalGroup ? 'GROUP_ASSIGNMENT_CHANGED' : 'EMPLOYEE_UPDATED',
      {
        employee: serializeEmployeeForSync(emp),
        activities: activities
      }
    );

    if (uiState.selectedEmployeeId === id) {
      uiState.activeGroup = emp.group;
      dom.employeeSearchInput.value = emp.name;
    }

    closeEditModal();
    renderSettingsAll();
    renderStage();
    showAlert(dom.settingsToast, 'Updated ' + emp.name + '.', 'success');
  }

  function openConfirmModal(opts) {
    hideAlert(dom.confirmModalError);
    dom.confirmModalTitle.textContent = opts.title;
    dom.confirmModalMessage.textContent = opts.message;
    dom.confirmProceedBtn.textContent = opts.confirmLabel || 'Confirm';
    dom.confirmPhraseWrap.hidden = !opts.requirePhrase;
    dom.confirmPhraseInput.value = '';
    uiState.pendingConfirmAction = opts.onConfirm;
    dom.confirmModal.hidden = false;

    if (opts.requirePhrase) {
      dom.confirmPhraseInput.focus();
    } else {
      dom.confirmProceedBtn.focus();
    }
  }

  function closeConfirmModal() {
    dom.confirmModal.hidden = true;
    uiState.pendingConfirmAction = null;
    hideAlert(dom.confirmModalError);
  }

  function requestRemoveEmployee(empId) {
    var store = readStore();
    var emp = findEmployeeById(store, empId);
    if (!emp) return;

    var msg = 'Remove "' + emp.name + '" from Group ' + emp.group + '?';
    if (emp.raffleNumber) {
      msg +=
        ' Their assigned number ' +
        emp.raffleNumber +
        ' will remain retired so it is never reused.';
    }

    openConfirmModal({
      title: 'Remove Employee',
      message: msg,
      confirmLabel: 'Remove',
      requirePhrase: false,
      onConfirm: function () {
        var fresh = readStore();
        fresh.employees = fresh.employees.filter(function (e) {
          return e.id !== empId;
        });
        writeStore(fresh);

        enqueueSyncEvent('EMPLOYEE_DELETED', {
          employeeId: emp.id,
          activity: {
            actionType: 'Employee Deleted',
            employeeId: emp.id,
            employeeName: emp.name,
            previousValue:
              'Group ' + emp.group + (emp.raffleNumber ? ' (' + emp.raffleNumber + ')' : ''),
            newValue: 'Deleted',
            description: 'Deleted employee ' + emp.name + ' from Group ' + emp.group
          }
        });

        if (uiState.selectedEmployeeId === empId) {
          uiState.selectedEmployeeId = null;
          dom.employeeSearchInput.value = '';
        }

        closeConfirmModal();
        renderSettingsAll();
        renderStage();
        showAlert(dom.settingsToast, 'Removed ' + emp.name + '.', 'success');
      }
    });
  }

  function requestResetAll() {
    openConfirmModal({
      title: 'Reset All Data',
      message:
        'This will permanently clear all employees, assigned raffle numbers, used pools, and raffle history from LocalStorage.',
      confirmLabel: 'Reset Everything',
      requirePhrase: true,
      onConfirm: function () {
        if (dom.confirmPhraseInput.value.trim().toUpperCase() !== 'RESET') {
          showAlert(dom.confirmModalError, 'Type RESET to confirm.', 'error');
          dom.confirmPhraseInput.focus();
          return;
        }
        var freshDefault = createDefaultStore();
        writeStore(freshDefault);
        enqueueSyncEvent('DATA_RESET', {
          employees: [],
          activity: {
            actionType: 'Data Reset',
            employeeId: '',
            employeeName: '',
            previousValue: 'Existing Local Data',
            newValue: 'Empty Store',
            description: 'Reset all local raffle employees, pools, and history'
          },
          snapshot: buildSnapshotPayload(freshDefault, 'Data Reset')
        });
        uiState.activeGroup = 'A';
        uiState.selectedEmployeeId = null;
        dom.employeeSearchInput.value = '';
        closeConfirmModal();
        renderSettingsAll();
        renderStage();
        showAlert(dom.settingsToast, 'All raffle data has been reset.', 'success');
      }
    });
  }

  // Event Binding
  function bindEvents() {
    // Searchable employee combobox
    dom.employeeSearchInput.addEventListener('focus', function () {
      openDropdown();
    });

    dom.employeeSearchInput.addEventListener('input', function () {
      if (uiState.selectedEmployeeId) {
        var store = readStore();
        var current = findEmployeeById(store, uiState.selectedEmployeeId);
        if (current && dom.employeeSearchInput.value.trim() !== current.name) {
          uiState.selectedEmployeeId = null;
          renderStage();
        }
      }
      uiState.dropdownHighlightIndex = 0;
      openDropdown();
      dom.clearSelectedEmployeeBtn.hidden =
        !uiState.selectedEmployeeId && !dom.employeeSearchInput.value;
    });

    dom.employeeSearchInput.addEventListener('keydown', function (event) {
      var options = dom.employeeDropdownList.querySelectorAll('.combobox-option');
      if (event.key === 'ArrowDown') {
        event.preventDefault();
        if (!uiState.dropdownOpen) openDropdown();
        if (options.length > 0) {
          uiState.dropdownHighlightIndex = (uiState.dropdownHighlightIndex + 1) % options.length;
          renderEmployeeDropdown(readStore());
        }
      } else if (event.key === 'ArrowUp') {
        event.preventDefault();
        if (options.length > 0) {
          uiState.dropdownHighlightIndex =
            (uiState.dropdownHighlightIndex - 1 + options.length) % options.length;
          renderEmployeeDropdown(readStore());
        }
      } else if (event.key === 'Enter') {
        if (uiState.dropdownOpen && options.length > 0) {
          event.preventDefault();
          var idx = uiState.dropdownHighlightIndex >= 0 ? uiState.dropdownHighlightIndex : 0;
          var targetOption = options[idx];
          if (targetOption) {
            selectEmployee(targetOption.getAttribute('data-emp-id'));
          }
        }
      } else if (event.key === 'Escape') {
        closeDropdown();
      }
    });

    dom.toggleEmployeeListBtn.addEventListener('click', function () {
      if (uiState.dropdownOpen) {
        closeDropdown();
      } else {
        openDropdown();
        dom.employeeSearchInput.focus();
      }
    });

    dom.clearSelectedEmployeeBtn.addEventListener('click', clearSelectedEmployee);

    dom.employeeDropdownList.addEventListener('click', function (event) {
      var option = event.target.closest('.combobox-option');
      if (!option) return;
      selectEmployee(option.getAttribute('data-emp-id'));
    });

    document.addEventListener('click', function (event) {
      if (!dom.employeeCombobox.contains(event.target)) {
        closeDropdown();
      }
    });

    // Main Draw CTA
    dom.drawBtn.addEventListener('click', handleDrawClick);

    // Settings Modal
    dom.openSettingsBtn.addEventListener('click', openSettingsModal);
    dom.closeSettingsBtn.addEventListener('click', closeSettingsModal);
    dom.settingsModal.addEventListener('click', function (event) {
      if (event.target === dom.settingsModal) closeSettingsModal();
    });

    document.querySelectorAll('[data-settings-tab]').forEach(function (tab) {
      tab.addEventListener('click', function () {
        setSettingsTab(tab.getAttribute('data-settings-tab'));
      });
    });

    // Employee Management
    dom.addEmployeeForm.addEventListener('submit', handleAddEmployee);
    dom.loadSampleBtn.addEventListener('click', handleLoadSamples);
    dom.excelFileInput.addEventListener('change', handleExcelFileChange);
    dom.excelImportForm.addEventListener('submit', handleExcelImport);
    dom.clearExcelBtn.addEventListener('click', function () {
      dom.excelFileInput.value = '';
      uiState.pendingExcelImport = null;
      hideAlert(dom.excelImportReport);
    });
    dom.downloadTemplateBtn.addEventListener('click', handleDownloadTemplate);

    dom.filterGroupSelect.addEventListener('change', function () {
      renderEmployeeDirectory(readStore());
    });
    dom.filterStatusSelect.addEventListener('change', function () {
      renderEmployeeDirectory(readStore());
    });
    dom.directorySearchInput.addEventListener('input', function () {
      renderEmployeeDirectory(readStore());
    });

    dom.employeeDirectoryTbody.addEventListener('click', function (event) {
      var btn = event.target.closest('button[data-action]');
      if (!btn) return;
      var action = btn.getAttribute('data-action');
      var id = btn.getAttribute('data-id');
      if (action === 'edit') openEditModal(id);
      if (action === 'remove') requestRemoveEmployee(id);
    });

    // Group Management
    dom.machineSettingsForm.addEventListener('submit', handleSaveMachineSettings);
    document.querySelectorAll('[data-gm-group]').forEach(function (tab) {
      tab.addEventListener('click', function () {
        uiState.gmInspectGroup = tab.getAttribute('data-gm-group');
        renderGroupManagement(readStore());
      });
    });

    // Records & Backup + Google Sheets Sync
    dom.recordsGroupFilter.addEventListener('change', function () {
      renderRaffleRecords(readStore());
    });
    dom.exportRecordsExcelBtn.addEventListener('click', handleExportRecordsExcel);
    dom.backupJsonBtn.addEventListener('click', handleBackupJson);
    dom.restoreJsonInput.addEventListener('change', handleRestoreJson);
    dom.resetAllBtn.addEventListener('click', requestResetAll);

    dom.sheetsConfigForm.addEventListener('submit', handleSaveSheetsConfig);
    dom.sheetsTestBtn.addEventListener('click', handleTestSheetsConnection);
    dom.sheetsSyncNowBtn.addEventListener('click', handleManualSyncNow);
    dom.sheetsBackupNowBtn.addEventListener('click', handleManualBackupNow);

    // Edit Modal
    dom.editEmployeeForm.addEventListener('submit', handleEditSubmit);
    dom.editCloseBtn.addEventListener('click', closeEditModal);
    dom.editCancelBtn.addEventListener('click', closeEditModal);
    dom.editModal.addEventListener('click', function (event) {
      if (event.target === dom.editModal) closeEditModal();
    });

    // Confirm Modal
    dom.confirmProceedBtn.addEventListener('click', function () {
      if (typeof uiState.pendingConfirmAction === 'function') {
        uiState.pendingConfirmAction();
      }
    });
    dom.confirmCloseBtn.addEventListener('click', closeConfirmModal);
    dom.confirmCancelBtn.addEventListener('click', closeConfirmModal);
    dom.confirmModal.addEventListener('click', function (event) {
      if (event.target === dom.confirmModal) closeConfirmModal();
    });

    // Keyboard Escape
    document.addEventListener('keydown', function (event) {
      if (event.key === 'Escape') {
        if (!dom.confirmModal.hidden) closeConfirmModal();
        else if (!dom.editModal.hidden) closeEditModal();
        else if (!dom.settingsModal.hidden) closeSettingsModal();
      }
    });

    // Multi-tab LocalStorage sync & online connectivity retry
    window.addEventListener('storage', function (event) {
      if (event.key === STORAGE_KEY) {
        renderStage();
        if (!dom.settingsModal.hidden) renderSettingsAll();
      }
      if (event.key === SHEETS_SYNC_STORAGE_KEY) {
        renderSheetsSyncStatus();
      }
    });

    window.addEventListener('online', function () {
      processSyncQueue();
    });
  }

  function cacheDom() {
    dom.confettiCanvas = document.getElementById('confetti-canvas');
    dom.openSettingsBtn = document.getElementById('open-settings-btn');

    dom.employeeCombobox = document.getElementById('employee-combobox');
    dom.employeeSearchInput = document.getElementById('employee-search-input');
    dom.clearSelectedEmployeeBtn = document.getElementById('clear-selected-employee-btn');
    dom.toggleEmployeeListBtn = document.getElementById('toggle-employee-list-btn');
    dom.employeeDropdownList = document.getElementById('employee-dropdown-list');

    dom.stageEmployeeName = document.getElementById('stage-employee-name');
    dom.stageEmployeeMeta = document.getElementById('stage-employee-meta');
    dom.randomizerMachine = document.getElementById('randomizer-machine');
    dom.machineKicker = document.getElementById('machine-kicker');
    dom.randomizerNumber = document.getElementById('randomizer-number');
    dom.machineCaption = document.getElementById('machine-caption');

    dom.drawBtn = document.getElementById('draw-btn');
    dom.drawFeedback = document.getElementById('draw-feedback');

    dom.settingsModal = document.getElementById('settings-modal');
    dom.settingsSyncPill = document.getElementById('settings-sync-pill');
    dom.closeSettingsBtn = document.getElementById('close-settings-btn');
    dom.settingsToast = document.getElementById('settings-toast');
    dom.paneEmployees = document.getElementById('settings-pane-employees');
    dom.paneGroups = document.getElementById('settings-pane-groups');
    dom.paneRecords = document.getElementById('settings-pane-records');

    dom.addEmployeeForm = document.getElementById('add-employee-form');
    dom.addEmpName = document.getElementById('add-emp-name');
    dom.addEmpGroup = document.getElementById('add-emp-group');
    dom.addEmpError = document.getElementById('add-emp-error');
    dom.loadSampleBtn = document.getElementById('load-sample-btn');

    dom.excelImportForm = document.getElementById('excel-import-form');
    dom.excelFileInput = document.getElementById('excel-file-input');
    dom.excelImportReport = document.getElementById('excel-import-report');
    dom.importExcelBtn = document.getElementById('import-excel-btn');
    dom.clearExcelBtn = document.getElementById('clear-excel-btn');
    dom.downloadTemplateBtn = document.getElementById('download-template-btn');

    dom.directorySummary = document.getElementById('directory-summary');
    dom.filterGroupSelect = document.getElementById('filter-group-select');
    dom.filterStatusSelect = document.getElementById('filter-status-select');
    dom.directorySearchInput = document.getElementById('directory-search-input');
    dom.employeeDirectoryTbody = document.getElementById('employee-directory-tbody');
    dom.employeeDirectoryEmpty = document.getElementById('employee-directory-empty');

    dom.machineSettingsForm = document.getElementById('machine-settings-form');
    dom.poolSizeA = document.getElementById('pool-size-A');
    dom.poolSizeB = document.getElementById('pool-size-B');
    dom.poolSizeC = document.getElementById('pool-size-C');
    dom.drawDurationSec = document.getElementById('draw-duration-sec');
    dom.confettiToggle = document.getElementById('confetti-toggle');
    dom.gmRosterTbody = document.getElementById('gm-roster-tbody');
    dom.gmRosterEmpty = document.getElementById('gm-roster-empty');

    dom.sheetsSyncBadge = document.getElementById('sheets-sync-badge');
    dom.sheetsConfigForm = document.getElementById('sheets-config-form');
    dom.sheetsWebAppUrl = document.getElementById('sheets-webapp-url');
    dom.sheetsSharedSecret = document.getElementById('sheets-shared-secret');
    dom.sheetsSpreadsheetUrl = document.getElementById('sheets-spreadsheet-url');
    dom.sheetsLastSync = document.getElementById('sheets-last-sync');
    dom.sheetsPendingCount = document.getElementById('sheets-pending-count');
    dom.sheetsSyncAlert = document.getElementById('sheets-sync-alert');
    dom.sheetsSaveConfigBtn = document.getElementById('sheets-save-config-btn');
    dom.sheetsTestBtn = document.getElementById('sheets-test-btn');
    dom.sheetsSyncNowBtn = document.getElementById('sheets-sync-now-btn');
    dom.sheetsBackupNowBtn = document.getElementById('sheets-backup-now-btn');
    dom.sheetsViewLink = document.getElementById('sheets-view-link');

    dom.recordsSummary = document.getElementById('records-summary');
    dom.recordsGroupFilter = document.getElementById('records-group-filter');
    dom.recordsTbody = document.getElementById('records-tbody');
    dom.recordsEmpty = document.getElementById('records-empty');
    dom.exportRecordsExcelBtn = document.getElementById('export-records-excel-btn');
    dom.backupJsonBtn = document.getElementById('backup-json-btn');
    dom.restoreJsonInput = document.getElementById('restore-json-input');
    dom.resetAllBtn = document.getElementById('reset-all-btn');

    dom.editModal = document.getElementById('edit-modal');
    dom.editCloseBtn = document.getElementById('edit-close-btn');
    dom.editCancelBtn = document.getElementById('edit-cancel-btn');
    dom.editEmployeeForm = document.getElementById('edit-employee-form');
    dom.editEmpInternalId = document.getElementById('edit-emp-internal-id');
    dom.editEmpName = document.getElementById('edit-emp-name');
    dom.editEmpGroup = document.getElementById('edit-emp-group');
    dom.editGroupLockNote = document.getElementById('edit-group-lock-note');
    dom.editModalError = document.getElementById('edit-modal-error');

    dom.confirmModal = document.getElementById('confirm-modal');
    dom.confirmCloseBtn = document.getElementById('confirm-close-btn');
    dom.confirmCancelBtn = document.getElementById('confirm-cancel-btn');
    dom.confirmProceedBtn = document.getElementById('confirm-proceed-btn');
    dom.confirmModalTitle = document.getElementById('confirm-modal-title');
    dom.confirmModalMessage = document.getElementById('confirm-modal-message');
    dom.confirmPhraseWrap = document.getElementById('confirm-phrase-wrap');
    dom.confirmPhraseInput = document.getElementById('confirm-phrase-input');
    dom.confirmModalError = document.getElementById('confirm-modal-error');
  }

  function init() {
    migrateLegacyV1IfPresent();
    cacheDom();
    bindEvents();
    var store = readStore();
    uiState.activeGroup = store.settings.selectedGroup || 'A';
    renderStage();
    populateSheetsConfigInputs();
    processSyncQueue();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
