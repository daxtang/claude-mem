/**
 * ============================================================================
 * AUTONOMOUS MONTHLY FINANCIAL BRIEFING
 * ============================================================================
 * Container-bound Google Apps Script for the Finances spreadsheet.
 *
 * ONE JOB: turn monthly financial state into a briefing you didn't have to
 * ask for. Operator, not dashboard. Quiet when nothing needs you.
 *
 * Entry points (run from the Apps Script editor):
 *   setupBriefingConfig()  - one-time: creates Briefing_Config + hidden state tab
 *   inspectSchema()        - emails you every tab's headers/row counts (sanity check)
 *   dryRunMonthly()        - generates + emails the monthly briefing, [DRY RUN],
 *                            no state writes, no triggers
 *   dryRunScan()           - runs the interrupt tripwire scan in dry-run mode
 *   installTriggers()      - ONLY after you approve dry-run output
 *   removeTriggers()       - uninstalls this script's triggers
 *
 * Script Properties required (Project Settings > Script Properties):
 *   ANTHROPIC_API_KEY   - your Anthropic API key (never in code)
 *   RECIPIENT_EMAIL     - optional; defaults to the account running the script
 *
 * Hard constraints honored:
 *   - Reads financial tabs; writes ONLY to Briefing_State (hidden) and the
 *     Active column of Briefing_Config (auto-deactivate). Never to financial data.
 *   - Recommends, never executes. No trades, transfers, or money movement.
 *   - No external connectors beyond the Anthropic API.
 * ============================================================================
 */

// ---------------------------------------------------------------------------
// Configuration
// ---------------------------------------------------------------------------

var CONFIG = {
  // Model tiering: capable model for the monthly briefing, cheap model for
  // the interrupt scan. Current model IDs as of mid-2026.
  MONTHLY_MODEL: 'claude-opus-4-8',
  SCAN_MODEL: 'claude-haiku-4-5',
  MONTHLY_MAX_TOKENS: 4000,
  SCAN_MAX_TOKENS: 1200,

  CONFIG_TAB: 'Briefing_Config',
  STATE_TAB: 'Briefing_State',

  // Financial tabs the script reads (read-only). Missing tabs are skipped
  // with a note rather than failing the run.
  DATA_TABS: [
    'Monthly Dashboard',
    'Budget Calculator',
    'Payroll',
    'Net_Worth',
    'Balance History',
    'N_Transactions'
  ],

  // Tabs that are large row-based logs: send headers + recent rows only.
  LOG_TABS: { 'Balance History': true, 'N_Transactions': true },
  LOG_RECENT_DAYS: 40,     // for log tabs, include rows from the last N days
  LOG_MAX_ROWS: 120,       // hard cap on rows sent per log tab
  SUMMARY_MAX_CELLS: 1200, // cap on cells sent for summary/dashboard tabs

  STALENESS_DAYS: 14,      // Balance History older than this => flag
  SCAN_COOLDOWN_DAYS: 7,   // don't re-fire the same interrupt within N days

  FOCUS_OPTIONS: ['Auto', 'Down payment', 'Retirement', 'Debt paydown']
};

function props_() { return PropertiesService.getScriptProperties(); }

function recipient_() {
  return props_().getProperty('RECIPIENT_EMAIL') ||
         Session.getEffectiveUser().getEmail();
}

// ---------------------------------------------------------------------------
// One-time setup: Briefing_Config + hidden Briefing_State
// ---------------------------------------------------------------------------

function setupBriefingConfig() {
  var ss = SpreadsheetApp.getActive();

  // --- Briefing_Config (visible; the only optional steering surface) ---
  var cfg = ss.getSheetByName(CONFIG.CONFIG_TAB);
  if (!cfg) {
    cfg = ss.insertSheet(CONFIG.CONFIG_TAB);
    cfg.getRange('A1').setValue('Briefing Config — edit anything here; the briefing reads it every run. Safe to ignore: defaults work with zero input.');
    cfg.getRange('A1').setFontWeight('bold');

    cfg.getRange('A3').setValue('Current Focus');
    cfg.getRange('B3').setValue('Auto');
    var rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(CONFIG.FOCUS_OPTIONS, true)
      .setAllowInvalid(false)
      .build();
    cfg.getRange('B3').setDataValidation(rule);

    cfg.getRange('A6:D6').setValues([['Target', 'Value', 'Deadline', 'Active (Y/N)']])
      .setFontWeight('bold');
    cfg.getRange('A7:D9').setValues([
      ['Down payment',          200000,      '', 'Y'],
      ['Contribution true-up',  '1689/mo',   '', 'Y'],
      ['Discretionary ceiling', '',          '', 'N']
    ]);
    cfg.autoResizeColumns(1, 4);
  }

  // --- Briefing_State (hidden; the system's own record) ---
  var st = ss.getSheetByName(CONFIG.STATE_TAB);
  if (!st) {
    st = ss.insertSheet(CONFIG.STATE_TAB);
    st.getRange('A1:B1').setValues([['Key', 'Value']]).setFontWeight('bold');
    st.getRange('A2:A6').setValues([
      ['last_monthly_run'], ['last_scan_run'], ['prior_snapshot'],
      ['last_focus'], ['recent_interrupts']
    ]);

    // Open-loop queue: the decision spine the system carries itself.
    // Edit Status to "done" to close an item; set "Snooze Until" to a date
    // to silence it until then (no monthly re-nag).
    st.getRange('A9:E9').setValues([[
      'Open Loop', 'Blocking / Status detail', 'Opened', 'Snooze Until', 'Status'
    ]]).setFontWeight('bold');
    var today = new Date();
    var seed = [
      ['Down-payment source decision', 'Blocked — funding source not chosen', today, '', 'open'],
      ['CPA capital-gains consult', 'Not booked', today, '', 'open'],
      ['Yifei alignment conversation', 'Not had', today, '', 'open'],
      ['Yifei credit-score pull', 'Not pulled', today, '', 'open'],
      ['Portfolio cleanup — sell GME / GMEWS / PFE / SIRI / GLDM (per account)', 'Sales not placed (you execute; system only recommends)', today, '', 'open'],
      ['Computershare → Fidelity ACATS transfer', 'Not initiated', today, '', 'open'],
      ['Contribution true-up ($1,689/mo)', 'Gap still open', today, '', 'open']
    ];
    st.getRange(10, 1, seed.length, 5).setValues(seed);
    st.autoResizeColumns(1, 5);
    st.hideSheet();
  }

  Logger.log('Setup complete. Edit the seeded open loops in the hidden "%s" tab (View > Hidden sheets) if you want, then run dryRunMonthly().', CONFIG.STATE_TAB);
}

// ---------------------------------------------------------------------------
// Schema inspection (build-sequence step 2, self-serve)
// ---------------------------------------------------------------------------

function inspectSchema() {
  var ss = SpreadsheetApp.getActive();
  var lines = ['Spreadsheet: ' + ss.getName() + ' (' + ss.getId() + ')', ''];
  ss.getSheets().forEach(function (sh) {
    var lr = sh.getLastRow(), lc = sh.getLastColumn();
    lines.push('== ' + sh.getName() + ' — ' + lr + ' rows x ' + lc + ' cols' + (sh.isSheetHidden() ? ' (hidden)' : ''));
    if (lr > 0 && lc > 0) {
      var head = sh.getRange(1, 1, Math.min(3, lr), lc).getDisplayValues();
      head.forEach(function (r, i) { lines.push('  row' + (i + 1) + ': ' + r.join(' | ')); });
    }
    lines.push('');
  });
  var body = lines.join('\n');
  Logger.log(body);
  MailApp.sendEmail(recipient_(), '[Briefing setup] Sheet schema dump', body);
}

// ---------------------------------------------------------------------------
// State helpers (key/value block + open-loop table on Briefing_State)
// ---------------------------------------------------------------------------

function stateSheet_() {
  var st = SpreadsheetApp.getActive().getSheetByName(CONFIG.STATE_TAB);
  if (!st) throw new Error('Briefing_State missing — run setupBriefingConfig() first.');
  return st;
}

function getState_(key) {
  var vals = stateSheet_().getRange('A2:B7').getValues();
  for (var i = 0; i < vals.length; i++) {
    if (vals[i][0] === key) return vals[i][1];
  }
  return '';
}

function setState_(key, value) {
  var st = stateSheet_();
  var vals = st.getRange('A2:A7').getValues();
  for (var i = 0; i < vals.length; i++) {
    if (vals[i][0] === key) { st.getRange(i + 2, 2).setValue(value); return; }
  }
}

/** Open loops, excluding done items and items snoozed into the future. */
function getOpenLoops_() {
  var st = stateSheet_();
  var last = st.getLastRow();
  if (last < 10) return [];
  var rows = st.getRange(10, 1, last - 9, 5).getValues();
  var now = new Date();
  return rows.filter(function (r) {
    if (!r[0]) return false;
    if (String(r[4]).toLowerCase().trim() === 'done') return false;
    if (r[3] instanceof Date && r[3] > now) return false; // snoozed
    return true;
  }).map(function (r) {
    var openedDays = (r[2] instanceof Date)
      ? Math.floor((now - r[2]) / 86400000) : null;
    return {
      item: String(r[0]),
      blocking: String(r[1]),
      openDays: openedDays
    };
  });
}

// ---------------------------------------------------------------------------
// Config reading + auto-deactivate
// ---------------------------------------------------------------------------

function readConfig_() {
  var cfg = SpreadsheetApp.getActive().getSheetByName(CONFIG.CONFIG_TAB);
  if (!cfg) throw new Error('Briefing_Config missing — run setupBriefingConfig() first.');

  var focus = String(cfg.getRange('B3').getValue() || 'Auto');

  // Track when focus last changed so the briefing can echo "set [date]".
  var lastFocusRaw = String(getState_('last_focus') || '');
  var lastFocus = {};
  try { lastFocus = JSON.parse(lastFocusRaw) || {}; } catch (e) {}
  if (lastFocus.value !== focus) {
    lastFocus = { value: focus, setDate: new Date().toISOString().slice(0, 10) };
    setState_('last_focus', JSON.stringify(lastFocus));
  }

  var last = cfg.getLastRow();
  var targets = [];
  if (last >= 7) {
    var rows = cfg.getRange(7, 1, last - 6, 4).getValues();
    rows.forEach(function (r, i) {
      if (!r[0]) return;
      targets.push({
        row: 7 + i,
        name: String(r[0]),
        value: r[1],
        deadline: r[2] instanceof Date ? r[2] : null,
        active: String(r[3]).toUpperCase().trim() === 'Y'
      });
    });
  }
  return { focus: focus, focusSetDate: lastFocus.setDate, targets: targets };
}

/**
 * Deterministic auto-deactivate: a target whose Deadline has passed gets
 * Active=N. Returns notes to surface in the briefing. (Value-met detection is
 * delegated to the model via a [[TARGET_MET: name]] marker — see below —
 * because "met" depends on which balance measures it.)
 */
function autoDeactivateExpired_(config, dryRun) {
  var cfg = SpreadsheetApp.getActive().getSheetByName(CONFIG.CONFIG_TAB);
  var notes = [];
  var now = new Date();
  config.targets.forEach(function (t) {
    if (t.active && t.deadline && t.deadline < now) {
      if (!dryRun) cfg.getRange(t.row, 4).setValue('N');
      t.active = false;
      notes.push('Target "' + t.name + '" deadline passed — set Active=N. Focus reverts to Auto unless reset.');
    }
  });
  return notes;
}

function deactivateTargetByName_(name) {
  var cfg = SpreadsheetApp.getActive().getSheetByName(CONFIG.CONFIG_TAB);
  var last = cfg.getLastRow();
  if (last < 7) return;
  var rows = cfg.getRange(7, 1, last - 6, 1).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === name.trim().toLowerCase()) {
      cfg.getRange(7 + i, 4).setValue('N');
      return;
    }
  }
}

// ---------------------------------------------------------------------------
// Data collection — header-driven, no assumed column positions
// ---------------------------------------------------------------------------

/** Compact extract of one tab. Summary tabs: bounded 2-D dump. Log tabs:
 *  headers + recent rows (found via whichever column header contains "date"). */
function extractTab_(sh) {
  var name = sh.getName();
  var lr = sh.getLastRow(), lc = sh.getLastColumn();
  if (lr === 0 || lc === 0) return { tab: name, note: 'empty' };

  if (CONFIG.LOG_TABS[name]) {
    var headers = sh.getRange(1, 1, 1, lc).getDisplayValues()[0];
    var dateCol = -1;
    for (var c = 0; c < headers.length; c++) {
      if (/date/i.test(headers[c])) { dateCol = c; break; }
    }
    var take = Math.min(CONFIG.LOG_MAX_ROWS, lr - 1);
    var startRow = Math.max(2, lr - take + 1);
    var vals = sh.getRange(startRow, 1, lr - startRow + 1, lc).getValues();
    var disp = sh.getRange(startRow, 1, lr - startRow + 1, lc).getDisplayValues();
    var cutoff = new Date(Date.now() - CONFIG.LOG_RECENT_DAYS * 86400000);
    var rows = [];
    var maxDate = null;
    for (var i = 0; i < vals.length; i++) {
      var d = dateCol >= 0 && vals[i][dateCol] instanceof Date ? vals[i][dateCol] : null;
      if (d && (!maxDate || d > maxDate)) maxDate = d;
      if (!d || d >= cutoff) rows.push(disp[i].join(' | '));
    }
    // Scan the whole date column (not just the tail window) for the true max.
    if (dateCol >= 0 && lr > 2) {
      sh.getRange(2, dateCol + 1, lr - 1, 1).getValues().forEach(function (r) {
        if (r[0] instanceof Date && (!maxDate || r[0] > maxDate)) maxDate = r[0];
      });
    }
    return {
      tab: name,
      headers: headers.join(' | '),
      rows: rows.slice(-CONFIG.LOG_MAX_ROWS),
      latestDate: maxDate ? maxDate.toISOString().slice(0, 10) : null
    };
  }

  // Summary/dashboard tab: bounded full dump of the used range.
  var rowsCap = Math.max(1, Math.floor(CONFIG.SUMMARY_MAX_CELLS / lc));
  var takeRows = Math.min(lr, rowsCap);
  var grid = sh.getRange(1, 1, takeRows, lc).getDisplayValues();
  var out = grid.map(function (r) { return r.join(' | '); })
                .filter(function (line) { return line.replace(/\s*\|\s*/g, '').trim() !== ''; });
  return { tab: name, rows: out, truncated: takeRows < lr };
}

function collectFinancialData_() {
  var ss = SpreadsheetApp.getActive();
  var extracts = [];
  var missing = [];
  CONFIG.DATA_TABS.forEach(function (tabName) {
    var sh = ss.getSheetByName(tabName);
    if (!sh) { missing.push(tabName); return; }
    extracts.push(extractTab_(sh));
  });

  // Staleness guard: latest date in Balance History.
  var staleness = null;
  extracts.forEach(function (e) {
    if (e.tab === 'Balance History' && e.latestDate) {
      var days = Math.floor((Date.now() - new Date(e.latestDate).getTime()) / 86400000);
      staleness = { lastSync: e.latestDate, daysOld: days, stale: days > CONFIG.STALENESS_DAYS };
    }
  });

  return { extracts: extracts, missing: missing, staleness: staleness };
}

function serializeData_(data) {
  return data.extracts.map(function (e) {
    var s = '### TAB: ' + e.tab + '\n';
    if (e.note) return s + '(' + e.note + ')\n';
    if (e.headers) s += 'HEADERS: ' + e.headers + '\n';
    s += (e.rows || []).join('\n') + '\n';
    if (e.truncated) s += '(truncated)\n';
    return s;
  }).join('\n');
}

// ---------------------------------------------------------------------------
// Anthropic Messages API (key from Script Properties only)
// ---------------------------------------------------------------------------

function callAnthropic_(model, systemPrompt, userContent, maxTokens, adaptiveThinking) {
  var key = props_().getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('Set ANTHROPIC_API_KEY in Script Properties (Project Settings > Script Properties).');

  var payload = {
    model: model,
    max_tokens: maxTokens,
    system: systemPrompt,
    messages: [{ role: 'user', content: userContent }]
  };
  if (adaptiveThinking) payload.thinking = { type: 'adaptive' };

  var options = {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  var attempts = 0, resp, code;
  while (attempts < 3) {
    attempts++;
    resp = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', options);
    code = resp.getResponseCode();
    if (code === 429 || code >= 500) { Utilities.sleep(2000 * attempts); continue; }
    break;
  }
  if (code !== 200) {
    throw new Error('Anthropic API error ' + code + ': ' + resp.getContentText().slice(0, 500));
  }
  var body = JSON.parse(resp.getContentText());
  if (body.stop_reason === 'refusal') throw new Error('Model refused the request.');
  var text = (body.content || [])
    .filter(function (b) { return b.type === 'text'; })
    .map(function (b) { return b.text; })
    .join('\n');
  if (!text) throw new Error('Empty model response (stop_reason: ' + body.stop_reason + ').');
  return text;
}

// ---------------------------------------------------------------------------
// Monthly briefing
// ---------------------------------------------------------------------------

var MONTHLY_SYSTEM_PROMPT =
  'You are a personal financial operator writing a monthly briefing email. ' +
  'Governing principle: you come to the reader; they never go to you. Say less when unsure. ' +
  'A "nothing needs you this month" verdict is a success state — never pad with filler. ' +
  'You RECOMMEND actions (trades, transfers, ACATS, rebalancing) but NEVER execute anything; the reader executes everything themselves.\n\n' +
  'Write PLAIN TEXT (no markdown syntax like ** or ##; simple dashes and blank lines only). Bottom-line-first: ' +
  'the first 1-2 lines must state the single most important thing this month (or "Nothing needs you this month.").\n\n' +
  'Then exactly three modules, in this order:\n' +
  '1) WHAT NEEDS YOU — the open decision queue provided. For each item: what it is, what is blocking it, how long it has been open. ' +
  'Only include items provided in the queue; do not invent items. If nothing is actionable, say so plainly in one line.\n' +
  '2) WHAT CHANGED — diff current data against the PRIOR SNAPSHOT provided. Report deltas only; never restate everything. Cover, when the data shows them: ' +
  'budget actuals vs plan (flag any category meaningfully over), the contribution gap, account events (ESPP purchase, RSU vest, positions worth tax-loss review), ' +
  'and deadlines entering a 30-day window (e.g. VA 529 deduction timing, estimated-tax dates, ESPP window). If the prior snapshot is empty, this is the baseline month: give a 3-5 line orientation instead of a diff.\n' +
  '3) WHERE YOU STAND — one load-bearing metric driven by Current Focus. Focus=Auto (or blank): net-worth trajectory + savings rate. ' +
  'Focus=specific goal: progress against that goal\'s active target (e.g. "$X of the $200,000 down-payment target"). ' +
  'Always echo the steering config, e.g. "Focus: down payment, target $200k, set 2026-06-15", so stale steering is visible.\n\n' +
  'Rules: use only numbers present in the data; never fabricate figures. If the staleness flag is set, open Module 2 with ' +
  '"Data last synced N days ago — figures may be incomplete" and treat numbers cautiously. Keep the whole email under ~450 words unless something genuinely demands more. ' +
  'No market/rate commentary (at most one optional footer line). No scenario modeling — at most flag WHEN a scenario is worth re-running in a chat session.\n\n' +
  'Machine marker: if the data clearly shows an active target\'s Value has been met, append a final line exactly of the form [[TARGET_MET: <target name>]] (this is parsed by the script; it will note "target reached — focus reverting to Auto unless reset").';

function buildMonthlyUserContent_(data, config, loops, deactivateNotes) {
  var parts = [];
  parts.push('DATE: ' + new Date().toDateString());
  parts.push('CURRENT FOCUS: ' + config.focus + ' (set ' + (config.focusSetDate || 'unknown') + ')');
  parts.push('TARGETS (from Briefing_Config): ' + JSON.stringify(config.targets.map(function (t) {
    return { name: t.name, value: t.value, deadline: t.deadline ? t.deadline.toISOString().slice(0, 10) : null, active: t.active };
  })));
  if (deactivateNotes.length) parts.push('CONFIG AUTO-CHANGES THIS RUN: ' + deactivateNotes.join(' / '));
  parts.push('OPEN DECISION QUEUE (snoozed/done items already excluded): ' + JSON.stringify(loops));
  if (data.staleness) {
    parts.push('DATA STALENESS: last Balance History sync ' + data.staleness.lastSync +
      ' (' + data.staleness.daysOld + ' days ago). STALE FLAG: ' + data.staleness.stale);
  }
  if (data.missing.length) parts.push('MISSING TABS (skipped): ' + data.missing.join(', '));

  var prior = String(getState_('prior_snapshot') || '');
  parts.push('--- PRIOR-CYCLE SNAPSHOT (for diffing; empty means baseline month) ---');
  parts.push(prior || '(none — first run)');
  parts.push('--- CURRENT DATA ---');
  parts.push(serializeData_(data));
  return parts.join('\n\n');
}

function runMonthlyBriefing_(dryRun) {
  var config = readConfig_();
  var deactivateNotes = autoDeactivateExpired_(config, dryRun);
  var loops = getOpenLoops_();
  var data = collectFinancialData_();

  var content = buildMonthlyUserContent_(data, config, loops, deactivateNotes);
  var briefing = callAnthropic_(
    CONFIG.MONTHLY_MODEL, MONTHLY_SYSTEM_PROMPT, content,
    CONFIG.MONTHLY_MAX_TOKENS, true
  );

  // Parse target-met markers -> auto-deactivate (live runs only).
  var markerRe = /\[\[TARGET_MET:\s*([^\]]+)\]\]/g, m;
  while ((m = markerRe.exec(briefing)) !== null) {
    if (!dryRun) deactivateTargetByName_(m[1]);
  }
  var emailBody = briefing.replace(markerRe, '').trim();

  var monthLabel = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMMM yyyy');
  var subject = (dryRun ? '[DRY RUN] ' : '') + 'Financial briefing — ' + monthLabel;
  MailApp.sendEmail(recipient_(), subject, emailBody);

  if (!dryRun) {
    // Store this cycle's data extract as the prior snapshot for next month's diff.
    var snapshot = serializeData_(data);
    if (snapshot.length > 45000) snapshot = snapshot.slice(0, 45000) + '\n(truncated snapshot)';
    setState_('prior_snapshot', snapshot);
    setState_('last_monthly_run', new Date().toISOString());
  }
  Logger.log('Monthly briefing sent%s to %s.', dryRun ? ' (dry run)' : '', recipient_());
}

function dryRunMonthly() { runMonthlyBriefing_(true); }
function monthlyBriefingTrigger() {
  try {
    runMonthlyBriefing_(false);
  } catch (e) {
    // Monthly is the heartbeat — a silent failure would look like "all quiet".
    MailApp.sendEmail(recipient_(), 'Financial briefing FAILED — ' +
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMMM yyyy'),
      'The monthly briefing run failed:\n\n' + e.message +
      '\n\nOpen the Apps Script editor > Executions for details.');
  }
}

// ---------------------------------------------------------------------------
// Interrupt scan (cheap model, silent unless a tripwire fires)
// ---------------------------------------------------------------------------

var SCAN_SYSTEM_PROMPT =
  'You are a silent financial tripwire scanner. You receive recent financial data plus a prior snapshot. ' +
  'Decide whether ANYTHING justifies interrupting the owner before the next monthly briefing. The bar is HIGH: ' +
  'fire only for (a) a spending category dramatically over budget mid-month, (b) a large unexplained balance drop, ' +
  '(c) a hard deadline entering a 7-day window (estimated taxes, ESPP election window), or (d) data sync stopped for 14+ days. ' +
  'Routine drift, small deltas, and anything that can wait for the monthly briefing must NOT fire. When unsure, do not fire.\n\n' +
  'Respond with ONLY a JSON object, no other text: ' +
  '{"fire": false} or {"fire": true, "reason_key": "<short-stable-slug>", "subject": "<short subject>", "body": "<plain-text email, bottom-line-first, under 120 words, recommend-only (never execute)>"}';

function runInterruptScan_(dryRun) {
  var data = collectFinancialData_();
  var config = readConfig_();

  var recentRaw = String(getState_('recent_interrupts') || '');
  var recent = {};
  try { recent = JSON.parse(recentRaw) || {}; } catch (e) {}

  var content = [
    'DATE: ' + new Date().toDateString(),
    'CURRENT FOCUS: ' + config.focus,
    data.staleness ? ('DATA STALENESS: last sync ' + data.staleness.lastSync + ' (' + data.staleness.daysOld + ' days ago), stale=' + data.staleness.stale) : 'DATA STALENESS: unknown',
    'RECENTLY FIRED INTERRUPTS (do not re-fire these reason_keys): ' + JSON.stringify(Object.keys(recent)),
    '--- PRIOR SNAPSHOT ---',
    String(getState_('prior_snapshot') || '(none)').slice(0, 20000),
    '--- CURRENT DATA ---',
    serializeData_(data)
  ].join('\n\n');

  var raw = callAnthropic_(CONFIG.SCAN_MODEL, SCAN_SYSTEM_PROMPT, content, CONFIG.SCAN_MAX_TOKENS, false);

  var verdict = null;
  try {
    var jsonMatch = raw.match(/\{[\s\S]*\}/);
    verdict = jsonMatch ? JSON.parse(jsonMatch[0]) : null;
  } catch (e) { /* unparseable => treat as no-fire */ }

  if (!verdict || verdict.fire !== true || !verdict.body) {
    Logger.log('Scan: quiet (no tripwire).');
    if (!dryRun) setState_('last_scan_run', new Date().toISOString());
    if (dryRun) MailApp.sendEmail(recipient_(), '[DRY RUN] Interrupt scan — quiet',
      'The scan ran and found nothing worth interrupting you for. (In live mode, no email would be sent.)\n\nRaw model verdict:\n' + raw.slice(0, 2000));
    return;
  }

  // Cooldown: same reason within SCAN_COOLDOWN_DAYS stays silent.
  var key = String(verdict.reason_key || 'unknown');
  var lastFired = recent[key] ? new Date(recent[key]) : null;
  if (lastFired && (Date.now() - lastFired.getTime()) < CONFIG.SCAN_COOLDOWN_DAYS * 86400000) {
    Logger.log('Scan: tripwire "%s" suppressed by cooldown.', key);
    if (!dryRun) setState_('last_scan_run', new Date().toISOString());
    return;
  }

  var subject = (dryRun ? '[DRY RUN] ' : '') + '⚠ ' + (verdict.subject || 'Financial interrupt');
  MailApp.sendEmail(recipient_(), subject, String(verdict.body));

  if (!dryRun) {
    recent[key] = new Date().toISOString();
    // Keep only entries from the last 30 days.
    Object.keys(recent).forEach(function (k) {
      if (Date.now() - new Date(recent[k]).getTime() > 30 * 86400000) delete recent[k];
    });
    setState_('recent_interrupts', JSON.stringify(recent));
    setState_('last_scan_run', new Date().toISOString());
  }
}

function dryRunScan() { runInterruptScan_(true); }
function interruptScanTrigger() {
  // Skip on the 1st — the monthly heartbeat covers it.
  if (new Date().getDate() === 1) return;
  try { runInterruptScan_(false); } catch (e) {
    Logger.log('Interrupt scan failed silently: ' + e.message); // scan failures never email
  }
}

// ---------------------------------------------------------------------------
// Triggers — install ONLY after approving dry-run output
// ---------------------------------------------------------------------------

var TRIGGER_HANDLERS = ['monthlyBriefingTrigger', 'interruptScanTrigger'];

function installTriggers() {
  removeTriggers();
  // Monthly heartbeat: 1st of the month, ~7am (script timezone).
  ScriptApp.newTrigger('monthlyBriefingTrigger')
    .timeBased().onMonthDay(1).atHour(7).create();
  // Lightweight tripwire scan: daily ~8am; silent unless something fires.
  ScriptApp.newTrigger('interruptScanTrigger')
    .timeBased().everyDays(1).atHour(8).create();
  Logger.log('Triggers installed: monthly (1st, ~7am) + daily scan (~8am, silent by default).');
}

function removeTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (TRIGGER_HANDLERS.indexOf(t.getHandlerFunction()) !== -1) {
      ScriptApp.deleteTrigger(t);
    }
  });
}
