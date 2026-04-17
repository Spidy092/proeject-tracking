// ============================================================
//  DAILY AGENDA → PROJECT TRACKING | Selective Sync
//  User picks which projects to sync — one, many, or all.
//  Same role-based phase logic. Nothing writes until confirmed.
// ============================================================

var AGENDA_URL      = 'https://docs.google.com/spreadsheets/d/16jVLthDuasJ3yskHokF03OStZXto8XDxv9DVx4iScY8/edit?gid=2010396448#gid=2010396448';
var AGENDA_TAB_NAME = null;
var TRIGGER_HOUR    = 19;

var EMPLOYEE_ROLES = {
  'NIHAAL'      : 'Design',
  'HOMSHREE.R'  : 'Design',
  'SUBASREE.K'  : 'Design',
  'HARIKA.P'    : 'Design',
  'PRAJWAL.JC'  : 'Development',
  'SANJANA. HP' : 'Development',
  'CHARAN.A'    : 'Development',
  'BINDHU. M'   : 'Development',
  'GOWTHAM.S'   : 'SEO',
  'GURURAJ.HR'  : 'SEO',
};

var PHASE_KEYWORDS = {
  'Design'      : ['design'],
  'Development' : ['development', 'dev phase', 'develop'],
  'SEO'         : ['seo', 'digital marketing', 'marketing'],
  'Testing'     : ['testing', 'test phase', 'qa'],
  'Content'     : ['content'],
};

var EMPLOYEE_NAME_MAP = {
  'HOMSHREE.R'  : ['Homshree', 'HOMSHREE', 'Hom'],
  'PRAJWAL.JC'  : ['Prajwal', 'PRAJWAL', 'prajwal'],
  'GOWTHAM.S'   : ['Gowtham', 'GOWTHAM'],
  'GURURAJ.HR'  : ['Gururaj', 'GURURAJ'],
  'CHETHAN.HR'  : ['Chethan', 'CHETHAN', 'chethan'],
  'SANJANA. HP' : ['Sanjana', 'SANJANA', 'Sanjana '],
  'HARIKA.P'    : ['Harika', 'HARIKA', 'harika'],
  'SUBASREE.K'  : ['Subasree', 'SUBASREE', 'Subhashree', 'Subasree.K'],
  'CHARAN.A'    : ['Charan', 'CHARAN'],
  'BINDHU. M'   : ['Bindhu', 'BINDHU'],
  'NIHAAL'      : ['Nihaal', 'NIHAAL', 'Nihal', 'Nihal '],
};

var PROJECT_ALIASES = {
  'nalanda pu'     : 'Nalanda',
  'nalanda'        : 'Nalanda',
  'chrysils'       : 'Nalanda',
  'spm mcom'       : ' SPM 09122024',
  'spmclg'         : ' SPM 09122024',
  'spm college'    : ' SPM 09122024',
  'spm base pu'    : 'SPM Base PU 20032025',
  'sipuc'          : 'SPM Base PU 20032025',
  'spuc main'      : 'SEPUC',
  'spuc mysore'    : 'SEPUC',
  'spuc kengri'    : 'SEPUC',
  'sedc'           : 'Edify 31012025',
  'sdc mysore mba' : 'Edify 31012025',
  'skdc'           : 'KLAADO',
  'swaragh'        : 'Vainathey',
  'vet pu'         : 'Nalanda',
  'consilient'     : 'JJEDC ON 18072025 ',
  'sungates'       : 'Sungates- 07042025',
  'pms'            : null,
  'updates'        : null,
  'admin  panel'   : null,
  'w cubes'        : null,
  'stannes'        : null,
};

var COL_ASSIGNED   = 2;
var COL_TOTALDAYS  = 3;
var COL_TOTALHRS   = 4;
var COL_SLNO       = 1;
var DATE_START_COL = 5;

// ── SKIP THESE SHEETS — never treat as project sheets ────────
var SYSTEM_SHEETS = ['Sync Log', '🧪 DRY RUN RESULTS', '🧪 TEST REPORT', 'Sheet36'];


// ── MENU ─────────────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🔄 Sync')
    .addItem('Select projects to sync…',      'showProjectSelector')
    .addItem('Sync ALL projects (full run)',   'syncAllProjects')
    .addSeparator()
    .addItem('🆕 Create New Project Sheet',      'showCreateProjectDialog')
    .addSeparator()
    .addItem('Setup daily auto-trigger',      'setupTrigger')
    .addItem('View Sync Log',                 'viewLog')
    .addToUi();
}


// ── CREATE NEW PROJECT DIALOG ─────────────────────────────────
// Accessible directly from the 🔄 Sync menu — always visible.
function showCreateProjectDialog() {
  var agendaInfo  = getAgendaProjectsAll();
  var newProjects = agendaInfo.newProjects;

  var height = newProjects.length === 0 ? 180 : Math.min(140 + newProjects.length * 68, 480);
  var html = buildCreateProjectHtml(newProjects);
  var dialog = HtmlService
    .createHtmlOutput(html)
    .setWidth(460)
    .setHeight(height)
    .setTitle('🆕 Create New Project Sheet');

  SpreadsheetApp.getUi().showModalDialog(dialog, '🆕 Create New Project Sheet');
}

function buildCreateProjectHtml(newProjects) {
  var body = '';

  if (!newProjects || newProjects.length === 0) {
    body = '<p style="margin:0;font-size:13px;color:#555">' +
           '✅ All projects in today\'s Daily Agenda already have tracking sheets.<br><br>' +
           'Nothing to create right now.</p>';
  } else {
    body = '<p style="margin:0 0 10px;font-size:12px;color:#555">' +
           'These projects appear in today\'s Agenda but have <strong>no tracking sheet yet</strong>. ' +
           'Click ➕ Create &amp; Populate to create one now:</p>';
    for (var i = 0; i < newProjects.length; i++) {
      var np = newProjects[i];
      body += '<div id="row-' + escHtml(np) + '" style="' +
              'display:flex;align-items:center;justify-content:space-between;gap:10px;' +
              'padding:10px 14px;border-radius:8px;margin-bottom:8px;' +
              'background:#fffbea;border:1.5px solid #f0c060">' +
              '<span style="font-size:14px;font-weight:600;flex:1">' + escHtml(np) + '</span>' +
              "<button onclick='go(" + JSON.stringify(np) + ")' id='btn-" + escHtml(np) + "' " +
              'style="background:#1a73e8;color:#fff;border:none;border-radius:6px;' +
              'padding:8px 18px;font-size:13px;font-weight:700;cursor:pointer;white-space:nowrap">' +
              '➕ Create &amp; Populate</button>' +
              '</div>';
    }
  }

  return '<!DOCTYPE html><html><head><style>' +
    'body{font-family:sans-serif;margin:0;padding:14px;color:#222}' +
    '#status{margin-top:10px;font-size:12px;min-height:18px;font-weight:500}' +
    '</style></head><body>' +
    body +
    '<div id="status"></div>' +
    '<script>' +
    'function go(name){' +
    '  var btn=document.getElementById("btn-"+name);' +
    '  if(btn){btn.disabled=true;btn.textContent="Creating...";}' +
    '  var st=document.getElementById("status");' +
    '  st.style.color="#1a73e8";' +
    '  st.textContent="Creating sheet for \\""+name+"\\"...";' +
    '  google.script.run' +
    '    .withSuccessHandler(function(r){' +
    '      var row=document.getElementById("row-"+name);' +
    '      if(row){row.style.background=r.ok?"#e6f4ea":"#fce8e6";' +
    '              row.style.borderColor=r.ok?"#81c995":"#f28b82";' +
    '              row.querySelector("button").textContent=r.ok?"✅ Created":"❌ Failed";}' +
    '      st.style.color=r.ok?"#137333":"#c5221f";' +
    '      st.textContent=r.message;' +
    '    })' +
    '    .withFailureHandler(function(e){' +
    '      var btn2=document.getElementById("btn-"+name);' +
    '      if(btn2){btn2.disabled=false;btn2.textContent="➕ Create & Populate";}' +
    '      st.style.color="#c5221f";' +
    '      st.textContent="Error: "+e.message;' +
    '    })' +
    '    .createAndPopulateProject(name);' +
    '}' +
    '<\/script></body></html>';
}


// ── GET ALL PROJECTS MENTIONED IN AGENDA (including unmatched) ─
// Returns { matched: [sheetNames], newProjects: [rawNames] }
function getAgendaProjectsAll() {
  try {
    var sheetId  = extractSheetId(AGENDA_URL);
    var agendaSS = SpreadsheetApp.openById(sheetId);
    var shts     = agendaSS.getSheets();
    if (!shts || shts.length === 0) return { matched: [], newProjects: [] };

    var ss       = SpreadsheetApp.getActiveSpreadsheet();
    var allNames = getProjectSheetNames(ss);
    var matched  = {}, newProjects = {};

    // Scan ALL sheets in the Daily Agenda to find historical new projects (like Caelum)
    for (var i = 0; i < shts.length; i++) {
      var entries = parseAgendaData(shts[i].getDataRange().getValues());
      for (var emp in entries) {
        for (var proj in entries[emp]) {
          var m = findMatchingSheetName(proj, allNames);
          if (m) { matched[m] = true; }
          else {
            // Only add if not explicitly null-mapped in PROJECT_ALIASES
            var lower = proj.toLowerCase().trim();
            var alias = PROJECT_ALIASES.hasOwnProperty(lower) ? PROJECT_ALIASES[lower] : proj.trim();
            if (alias !== null) newProjects[proj.trim()] = true;
          }
        }
      }
    }
    return { matched: Object.keys(matched), newProjects: Object.keys(newProjects) };
  } catch(e) {
    return { matched: [], newProjects: [] };
  }
}


// ── PROJECT SELECTOR DIALOG ───────────────────────────────────
function showProjectSelector() {
  var ss         = SpreadsheetApp.getActiveSpreadsheet();
  var ui         = SpreadsheetApp.getUi();
  var sheetNames = getProjectSheetNames(ss);

  // Parse agenda — existing matched sheets + brand-new projects not yet in tracking
  var agendaInfo    = getAgendaProjectsAll();
  var agendaToday   = agendaInfo.matched;    // existing sheets seen today
  var newProjects   = agendaInfo.newProjects; // agenda names with no matching sheet

  // Build checkbox HTML dialog (existing sheets + new-project entries)
  var html = buildSelectorHtml(sheetNames, agendaToday, newProjects);
  var dialog = HtmlService
    .createHtmlOutput(html)
    .setWidth(480)
    .setHeight(580)
    .setTitle('Select projects to sync');

  ui.showModalDialog(dialog, 'Select projects to sync');
}


// ── CALLED FROM DIALOG when user clicks Sync ─────────────────
// isBulk = true  → Sync ALL (never creates new sheets)
// isBulk = false → User-selected (will prompt before creating)
function runSyncForSelected(selectedNames, dryRun, isBulk) {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var log = [];
  var results = [];

  try {
    var sheetId     = extractSheetId(AGENDA_URL);
    var agendaSS    = SpreadsheetApp.openById(sheetId);
    var agendaSheet = getAgendaSheet(agendaSS);
    if (!agendaSheet) throw new Error('Could not find today\'s agenda tab.');

    var today   = getTodayDateString();
    var entries = parseAgendaData(agendaSheet.getDataRange().getValues());

    log.push((dryRun ? '🔍 DRY RUN' : '✅ LIVE SYNC') + ' | Date: ' + today + ' | Tab: ' + agendaSheet.getName());
    log.push('Projects selected: ' + selectedNames.join(', '));

    var syncCount = 0, skipCount = 0;
    // Track sheets already initialized this run (avoid re-prompting)
    var initializedThisRun = {};
    // Project sheets present in this spreadsheet
    var existingSheetNames  = getProjectSheetNames(ss);

    // ── Step 1: Handle new-project creation (selected-sync only) ──────
    // selectedNames may contain raw agenda project names that have no sheet yet.
    // For each such name, prompt + create (unless dryRun or isBulk).
    if (!isBulk) {
      for (var si = 0; si < selectedNames.length; si++) {
        var sel = selectedNames[si];
        // Already exists? nothing to do here.
        if (ss.getSheetByName(sel)) continue;
        // Does it loosely match an existing sheet?
        var loose = findMatchingSheetName(sel, existingSheetNames);
        if (loose) continue; // will be matched in the write loop below

        // --- New project ---
        if (dryRun) {
          results.push({
            emp: '—', role: '—', project: sel, phase: '—',
            time: '—', tasks: '—',
            action: '🆕 WOULD CREATE new project sheet: ' + capitalize(sel),
            status: 'preview'
          });
          syncCount++;
          continue;
        }

        // Prompt the user
        var ui  = SpreadsheetApp.getUi();
        var btn = ui.alert(
          '🆕 New project detected',
          'Project "' + sel + '" has no tracking sheet yet.\n\nCreate and initialize it now?',
          ui.ButtonSet.YES_NO
        );

        if (btn !== ui.Button.YES) {
          log.push('⏭ Skipped new project (user declined): ' + sel);
          skipCount++;
          continue;
        }

        // Create + initialize sheet
        var newSheet = initializeProjectSheet(ss, sel);
        log.push('🆕 Created project sheet: ' + newSheet.getName());

        // Populate with ALL agenda entries for this project
        var projEntries = collectEntriesForProject(entries, sel, existingSheetNames);
        var populated   = populateNewProjectSheet(newSheet, projEntries, today, log);
        syncCount += populated;
        initializedThisRun[sel] = newSheet.getName();

        // Refresh existingSheetNames so the write-loop below can find it
        existingSheetNames = getProjectSheetNames(ss);

        results.push({
          emp: 'ALL', role: 'ALL', project: newSheet.getName(), phase: 'ALL',
          time: '—', tasks: '—',
          action: '✅ Sheet created + populated (' + populated + ' entries)',
          status: 'success'
        });
      }
    }

    // ── Step 2: Normal write loop for existing sheets ──────────────────
    for (var empName in entries) {
      var empRole  = EMPLOYEE_ROLES[empName] || null;
      var projects = entries[empName];

      for (var projName in projects) {
        var d = projects[projName];

        // Match only within the selected list
        var matchName = findMatchingSheetName(projName, selectedNames);
        if (!matchName) continue;

        // Skip if already handled as a new-project initialization this run
        if (initializedThisRun[matchName] || initializedThisRun[projName]) continue;

        var targetSheet = ss.getSheetByName(matchName);
        if (!targetSheet) {
          // On bulk sync, silently skip; on selected sync it was already handled above
          if (!isBulk) log.push('⚠️ Sheet not found after init attempt: ' + matchName);
          skipCount++;
          continue;
        }

        var sheetData = targetSheet.getDataRange().getValues();

        if (dryRun) {
          var phaseRow  = findPhaseSection(sheetData, empRole);
          var personRow = phaseRow !== -1
            ? findPersonRowInSection(sheetData, empName, phaseRow)
            : findPersonRowInSection(sheetData, empName, 0);

          var action;
          if (personRow === -1) {
            action = '🆕 NEW ROW for ' + empName + ' in ' + (empRole || '?') + ' section';
          } else {
            var hdrRow     = findDateHeaderRow(sheetData, personRow);
            var dateExists = hdrRow !== -1 && checkDateExists(sheetData[hdrRow], today);
            action = dateExists
              ? '✏️ UPDATE cell at row ' + (personRow + 1)
              : '➕ ADD new date column at row ' + (personRow + 1);
          }

          results.push({
            emp     : empName,
            role    : empRole || '?',
            project : matchName,
            phase   : phaseRow !== -1 ? 'Found (row ' + (phaseRow + 1) + ')' : 'Not found — will search whole sheet',
            time    : d.timeTaken || '(no time)',
            tasks   : d.tasks.join(' | ') || '(no task)',
            action  : action,
            status  : 'preview'
          });
          syncCount++;

        } else {
          var result = writeEntry(targetSheet, sheetData, empName, empRole, today, d.timeTaken, d.tasks);
          recalcSheet(targetSheet, targetSheet.getDataRange().getValues());

          results.push({
            emp     : empName,
            role    : empRole || '?',
            project : matchName,
            phase   : empRole || '?',
            time    : d.timeTaken || '(no time)',
            tasks   : d.tasks.join(' | ') || '(no task)',
            action  : result.success ? '✅ Written to col ' + result.col : '❌ ' + result.error,
            status  : result.success ? 'success' : 'error'
          });

          if (result.success) {
            log.push('✅ ' + empName + ' [' + empRole + '] → ' + matchName + ' : ' + d.timeTaken);
            syncCount++;
          } else {
            log.push('❌ ' + empName + ' → ' + matchName + ' | ' + result.error);
            skipCount++;
          }
        }
      }
    }

    log.push('--- Done: ' + syncCount + ' entries | ' + skipCount + ' skipped ---');
    saveLog(ss, log);
    writeTestReport(ss, results, dryRun, today, selectedNames);

    return {
      ok      : true,
      dryRun  : dryRun,
      count   : syncCount,
      skipped : skipCount,
      message : (dryRun ? '🔍 Preview complete' : '✅ Sync complete') +
                '\n\nEntries: ' + syncCount + ' | Skipped: ' + skipCount +
                '\n\nCheck "🧪 TEST REPORT" sheet for full details.'
    };

  } catch(e) {
    log.push('💥 ERROR: ' + e.message);
    saveLog(ss, log);
    return { ok: false, message: '❌ Error: ' + e.message };
  }
}


// ── SYNC ALL (full run, no selector) ─────────────────────────
// isBulk = true → NEVER creates new sheets
function syncAllProjects() {
  var ss         = SpreadsheetApp.getActiveSpreadsheet();
  var sheetNames = getProjectSheetNames(ss);
  var result = runSyncForSelected(sheetNames, false, true /*isBulk*/);
  SpreadsheetApp.getUi().alert(result.message);
}


// ── BUILD SELECTOR HTML ───────────────────────────────────────
// allSheets    : existing sheet names
// agendaToday  : existing sheet names that appear in today's agenda
// newProjects  : raw agenda project names with no matching sheet
function buildSelectorHtml(allSheets, agendaToday, newProjects) {
  var rows = '';

  // --- New projects from agenda (no sheet yet) — shown FIRST so Create buttons are immediately visible ---
  if (newProjects && newProjects.length > 0) {
    rows += '<div style="font-size:11px;color:#b45309;font-weight:700;margin-bottom:4px">📋 New projects — click to create sheet</div>';
    for (var j = 0; j < newProjects.length; j++) {
      var np = newProjects[j];
      rows += '<div id="row-' + escHtml(np) + '" style="display:flex;align-items:center;justify-content:space-between;gap:8px;' +
              'padding:8px 10px;border-radius:6px;margin-bottom:4px;background:var(--c-new);border:1px solid #f0c060">' +
              '<span style="font-size:13px;font-weight:500;flex:1">' + escHtml(np) +
              '<span style="background:#e37400;color:#fff;font-size:10px;padding:1px 6px;border-radius:10px;margin-left:6px">🆕 new</span>' +
              '</span>' +
              "<button onclick='createProject(" + JSON.stringify(np) + ")' id='btn-" + escHtml(np) + "' " +
              ' style="background:#1a73e8;color:#fff;border:none;border-radius:5px;padding:5px 14px;font-size:12px;font-weight:600;cursor:pointer;white-space:nowrap">' +
              '➕ Create &amp; Populate</button>' +
              '</div>';
    }
    rows += '<div style="border-bottom:2px solid #e0e0e0;margin:8px 0 6px"></div>';
    rows += '<div style="font-size:11px;color:#888;font-weight:600;margin-bottom:4px">📂 Existing project sheets</div>';
  }

  // --- Existing sheets ---
  for (var i = 0; i < allSheets.length; i++) {
    var name     = allSheets[i];
    var inAgenda = agendaToday.indexOf(name) !== -1;
    var checked  = inAgenda ? 'checked' : '';
    var badge    = inAgenda
      ? '<span style="background:#1D9E75;color:#fff;font-size:10px;padding:1px 6px;border-radius:10px;margin-left:6px">today</span>'
      : '';
    rows += '<label style="display:flex;align-items:center;gap:8px;padding:6px 8px;border-radius:6px;cursor:pointer;' +
            (inAgenda ? 'background:var(--c-highlight)' : '') + '">' +
            '<input type="checkbox" name="proj" value="' + escHtml(name) + '" ' + checked +
            ' style="width:15px;height:15px;cursor:pointer">' +
            '<span style="font-size:13px">' + escHtml(name) + badge + '</span>' +
            '</label>';
  }

  var allTodaySheets = agendaToday.concat(newProjects || []);

  return '<!DOCTYPE html><html><head><style>' +
    ':root{--c-highlight:#e1f5ee;--c-new:#fff8e1}' +
    '@media(prefers-color-scheme:dark){:root{--c-highlight:#085041;--c-new:#3d2e00}}' +
    'body{font-family:sans-serif;margin:0;padding:12px;background:var(--bg,#fff);color:var(--fg,#222)}' +
    '.toolbar{display:flex;gap:8px;margin-bottom:10px}' +
    'button{padding:6px 14px;border-radius:6px;border:1px solid #ccc;cursor:pointer;font-size:13px}' +
    '.btn-sync{background:#1a73e8;color:#fff;border-color:#1a73e8;font-weight:500}' +
    '.btn-preview{background:#34a853;color:#fff;border-color:#34a853}' +
    '.btn-sel{background:none}' +
    '.list{max-height:390px;overflow-y:auto;border:1px solid #ddd;border-radius:8px;padding:6px}' +
    '.search{width:100%;box-sizing:border-box;padding:7px 10px;margin-bottom:8px;border:1px solid #ccc;border-radius:6px;font-size:13px}' +
    '#status{margin-top:10px;font-size:12px;color:#666}' +
    '</style></head><body>' +

    '<input class="search" id="search" placeholder="Search projects..." oninput="filterList()">' +

    '<div class="toolbar">' +
    '<button class="btn-sel" onclick="selectAll()">Select all</button>' +
    '<button class="btn-sel" onclick="selectNone()">Clear</button>' +
    '<button class="btn-sel" onclick="selectToday()">Today only</button>' +
    '</div>' +

    '<div class="list" id="list">' + rows + '</div>' +

    '<div class="toolbar" style="margin-top:12px">' +
    '<button class="btn-preview" onclick="run(true)">🔍 Preview (dry run)</button>' +
    '<button class="btn-sync"    onclick="run(false)">🔄 Sync selected</button>' +
    '</div>' +

    '<div id="status"></div>' +

    '<script>' +
    'var todaySheets = ' + JSON.stringify(allTodaySheets) + ';' +

    'function getChecked(){' +
    '  return [...document.querySelectorAll("input[name=proj]:checked")].map(e=>e.value);' +
    '}' +
    'function selectAll(){' +
    '  document.querySelectorAll("input[name=proj]").forEach(e=>e.checked=true);' +
    '}' +
    'function selectNone(){' +
    '  document.querySelectorAll("input[name=proj]").forEach(e=>e.checked=false);' +
    '}' +
    'function selectToday(){' +
    '  document.querySelectorAll("input[name=proj]").forEach(e=>{' +
    '    e.checked = todaySheets.indexOf(e.value) !== -1;' +
    '  });' +
    '}' +
    'function filterList(){' +
    '  var q = document.getElementById("search").value.toLowerCase();' +
    '  document.querySelectorAll("#list label").forEach(function(l){' +
    '    l.style.display = l.textContent.toLowerCase().indexOf(q) !== -1 ? "" : "none";' +
    '  });' +
    '}' +
    'function run(dryRun){' +
    '  var sel = getChecked();' +
    '  if(sel.length === 0){' +
    '    document.getElementById("status").textContent = "Please select at least one project.";' +
    '    return;' +
    '  }' +
    '  var label = dryRun ? "Previewing..." : "Syncing...";' +
    '  document.getElementById("status").textContent = label + " " + sel.length + " project(s)";' +
    '  google.script.run' +
    '    .withSuccessHandler(function(r){' +
    '      document.getElementById("status").textContent = r.message;' +
    '      if(r.ok) setTimeout(function(){ google.script.host.close(); }, 2500);' +
    '    })' +
    '    .withFailureHandler(function(e){' +
    '      document.getElementById("status").textContent = "Error: " + e.message;' +
    '    })' +
    '    .runSyncForSelected(sel, dryRun, false);' +
    '}' +

    // ── Create & Populate button handler ────────────────────────────
    'function createProject(name){' +
    '  var btn = document.getElementById("btn-" + name);' +
    '  if(btn){ btn.disabled = true; btn.textContent = "Creating..."; }' +
    '  var st = document.getElementById("status");' +
    '  st.style.color = "#1a73e8";' +
    '  st.textContent = "Creating project sheet for \"" + name + "\"...";' +
    '  google.script.run' +
    '    .withSuccessHandler(function(r){' +
    '      var row = document.getElementById("row-" + name);' +
    '      if(row){' +
    '        row.style.background = r.ok ? "#e6f4ea" : "#fce8e6";' +
    '        row.style.border = r.ok ? "1px solid #81c995" : "1px solid #f28b82";' +
    '        row.querySelector("button").textContent = r.ok ? "✅ Created" : "❌ Failed";' +
    '      }' +
    '      st.style.color = r.ok ? "#137333" : "#c5221f";' +
    '      st.textContent = r.message;' +
    '    })' +
    '    .withFailureHandler(function(e){' +
    '      var btn2 = document.getElementById("btn-" + name);' +
    '      if(btn2){ btn2.disabled = false; btn2.textContent = "➕ Create & Populate"; }' +
    '      st.style.color = "#c5221f";' +
    '      st.textContent = "Error: " + e.message;' +
    '    })' +
    '    .createAndPopulateProject(name);' +
    '}' +

    '<\/script></body></html>';
}

function escHtml(s) {
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}


// ── GET AGENDA PROJECTS FOR TODAY (existing sheets only) ──────
function getAgendaProjectsForToday() {
  return getAgendaProjectsAll().matched;
}


// ── GET ALL VALID PROJECT SHEET NAMES ─────────────────────────
function getProjectSheetNames(ss) {
  return ss.getSheets()
    .map(function(s){ return s.getName(); })
    .filter(function(n){ return SYSTEM_SHEETS.indexOf(n) === -1; })
    .sort();
}


// ── WRITE TEST REPORT SHEET ───────────────────────────────────
function writeTestReport(ss, results, dryRun, today, selectedNames) {
  var old = ss.getSheetByName('🧪 TEST REPORT');
  if (old) ss.deleteSheet(old);

  var rpt = ss.insertSheet('🧪 TEST REPORT');

  var header = [
    (dryRun ? '🔍 DRY RUN PREVIEW' : '✅ LIVE SYNC REPORT') + ' — ' +
    new Date().toLocaleString('en-IN', {timeZone:'Asia/Kolkata'}),
    '', '', '', '', '', ''
  ];
  var sub = ['Date: ' + today, 'Projects: ' + selectedNames.join(', '), '', '', '', '', ''];
  var blank = ['','','','','','',''];
  var cols  = ['👤 Employee', '🎯 Role', '🗂 Project sheet', '📐 Phase section', '⏱ Time', '📝 Tasks', '✅ Action'];

  var rows = [header, sub, blank, cols];

  for (var i = 0; i < results.length; i++) {
    var r = results[i];
    rows.push([r.emp, r.role, r.project, r.phase, r.time, r.tasks, r.action]);
  }

  rpt.getRange(1, 1, rows.length, 7).setValues(rows);

  // Style
  rpt.getRange(1,1,1,7).setBackground('#1a73e8').setFontColor('#fff').setFontWeight('bold').setFontSize(12);
  rpt.getRange(4,1,1,7).setBackground('#34a853').setFontColor('#fff').setFontWeight('bold');

  // Colour action column by status
  for (var i = 4; i < rows.length; i++) {
    var cell = rpt.getRange(i+1, 7);
    var val  = String(rows[i][6]);
    if (val.indexOf('✅') !== -1)      cell.setBackground('#e6f4ea');
    else if (val.indexOf('🆕') !== -1) cell.setBackground('#e8f0fe');
    else if (val.indexOf('➕') !== -1) cell.setBackground('#fef9e3');
    else if (val.indexOf('❌') !== -1) cell.setBackground('#fce8e6');
  }

  for (var c = 1; c <= 7; c++) rpt.autoResizeColumn(c);
  ss.setActiveSheet(rpt);
}


// ══════════════════════════════════════════════════════════════
//  CORE SYNC LOGIC (same as main script)
// ══════════════════════════════════════════════════════════════

function writeEntry(sheet, data, empName, empRole, dateStr, timeTaken, tasks) {
  try {
    var sectionStart = findPhaseSection(data, empRole);
    if (sectionStart === -1) sectionStart = 0;

    var personRow = findPersonRowInSection(data, empName, sectionStart);
    if (personRow === -1) {
      personRow = createPersonRowInSection(sheet, data, empName, sectionStart);
      if (personRow === -1) return { success:false, error:'Could not create row for '+empName };
      data = sheet.getDataRange().getValues();
    }

    var dateHeaderRow = findDateHeaderRow(data, personRow);
    var numCols       = sheet.getLastColumn();
    var dateCol       = findOrCreateDateCol(sheet, data, dateHeaderRow, dateStr, numCols);
    if (dateCol === -1) return { success:false, error:'Could not find/create date column' };

    sheet.getRange(personRow + 1, dateCol).setValue(timeTaken || '00:00:00');

    var taskRow = personRow + 2;
    if (taskRow <= sheet.getLastRow()) {
      var existing = String(sheet.getRange(taskRow, dateCol).getValue()).trim();
      var taskStr  = tasks.filter(function(t){ return t && t !== 'NaN'; }).join(', ');
      if (existing === '' || existing === '0') sheet.getRange(taskRow, dateCol).setValue(taskStr);
      else if (taskStr) sheet.getRange(taskRow, dateCol).setValue(existing + ', ' + taskStr);
    }

    return { success:true, col:columnToLetter(dateCol) };
  } catch(e) {
    return { success:false, error:e.message };
  }
}

function findPhaseSection(data, role) {
  if (!role) return -1;
  var keywords = PHASE_KEYWORDS[role] || [role.toLowerCase()];
  for (var r = 0; r < data.length; r++) {
    var a = String(data[r][0]).toLowerCase().trim();
    for (var k = 0; k < keywords.length; k++)
      if (a.indexOf(keywords[k]) !== -1) return r;
  }
  return -1;
}

function findPersonRowInSection(data, empName, sectionStart) {
  var allKw = getAllPhaseKeywords();
  for (var r = sectionStart + 1; r < data.length; r++) {
    var a = String(data[r][0]).toLowerCase().trim();
    if (r > sectionStart + 1 && isPhaseHeader(a, allKw)) break;
    if (matchesEmployee(String(data[r][COL_ASSIGNED-1]).trim(), empName)) return r;
  }
  return -1;
}

function createPersonRowInSection(sheet, data, empName, sectionStart) {
  var allKw = getAllPhaseKeywords();
  var insertAt = sectionStart + 2;
  for (var r = sectionStart + 1; r < data.length; r++) {
    var a = String(data[r][0]).toLowerCase().trim();
    if (r > sectionStart + 1 && isPhaseHeader(a, allKw)) break;
    var b = String(data[r][COL_ASSIGNED-1]).trim();
    if (b !== '' && b.toLowerCase() !== 'assigned') insertAt = r + 1;
  }
  var newRow = insertAt + 2;
  sheet.getRange(newRow, COL_SLNO).setValue(getNextSlNo(data));
  sheet.getRange(newRow, COL_ASSIGNED).setValue(normalizeEmpForSheet(empName));
  return newRow - 1;
}

function findDateHeaderRow(data, personRowIndex) {
  var start = Math.max(0, personRowIndex - 4);
  for (var r = personRowIndex - 1; r >= start; r--)
    for (var c = DATE_START_COL-1; c < Math.min(data[r].length, DATE_START_COL+5); c++) {
      var v = data[r][c];
      if (v instanceof Date || (typeof v === 'string' && /\d{1,2}[\/\-]\d{1,2}/.test(v))) return r;
    }
  return Math.max(0, personRowIndex - 1);
}

function checkDateExists(headerRow, dateStr) {
  if (!headerRow) return false;
  var target = parseDate(dateStr);
  for (var c = DATE_START_COL-1; c < headerRow.length; c++) {
    var d = parseDate(formatCellDate(headerRow[c]));
    if (d && target && isSameDay(d, target)) return true;
  }
  return false;
}

function findOrCreateDateCol(sheet, data, headerRowIdx, dateStr, numCols) {
  var r1     = headerRowIdx + 1;
  var width  = Math.max(1, numCols - DATE_START_COL + 1);
  var vals   = sheet.getRange(r1, DATE_START_COL, 1, width).getValues()[0];
  var target = parseDate(dateStr);
  for (var c = 0; c < vals.length; c++) {
    var d = parseDate(formatCellDate(vals[c]));
    if (d && target && isSameDay(d, target)) return DATE_START_COL + c;
  }
  var newCol = numCols + 1;
  sheet.getRange(r1, newCol).setValue(dateStr);
  return newCol;
}

function recalcSheet(sheet, data) {
  try {
    for (var r = 0; r < data.length; r++) {
      var b = String(data[r][COL_ASSIGNED-1]).trim().toLowerCase();
      if (!b || b === 'assigned' || b === 'nan') continue;
      var days = 0, secs = 0;
      for (var c = DATE_START_COL-1; c < data[r].length; c++) {
        var v = data[r][c];
        if (!v || v === '') continue;
        var s = valueToSeconds(v);
        if (s > 0) { days++; secs += s; }
      }
      if (days > 0) {
        sheet.getRange(r+1, COL_TOTALDAYS).setValue(days);
        sheet.getRange(r+1, COL_TOTALHRS).setValue(secondsToTime(secs));
      }
    }
  } catch(e) {}
}

function parseAgendaData(data) {
  var result = {}, currentEmp = null;
  for (var r = 0; r < data.length; r++) {
    var row        = data[r];
    var siNo       = String(row[0]).trim();
    var name       = String(row[2]).trim();
    var proj       = String(row[3]).trim();
    var agenda     = String(row[4]).trim();
    var timeReq    = String(row[5]).trim();
    var actualProj = String(row[6]).trim();
    var task       = String(row[7]).trim();
    var timeTaken  = String(row[8]).trim();

    if (isNum(siNo) && isVal(name)) { currentEmp = name; if (!result[currentEmp]) result[currentEmp] = {}; }
    if (!currentEmp) continue;
    if (agenda === 'Total:' || task === 'Total:') continue;

    var eProj=null, eTask=null, eTime=null;
    if (isVal(actualProj) && isVal(task)) {
      eProj=actualProj; eTask=task; eTime=isVal(timeTaken)?timeTaken:null;
    } else if (isVal(proj) && isVal(agenda)) {
      eProj=proj; eTask=agenda; eTime=isVal(timeReq)?timeReq:null;
    } else if (isVal(proj)) {
      eProj=proj; eTask=isVal(agenda)?agenda:null; eTime=isVal(timeReq)?timeReq:null;
    }
    if (!eProj) continue;
    var norm = normalizeProject(eProj);
    if (norm === null) continue;
    if (!result[currentEmp][norm]) result[currentEmp][norm] = {timeTaken:null, tasks:[]};
    if (eTask) result[currentEmp][norm].tasks.push(eTask);
    if (eTime) {
      var ex = result[currentEmp][norm].timeTaken;
      result[currentEmp][norm].timeTaken = ex ? addTimes(ex,eTime) : eTime;
    }
  }
  return result;
}

function findMatchingSheetName(projName, sheetNames) {
  var lower = projName.toLowerCase().trim();
  if (PROJECT_ALIASES.hasOwnProperty(lower)) {
    var alias = PROJECT_ALIASES[lower];
    if (alias === null) return null;
    for (var i=0;i<sheetNames.length;i++)
      if (sheetNames[i].toLowerCase().trim()===alias.toLowerCase().trim()) return sheetNames[i];
  }
  
  // Exact match
  for (var i=0;i<sheetNames.length;i++)
    if (sheetNames[i].toLowerCase().trim()===lower) return sheetNames[i];
    
  // Substring match (stricter: require 4+ characters)
  for (var i=0;i<sheetNames.length;i++) {
    var sn=sheetNames[i].toLowerCase().trim();
    if (sn.length > 3 && lower.length > 3) {
      if (sn.indexOf(lower)!==-1||lower.indexOf(sn)!==-1) return sheetNames[i];
    }
  }
  
  // Word parts overlap match (stricter: require 4+ characters)
  var words=lower.split(/\s+/).filter(function(w){return w.length>3;});
  var best=null,bestScore=0;
  for (var i=0;i<sheetNames.length;i++) {
    var sw=sheetNames[i].toLowerCase().split(/[\s\-_]+/);
    var score=0;
    for (var j=0;j<words.length;j++) {
      for (var k=0;k<sw.length;k++) {
        if (sw[k].length > 3 && (sw[k].indexOf(words[j])!==-1||words[j].indexOf(sw[k])!==-1)) score++;
      }
    }
    if (score>bestScore){bestScore=score;best=sheetNames[i];}
  }
  return bestScore>0?best:null;
}

function getAllPhaseKeywords() {
  var all=[];
  for (var role in PHASE_KEYWORDS) { var kws=PHASE_KEYWORDS[role]; for(var i=0;i<kws.length;i++) all.push(kws[i]); }
  return all;
}
function isPhaseHeader(cellALower,keywords) {
  for(var i=0;i<keywords.length;i++) if(cellALower.indexOf(keywords[i])!==-1) return true;
  return false;
}

// ── TRIGGER ───────────────────────────────────────────────────
function setupTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i=0;i<triggers.length;i++)
    if (triggers[i].getHandlerFunction()==='syncAllProjects') ScriptApp.deleteTrigger(triggers[i]);
  ScriptApp.newTrigger('syncAllProjects').timeBased().everyDays(1).atHour(TRIGGER_HOUR).create();
  SpreadsheetApp.getUi().alert('✅ Daily trigger set at '+TRIGGER_HOUR+':00 IST.\n\nGo to Apps Script → Project Settings → set timezone to Asia/Kolkata.');
}


// ══════════════════════════════════════════════════════════════
//  NEW PROJECT INITIALIZATION
// ══════════════════════════════════════════════════════════════

/**
 * Creates a blank project sheet with standard phase structure.
 * Structure mirrors existing sheets: Design phase → Dev phase.
 * Returns the created Sheet object.
 */
function initializeProjectSheet(ss, projectName) {
  var sheetName = capitalize(projectName);
  // Safety: return existing sheet rather than create a duplicate
  var existing = ss.getSheetByName(sheetName);
  if (existing) return existing;
  // Also try the raw name
  existing = ss.getSheetByName(projectName);
  if (existing) return existing;

  var sheet = ss.insertSheet(sheetName);

  // ── Design phase ──────────────────────────────────────────
  sheet.getRange(1, 1).setValue('Design phase');
  // Row 2: blank separator
  sheet.getRange(3, COL_SLNO).setValue('sl no');
  sheet.getRange(3, COL_ASSIGNED).setValue('assigned');
  sheet.getRange(3, COL_TOTALDAYS).setValue('Total Days');
  sheet.getRange(3, COL_TOTALHRS).setValue('Total hours');
  // Rows 4-12: blank (space for employees)

  // ── Development phase ─────────────────────────────────────
  sheet.getRange(14, 1).setValue('Development phase');
  // Row 15: blank separator
  sheet.getRange(16, COL_SLNO).setValue('sl no');
  sheet.getRange(16, COL_ASSIGNED).setValue('assigned');
  sheet.getRange(16, COL_TOTALDAYS).setValue('Total Days');
  sheet.getRange(16, COL_TOTALHRS).setValue('Total hours');
  // Rows 17+: blank (space for employees)

  // Basic header formatting
  var headerRows = [sheet.getRange(3,1,1,4), sheet.getRange(16,1,1,4)];
  for (var h = 0; h < headerRows.length; h++) {
    headerRows[h].setFontWeight('bold').setBackground('#f3f3f3');
  }
  sheet.getRange(1,1).setFontWeight('bold').setFontSize(11);
  sheet.getRange(14,1).setFontWeight('bold').setFontSize(11);

  return sheet;
}


/**
 * Infer a phase role from task text when employee is not in EMPLOYEE_ROLES.
 * Returns 'Design' | 'Development' | 'Testing' | 'SEO' | 'Content'.
 */
function inferRoleFromTasks(tasks) {
  var combined = tasks.join(' ').toLowerCase();
  if (/\btest|\bbug|\bqa\b/.test(combined))          return 'Testing';
  if (/\bdevelop|\bcode|\bprogramm|\breact|\bnode/.test(combined)) return 'Development';
  if (/\bseo|\bbacklink|\bads|\bmarketing/.test(combined))        return 'SEO';
  if (/\bcontent|\bblog/.test(combined))                          return 'Content';
  if (/\bdesign|\btemplate|\bslice|\bui\b|\bux\b/.test(combined)) return 'Design';
  return 'Design'; // safest default for this organisation
}


/**
 * Collects all agenda entries across all employees for a specific project.
 * Returns an array: [{ empName, role, timeTaken, tasks, date }]
 * `date` here is the agenda's date string (today's date is passed in).
 */
function collectEntriesForProject(allEntries, projRawName, existingSheetNames) {
  var collected = [];
  for (var empName in allEntries) {
    var empProjects = allEntries[empName];
    for (var proj in empProjects) {
      // Match by exact raw name or alias
      var normalised = normalizeProject(proj);
      var isMatch    = (proj.toLowerCase().trim() === projRawName.toLowerCase().trim()) ||
                       (normalised && normalised.toLowerCase().trim() === projRawName.toLowerCase().trim());
      if (!isMatch) continue;

      var d    = empProjects[proj];
      var role = EMPLOYEE_ROLES[empName] || inferRoleFromTasks(d.tasks);

      collected.push({
        empName  : empName,
        role     : role,
        timeTaken: d.timeTaken,
        tasks    : d.tasks
      });
    }
  }
  return collected;
}


/**
 * Populates a freshly initialized project sheet with entries.
 * `entries` = result of collectEntriesForProject().
 * `dateStr`  = today's date string (dd/MM/yyyy).
 * Returns the number of entries written.
 */
function populateNewProjectSheet(sheet, entries, dateStr, log) {
  var count = 0;
  for (var i = 0; i < entries.length; i++) {
    var e    = entries[i];
    var data = sheet.getDataRange().getValues();
    var result = writeEntry(sheet, data, e.empName, e.role, dateStr, e.timeTaken, e.tasks);

    if (result.success) {
      log.push('  👤 Added employee: ' + e.empName + ' → ' + sheet.getName());
      log.push('  📅 Added date: ' + dateStr + ' in ' + sheet.getName());
      log.push('  ⏱ Wrote time: ' + (e.timeTaken || '00:00:00') + ' for ' + e.empName);
      count++;
    } else {
      log.push('  ⚠️ Could not write ' + e.empName + ': ' + result.error);
    }
  }
  // Recalc totals after all writes
  recalcSheet(sheet, sheet.getDataRange().getValues());
  return count;
}


/**
 * Capitalize first letter of a string.
 */
function capitalize(s) {
  if (!s) return s;
  s = s.trim();
  return s.charAt(0).toUpperCase() + s.slice(1);
}


/**
 * Called directly from the ➕ Create & Populate button in the selector dialog.
 * Creates the project sheet and populates it with ALL historical agenda data for that project.
 * Returns { ok, message } for the dialog to display.
 */
function createAndPopulateProject(projRawName) {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var log = [];

  try {
    // 1. Load agenda data (ALL sheets)
    var sheetId  = extractSheetId(AGENDA_URL);
    var agendaSS = SpreadsheetApp.openById(sheetId);
    var shts     = agendaSS.getSheets();
    if (!shts || shts.length === 0) return { ok: false, message: '❌ Could not read Daily Agenda sheets.' };

    // 2. Safety: don't create if a matching sheet already exists
    var existingSheetNames = getProjectSheetNames(ss);
    var existing = findMatchingSheetName(projRawName, existingSheetNames);
    if (existing) {
      return { ok: false, message: '⚠️ Sheet "' + existing + '" already exists. Use Sync Selected to update it.' };
    }

    // 3. Create + initialize sheet structure
    var newSheet = initializeProjectSheet(ss, projRawName);
    log.push('🆕 Created project sheet: ' + newSheet.getName());

    // 4. Collect ALL agenda entries for this project across ALL sheets
    var totalEntriesWritten = 0;
    
    // We iterate backwards (or forwards depending on preference) 
    // Usually Daily Agenda sheets are newest first, but writing oldest first makes more chronological sense.
    // Let's iterate from last index (oldest) to 0 (newest).
    for (var i = shts.length - 1; i >= 0; i--) {
      var agendaSheet = shts[i];
      var theDateStr  = agendaSheet.getName().replace(/__/g, '-').trim(); // Approximate the date from the tab name
      var entries     = parseAgendaData(agendaSheet.getDataRange().getValues());
      
      var projEntries = collectEntriesForProject(entries, projRawName, existingSheetNames);
      if (projEntries.length > 0) {
        var count = populateNewProjectSheet(newSheet, projEntries, theDateStr, log);
        totalEntriesWritten += count;
      }
    }

    saveLog(ss, log);

    if (totalEntriesWritten === 0) {
      return {
        ok: true,
        message: '✅ Sheet "' + newSheet.getName() + '" created.\n\n' +
                 'No agenda entries found — sheet is ready for future data.'
      };
    }

    return {
      ok: true,
      message: '✅ "' + newSheet.getName() + '" created and populated!\n' +
               totalEntriesWritten + ' historical entr' + (totalEntriesWritten === 1 ? 'y' : 'ies') + ' written.\n' +
               'Navigate to the sheet to review.'
    };

  } catch(e) {
    log.push('💥 ERROR: ' + e.message);
    saveLog(ss, log);
    return { ok: false, message: '❌ Error: ' + e.message };
  }
}

// ── LOG ───────────────────────────────────────────────────────
function saveLog(ss,lines) {
  var s=ss.getSheetByName('Sync Log');
  if(!s){s=ss.insertSheet('Sync Log');s.hideSheet();s.appendRow(['Timestamp','Message']);}
  var ts=new Date().toLocaleString('en-IN',{timeZone:'Asia/Kolkata'});
  lines.forEach(function(l){s.appendRow([ts,l]);});
  s.appendRow(['---','---']);
}
function viewLog() {
  var s=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sync Log');
  if(!s){SpreadsheetApp.getUi().alert('No sync log yet.');return;}
  s.showSheet();
  SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(s);
}

// ── SMALL UTILITIES ───────────────────────────────────────────
function extractSheetId(url) {
  var m=url.match(/\/spreadsheets\/d\/([a-zA-Z0-9\-_]+)/);
  return m?m[1]:url.trim();
}
function getAgendaSheet(ss) {
  if(AGENDA_TAB_NAME) return ss.getSheetByName(AGENDA_TAB_NAME);
  var today = new Date();
  var fmts = [
    // Exact formats matching daily agenda tabs like "10-APR2026"
    Utilities.formatDate(today,'Asia/Kolkata','dd-MMMMyyyy').toUpperCase().slice(0,2) + '-' +
      Utilities.formatDate(today,'Asia/Kolkata','MMM').toUpperCase() +
      Utilities.formatDate(today,'Asia/Kolkata','yyyy'),   // → 10-APR2026
    Utilities.formatDate(today,'Asia/Kolkata','d-MMMMyyyy').toUpperCase().slice(0,1) + '-' +
      Utilities.formatDate(today,'Asia/Kolkata','MMM').toUpperCase() +
      Utilities.formatDate(today,'Asia/Kolkata','yyyy'),   // → 10-APR2026 single digit
    // With hyphens
    Utilities.formatDate(today,'Asia/Kolkata','dd-MMM-yyyy'),
    Utilities.formatDate(today,'Asia/Kolkata','d-MMM-yyyy'),
    Utilities.formatDate(today,'Asia/Kolkata','dd/MM/yyyy'),
    Utilities.formatDate(today,'Asia/Kolkata','dd-MM-yyyy'),
  ];
  // Try each format directly
  for(var i=0;i<fmts.length;i++){if(fmts[i]){var s=ss.getSheetByName(fmts[i]);if(s)return s;}}

  // Fuzzy fallback: find any tab whose name contains today's date digits
  var day  = Utilities.formatDate(today,'Asia/Kolkata','d');   // e.g. "10"
  var mon  = Utilities.formatDate(today,'Asia/Kolkata','MMM').toUpperCase(); // e.g. "APR"
  var yr   = Utilities.formatDate(today,'Asia/Kolkata','yyyy'); // e.g. "2026"
  var shts = ss.getSheets();
  for(var j=0;j<shts.length;j++){
    var nm = shts[j].getName().toUpperCase();
    if(nm.indexOf(day)!==-1 && nm.indexOf(mon)!==-1 && nm.indexOf(yr)!==-1) return shts[j];
  }

  return ss.getSheets()[0]; // last resort
}
function getTodayDateString(){return Utilities.formatDate(new Date(),'Asia/Kolkata','dd/MM/yyyy');}
function normalizeProject(name){
  var lower=name.toLowerCase().trim();
  return PROJECT_ALIASES.hasOwnProperty(lower)?PROJECT_ALIASES[lower]:name.trim();
}
function normalizeEmpForSheet(n){var v=EMPLOYEE_NAME_MAP[n];return v?v[0]:n;}
function matchesEmployee(cellVal,agendaEmpName){
  if(!cellVal||cellVal==='NaN')return false;
  var lower=cellVal.toLowerCase().trim();
  var variants=EMPLOYEE_NAME_MAP[agendaEmpName]||[agendaEmpName];
  for(var i=0;i<variants.length;i++)
    if(lower===variants[i].toLowerCase().trim()||lower.indexOf(variants[i].toLowerCase().trim())!==-1)return true;
  return false;
}
function formatCellDate(val){
  if(!val)return'';
  if(val instanceof Date)return Utilities.formatDate(val,'Asia/Kolkata','dd/MM/yyyy');
  return String(val);
}
function parseDate(str){
  if(!str)return null;
  str=String(str).trim();
  var m=str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if(m)return new Date(+m[3],+m[2]-1,+m[1]);
  m=str.match(/^(\d{1,2})-([A-Za-z]+)-(\d{4})$/);
  if(m){var mo={jan:0,feb:1,mar:2,apr:3,may:4,jun:5,jul:6,aug:7,sep:8,oct:9,nov:10,dec:11}[m[2].toLowerCase().slice(0,3)];if(mo!==undefined)return new Date(+m[3],mo,+m[1]);}
  return null;
}
function isSameDay(a,b){return a.getFullYear()===b.getFullYear()&&a.getMonth()===b.getMonth()&&a.getDate()===b.getDate();}
function valueToSeconds(val){
  if(val instanceof Date)return val.getHours()*3600+val.getMinutes()*60+val.getSeconds();
  if(typeof val==='number')return Math.round(val*86400);
  return toSecs(val);
}
function addTimes(t1,t2){return secondsToTime(toSecs(t1)+toSecs(t2));}
function toSecs(t){var p=String(t).trim().split(':');return p.length===3?+p[0]*3600+ +p[1]*60+ +p[2]:0;}
function secondsToTime(s){s=Math.max(0,Math.round(s));return pad2(Math.floor(s/3600))+':'+pad2(Math.floor((s%3600)/60))+':'+pad2(s%60);}
function pad2(n){return n<10?'0'+n:String(n);}
function isVal(s){return s&&s!==''&&s!=='NaN'&&s!=='undefined';}
function isNum(s){return isVal(s)&&!isNaN(parseFloat(s));}
function columnToLetter(col){var l='';while(col>0){var r=(col-1)%26;l=String.fromCharCode(65+r)+l;col=Math.floor((col-1)/26);}return l;}
function getNextSlNo(data){var max=0;for(var r=0;r<data.length;r++){var v=parseFloat(data[r][COL_SLNO-1]);if(!isNaN(v)&&v>max)max=v;}return max+1;}