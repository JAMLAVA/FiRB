/* FRPB page: intake form, Word export (AI off) and Claude package (AI on). */
(function () {
  'use strict';
  var $ = function (id) { return document.getElementById(id); };
  var PKEY = 'frpb-projects-v4', DKEY = 'frpb-draft-v4', RV = 7;
  var ROLES = [['UNS', 'Architect'], ['OWN', 'Owner'], ['GC', 'Contractor'], ['STR', 'Structural'], ['MEP', 'MEPFP'], ['CIV', 'Civil']];
  var SINGLE_SUG = ['SITE', 'EXTERIOR', 'INTERIOR', 'MEPFP', 'COMMUNITY ROOM', 'OTHERS'];
  var SUBS = ['Foundation', 'Exterior', 'Structural', 'Interior', 'MEPFP', 'Others'];

  var FIRM = 'UNION'; // fixed for the office
  // Standing rules sent with every package. Office-wide and not editable on the page: change them here.
  var DEFAULT_RULES = [
    'WORDING (the architect observes; the contractor supervises and inspects)',
    '- Use observe/observation, review, discuss, recommend, advise, note. Never inspect/inspection, supervise, direct, instruct or order.',
    '- Use "reviewed", never "approved".',
    '- Never "unsafe", "hazard", "dangerous", "violation" or "mold". Describe the physical condition neutrally, without legal conclusions.',
    '- Never "complete" or "done" unless I confirmed it. If my notes are unclear, ask me before building.',
    '- No "It was observed that ...". State the condition directly: "The sill plate was not sealed per the detail."',
    '- Fix any wording like this yourself in the report, and list every change (old -> new) in your delivery summary.',
    '- Flag, do not silently delete: ask me about anything that could create liability, such as something outside our scope that shows in a photo.',
    '',
    'PHOTOS',
    '- My dictated photo notes are part of my notes. Turn them into report lines alongside my written notes; where a photo note and a written note cover the same thing, merge them into one line.',
    '- Every photo in the report must be called out at least once. General site-condition photos can be grouped on one line.',
    '- Never match a photo to a line, or add anything to the report, based on the picture alone. If you cannot tell where a photo belongs, ask me.',
    '',
    'WRITING THE OBSERVATIONS',
    '1. One line = one condition or decision, as a full sentence. No "Label:" lead-ins; put the location inside the sentence.',
    '2. Merge everything about the same item into one line: the written note, its photo notes and its action.',
    '3. Describe the condition on site, not the picture. Never write "is shown", "the image shows" or "existing condition".',
    '4. Keep my meaning exactly. Fix grammar only. Do not add causes, costs, reasons or conclusions I did not say.',
    '5. Tense: past tense for what was observed in place ("were installed", "was poured"), present progressive for ongoing work ("is being roughed in"), "is still to be installed" for work that remains.',
    '6. Keep my abbreviations (SK, CW, 430 board).',
    '7. Keep each line succinct. No filler.',
    '',
    'ACTION ITEMS',
    '- Phrase as "{FIRM} to ..."; "{FIRM} (initials) to ..." when I name a person. Combine actions with the same owner.',
    '- Where my notes name no owner, write the action without an owner (for example "The door swing is to be revised.") and flag it in your questions to me.',
    '',
    'HEADINGS',
    '- Single building: area and trade headings, as in the template: SITE, EXTERIOR, UNIT 101, MEPFP, COMMUNITY ROOM, OTHERS and so on.',
    '- Multiple buildings: SITE, then BUILDING N with subheadings Foundation, Exterior, Structural, Interior, MEPFP, Others.',
    '- Trades go under MEPFP. Give a trade its own heading only if it has an unusual number of items, and ask me first.',
    '- Anything that fits nowhere goes under OTHERS. Leave out any heading with no items.',
    '',
    'EXAMPLES (bad -> good)',
    '- "Gazebo: the concrete work outside the gazebo and the new handicap ramp to access the gazebo were completed (Photos 1-3). The ramp railing still needs to be installed (Photo 2)."',
    '  -> text "The accessible ramp to the gazebo and the adjacent concrete work were installed. The railing is still to be installed." photos [1,2,3]',
    '- "Replacement of the five exterior doors was discussed because they will be harder to replace later. The exterior metal doors are currently mounted to the CMU (Photos 6-7). CW indicated Ownership would likely cover the cost. {FIRM} to prepare a door schedule. {FIRM} (JV) to prepare a sketch for the replacement doors."',
    '  -> text "Replacing the five exterior metal doors now was discussed, as they will be harder to replace later. CW indicated ownership would likely want to replace these doors." photos [6,7] action "{FIRM} (JV) to prepare a door schedule and SK."',
    '- "It was observed that the sill plate was not sealed. Contractor was instructed to fix it."',
    '  -> text "The sill plate was not sealed per the detail." photos [3] action "GC to seal the sill plate per the detail." (only if I named the GC as owner)'
  ].join('\n');

  var PROCEDURE = [
    '# How to build the field report (read after the brief)',
    '',
    'You write the report text. A script in this zip builds the Word file from the office template, so you never edit Word XML yourself.',
    '',
    'What is in this zip: 00 BRIEF (facts, notes and rules), report-start.json (the report data so far), photos/ (already upright and numbered), and tools/ (build-report.js, the two office templates and a zip library). You need to run Node.js. If you cannot run code or create files, say so plainly and stop. Do not paste a made-up report into the chat.',
    '',
    '## Order of work',
    '1. Read 00 BRIEF and look at the photos.',
    '2. Send me ONE message, then stop and wait for my answers:',
    '   a. Questions about anything unclear in my notes: which heading or building a note belongs to, who owns an action, whether something is complete. Never assume.',
    '   b. Open action items from previous reports: for each item (O1, O2, ...), ask whether it was closed, and if so when.',
    '   c. The full list of proposed lines, under their headings, each with its photo numbers and action item. Mark the lines that came from photo notes. Mark any wording you changed for liability (old -> new). List any photo you could not place, and anything that could create liability.',
    '3. After I answer: copy report-start.json to report.json. Fill "sections" with the lines I approved and update "openItems" with what I said was closed. Do not change the other fields unless I tell you to.',
    '4. Run: node tools/build-report.js report.json "<the file name from the brief>". Fix every WARNING it prints, or tell me about it.',
    '5. Check the result. If you can, convert it to PDF and look at the pages: headings, bullets, action items in bold italic, the open action items table, and the photo pages.',
    '6. Deliver the .docx. In a few lines say what is in it, every wording change you made for liability (old -> new), and anything you left out.',
    '',
    '## report.json: what you fill in',
    'sections: the observation headings, in order, each with its items. Leave out headings with no items.',
    '',
    'Single building:',
    '```json',
    '"sections": [',
    '  { "title": "SITE", "items": [',
    '    { "text": "The accessible ramp to the gazebo and the adjacent concrete work were installed. The railing is still to be installed.", "photos": [1, 2, 3] }',
    '  ]},',
    '  { "title": "EXTERIOR", "items": [',
    '    { "text": "Replacing the five exterior metal doors now was discussed.", "photos": [6, 7], "action": "UNION (JV) to prepare a door schedule and SK." },',
    '    { "text": "", "action": "UNION to confirm if a larger louver is needed at the generator room." }',
    '  ]}',
    ']',
    '```',
    '',
    'Multiple buildings: SITE first, then one section per building with subsections (Foundation, Exterior, Structural, Interior, MEPFP, Others). Items directly under a building go in its "items".',
    '```json',
    '"sections": [',
    '  { "title": "SITE", "items": [ { "text": "...", "photos": [1] } ] },',
    '  { "title": "BUILDING 1", "items": [], "subsections": [',
    '    { "title": "Foundation", "items": [ { "text": "...", "photos": [2, 3] } ] },',
    '    { "title": "MEPFP", "items": [ { "text": "...", "photos": [4], "action": "..." } ] }',
    '  ]}',
    ']',
    '```',
    '',
    'Rules for the fields:',
    '- text: the note only, in full sentences. No photo references and no action item in it. The script adds "Refer to Photos (2-4, 6)." after the note.',
    '- photos: the photo numbers this line calls out. Every photo must appear in at least one line.',
    '- action: the action item only. The script makes it bold italic.',
    '- If, after the report is built, I ask to leave a photo out: do not renumber. Set "omitted": true on that photo in report.json, take it out of the lines that call it out, and run the script again. Its cell then reads "Photo (4) – Omitted".',
    '- openItems: keep every item. Items already marked closed in report-start.json stay closed. For each other one I say was closed, set "closed": true and "closedNote": "Closed MM/DD/YYYY". Leave the rest open. New action items from this visit go in the observations, not in this table.'
  ].join('\n');

  // ---------- storage ----------
  function ls(op, k, v) { try { return op === 'get' ? localStorage.getItem(k) : localStorage.setItem(k, v); } catch (e) { return null; } }
  var PROJECTS = []; try { PROJECTS = JSON.parse(ls('get', PKEY)) || []; } catch (e) { PROJECTS = []; }
  function saveProjects() { ls('set', PKEY, JSON.stringify(PROJECTS)); }

  var S = blank();
  function blank() {
    return { rv: RV, ai: true, projId: '', tpl: 'single', num: '', numAuto: true, date: '', time: '', weather: '', by: '', byi: '',
      roster: [], present: {}, onlyPresent: false, heads: [{ title: 'SITE', items: [{ text: '', photos: '', action: '' }] }], buildings: [{ title: 'SITE', items: [{ text: '', photos: '', action: '' }], subs: [], subItems: {} }, { title: 'BUILDING 1', items: [{ text: '', photos: '', action: '' }], subs: [], subItems: {} }],
      openItems: [], notes: '', wnotes: [], removed: [], prevName: '' };
  }
  function saveDraft() { ls('set', DKEY, JSON.stringify(S)); }
  (function () { var t = ls('get', DKEY); if (!t) return; try { var d = JSON.parse(t); if (d && d.rv === RV) { var b = blank(); Object.keys(b).forEach(function (k) { if (d[k] != null) S[k] = d[k]; }); } } catch (e) { } })();

  function proj() { for (var i = 0; i < PROJECTS.length; i++) if (PROJECTS[i].id === S.projId) return PROJECTS[i]; return null; }
  function companies() { var p = proj() || {}, c = p.companies || {}; return { UNS: FIRM, OWN: c.OWN || '', GC: c.GC || '', STR: c.STR || '', MEP: c.MEP || '', CIV: c.CIV || '' }; }

  // ---------- helpers ----------
  function el(tag, attrs, kids) {
    var e = document.createElement(tag);
    Object.keys(attrs || {}).forEach(function (k) { if (k === 'text') e.textContent = attrs[k]; else if (k.slice(0, 2) === 'on') e[k] = attrs[k]; else e.setAttribute(k, attrs[k]); });
    (kids || []).forEach(function (c) { if (c) e.appendChild(c); });
    return e;
  }
  function fmtDate(v) { if (!v) return ''; var p = v.split('-'); return p[1] + '/' + p[2] + '/' + p[0]; }
  function prefix(v) { if (!v) return 'MMDD'; var p = v.split('-'); return p[0].slice(2) + '_' + p[1] + p[2]; }
  function two(n) { n = String(n || '').trim(); return /^\d$/.test(n) ? '0' + n : n; }
  function natural(a, b) { return a.localeCompare(b, undefined, { numeric: true }); }
  function esc(t) { return String(t); }

  // ---------- mode ----------
  function applyMode() {
    document.body.className = S.ai ? 'ai-on' : 'ai-off';
    $('useai').checked = S.ai;
    $('modeline').textContent = S.ai ? 'On: makes a report package for Claude, which asks its questions and builds the Word file from your notes.' : 'Off: write the lines under each heading here, and the page exports the Word file itself. Anything left empty gets a blank bullet to fill in in Word.';
    $('oihint').textContent = 'Tick Closed and set the date for any that were closed; the report ticks their Completed box and adds the date.' + (S.ai ? ' Claude asks about the rest.' : ' The rest go in unticked.');
    drawWalk();
  }
  $('useai').onchange = function () { S.ai = $('useai').checked; applyMode(); changed(); };

  // ---------- projects ----------
  function renderProjects() {
    var sel = $('proj'); sel.textContent = '';
    sel.appendChild(el('option', { value: '', text: PROJECTS.length ? 'Choose a project ...' : 'No projects yet' }));
    PROJECTS.forEach(function (p) { sel.appendChild(el('option', { value: p.id, text: (p.code ? p.code + ' | ' : '') + p.name })); });
    sel.appendChild(el('option', { value: '__new__', text: '+ Add a new project ...' }));
    sel.value = S.projId; if (sel.value !== S.projId) { sel.value = ''; S.projId = ''; }
    $('pedit').hidden = !proj();
  }
  function openProjForm(p) {
    $('projform').hidden = false; $('pmsg').textContent = '';
    $('pcode').value = p ? p.code : ''; $('pname').value = p ? p.name : ''; $('pnum').value = p ? p.number : ''; $('paddr').value = p ? (p.address || '') : '';
    $('plast').value = p ? (p.last || '') : '';
    ['OWN', 'GC', 'STR', 'MEP', 'CIV'].forEach(function (r) { $('c' + r).value = p && p.companies ? (p.companies[r] || '') : ''; });
    $('pdel').hidden = !p; $('projform').dataset.edit = p ? p.id : '';
    $('pname').focus();
  }
  $('proj').onchange = function () {
    if ($('proj').value === '__new__') { $('proj').value = S.projId; openProjForm(null); return; }
    selectProject($('proj').value);
  };
  function selectProject(id) {
    S.projId = id; var p = proj();
    $('projform').hidden = true;
    if (p) { S.roster = (p.roster || []).map(function (r) { return { name: r.name, initials: r.initials, role: r.role }; }); S.present = {}; (p.lastPresent || []).forEach(function (n) { S.present[n] = false; }); S.tpl = p.template || S.tpl; }
    S.numAuto = true; suggestNum(); renderProjects(); drawTpl(); drawRoster(); changed();
  }
  $('pedit').onclick = function () { openProjForm(proj()); };
  $('pcancel').onclick = function () { $('projform').hidden = true; };
  $('psave').onclick = function () {
    var name = $('pname').value.trim(), code = $('pcode').value.trim().toUpperCase();
    if (!name || !code) { $('pmsg').textContent = 'Enter the project code and name.'; return; }
    var id = $('projform').dataset.edit, p = id ? PROJECTS.filter(function (x) { return x.id === id; })[0] : null;
    if (!p) { p = { id: 'p' + Date.now(), roster: S.roster.slice(), template: S.tpl, lastPresent: [] }; PROJECTS.push(p); }
    p.name = name; p.code = code; p.number = $('pnum').value.trim(); p.address = $('paddr').value.trim();
    p.last = parseInt($('plast').value, 10) || 0;
    p.companies = {}; ['OWN', 'GC', 'STR', 'MEP', 'CIV'].forEach(function (r) { p.companies[r] = $('c' + r).value.trim(); });
    saveProjects(); selectProject(p.id);
  };
  $('pdel').onclick = function () {
    var id = $('projform').dataset.edit; if (!id) return;
    PROJECTS = PROJECTS.filter(function (x) { return x.id !== id; }); saveProjects();
    if (S.projId === id) S.projId = ''; $('projform').hidden = true; renderProjects(); suggestNum(); changed();
  };
  function suggestNum() {
    var p = proj();
    $('numhint').textContent = p ? (p.last ? 'Last report: ' + p.last + '. Suggested: ' + (p.last + 1) + '.' : 'No reports yet. Suggested: 1.') : '';
    if (S.numAuto) { S.num = p ? String((p.last || 0) + 1) : ''; $('num').value = S.num; }
  }

  // ---------- template ----------
  function drawTpl() {
    document.querySelectorAll('input[name=tpl]').forEach(function (r) { r.checked = r.value === S.tpl; });
    $('hsingle').hidden = S.tpl !== 'single'; $('hmulti').hidden = S.tpl !== 'multi';
    drawHeads();
  }
  document.querySelectorAll('input[name=tpl]').forEach(function (r) { r.onchange = function () { S.tpl = r.value; var p = proj(); if (p) { p.template = S.tpl; saveProjects(); } drawTpl(); changed(); }; });

  // ---------- report fields ----------
  [['num', 'num'], ['date', 'date'], ['time', 'time'], ['weather', 'weather'], ['by', 'by'], ['byi', 'byi'], ['notes', 'notes']].forEach(function (f) {
    $(f[0]).addEventListener('input', function () { S[f[1]] = $(f[0]).value; if (f[0] === 'num') S.numAuto = false; changed(); });
  });
  $('onlypresent').onchange = function () { S.onlyPresent = $('onlypresent').checked; changed(); };
  function fillFields() { ['num', 'date', 'time', 'weather', 'by', 'byi', 'notes'].forEach(function (k) { $(k).value = S[k] || ''; }); $('onlypresent').checked = !!S.onlyPresent; }

  // ---------- roster ----------
  function drawRoster() {
    var box = $('roster'); box.textContent = '';
    ROLES.forEach(function (r) {
      var ps = S.roster.filter(function (a) { return a.role === r[0]; });
      if (!ps.length) return;
      var g = el('div', { class: 'group' }, [el('h3', { text: r[1] + (companies()[r[0]] ? ' – ' + companies()[r[0]] : '') })]);
      ps.forEach(function (a) {
        var cb = el('input', { type: 'checkbox', 'aria-label': a.name + ' present' }); cb.checked = !!S.present[a.name];
        cb.onchange = function () { S.present[a.name] = cb.checked; changed(); };
        var nm = el('input', { type: 'text', value: a.name, 'aria-label': 'Name' });
        nm.onchange = function () { var old = a.name; a.name = nm.value.trim() || old; if (old !== a.name) { S.present[a.name] = S.present[old]; delete S.present[old]; } syncRoster(); changed(); };
        var ini = el('input', { type: 'text', value: a.initials || '', 'aria-label': 'Initials', maxlength: '4' });
        ini.onchange = function () { a.initials = ini.value.trim().toUpperCase(); syncRoster(); changed(); };
        var rs = el('select', { 'aria-label': 'Role of ' + a.name });
        ROLES.forEach(function (o) { var op = el('option', { value: o[0], text: o[1] }); if (o[0] === a.role) op.selected = true; rs.appendChild(op); });
        rs.onchange = function () { a.role = rs.value; syncRoster(); drawRoster(); changed(); };
        var x = el('button', { class: 'x', type: 'button', text: '×', 'aria-label': 'Remove ' + a.name, onclick: function () { S.roster = S.roster.filter(function (b) { return b !== a; }); delete S.present[a.name]; syncRoster(); drawRoster(); changed(); } });
        g.appendChild(el('div', { class: 'person' }, [cb, nm, ini, rs, x]));
      });
      box.appendChild(g);
    });
    if (!S.roster.length) box.appendChild(el('p', { class: 'hint', text: 'No people yet. Add them below; they are saved to the project.' }));
  }
  function syncRoster() { var p = proj(); if (p) { p.roster = S.roster.map(function (a) { return { name: a.name, initials: a.initials, role: a.role }; }); saveProjects(); } }
  function addPerson() {
    var n = $('aname').value.trim(); if (!n) { $('aname').focus(); return; }
    var ini = $('ainit').value.trim().toUpperCase() || n.split(/\s+/).map(function (w) { return w[0]; }).join('').toUpperCase().slice(0, 3);
    S.roster.push({ name: n, initials: ini, role: $('arole').value }); S.present[n] = true;
    $('aname').value = ''; $('ainit').value = ''; syncRoster(); drawRoster(); changed(); $('aname').focus();
  }
  $('aadd').onclick = addPerson;
  ['aname', 'ainit'].forEach(function (id) { $(id).addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); addPerson(); } }); });

  // ---------- observations (AI off) ----------
  // Single: S.heads = [{title, items}]. Multiple: S.buildings = [{title, items, subs:[names], subItems:{name: items}}].
  // An item is {text, photos, action}; photos is typed as "2-4, 6".
  function newLine() { return { text: '', photos: '', action: '' }; }
  function normHeads() {
    S.heads = (S.heads || []).map(function (h) { return typeof h === 'string' ? { title: h, items: [newLine()] } : h; });
    S.buildings = (S.buildings || []).map(function (b) { b.items = b.items || [newLine()]; b.subs = b.subs || []; b.subItems = b.subItems || {}; b.subs.forEach(function (n) { if (!b.subItems[n]) b.subItems[n] = [newLine()]; }); return b; });
  }
  function fitTa(ta) { ta.style.height = 'auto'; ta.style.height = (ta.scrollHeight + 2) + 'px'; }
  function linesEl(items, label) {
    var wrap = el('div', { class: 'lines' });
    items.forEach(function (it, i) {
      var ta = el('textarea', { class: 'note', rows: '1', placeholder: 'Note', 'aria-label': label + ' note ' + (i + 1) }); ta.value = it.text || '';
      ta.oninput = function () { it.text = ta.value; fitTa(ta); changed(); };
      var ph = el('input', { type: 'text', placeholder: 'Photos, e.g. 2-4, 6', 'aria-label': label + ' photos ' + (i + 1) }); ph.value = it.photos || '';
      ph.oninput = function () { it.photos = ph.value; changed(); };
      var ac = el('input', { type: 'text', class: 'act', placeholder: 'Action item (optional)', 'aria-label': label + ' action item ' + (i + 1) }); ac.value = it.action || '';
      ac.oninput = function () { it.action = ac.value; changed(); };
      var x = el('button', { class: 'x', type: 'button', text: '×', 'aria-label': 'Remove line ' + (i + 1) + ' of ' + label, onclick: function () { items.splice(i, 1); drawHeads(); changed(); } });
      wrap.appendChild(el('div', { class: 'line' }, [ta, el('div', { class: 'line2' }, [ph, ac, x])]));
    });
    wrap.appendChild(el('button', { class: 'btn addline', type: 'button', text: '+ Add a line', onclick: function () { items.push(newLine()); drawHeads(); changed(); } }));
    return wrap;
  }
  function drawHeads() {
    normHeads();
    var sug = $('hsug'); sug.textContent = '';
    var titles = S.heads.map(function (h) { return h.title; });
    SINGLE_SUG.forEach(function (h) {
      if (titles.indexOf(h) >= 0) return;
      sug.appendChild(el('button', { class: 'chip toggle sug', type: 'button', text: '+ ' + h, onclick: function () { S.heads.push({ title: h, items: [newLine()] }); drawHeads(); changed(); } }));
    });
    var list = $('hlist'); list.textContent = '';
    S.heads.forEach(function (h, i) {
      var up = el('button', { class: 'x', type: 'button', text: '↑', 'aria-label': 'Move ' + h.title + ' up', onclick: function () { if (i) { S.heads.splice(i - 1, 0, S.heads.splice(i, 1)[0]); drawHeads(); changed(); } } });
      var x = el('button', { class: 'x', type: 'button', text: '×', 'aria-label': 'Remove ' + h.title, onclick: function () { S.heads.splice(i, 1); drawHeads(); changed(); } });
      list.appendChild(el('div', { class: 'bld' }, [el('div', { class: 'head' }, [el('strong', { class: 'htitle', text: h.title }), el('span', { class: 'grow' }), up, x]), linesEl(h.items, h.title)]));
    });
    var bl = $('blist'); bl.textContent = '';
    S.buildings.forEach(function (b, i) {
      var t = el('input', { type: 'text', value: b.title, 'aria-label': 'Building name' });
      t.onchange = function () { b.title = t.value.trim().toUpperCase() || b.title; t.value = b.title; drawHeads(); changed(); };
      var x = el('button', { class: 'x', type: 'button', text: '×', 'aria-label': 'Remove ' + b.title, onclick: function () { S.buildings.splice(i, 1); drawHeads(); changed(); } });
      var isSite = b.title === 'SITE', kids = [el('div', { class: 'head' }, [t, x])];
      if (!isSite) {
        var chips = el('div', { class: 'chips' });
        SUBS.forEach(function (s) {
          var on = b.subs.indexOf(s) >= 0;
          chips.appendChild(el('button', { class: 'chip toggle' + (on ? ' on' : ''), type: 'button', text: s, 'aria-pressed': String(on), onclick: function () { if (on) b.subs.splice(b.subs.indexOf(s), 1); else { b.subs.push(s); if (!b.subItems[s]) b.subItems[s] = [newLine()]; } b.subs.sort(function (a, c) { return SUBS.indexOf(a) - SUBS.indexOf(c); }); drawHeads(); changed(); } }));
        });
        kids.push(el('div', { class: 'sublabel', text: 'Subheadings' }), chips);
        kids.push(el('div', { class: 'sublabel', text: b.subs.length ? 'General (straight under ' + b.title + ', optional)' : 'Lines' }), linesEl(b.items, b.title));
        b.subs.forEach(function (s) { kids.push(el('div', { class: 'subhead', text: s }), linesEl(b.subItems[s], b.title + ' ' + s)); });
      } else kids.push(linesEl(b.items, 'SITE'));
      bl.appendChild(el('div', { class: 'bld' }, kids));
    });
    [].forEach.call(document.querySelectorAll('#hsingle textarea.note, #hmulti textarea.note'), fitTa);
  }
  function addHead() { var v = $('hnew').value.trim().toUpperCase(); if (!v) return; if (!S.heads.some(function (h) { return h.title === v; })) S.heads.push({ title: v, items: [newLine()] }); $('hnew').value = ''; drawHeads(); changed(); }
  $('hadd').onclick = addHead; $('hnew').addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); addHead(); } });
  function addBld() { var v = $('bnew').value.trim().toUpperCase(); if (!v) v = 'BUILDING ' + (S.buildings.filter(function (b) { return b.title !== 'SITE'; }).length + 1); S.buildings.push({ title: v, items: [newLine()], subs: [], subItems: {} }); $('bnew').value = ''; drawHeads(); changed(); }
  $('badd').onclick = addBld; $('bnew').addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); addBld(); } });

  // ---------- open action items ----------
  function itemText(it) { return [it.text, it.action].filter(Boolean).join(' '); }
  function drawOI() {
    var list = $('oilist'); list.textContent = '';
    S.openItems.forEach(function (it, i) {
      var ta = el('textarea', { 'aria-label': 'Open action item ' + (i + 1) }); ta.value = itemText(it);
      ta.oninput = function () { var sp = splitAction(ta.value); it.text = sp.text; it.action = sp.action; fitTa(ta); changed(); };
      var x = el('button', { class: 'x', type: 'button', text: '×', 'aria-label': 'Remove item ' + (i + 1), onclick: function () { S.openItems.splice(i, 1); drawOI(); changed(); } });
      // Closed + date closed: ticks the Completed box in the report and adds "Closed MM/DD/YYYY".
      var cb = el('input', { type: 'checkbox', 'aria-label': 'Item ' + (i + 1) + ' closed' }); cb.checked = !!it.closed;
      var dt = el('input', { type: 'date', 'aria-label': 'Date item ' + (i + 1) + ' was closed' }); dt.value = it.closedDate || ''; dt.disabled = !it.closed;
      cb.onchange = function () { it.closed = cb.checked; if (it.closed && !it.closedDate) it.closedDate = S.date || new Date().toISOString().slice(0, 10); dt.value = it.closed ? it.closedDate : ''; dt.disabled = !it.closed; row.classList.toggle('closed', it.closed); changed(); };
      dt.oninput = function () { it.closedDate = dt.value; changed(); };
      var closeRow = el('div', { class: 'closerow' }, [el('label', { class: 'check' }, [cb, document.createTextNode('Closed')]), dt]);
      var row = el('div', { class: 'li' + (it.closed ? ' closed' : '') }, [el('div', {}, [el('div', { class: 'sublabel', style: 'margin:0 0 4px', text: 'O' + (i + 1) }), ta, closeRow]), el('div', { class: 'acts' }, [x])]);
      list.appendChild(row);
    });
    if (!S.openItems.length) list.appendChild(el('p', { class: 'hint', text: 'None. Drop in the last report to bring its open items forward.' }));
    fitAll();
  }
  // Action item boxes grow to fit their text: no scroll bars.
  function fitAll() { [].forEach.call(document.querySelectorAll('#oilist textarea, textarea.note'), fitTa); }
  window.addEventListener('resize', function () { clearTimeout(fitAll.t); fitAll.t = setTimeout(fitAll, 100); });
  if (document.fonts && document.fonts.ready) document.fonts.ready.then(function () { fitAll(); });
  // "Note. FIRM to do X." -> note + action (the action starts at the last sentence that reads "... to ...")
  function splitAction(t) {
    t = t.trim(); var parts = t.match(/[^.!?]+[.!?]*/g) || [t];
    for (var i = parts.length - 1; i >= 0; i--) {
      if (/^\s*[A-Z][\w&.\- ]*(\([A-Z]{1,4}\))?\s+to\s+\w/.test(parts[i])) return { text: parts.slice(0, i).join('').trim(), action: parts.slice(i).join('').trim() };
    }
    return { text: t, action: '' };
  }
  $('oiadd').onclick = function () { S.openItems.push({ text: '', action: '' }); drawOI(); changed(); var t = $('oilist').querySelectorAll('textarea'); if (t.length) t[t.length - 1].focus(); };

  // ---------- last report ----------
  var pd = $('prevdrop');
  pd.onclick = function () { $('prevf').click(); };
  pd.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); $('prevf').click(); } });
  ['dragover', 'dragenter'].forEach(function (ev) { pd.addEventListener(ev, function (e) { e.preventDefault(); pd.classList.add('over'); }); });
  ['dragleave', 'drop'].forEach(function (ev) { pd.addEventListener(ev, function (e) { e.preventDefault(); pd.classList.remove('over'); }); });
  pd.addEventListener('drop', function (e) { var f = e.dataTransfer.files[0]; if (f) readPrev(f); });
  $('prevf').onchange = function () { var f = $('prevf').files[0]; if (f) readPrev(f); };
  function readPrev(f) {
    var st = $('previnfo'); st.className = 'status'; st.textContent = 'Reading ' + f.name + ' ...';
    FRPBuild.readPrevious(f, JSZip).then(function (info) {
      var d = info.data || info.legacy, msg = [];
      if (d && d.project && d.project.name) {
        var p = PROJECTS.filter(function (x) { return x.code === d.project.code && x.name === d.project.name; })[0];
        if (!p) { p = { id: 'p' + Date.now(), roster: [], lastPresent: [] }; PROJECTS.push(p); msg.push('new project added'); }
        p.name = d.project.name; p.code = d.project.code || ''; p.number = d.project.number || p.number || ''; p.address = d.project.address || p.address || '';
        p.template = d.template || p.template || 'single';
        p.companies = p.companies || {}; Object.keys(d.companies || {}).forEach(function (k) { if (k !== 'UNS' && d.companies[k]) p.companies[k] = d.companies[k]; });
        (d.roster || []).forEach(function (r) { if (!p.roster.some(function (x) { return x.name === r.name; })) p.roster.push(r); });
        var n = parseInt(d.reportNo, 10) || 0; if (n > (p.last || 0)) p.last = n;
        saveProjects(); S.projId = p.id; selectProject(p.id);
        msg.unshift((p.code ? p.code + ' | ' : '') + p.name + ', report ' + two(d.reportNo));
        msg.push((d.roster || []).length + ' people read');
        if (!info.data) msg.push('older report: check each person\'s role, and the project code and number under Edit project details');
      } else msg.push('no project details found, so only its action items were read');
      var seen = {}; S.openItems = [];
      info.openItems.concat(info.newActions).forEach(function (it) { var k = itemText(it).toLowerCase(); if (!k || seen[k]) return; seen[k] = 1; S.openItems.push({ text: it.text, action: it.action }); });
      msg.push(S.openItems.length + ' open action item' + (S.openItems.length === 1 ? '' : 's') + ' brought forward');
      S.prevName = f.name; st.className = 'status ok'; st.textContent = f.name + ': ' + msg.join('; ') + '.';
      drawOI(); changed();
    }).catch(function () { st.className = 'status bad'; st.textContent = 'Could not read that file as a Word report.'; });
  }

  // ---------- photos ----------
  var photos = []; // {name, blob: () => Promise<Blob>}
  var prepCache = {};
  var drop = $('drop');
  drop.onclick = function () { $('pfiles').click(); };
  drop.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); $('pfiles').click(); } });
  ['dragover', 'dragenter'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); }); });
  ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('over'); }); });
  drop.addEventListener('drop', function (e) { loadFiles([].slice.call(e.dataTransfer.files)); });
  $('pfiles').onchange = function () { loadFiles([].slice.call($('pfiles').files)); $('pfiles').value = ''; };
  function loadFiles(files) {
    var st = $('zipstatus'); if (!files.length) return;
    var zips = files.filter(function (f) { return /\.zip$/i.test(f.name); }), imgs = files.filter(function (f) { return /\.(jpe?g|png)$/i.test(f.name); });
    var keepNotes = photos.length === 0;
    var p = zips.length ? JSZip.loadAsync(zips[0]).then(function (z) {
      var e = Object.keys(z.files).filter(function (n) { return !z.files[n].dir && /\.(jpe?g|png)$/i.test(n) && n.indexOf('__MACOSX') < 0; });
      e.sort(function (a, b) { var na = (a.match(/\((\d+)\)/) || [])[1], nb = (b.match(/\((\d+)\)/) || [])[1]; if (na && nb) return na - nb; return natural(a, b); });
      return e.map(function (n) { return { name: n.split('/').pop(), blob: function () { return z.files[n].async('blob'); } }; });
    }) : Promise.resolve(imgs.sort(function (a, b) { return natural(a.name, b.name); }).map(function (f) { return { name: f.name, blob: function () { return Promise.resolve(f); } }; }));
    st.className = 'status'; st.textContent = 'Reading photos ...';
    p.then(function (list) {
      if (!list.length) { st.className = 'status bad'; st.textContent = 'No JPG or PNG photos found.'; return; }
      photos = list; prepCache = {}; wurls = {};
      if (!keepNotes || S.wnotes.length !== list.length) { S.wnotes = list.map(function (_, i) { return S.wnotes[i] || ''; }); }
      S.removed = (S.removed || []).filter(function (n) { return n <= list.length; });
      st.className = 'status ok'; st.textContent = list.length + ' photos loaded.';
      wcur = 0; drawThumbs(); drawWalk(); changed();
    }).catch(function () { st.className = 'status bad'; st.textContent = 'Could not read those files.'; });
  }
  // Upright (EXIF), long side 1400 px, JPEG. Returns Uint8Array.
  function prep(i) {
    if (prepCache[i]) return prepCache[i];
    return prepCache[i] = photos[i].blob().then(function (b) {
      var bmpP = window.createImageBitmap ? createImageBitmap(b, { imageOrientation: 'from-image' }).catch(function () { return createImageBitmap(b); }) : null;
      return (bmpP || new Promise(function (res, rej) { var im = new Image(); im.onload = function () { res(im); }; im.onerror = rej; im.src = URL.createObjectURL(b); })).then(function (img) {
        var w = img.width, h = img.height, s = Math.min(1, 1400 / Math.max(w, h)), c = document.createElement('canvas');
        c.width = Math.round(w * s); c.height = Math.round(h * s);
        c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
        return new Promise(function (res) { c.toBlob(res, 'image/jpeg', 0.82); });
      }).then(function (jb) { return jb.arrayBuffer(); }).then(function (ab) { return new Uint8Array(ab); });
    });
  }
  // Removed photos (taken out before the report is written) are left out entirely; the rest are numbered in order.
  // n here is the photo's position as loaded (1-based); reportNo(n) is its number in the report.
  function isRemoved(n) { return (S.removed || []).indexOf(n) >= 0; }
  function toggleRemove(n) { S.removed = S.removed || []; if (isRemoved(n)) S.removed.splice(S.removed.indexOf(n), 1); else S.removed.push(n); S.removed.sort(function (a, b) { return a - b; }); drawThumbs(); drawWalk(); changed(); }
  function included() { var out = []; photos.forEach(function (_, i) { if (!isRemoved(i + 1)) out.push(i + 1); }); return out; }
  function reportNo(n) { var k = included().indexOf(n); return k < 0 ? 0 : k + 1; }
  function drawThumbs() {
    var box = $('thumbs'); box.textContent = '';
    photos.forEach(function (ph, i) {
      var n = i + 1, img = el('img', { alt: 'Photo ' + n });
      wurl(i).then(function (u) { img.src = u; });
      var b = el('button', { type: 'button', text: isRemoved(n) ? 'Put back' : 'Remove', 'aria-label': (isRemoved(n) ? 'Put back photo ' : 'Remove photo ') + (reportNo(n) || '') , onclick: function () { toggleRemove(n); } });
      box.appendChild(el('div', { class: 'thumb' + (isRemoved(n) ? ' omit' : '') }, [img, isRemoved(n) ? null : el('span', { class: 'n', text: String(reportNo(n)) }), b]));
    });
  }

  // walkthrough (AI on)
  var wcur = 0, wurls = {}, dict = null, listening = false, pend = null, lastW = [], consumed = 0, target = 'photo';
  function wurl(i) { if (wurls[i]) return Promise.resolve(wurls[i]); return photos[i].blob().then(function (b) { return wurls[i] = URL.createObjectURL(b); }); }
  function wwords(t) { return (t || '').trim().split(/\s+/).filter(Boolean); }
  function drawWalk() {
    $('walk').hidden = !photos.length;
    if (!photos.length) return;
    var s = $('wstrip'); s.textContent = '';
    photos.forEach(function (_, i) { s.appendChild(el('button', { type: 'button', text: isRemoved(i + 1) ? '×' : String(reportNo(i + 1)), 'aria-label': isRemoved(i + 1) ? 'Removed photo' : 'Photo ' + reportNo(i + 1), onclick: function () { wgo(i); } })); });
    wshow(Math.min(wcur, photos.length - 1));
  }
  function wshow(i) {
    if (i < 0 || i >= photos.length) return;
    if (listening && i !== wcur && lastW.length > consumed) { wappend(pend == null ? wcur : pend, lastW.slice(consumed).join(' ')); consumed = lastW.length; }
    if (listening && i !== wcur && lastW.length > 0) pend = i;
    wcur = i; $('wbadge').textContent = isRemoved(i + 1) ? 'Removed' : 'Photo (' + reportNo(i + 1) + ')'; $('wcn').textContent = isRemoved(i + 1) ? '(removed)' : String(reportNo(i + 1)); $('wnote').value = S.wnotes[i] || '';
    $('womit').textContent = isRemoved(i + 1) ? 'Put back in report' : 'Remove from report';
    wurl(i).then(function (u) { if (wcur === i) $('wimg').src = u; });
    if (i + 1 < photos.length) wurl(i + 1);
    $('wprev').disabled = i === 0; $('wnext').disabled = i === photos.length - 1; wstrip();
  }
  function wstrip() {
    var bs = $('wstrip').children;
    for (var i = 0; i < bs.length; i++) bs[i].className = (i === wcur ? 'cur ' : '') + ((S.wnotes[i] || '').trim() ? 'has' : '');
    var c = bs[wcur]; if (c && c.scrollIntoView) c.scrollIntoView({ block: 'nearest', inline: 'center' });
  }
  function wappend(i, text) { text = (text || '').trim(); if (!text) return; S.wnotes[i] = S.wnotes[i] ? S.wnotes[i].replace(/\s+$/, '') + ' ' + text : text; if (i === wcur) $('wnote').value = S.wnotes[i]; wstrip(); changed(); }
  function wgo(i) {
    if (i < 0 || i >= photos.length || i === wcur) return;
    if (listening && dict && target === 'photo') { dict.stop().catch(function () { }).then(function () { wshow(i); try { dict.start().catch(function () { }); } catch (e) { } }); }
    else wshow(i);
  }
  $('wprev').onclick = function () { wgo(wcur - 1); };
  $('wnext').onclick = function () { wgo(wcur + 1); };
  $('womit').onclick = function () { toggleRemove(wcur + 1); };
  document.addEventListener('keydown', function (e) {
    if (!S.ai || !photos.length) return; var t = e.target.tagName; if (t === 'TEXTAREA' || t === 'INPUT' || t === 'SELECT') return;
    if (e.key === 'ArrowRight') { e.preventDefault(); wgo(wcur + 1); }
    if (e.key === 'ArrowLeft') { e.preventDefault(); wgo(wcur - 1); }
  });
  $('wnote').addEventListener('input', function () { S.wnotes[wcur] = $('wnote').value; wstrip(); changed(); });
  (function () {
    var sx = null, st = $('wimg').parentNode;
    st.addEventListener('touchstart', function (e) { sx = e.touches[0].clientX; }, { passive: true });
    st.addEventListener('touchend', function (e) { if (sx == null) return; var dx = e.changedTouches[0].clientX - sx; sx = null; if (Math.abs(dx) > 50) wgo(wcur + (dx < 0 ? 1 : -1)); }, { passive: true });
  })();

  // dictation: the Claude page's dictation capability when present, else the browser's speech recognition
  function setMic(on) {
    listening = on; var b = $('wmic'), pm = on && target === 'photo'; b.textContent = pm ? 'Stop mic' : 'Start mic'; b.className = 'btn' + (pm ? ' rec' : '');
    var nb = $('nmic'), nm = on && target === 'notes'; nb.textContent = nm ? 'Stop' : 'Dictate'; nb.className = 'btn' + (nm ? ' rec' : ''); if (!on && target === 'notes') $('nst').textContent = 'Mic is off.';
    var l = $('wlive'); l.className = 'live' + (on ? ' on' : '');
    if (!on) { pend = null; lastW = []; consumed = 0; l.textContent = 'Mic is off.'; } else l.textContent = 'Listening...';
  }
  function makeDict() {
    var SR = window.SpeechRecognition || window.webkitSpeechRecognition; if (!SR) return null;
    var rec = null, running = false, stopRes = null, cb = { p: [], f: [], s: [] };
    function emit(k, a) { cb[k].forEach(function (f) { f(a); }); }
    return {
      onPartial: function (f) { cb.p.push(f); }, onFinal: function (f) { cb.f.push(f); }, onState: function (f) { cb.s.push(f); },
      start: function () {
        return new Promise(function (res, rej) {
          rec = new SR(); rec.continuous = true; rec.interimResults = true; rec.lang = 'en-US';
          rec.onresult = function (e) { var interim = ''; for (var i = e.resultIndex; i < e.results.length; i++) { var r = e.results[i]; if (r.isFinal) emit('f', { text: r[0].transcript }); else interim += r[0].transcript; } if (interim) emit('p', { text: interim }); };
          rec.onstart = function () { running = true; emit('s', { state: 'listening' }); res(); };
          rec.onerror = function (e) { if (e.error === 'not-allowed' || e.error === 'service-not-allowed') rej({ reason: 'not_granted' }); else emit('s', { state: 'idle', reason: e.error }); };
          rec.onend = function () { running = false; emit('s', { state: 'idle', reason: 'stopped' }); if (stopRes) { stopRes(); stopRes = null; } };
          try { rec.start(); } catch (err) { rej(err); }
        });
      },
      stop: function () { return new Promise(function (res) { if (!rec || !running) { res(); return; } stopRes = res; try { rec.stop(); } catch (e) { res(); } }); }
    };
  }
  var dictP = (window.claude && window.claude.use) ? window.claude.use('dictation').then(function (d) { return d || makeDict(); }).catch(function () { return makeDict(); }) : Promise.resolve(makeDict());
  dictP.then(function (d) {
    dict = d;
    if (!d) { $('wmic').disabled = true; $('nmic').disabled = true; $('nst').textContent = 'Voice input is not available in this browser.'; $('wmst').className = 'status bad'; $('wmst').textContent = 'Voice input is not available in this browser. Use Chrome, or your device keyboard dictation.'; return; }
    d.onPartial(function (p) {
      if (target === 'notes') { $('nst').className = 'status'; $('nst').textContent = p.text; return; }
      if (pend == null) pend = wcur; lastW = wwords(p.text);
      $('wlive').className = 'live on'; $('wlive').textContent = 'Photo ' + (wcur + 1) + ': ' + lastW.slice(consumed).join(' ');
    });
    d.onFinal(function (p) {
      if (target === 'notes') { nappend(p.text); $('nst').textContent = 'Listening...'; return; }
      var i = pend == null ? wcur : pend; wappend(i, wwords(p.text).slice(consumed).join(' ')); pend = null; lastW = []; consumed = 0; $('wlive').textContent = 'Listening...';
    });
    d.onState(function (s) {
      if (s.state === 'listening') setMic(true);
      else { setMic(false); if (s.reason && s.reason !== 'stopped' && s.reason !== 'viewer_stopped') { $('wmst').className = 'status bad'; $('wmst').textContent = 'Mic stopped (' + s.reason + '). Press Start mic to continue.'; } }
    });
  }).catch(function () { });
  function micStart(t, stEl) {
    if (!dict) return; if (listening) { dict.stop().catch(function () { }); return; }
    target = t; stEl.className = 'status'; stEl.textContent = '';
    dict.start().catch(function (err) { var r = (err && (err.reason || err.message)) || String(err); stEl.className = 'status bad'; stEl.textContent = /not_granted/.test(r) ? 'Mic permission was declined. You can still type.' : 'Could not start the mic (' + r + ').'; });
  }
  $('wmic').onclick = function () { micStart('photo', $('wmst')); };
  $('nmic').onclick = function () { micStart('notes', $('nst')); };
  function nappend(t) { t = (t || '').trim(); if (!t) return; t = t.charAt(0).toUpperCase() + t.slice(1); var n = $('notes'); n.value = (n.value && !/\n$/.test(n.value) ? n.value + '\n' : n.value) + t; S.notes = n.value; changed(); }
  $('nclean').onclick = function () {
    var t = $('notes').value.replace(/\b(um+|uh+|er+|you know|i mean)\b[,.]?\s*/gi, '').replace(/[ \t]+/g, ' '), seen = {}, out = [];
    t.split('\n').forEach(function (l) { var k = l.trim().toLowerCase(); if (!k) { out.push(''); return; } if (seen[k]) return; seen[k] = 1; out.push(l.trim().replace(/^[a-z]/, function (m) { return m.toUpperCase(); })); });
    $('notes').value = out.join('\n').replace(/\n{3,}/g, '\n\n'); S.notes = $('notes').value; changed();
  };

  // ---------- report data ----------
  function photoName(n) { var p = proj() || {}; return prefix(S.date) + ' ' + (p.code || 'CODE') + ' Site Photo (' + n + ').jpg'; }
  function reportFile() { var p = proj() || {}; return prefix(S.date) + ' ' + (p.code || 'CODE') + ' Field Report ' + two(S.num || '00') + '.docx'; }
  function attendees() { return S.roster.map(function (a) { return { name: a.name, initials: a.initials, role: a.role, present: !!S.present[a.name] }; }); }
  function baseReport() {
    var p = proj() || { code: '', name: '', number: '' };
    return {
      template: S.tpl, project: { code: p.code, name: p.name, number: p.number, address: p.address || '' },
      reportNo: two(S.num), date: fmtDate(S.date), time: (S.time || '').trim(), weather: (S.weather || '').trim(),
      reportBy: { name: (S.by || '').trim(), initials: (S.byi || '').trim().toUpperCase() },
      companies: companies(), attendees: attendees(), onlyPresent: !!S.onlyPresent,
      sections: [],
      openItems: S.openItems.filter(function (it) { return itemText(it).trim(); }).map(function (it) { var o = { text: it.text, action: it.action, closed: !!it.closed }; if (it.closed) o.closedNote = 'Closed' + (it.closedDate ? ' ' + fmtDate(it.closedDate) : ''); return o; }),
      photos: included().map(function (_, k) { return { n: k + 1, file: 'photos/' + photoName(k + 1) }; })
    };
  }
  function parsePhotos(t) {
    var out = []; String(t || '').split(/[,;\s]+/).forEach(function (p) { var m = p.match(/^(\d+)(?:-(\d+))?$/); if (!m) return; var a = +m[1], b = m[2] ? +m[2] : a; for (var n = Math.min(a, b); n <= Math.max(a, b) && n - a < 200; n++) out.push(n); });
    return out;
  }
  // Lines typed on the page become report items; a heading with no typed lines gets one empty bullet.
  function formItems(items) {
    var out = (items || []).filter(function (it) { return (it.text || '').trim() || (it.action || '').trim() || (it.photos || '').trim(); }).map(function (it) {
      var o = { text: (it.text || '').trim() }, ph = parsePhotos(it.photos); if (ph.length) o.photos = ph; if ((it.action || '').trim()) o.action = it.action.trim(); return o;
    });
    return out;
  }
  function formSections() {
    normHeads();
    var e = function (items) { var f = formItems(items); return f.length ? f : [{ text: '' }]; };
    if (S.tpl === 'single') return S.heads.map(function (h) { return { title: h.title, items: e(h.items) }; });
    return S.buildings.map(function (b) {
      if (b.title === 'SITE' || !b.subs.length) return { title: b.title, items: e(b.items) };
      return { title: b.title, items: formItems(b.items), subsections: b.subs.map(function (s) { return { title: s, items: e(b.subItems[s]) }; }) };
    });
  }
  function missing() {
    var m = [], p = proj();
    if (!p) m.push('a project'); if (!S.num) m.push('the report number'); if (!S.date) m.push('the visit date'); if (!S.by) m.push('who the report is by');
    if (!S.roster.some(function (a) { return S.present[a.name]; })) m.push('who was present');
    return m;
  }

  // ---------- brief (AI on) ----------
  function brief() {
    var p = proj() || {}, R = baseReport(), L = [];
    var rules = DEFAULT_RULES.replace(/\{FIRM\}/g, FIRM);
    L.push('Need a new field report. Everything for it is in this zip. Read this brief first, then follow "01 PROCEDURE - how to build the report.md".', '');
    L.push('Project: ' + (p.name ? (p.code ? p.code + ' | ' : '') + p.name + (p.number ? ', Project #' + p.number : '') : '[choose a project]'));
    if (p.address) L.push('Address: ' + p.address);
    L.push('Template: ' + (S.tpl === 'multi' ? 'Multiple buildings' : 'Single building'));
    L.push('Report number: ' + (two(S.num) || '[report number]'));
    L.push('Date/time: ' + ([fmtDate(S.date), S.time].filter(Boolean).join(' / ') || '[date]'));
    L.push('Weather: ' + (S.weather || '[weather]'));
    L.push('Report by: ' + (S.by ? S.by + (S.byi ? ' (' + S.byi.toUpperCase() + ')' : '') : '[name]'));
    L.push('Word file name: ' + reportFile(), '');
    L.push('Present at site (already in report-start.json; do not change):');
    var any = false;
    ROLES.forEach(function (r) {
      var ps = R.attendees.filter(function (a) { return a.role === r[0]; }); if (!ps.length) return; any = true;
      L.push('- ' + r[1] + (R.companies[r[0]] ? ' (' + R.companies[r[0]] + ')' : '') + ': ' + ps.map(function (a) { return a.name + (a.initials ? ' (' + a.initials + ')' : '') + (a.present ? '' : ' [not present]'); }).join(', '));
    });
    if (!any) L.push('- [none listed]');
    L.push('');
    L.push('Open action items from previous reports (items marked closed are done; ask me whether each of the others was closed, and when):');
    if (R.openItems.length) R.openItems.forEach(function (it, i) { L.push('O' + (i + 1) + '. ' + itemText(it) + (it.closed ? ' [' + it.closedNote + ']' : '')); }); else L.push('- none');
    L.push('');
    var inc = included(), n = inc.length;
    L.push('Photos: ' + (n ? n + ' photos in the "photos" folder, numbered Photo (1) to Photo (' + n + '). My photo notes use these numbers.' : 'none.'));
    L.push('');
    L.push('Standing rules:'); L.push(rules); L.push('');
    L.push('My notes:'); L.push((S.notes || '').trim() || '[notes]');
    var pn = []; inc.forEach(function (orig, k) { var t = (S.wnotes[orig - 1] || '').trim().replace(/\s+/g, ' '); if (t) pn.push('Photo (' + (k + 1) + '): ' + t); });
    if (pn.length) { L.push('', 'My photo notes:'); L.push(pn.join('\n')); }
    return L.join('\n');
  }

  // ---------- summary (AI off) ----------
  function drawSummary() {
    var u = $('sum'); u.textContent = ''; var p = proj(), R = baseReport();
    var heads = S.tpl === 'single' ? S.heads.length : S.buildings.length;
    [p ? (p.code + ' | ' + p.name + ', report ' + two(S.num || '?')) : 'No project chosen',
      (S.tpl === 'multi' ? 'Multiple buildings' : 'Single building') + ' template' + (S.ai ? '' : ', ' + heads + ' heading' + (heads === 1 ? '' : 's')),
      R.attendees.filter(function (a) { return a.present; }).length + ' people present',
      R.openItems.length + ' open action item' + (R.openItems.length === 1 ? '' : 's') + (R.openItems.some(function (o) { return o.closed; }) ? ' (' + R.openItems.filter(function (o) { return o.closed; }).length + ' closed)' : ''),
      included().length + ' photo' + (included().length === 1 ? '' : 's') + ((S.removed || []).length ? ' (' + S.removed.length + ' removed)' : ''),
      S.ai ? ((S.notes || '').trim() ? 'Notes added' : 'No notes yet') + ', ' + pnCount() + ' photo note' + (pnCount() === 1 ? '' : 's') : null
    ].forEach(function (t) { if (t) u.appendChild(el('li', { text: t })); });
  }

  function pnCount() { return included().filter(function (n) { return (S.wnotes[n - 1] || '').trim(); }).length; }
  function render() { drawSummary(); }
  function changed() { saveDraft(); render(); }

  // ---------- files ----------
  function fetchBin(path) { return fetch(path).then(function (r) { if (!r.ok) throw new Error(path); return r.arrayBuffer(); }); }
  function fetchText(path) { return fetch(path).then(function (r) { if (!r.ok) throw new Error(path); return r.text(); }); }
  // Templates come from templates.js (base64), so the page works where .dotx files cannot be served.
  function tplBytes(t) {
    var b64 = window.FRPB_TEMPLATES && window.FRPB_TEMPLATES[t === 'multi' ? 'multi' : 'single'];
    if (!b64) return Promise.reject(new Error('templates.js did not load'));
    var bin = atob(b64), u8 = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    return Promise.resolve(u8);
  }
  function saveBlob(name, blob) {
    function anchor() { var u = URL.createObjectURL(blob), a = document.createElement('a'); a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(function () { URL.revokeObjectURL(u); }, 4000); }
    if (window.claude && window.claude.use) return window.claude.use('downloads').then(function (d) { if (d) return d.save({ filename: name, data: blob }); anchor(); }).catch(function () { anchor(); });
    anchor(); return Promise.resolve();
  }
  function allPhotos(progress) {
    var out = {}, i = 0;
    var inc = included();
    function next() { if (i >= inc.length) return Promise.resolve(out); var k = i++; return prep(inc[k] - 1).then(function (u8) { out[k + 1] = u8; if (progress) progress(i, inc.length); return next(); }); }
    return next();
  }
  function remember() { var p = proj(), n = parseInt(S.num, 10); if (p) { if (n > (p.last || 0)) p.last = n; p.lastPresent = S.roster.map(function (a) { return a.name; }); saveProjects(); } }

  $('export').onclick = function () {
    var msg = $('xmsg'), w = $('xwarn'); w.textContent = ''; msg.style.color = '';
    var m = missing(); if (m.length) { msg.style.color = 'var(--warn)'; msg.textContent = 'Still needed: ' + m.join(', ') + '.'; return; }
    $('export').disabled = true; msg.textContent = 'Preparing photos ...';
    var R = baseReport(); R.sections = formSections();
    Promise.all([tplBytes(S.tpl), allPhotos(function (a, b) { msg.textContent = 'Preparing photos ... ' + a + ' of ' + b; })]).then(function (r) {
      msg.textContent = 'Building the Word file ...';
      return FRPBuild.build(R, r[0], r[1], JSZip);
    }).then(function (res) {
      res.warnings.forEach(function (t) { w.appendChild(el('li', { text: t })); });
      return saveBlob(reportFile(), new Blob([res.data], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' })).then(function () { remember(); msg.textContent = 'Saved ' + reportFile() + '.'; });
    }).catch(function (e) { msg.style.color = 'var(--warn)'; msg.textContent = 'Could not build the Word file' + (e && e.message ? ' (' + e.message + ')' : '') + '.'; })
      .then(function () { $('export').disabled = false; });
  };

  $('pack').onclick = function () {
    var msg = $('toast'); msg.style.color = '';
    var m = missing(); if (m.length) { msg.style.color = 'var(--warn)'; msg.textContent = 'Still needed: ' + m.join(', ') + '.'; return; }
    if (!(S.notes || '').trim() && !S.wnotes.some(function (t) { return (t || '').trim(); })) { msg.style.color = 'var(--warn)'; msg.textContent = 'Add your notes or photo notes first.'; return; }
    $('pack').disabled = true; msg.textContent = 'Preparing photos ...';
    var out = new JSZip(), R = baseReport();
    out.file('00 BRIEF - read first.txt', brief());
    out.file('01 PROCEDURE - how to build the report.md', PROCEDURE);
    out.file('report-start.json', JSON.stringify(R, null, 2));
    Promise.all([fetchText('build-report.js'), fetchText('lib/jszip.min.js'), tplBytes('single'), tplBytes('multi'),
      allPhotos(function (a, b) { msg.textContent = 'Preparing photos ... ' + a + ' of ' + b; })]).then(function (r) {
      out.file('tools/build-report.js', r[0]); out.file('tools/lib/jszip.min.js', r[1]);
      out.file('tools/templates/single-building.dotx', r[2]); out.file('tools/templates/multiple-buildings.dotx', r[3]);
      Object.keys(r[4]).forEach(function (n) { out.file('photos/' + photoName(n), r[4][n]); });
      msg.textContent = 'Building the package ...';
      return out.generateAsync({ type: 'blob', compression: 'STORE' });
    }).then(function (blob) {
      var p = proj() || {}, name = prefix(S.date) + ' ' + (p.code || 'CODE') + ' Field Report ' + two(S.num) + ' package.zip';
      return saveBlob(name, blob).then(function () { remember(); msg.textContent = 'Saved ' + name + '. Attach it in a Claude chat.'; });
    }).catch(function (e) { msg.style.color = 'var(--warn)'; msg.textContent = 'Could not build the package' + (e && e.message ? ' (' + e.message + ')' : '') + '.'; })
      .then(function () { $('pack').disabled = false; });
  };

  // ---------- settings, session, clear ----------
  function mvClose() { $('mvdrop').hidden = true; $('mvmenu').setAttribute('aria-expanded', 'false'); }
  $('mvmenu').onclick = function (e) { e.stopPropagation(); var d = $('mvdrop'); d.hidden = !d.hidden; $('mvmenu').setAttribute('aria-expanded', String(!d.hidden)); };
  document.addEventListener('click', function (e) { if (!$('mvdrop').hidden && !$('mvdrop').contains(e.target)) mvClose(); });
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') mvClose(); });
  $('mvcopy').onclick = function () {
    var t = 'FRB4:' + btoa(unescape(encodeURIComponent(JSON.stringify({ s: S, projects: PROJECTS })))), b = $('mvcopy');
    $('mvbox').value = t;
    try { navigator.clipboard.writeText(t).then(function () { b.textContent = 'Copied'; setTimeout(function () { b.textContent = 'Copy session'; mvClose(); }, 1200); }, function () { mvClose(); $('mvpanel').hidden = false; $('mvbox').select(); }); } catch (e) { mvClose(); $('mvpanel').hidden = false; }
  };
  $('mvopen').onclick = function () { mvClose(); var p = $('mvpanel'); p.hidden = !p.hidden; if (!p.hidden) $('mvbox').focus(); };
  $('mvload').onclick = function () {
    var m = $('mvmsg');
    try {
      var t = $('mvbox').value.trim(); if (t.indexOf('FRB4:') !== 0) throw new Error();
      var d = JSON.parse(decodeURIComponent(escape(atob(t.slice(5)))));
      (d.projects || []).forEach(function (np) { var f = PROJECTS.filter(function (x) { return x.id === np.id; })[0]; if (!f) PROJECTS.push(np); else (np.roster || []).forEach(function (r) { if (!f.roster.some(function (x) { return x.name === r.name; })) f.roster.push(r); }); });
      saveProjects(); var b = blank(); Object.keys(b).forEach(function (k) { if (d.s && d.s[k] != null) S[k] = d.s[k]; });
      init(); m.style.color = ''; m.textContent = 'Loaded. ' + (photos.length ? '' : 'Load the photos again to see your photo notes.');
    } catch (e) { m.style.color = 'var(--warn)'; m.textContent = 'That does not look like a copied session.'; }
  };
  $('clear').onclick = function () {
    var keep = { ai: S.ai, by: S.by, byi: S.byi };
    S = blank(); Object.keys(keep).forEach(function (k) { S[k] = keep[k]; });
    photos = []; prepCache = {}; wurls = {}; $('zipstatus').className = 'status'; $('zipstatus').textContent = 'No photos loaded.'; $('previnfo').className = 'status'; $('previnfo').textContent = 'No report loaded.';
    $('xwarn').textContent = ''; $('xmsg').textContent = ''; $('toast').textContent = '';
    init();
  };

  function init() {
    if (S.site !== undefined) { if (S.site !== false && !S.buildings.some(function (b) { return b.title === 'SITE'; })) S.buildings.unshift({ title: 'SITE', subs: [] }); delete S.site; }
    fillFields(); renderProjects(); suggestNum(); applyMode(); drawTpl(); drawRoster(); drawOI(); drawThumbs(); render();
  }
  init();
  window.FRPB_DEFAULTS = { rules: DEFAULT_RULES, procedure: PROCEDURE };
})();
