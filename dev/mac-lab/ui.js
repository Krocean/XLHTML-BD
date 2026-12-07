// osascript -l JavaScript dev/mac-lab/ui.js <app name> dump|dismiss|state|macros enable|disable
// (from the Mac lab of PPHTML-BD, with the name of the program as the first argument)
// dump: list the windows of the program and the controls and text in them.
// dismiss: press one control that moves a first-run, sales or privacy sheet along without signing in,
// buying, starting a trial or sending optional data. "Accept" is pressed only to confirm the privacy
// choice "No, don't send optional data" once that is selected. Close button only when nothing else fits.
function run(argv) {
  const appName = argv[0] || 'Microsoft Excel';
  const mode = argv[1] || 'dump';
  argv = argv.slice(1);
  const se = Application('System Events');
  const out = [];
  let p;
  try { p = se.processes.byName(appName); p.name(); } catch (e) { return appName + ' is not running'; }
  // Only dialogs are read in full: the slide show window holds the whole page of a content block, which took
  // System Events 15 minutes to list (run 14).
  const isDialog = (w) => { try { return /Dialog/.test(w.subrole()); } catch (e) { return false; } };
  const shallow = (w) => {
    const els = [];
    for (const kind of ['buttons', 'staticTexts', 'sheets']) { try { els.push(...w[kind]()); } catch (e) { /* none */ } }
    return els;
  };
  if (mode === 'show') {
    // Start the slide show the way a person does: menu bar "Slide Show" > "Play from Start".
    try {
      const bar = p.menuBars[0];
      const item = bar.menuBarItems().find((m) => /slide show/i.test(m.name()));
      const entry = item.menus[0].menuItems().find((m) => { try { return /play from start|from beginning/i.test(m.name()); } catch (e) { return false; } });
      entry.click();
      return 'clicked menu: ' + item.name() + ' > ' + entry.name();
    } catch (e) { return 'menu failed: ' + e; }
  }
  if (mode === 'menu') {
    // Click a menu entry the way a person does: menu Tools Macro Macros  (each name: start of the title).
    try {
      let items = p.menuBars[0].menuBarItems();
      let hit = null;
      const path = [];
      for (const want of argv.slice(1)) {
        const re = new RegExp('^' + want, 'i');
        hit = items.find((m) => { try { return re.test(m.name() || ''); } catch (e) { return false; } });
        if (!hit) return 'menu: no entry "' + want + '" after ' + path.join(' > ') + ' (there: ' + items.map((m) => { try { return m.name(); } catch (e) { return '?'; } }).join(', ').slice(0, 400) + ')';
        path.push(hit.name());
        try { items = hit.menus[0].menuItems(); } catch (e) { items = []; }
      }
      hit.click();
      return 'clicked menu: ' + path.join(' > ');
    } catch (e) { return 'menu failed: ' + e; }
  }
  if (mode === 'press') {
    // Press the first button whose text fits (press '^run$').
    const re = new RegExp(argv[1], 'i');
    for (const w of p.windows()) {
      let els = [];
      try { els = isDialog(w) ? w.entireContents() : shallow(w); } catch (e) { continue; }
      for (const el of els) {
        let role = '', text = '';
        try { role = el.role(); } catch (e) { continue; }
        if (role !== 'AXButton') continue;
        for (const k of ['name', 'title', 'description']) { try { const v = el[k](); if (v && typeof v === 'string') { text = v; break; } } catch (e) { /* none */ } }
        if (re.test(text)) { el.click(); return 'pressed: ' + text; }
      }
    }
    return 'pressed: nothing';
  }
  if (mode === 'texts') {
    // Every text of the dialogs in full (the message of a macro).
    for (const w of p.windows()) {
      if (!isDialog(w)) continue;
      let els = [];
      try { els = w.entireContents(); } catch (e) { continue; }
      for (const el of els) {
        try { if (el.role() !== 'AXStaticText' && el.role() !== 'AXTextArea' && el.role() !== 'AXTextField') continue; } catch (e) { continue; }
        for (const k of ['value', 'name', 'title', 'description']) { try { const v = el[k](); if (v && typeof v === 'string') { out.push(v); break; } } catch (e) { /* none */ } }
      }
    }
    return out.join('\n---\n');
  }
  if (mode === 'macros') {
    // The macro warning of a .pptm with a VBA project: press "Enable Macros" or "Disable Macros" (argv[1]).
    const want = new RegExp('^' + (argv[1] === 'enable' ? 'enable' : 'disable') + ' macros', 'i');
    const seen = [];
    for (const w of p.windows()) {
      let els = [];
      try { els = isDialog(w) ? w.entireContents() : shallow(w); } catch (e) { continue; }
      for (const el of els) {
        let role = '', text = '';
        try { role = el.role(); } catch (e) { continue; }
        for (const k of ['name', 'title', 'description']) { try { const v = el[k](); if (v && typeof v === 'string') { text = v; break; } } catch (e) { /* none */ } }
        if (role === 'AXStaticText' || role === 'AXButton') seen.push(`${role}: ${text.slice(0, 140)}`);
        if (role === 'AXButton' && want.test(text)) { el.click(); return seen.concat('clicked: ' + text).join('\n'); }
      }
    }
    return seen.concat('clicked: nothing').join('\n');
  }
  if (mode === 'state') {
    // "dialog" while a first-run, sales or privacy sheet is up (they are windows with the dialog subrole).
    const kinds = p.windows().map((w) => { try { return w.subrole(); } catch (e) { return ''; } });
    return kinds.some((k) => /Dialog/.test(k)) ? 'dialog' : 'clear ' + kinds.join(',');
  }
  const label = (el) => {
    const parts = [];
    for (const k of ['name', 'title', 'description']) {
      try { const v = el[k](); if (v && typeof v === 'string' && !parts.includes(v)) parts.push(v); } catch (e) { /* no such attribute */ }
    }
    return parts.join(' | ');
  };
  const never = /buy|trial|subscribe|purchase|start|pay|upgrade|sign up|sign in|create|agree|allow|yes, send|yes\b/i;
  const ranks = [
    /read-only/i,                                     // "Skip to read-only mode", "Continue to read-only mode"
    /don.t send|do not send/i,                        // the privacy choice that sends nothing optional
    /^(next|done|continue|ok|got it|close)\b/i,       // move the sheet along
    /not now|maybe later|later|no thanks|skip|dismiss|cancel/i,
  ];
  const candidates = [];
  const wins = p.windows();
  out.push(`${wins.length} window(s)`);
  for (const w of wins) {
    out.push('window: ' + label(w) + (isDialog(w) ? ' (dialog)' : ''));
    let els = [];
    try { els = isDialog(w) ? w.entireContents() : shallow(w); } catch (e) { out.push('  (contents not readable: ' + e + ')'); }
    const controls = [];
    for (const el of els) {
      let role = '';
      try { role = el.role(); } catch (e) { continue; }
      if (!/AXButton|AXLink|AXCheckBox|AXRadioButton|AXStaticText/.test(role)) continue;
      const text = label(el);
      if (role === 'AXStaticText') { if (text) out.push(`  text: ${text.slice(0, 120)}`); continue; }
      let selected = false;
      if (role === 'AXRadioButton' || role === 'AXCheckBox') { try { selected = el.value() === 1; } catch (e) { /* none */ } }
      out.push(`  ${role}${selected ? ' (selected)' : ''}: ${text}`);
      controls.push({ role, text, selected, el });
    }
    const noSendChosen = controls.some((c) => c.selected && /don.t send|do not send/i.test(c.text));
    for (const c of controls) {
      if (!c.text || c.selected || /close button|zoom|minimize|full screen|arrow button|page button/i.test(c.text)) continue;
      if (/^accept\b/i.test(c.text)) {
        if (noSendChosen) candidates.push({ rank: 2, el: c.el, text: c.text });
        continue;
      }
      if (never.test(c.text)) continue;
      const rank = ranks.findIndex((re) => re.test(c.text));
      if (rank >= 0) candidates.push({ rank, el: c.el, text: c.text });
    }
  }
  if (mode !== 'dismiss') return out.join('\n');
  candidates.sort((a, b) => a.rank - b.rank);
  let clicked = '';
  for (const c of candidates) {
    try { c.el.click(); clicked = c.text; break; } catch (e) { out.push('  click failed: ' + c.text + ': ' + e); }
  }
  if (!clicked && wins.length) {
    try { wins[0].buttons.whose({ subrole: 'AXCloseButton' })[0].click(); clicked = 'window close button'; } catch (e) { out.push('close button failed: ' + e); }
  }
  out.push('clicked: ' + (clicked || 'nothing'));
  return out.join('\n');
}
