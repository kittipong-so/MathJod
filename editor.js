/**
 * MathJod - equation editor dialog.
 * Expects catalog.js, Office.js and MathLive to be loaded by editor.html.
 */
const { GREEK, SYMBOL_GROUPS, TEMPLATES, STRUCTURES, searchCatalog, fillEmptyCells } = window.MathJodCatalog;

const RECENT_KEY = 'mathjod_recent';
const DRAFT_KEY = 'mathjod_draft'; // also written by app.js when an insert fails
const MAX_RECENT = 12;
const EMPTY_BOX = '\\placeholder{}';

const $ = (id) => document.getElementById(id);
const mathField = $('mathField');
const latexInput = $('latexInput');
const latexError = $('latexError');
const btnInsert = $('btnInsert');
const btnInsertText = $('btnInsertText');
const btnCancel = $('btnCancel');
const dialogNotice = $('dialogNotice');
const searchInput = $('searchInput');
const searchResults = $('searchResults');

let isEditing = false;
let initialValue = '';
let ready = false;
let emptyBoxesAccepted = false;
let escapeArmed = false;
let noticeTimer = null;

/* ---------- Storage (may be blocked inside Office iframes) ---------- */

function loadJson(key, fallback) {
  try {
    return JSON.parse(localStorage.getItem(key)) ?? fallback;
  } catch (_) {
    return fallback;
  }
}

function saveJson(key, value) {
  try {
    if (value === null) localStorage.removeItem(key);
    else localStorage.setItem(key, JSON.stringify(value));
  } catch (_) {}
}

/* ---------- Notices ---------- */

function showNotice(msg, type = 'error', duration = 6000) {
  clearTimeout(noticeTimer);
  dialogNotice.textContent = msg;
  dialogNotice.className = `dialog-notice ${type}`;
  dialogNotice.style.display = 'block';
  noticeTimer = setTimeout(hideNotice, duration);
}

function hideNotice() {
  dialogNotice.style.display = 'none';
}

/* ---------- Keeping the canvas and the LaTeX box in sync ---------- */

function onEquationChanged() {
  if (!ready) return;
  emptyBoxesAccepted = false;
  escapeArmed = false;
  if (document.activeElement !== latexInput) {
    latexInput.value = mathField.value;
    latexError.textContent = '';
  }
  // Keep a draft so closing the window by accident does not lose a new equation.
  if (!isEditing) saveJson(DRAFT_KEY, mathField.value.trim() || null);
}

latexInput.addEventListener('input', () => {
  if (!ready) return;
  mathField.setValue(latexInput.value, { silenceNotifications: true });
  const error = (mathField.errors || [])[0];
  latexError.textContent = error
    ? (error.code === 'unknown-command' ? `Unknown command: ${error.arg}` : 'This LaTeX is not complete yet.')
    : '';
  onEquationChanged();
});

/* ---------- Inserting ---------- */

function insertLatex(latex) {
  if (!ready) return;
  mathField.insert(latex, { selectionMode: 'placeholder', focus: true, scrollIntoView: true });
  onEquationChanged();
}

function typeText() {
  if (mathField.selectionIsCollapsed) {
    mathField.executeCommand(['switchMode', mathField.mode === 'text' ? 'math' : 'text']);
    mathField.focus();
  } else {
    insertLatex('\\text{#0}');
  }
}

/**
 * Add/remove a matrix row or column, then show boxes in the new cells.
 * Worked out on a hidden copy so the canvas changes once and a single undo reverts it.
 */
function modifyMatrix(action) {
  if (!ready) return;
  const scratch = $('scratchField');
  const marker = '\\clubsuit';
  scratch.value = mathField.value;
  const before = scratch.value;
  scratch.selection = mathField.selection;
  scratch.executeCommand(action);

  // Outside a matrix MathLive either does nothing or splits the whole equation into lines.
  const splitLines = scratch.value.includes('\\displaylines') && !before.includes('\\displaylines');
  if (scratch.value === before || splitLines) {
    showNotice('Click inside a matrix first, then add or remove rows and columns.', 'info');
    mathField.focus();
    return;
  }

  let selection = { ranges: [[scratch.position, scratch.position]] };
  if (action.startsWith('add')) {
    // Mark the cursor's new cell so its box can be selected after filling the others.
    scratch.insert(marker);
    scratch.value = fillEmptyCells(scratch.value);
    for (let i = 1; i <= scratch.lastOffset; i++) {
      if (scratch.getValue(i - 1, i, 'latex').trim() === marker) {
        selection = { ranges: [[i - 1, i]] };
        break;
      }
    }
  }
  // Moving the cursor stops MathLive merging consecutive edits into one undo step.
  mathField.executeCommand('moveToMathfieldEnd');
  mathField.setValue(scratch.value.replace(marker, EMPTY_BOX), { silenceNotifications: true });
  mathField.selection = selection;
  mathField.focus();
  onEquationChanged();
}

/* ---------- Generated buttons ---------- */

/** Catalog latex -> latex suitable for a small preview. */
function previewLatex(latex) {
  return latex.replace(/#[@0?]/g, '\\square ').replace(/^\^/, '\\square^');
}

function mathPreview(latex) {
  const span = document.createElement('math-span');
  span.textContent = latex;
  span.setAttribute('aria-hidden', 'true');
  return span;
}

function catalogButton([latex, name, , typed], className = 'tool-btn') {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = className;
  btn.title = typed ? `${name} (type ${typed})` : name;
  btn.setAttribute('aria-label', name);
  btn.append(mathPreview(previewLatex(latex)));
  btn.addEventListener('click', () => insertLatex(latex));
  return btn;
}

function buildPanels() {
  $('tab-greek').append(...GREEK.map((e) => catalogButton(e)));

  for (const [group, entries] of Object.entries(SYMBOL_GROUPS)) {
    const row = document.createElement('div');
    row.className = 'symbol-group';
    const label = document.createElement('span');
    label.className = 'panel-label';
    label.textContent = group;
    row.append(label, ...entries.map((e) => catalogButton(e)));
    $('tab-symbols').append(row);
  }

  for (const entry of TEMPLATES) {
    const btn = catalogButton(entry, 'tool-btn template-btn');
    const caption = document.createElement('span');
    caption.className = 'template-name';
    caption.textContent = entry[1];
    btn.append(caption);
    $('tab-templates').append(btn);
  }

  const structure = (name) => STRUCTURES.find((e) => e[1] === name);
  $('matrixExtras').append(
    catalogButton(structure('Piecewise / cases')),
    catalogButton(structure('Aligned steps'))
  );
}

function renderRecent() {
  const panel = $('tab-recent');
  const recent = loadJson(RECENT_KEY, []);
  panel.replaceChildren();
  if (!recent.length) {
    const empty = document.createElement('span');
    empty.className = 'panel-empty';
    empty.textContent = 'Equations you insert will appear here so you can reuse them.';
    panel.append(empty);
    return;
  }
  panel.append(...recent.map((latex) => catalogButton([latex, latex], 'tool-btn template-btn')));
}

function rememberRecent(latex) {
  const recent = loadJson(RECENT_KEY, []).filter((l) => l !== latex);
  saveJson(RECENT_KEY, [latex, ...recent].slice(0, MAX_RECENT));
}

/* ---------- Search ---------- */

let activeResult = 0;

function closeSearch() {
  searchResults.hidden = true;
  searchInput.setAttribute('aria-expanded', 'false');
  searchInput.removeAttribute('aria-activedescendant');
}

function highlightResult(index) {
  const items = [...searchResults.querySelectorAll('[role=option]')];
  if (!items.length) return;
  activeResult = (index + items.length) % items.length;
  items.forEach((el, i) => el.setAttribute('aria-selected', String(i === activeResult)));
  items[activeResult].scrollIntoView({ block: 'nearest' });
  searchInput.setAttribute('aria-activedescendant', items[activeResult].id);
}

function renderSearch() {
  const query = searchInput.value;
  searchResults.replaceChildren();
  if (!query.trim()) return closeSearch();

  const found = searchCatalog(query);
  found.forEach((entry, i) => {
    const [latex, name, , typed] = entry;
    const row = document.createElement('div');
    row.id = `result-${i}`;
    row.className = 'search-result';
    row.setAttribute('role', 'option');
    const preview = document.createElement('span');
    preview.className = 'result-preview';
    preview.append(mathPreview(previewLatex(latex)));
    const label = document.createElement('span');
    label.className = 'result-name';
    label.textContent = name;
    row.append(preview, label);
    if (typed) {
      const hint = document.createElement('span');
      hint.className = 'result-hint';
      hint.append('type ');
      const key = document.createElement('kbd');
      key.textContent = typed;
      hint.append(key);
      row.append(hint);
    }
    row.addEventListener('mousedown', (e) => e.preventDefault());
    row.addEventListener('click', () => chooseResult(latex));
    searchResults.append(row);
  });
  if (!found.length) {
    const none = document.createElement('div');
    none.className = 'search-none';
    none.textContent = 'No match. Try a word like "root", "integral" or "arrow".';
    searchResults.append(none);
  }
  searchResults.hidden = false;
  searchInput.setAttribute('aria-expanded', 'true');
  highlightResult(0);
}

function chooseResult(latex) {
  searchInput.value = '';
  closeSearch();
  insertLatex(latex);
}

searchInput.addEventListener('input', renderSearch);
searchInput.addEventListener('focus', renderSearch);
searchInput.addEventListener('blur', closeSearch);
searchInput.addEventListener('keydown', (e) => {
  if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
    e.preventDefault();
    highlightResult(activeResult + (e.key === 'ArrowDown' ? 1 : -1));
  } else if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey) {
    e.preventDefault();
    const entry = searchCatalog(searchInput.value)[activeResult];
    if (entry) chooseResult(entry[0]);
  }
});

/* ---------- Ribbon ---------- */

// Toolbar clicks must not steal focus, or the selection to wrap would be lost.
document.querySelectorAll('#ribbon, .editor-label').forEach((bar) => {
  bar.addEventListener('mousedown', (e) => {
    if (e.target.closest('button')) e.preventDefault();
  });
});

document.querySelectorAll('.tab-btn').forEach((tabBtn) => {
  tabBtn.addEventListener('click', () => {
    if (tabBtn.dataset.tab === 'tab-recent') renderRecent();
    document.querySelectorAll('.tab-btn').forEach((b) => b.classList.toggle('active', b === tabBtn));
    document.querySelectorAll('.ribbon-panel').forEach((p) => p.classList.toggle('active', p.id === tabBtn.dataset.tab));
  });
});

document.querySelectorAll('[data-arg]').forEach((btn) => {
  btn.addEventListener('click', () => insertLatex(btn.dataset.arg));
});
document.querySelectorAll('[data-matrix-action]').forEach((btn) => {
  btn.addEventListener('click', () => modifyMatrix(btn.dataset.matrixAction));
});
document.querySelectorAll('[data-action]').forEach((btn) => {
  btn.addEventListener('click', () => {
    if (!ready) return;
    mathField.executeCommand(btn.dataset.action);
    mathField.focus();
    onEquationChanged();
  });
});
document.querySelectorAll('[data-color], [data-bgcolor]').forEach((btn) => {
  btn.addEventListener('click', () => {
    if (!ready) return;
    const { color, bgcolor } = btn.dataset;
    mathField.applyStyle(color ? { color } : { backgroundColor: bgcolor });
    mathField.focus();
    onEquationChanged();
  });
});
$('btnText').addEventListener('click', typeText);

/* ---------- Talking to the task pane ---------- */

/** Send over every channel available; the hub ignores duplicates by timestamp. */
function sendToParent(action, latex = '') {
  const payload = JSON.stringify({ action, latex, timestamp: Date.now() });
  const attempt = (label, fn) => {
    try {
      fn();
    } catch (err) {
      console.warn(`${label} failed:`, err);
    }
  };

  attempt('messageParent', () => window.Office?.context?.ui?.messageParent?.(payload));
  attempt('postMessage', () => {
    if (window.opener) window.opener.postMessage(payload, '*');
    if (window.parent && window.parent !== window) window.parent.postMessage(payload, '*');
  });
  attempt('BroadcastChannel', () => {
    const channel = new BroadcastChannel('mathtype_bridge_channel');
    channel.postMessage(payload);
    channel.close();
  });
  attempt('localStorage bridge', () => localStorage.setItem('mathtype_dialog_bridge', payload));

  if (action === 'cancel') {
    setTimeout(() => attempt('close', () => window.close()), 150);
  }
}

function submit() {
  if (!ready || btnInsert.disabled) return;
  const latex = mathField.value.trim();
  if (!latex) {
    showNotice('The equation is empty. Type something first, or click Cancel.');
    mathField.focus();
    return;
  }
  if (latex.includes(EMPTY_BOX) && !emptyBoxesAccepted) {
    emptyBoxesAccepted = true;
    mathField.focus();
    mathField.executeCommand('moveToMathfieldStart');
    mathField.executeCommand('moveToNextPlaceholder');
    showNotice('Some boxes are still empty. Fill them in, or insert again to keep them as blank squares.', 'info', 10000);
    return;
  }
  btnInsert.disabled = true;
  btnInsertText.textContent = 'Inserting...';
  rememberRecent(latex);
  if (!isEditing) saveJson(DRAFT_KEY, null);
  sendToParent('insert', latex);
}

function cancel() {
  btnCancel.disabled = true;
  if (!isEditing) saveJson(DRAFT_KEY, null);
  sendToParent('cancel');
}

btnInsert.addEventListener('click', submit);
btnCancel.addEventListener('click', cancel);

/* ---------- Keyboard ---------- */

window.addEventListener('keydown', (e) => {
  const mod = e.ctrlKey || e.metaKey;
  if (mod && e.key === 'Enter') {
    e.preventDefault();
    e.stopPropagation();
    submit();
  } else if (mod && !e.shiftKey && !e.altKey && e.key.toLowerCase() === 'k') {
    e.preventDefault();
    e.stopPropagation();
    searchInput.focus();
    searchInput.select();
  } else if (e.key === 'Escape') {
    if (document.activeElement === searchInput) {
      e.preventDefault();
      searchInput.value = '';
      closeSearch();
      mathField.focus();
      return;
    }
    if (ready && mathField.mode === 'latex') return; // MathLive leaves \command entry
    e.preventDefault();
    e.stopPropagation();
    if (!ready || mathField.value === initialValue || escapeArmed) {
      cancel();
    } else {
      escapeArmed = true;
      showNotice('Press Esc again to close without saving this equation.', 'info');
    }
  }
}, true);

/* ---------- Startup ---------- */

async function start() {
  // Never touch mathField.value before MathLive has upgraded the element: that would
  // create a plain property hiding the real one, and the equation could not be read.
  const loaded = customElements.whenDefined('math-field').then(() => true);
  const timeout = new Promise((resolve) => setTimeout(() => resolve(false), 15000));
  if (!(await Promise.race([loaded, timeout]))) {
    showNotice('The equation editor is taking a long time to load. Please check your internet connection.', 'error', 60000);
    await loaded;
    hideNotice();
  }

  try {
    mathField.menuItems = [];
  } catch (_) {}
  buildPanels();

  const param = new URLSearchParams(window.location.search).get('latex');
  isEditing = Boolean(param);
  const draft = isEditing ? null : loadJson(DRAFT_KEY, null);

  mathField.setValue(param ? decodeURIComponent(param) : '', { silenceNotifications: true });
  initialValue = mathField.value;
  if (draft) {
    mathField.setValue(draft, { silenceNotifications: true });
    showNotice('Restored your unfinished equation. Use Clear to start over.', 'info');
  }

  ready = true;
  latexInput.value = mathField.value;
  btnInsertText.textContent = isEditing ? 'Update Equation' : 'Insert into Document';
  btnInsert.disabled = false;
  mathField.addEventListener('input', onEquationChanged);
  setTimeout(() => mathField.focus(), 200);
}

// Office.js must finish initialising before messageParent works, but typing need not wait.
window.Office?.onReady?.();
start();
