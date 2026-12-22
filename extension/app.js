/*
 * Assigner - course remediation task assignment
 * Plain browser JavaScript. No server, no build step.
 */
(function () {
  'use strict';

  const STORAGE_KEY = 'courseTaskAssignment.teamMembers.v1'; // kept so saved members carry over
  const METHOD_KEY = 'asswinigner.method';
  const METHOD_NAMES = { chapter: 'Chapter-wise', file: 'File-wise' };
  const MAX_CHAPTERS = 50;
  const MAX_FILES = 200;
  // Also matches "_Chapter not identified": an underscore in front is not a word break for \b.
  const CHAPTER_WORDS = /(?:^|[^a-z])(chapter|unit|module|lesson)\b/i;
  // Course pages often put progress text inside the heading, e.g. "Chapter 01 0 of 1 complete Not started".
  function cleanChapterTitle(text) {
    return cleanText(text)
      .replace(/^[_\s-]+/, '')
      .replace(/\s*\d+\s+of\s+\d+\s+(complete|completed)\b.*$/i, '')
      .replace(/\s*\b(not started|in progress|completed?)\s*$/i, '')
      .trim();
  }
  const FILE_EXT = /\.(docx?|pptx?)$/i;
  const FILE_IN_TEXT = /[A-Za-z0-9][\w.()-]*\.(?:docx?|pptx?)(?!\w)/gi;
  const TOAST_ICON = 'toast.png'; // replaced by the embedded logo in the single-file build
  const CAPTURE_MARK = 'ASSIGNING-ASSISTANT-CAPTURE';
  const INTRO_KEY = 'assigningAssistant.captureIntroSeen';
  const TYPE_NAMES = { word: 'Word only', ppt: 'PowerPoint only', both: 'Word and PowerPoint' };
  const ICON_GRIP = '<svg viewBox="0 0 12 16" aria-hidden="true" focusable="false"><circle cx="3" cy="3" r="1.5"/><circle cx="9" cy="3" r="1.5"/><circle cx="3" cy="8" r="1.5"/><circle cx="9" cy="8" r="1.5"/><circle cx="3" cy="13" r="1.5"/><circle cx="9" cy="13" r="1.5"/></svg>';
  const ICON_X = '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M18 6 6 18M6 6l12 12"/></svg>';

  const state = {
    members: [],          // saved team members (persisted in localStorage)
    selected: [],         // members chosen for the current assignment
    courseTitle: '',
    titleAuto: false,     // true while the title was filled in from analysed HTML
    chapters: [{ title: 'Chapter 1', words: [], ppts: [] }],
    assignments: null,    // generated preview, null when stale or not yet generated
    manualEnds: null      // block ends set by dragging the dividers
  };

  const $ = (id) => document.getElementById(id);
  const esc = (value) => String(value).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
  const cleanText = (value) => String(value || '').replace(/\s+/g, ' ').trim();
  const clampInt = (value, min, max) => {
    const n = parseInt(value, 10);
    return Number.isNaN(n) ? min : Math.min(max, Math.max(min, n));
  };
  const setMessage = (el, text) => { el.textContent = text || ''; el.hidden = !text; };
  const formatDate = (iso) => new Date(iso + 'T00:00:00').toLocaleDateString(undefined, { year: 'numeric', month: 'short', day: 'numeric' });
  const sumBy = (list, key) => list.reduce((total, ch) => total + ch[key].length, 0);
  const included = () => state.chapters.filter((ch) => ch.include !== false);

  /* ---------- Saved team members (localStorage) ---------- */

  // First letter of every word is a capital; the rest stays as typed.
  const properName = (n) => String(n).replace(/(^|[\s.'-])(\p{L})/gu, (m, a, b) => a + b.toUpperCase());

  function loadMembers() {
    try {
      const parsed = JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]');
      const names = Array.isArray(parsed) ? parsed.filter((n) => typeof n === 'string' && n.trim() !== '').map(properName) : [];
      return names.filter((n, i) => names.findIndex((x) => x.toLowerCase() === n.toLowerCase()) === i);
    } catch (err) {
      return [];
    }
  }

  function sortMembers() {
    state.members.sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }));
  }

  function saveMembers() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state.members));
      return true;
    } catch (err) {
      return false;
    }
  }

  function addMembers(raw) {
    const names = String(raw).split(',').map(cleanText).filter(Boolean).map(properName);
    if (names.length === 0) {
      return { error: 'Enter at least one name. Separate several names with commas.' };
    }
    const known = new Set(state.members.map((m) => m.toLowerCase()));
    const added = [];
    const duplicates = [];
    names.forEach((name) => {
      const key = name.toLowerCase();
      if (known.has(key)) {
        duplicates.push(name);
      } else {
        known.add(key);
        added.push(name);
      }
    });
    if (added.length) {
      state.members.push(...added);
      sortMembers();
      if (!saveMembers()) {
        return { added, duplicates, error: 'The list could not be saved in this browser. Check that site data is allowed, then try again.' };
      }
    }
    return { added, duplicates };
  }

  function removeSavedMember(name) {
    state.members = state.members.filter((m) => m !== name);
    state.selected = state.selected.filter((m) => m !== name);
    const saved = saveMembers();
    invalidatePreview();
    renderTeam();
    renderSavedList();
    setMessage($('modalInfo'), '');
    setMessage($('modalError'), saved ? '' : 'The change could not be saved in this browser.');
    if (saved) setMessage($('modalInfo'), 'Removed ' + name + ' from the saved list.');
  }

  /* ---------- Selecting members for the current assignment ---------- */

  function selectMember(name) {
    if (!state.selected.includes(name)) {
      state.selected.push(name);
      invalidatePreview();
      renderTeam();
    }
  }

  function deselectMember(name) {
    state.selected = state.selected.filter((m) => m !== name);
    invalidatePreview();
    renderTeam();
  }

  let shownChips = new Set();

  function renderTeam() {
    $('selectedChips').innerHTML = state.selected.map((name, i) =>
      '<li class="chip" draggable="true" data-name="' + esc(name) + '">' +
      '<span class="grip" tabindex="0" role="button" data-grip="' + esc(name) + '" title="Drag to change the order" aria-label="Position ' + (i + 1) + ' of ' + state.selected.length + ': ' + esc(name) + '. Drag, or press the left and right arrow keys, to move">' + ICON_GRIP + '</span>' +
      '<span class="order">' + (i + 1) + '.</span>' + esc(name) +
      '<button type="button" class="x-btn" data-deselect="' + esc(name) + '" aria-label="Remove ' + esc(name) + ' from this assignment">' + ICON_X + '</button></li>'
    ).join('');
    $('selectedChips').querySelectorAll('.chip').forEach((chip) => {
      if (!shownChips.has(chip.dataset.name)) reveal(chip, 0);
    });
    shownChips = new Set(state.selected);
    collapsible($('selectedChips'), 'selected', 'members');
    updateNav();
    $('selectedEmpty').hidden = state.selected.length > 0;

    const available = state.members.filter((m) => !state.selected.includes(m));
    $('availableChips').innerHTML = available.map((name) =>
      '<button type="button" class="pill" data-select="' + esc(name) + '" aria-label="Add ' + esc(name) + ' to this assignment">+ ' + esc(name) + '</button>'
    ).join('');
    collapsible($('availableChips'), 'available', 'members');
    $('addAllMembers').hidden = available.length < 2;
    $('savedEmpty').hidden = state.members.length > 0;

    if (state.selected.length) setMessage($('teamError'), '');
  }

  /* ---------- Manage Team Members modal ---------- */

  const modal = $('membersModal');
  let lastFocus = null;

  function openModal() {
    lastFocus = document.activeElement;
    setMessage($('modalError'), '');
    setMessage($('modalInfo'), '');
    renderSavedList();
    modal.hidden = false;
    $('newMembers').focus();
  }

  function closeModal() {
    if (modal.hidden) return;
    modal.hidden = true;
    if (lastFocus && typeof lastFocus.focus === 'function') lastFocus.focus();
  }

  function renderSavedList() {
    $('savedCount').textContent = state.members.length;
    const list = $('savedList');
    if (state.members.length === 0) {
      list.innerHTML = '<li class="help">No saved members yet.</li>';
      return;
    }
    list.innerHTML = state.members.map((name) =>
      '<li><span>' + esc(name) + '</span>' +
      '<button type="button" class="x-btn" data-remove-saved="' + esc(name) + '" aria-label="Delete ' + esc(name) + ' from saved members">' + ICON_X + '</button></li>'
    ).join('');
    collapsible(list, 'saved', 'members');
  }

  /* ---------- Motion helpers ---------- */

  const calm = () => window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  // Count a number up to its value. Text that isn't a plain number is left as it is.
  function countTo(el, to) {
    const from = Number(el.dataset.v || 0);
    el.dataset.v = to;
    if (calm() || from === to) { el.textContent = to; return; }
    const start = performance.now(), dur = 450;
    const step = (now) => {
      const p = Math.min(1, (now - start) / dur), e = 1 - Math.pow(1 - p, 3);
      el.textContent = Math.round(from + (to - from) * e);
      if (p < 1) requestAnimationFrame(step);
    };
    requestAnimationFrame(step);
  }

  function countUp(el) {
    const n = Number(el.textContent);
    if (!el.textContent.trim() || Number.isNaN(n)) return;
    el.dataset.v = 0;
    countTo(el, n);
  }

  function reveal(el, i) {
    if (calm()) return;
    el.style.setProperty('--i', i);
    el.classList.remove('reveal');
    void el.offsetWidth;
    el.classList.add('reveal');
  }

  /* Manual input panel */
  function setManualOpen(open) {
    $('manualBody').classList.toggle('open', open);
    $('manualToggle').setAttribute('aria-expanded', String(open));
    $('manualHint').textContent = open ? 'Hide' : 'Show';
  }
  $('manualToggle').addEventListener('click', () => setManualOpen($('manualToggle').getAttribute('aria-expanded') !== 'true'));

  /* ---------- Long lists: show 5, the rest behind a toggle ---------- */

  const expandedLists = new Set();

  function collapsible(container, key, noun, after) {
    const items = Array.from(container.children);
    const anchor = after || container;
    let btn = document.querySelector('[data-more="' + CSS.escape(key) + '"]');
    if (items.length <= 5) {
      items.forEach((el) => el.classList.remove('is-collapsed'));
      if (btn) btn.remove();
      return;
    }
    const open = expandedLists.has(key);
    items.forEach((el, i) => {
      const was = el.classList.contains('is-collapsed');
      el.classList.toggle('is-collapsed', !open && i >= 5);
      if (was && open) reveal(el, i - 5);
    });
    if (!btn) {
      btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'btn small more-toggle';
      btn.dataset.more = key;
      anchor.insertAdjacentElement('afterend', btn);
    }
    btn.textContent = open ? 'Show fewer' : 'Show all ' + items.length + (noun ? ' ' + noun : '');
    btn.setAttribute('aria-expanded', String(open));
    btn.onclick = () => {
      if (open) expandedLists.delete(key); else expandedLists.add(key);
      collapsible(container, key, noun, after);
    };
  }

  $('openMembers').addEventListener('click', openModal);
  $('closeModal').addEventListener('click', closeModal);
  $('closeModalFooter').addEventListener('click', closeModal);
  modal.addEventListener('click', (e) => { if (e.target === modal) closeModal(); });

  document.addEventListener('keydown', (e) => {
    if (e.key !== 'Escape') return;
    if (!$('typeModal').hidden) finishType(null);
    else if (!$('teamsModal').hidden) closeTeams();
    else if (!$('updateModal').hidden) closeUpdate();
    else if (!$('hoursModal').hidden) closeHours();
    else if (!$('dashModal').hidden) closeDash();
    else if (!$('sheetModal').hidden) closeSheet();
    else if (!$('historyModal').hidden) closeHistory();
    else if (!$('introModal').hidden) closeIntro();
    else closeModal();
  });

  // Keep keyboard focus inside whichever modal is open.
  document.querySelectorAll('.modal-backdrop').forEach((box) => box.addEventListener('keydown', (e) => {
    if (e.key !== 'Tab') return;
    const items = Array.from(box.querySelectorAll('button, input, a[href]')).filter((el) => !el.disabled && el.offsetParent !== null);
    if (items.length === 0) return;
    const first = items[0];
    const last = items[items.length - 1];
    if (e.shiftKey && document.activeElement === first) {
      e.preventDefault();
      last.focus();
    } else if (!e.shiftKey && document.activeElement === last) {
      e.preventDefault();
      first.focus();
    }
  }));

  $('addMemberForm').addEventListener('submit', (e) => {
    e.preventDefault();
    const input = $('newMembers');
    const result = addMembers(input.value);
    renderSavedList();
    renderTeam();

    if (result.error) {
      setMessage($('modalInfo'), '');
      setMessage($('modalError'), result.error);
      return;
    }
    setMessage($('modalError'), '');
    const parts = [];
    if (result.added.length) parts.push('Added: ' + result.added.join(', ') + '.');
    if (result.duplicates.length) parts.push('Already saved: ' + result.duplicates.join(', ') + '.');
    if (!parts.length) {
      setMessage($('modalError'), 'Enter at least one name. Separate several names with commas.');
      return;
    }
    setMessage($('modalInfo'), parts.join(' '));
    if (result.added.length) input.value = '';
    input.focus();
  });

  $('savedList').addEventListener('click', (e) => {
    const btn = e.target.closest('[data-remove-saved]');
    if (!btn) return;
    removeSavedMember(btn.dataset.removeSaved);
    $('newMembers').focus();
  });

  // Put a member at position `to` (0-based) in the work order.
  function placeMember(name, to, keepFocus) {
    const from = state.selected.indexOf(name);
    if (from < 0) return;
    to = Math.max(0, Math.min(state.selected.length - 1, to));
    if (to === from) return;
    state.selected.splice(from, 1);
    state.selected.splice(to, 0, name);
    invalidatePreview();
    renderTeam();
    $('orderStatus').textContent = name + ' is now number ' + (to + 1) + ' of ' + state.selected.length + '.';
    if (keepFocus) {
      const grip = document.querySelector('[data-grip="' + CSS.escape(name) + '"]');
      if (grip) grip.focus();
    }
  }

  const chipBox = $('selectedChips');
  let dragName = null;
  const clearDropMarks = () => chipBox.querySelectorAll('.drop-before, .drop-after').forEach((c) => c.classList.remove('drop-before', 'drop-after'));

  chipBox.addEventListener('dragstart', (e) => {
    const chip = e.target.closest('.chip');
    if (!chip) return;
    dragName = chip.dataset.name;
    e.dataTransfer.effectAllowed = 'move';
    e.dataTransfer.setData('text/plain', dragName);
    chip.classList.add('dragging');
  });

  chipBox.addEventListener('dragover', (e) => {
    if (!dragName) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = 'move';
    const chip = e.target.closest('.chip');
    clearDropMarks();
    if (!chip || chip.dataset.name === dragName) return;
    const r = chip.getBoundingClientRect();
    chip.classList.add(e.clientX < r.left + r.width / 2 ? 'drop-before' : 'drop-after');
  });

  chipBox.addEventListener('drop', (e) => {
    if (!dragName) return;
    e.preventDefault();
    const chip = e.target.closest('.chip');
    const name = dragName;
    clearDropMarks();
    if (!chip || chip.dataset.name === name) return;
    const r = chip.getBoundingClientRect();
    const before = e.clientX < r.left + r.width / 2;
    const rest = state.selected.filter((m) => m !== name);
    let to = rest.indexOf(chip.dataset.name) + (before ? 0 : 1);
    placeMember(name, to, false);
  });

  chipBox.addEventListener('dragend', () => {
    dragName = null;
    clearDropMarks();
    chipBox.querySelectorAll('.dragging').forEach((c) => c.classList.remove('dragging'));
  });

  chipBox.addEventListener('keydown', (e) => {
    const grip = e.target.closest('[data-grip]');
    if (!grip) return;
    const name = grip.dataset.grip;
    const i = state.selected.indexOf(name);
    const moves = { ArrowLeft: i - 1, ArrowUp: i - 1, ArrowRight: i + 1, ArrowDown: i + 1, Home: 0, End: state.selected.length - 1 };
    if (!(e.key in moves)) return;
    e.preventDefault();
    placeMember(name, moves[e.key], true);
  });

  chipBox.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-deselect]');
    if (btn) deselectMember(btn.dataset.deselect);
  });

  $('addAllMembers').addEventListener('click', () => {
    state.members.forEach((m) => { if (!state.selected.includes(m)) state.selected.push(m); });
    invalidatePreview();
    renderTeam();
  });

  $('availableChips').addEventListener('click', (e) => {
    const btn = e.target.closest('[data-select]');
    if (btn) selectMember(btn.dataset.select);
  });

  /* ---------- Course information: manual input ---------- */

  function setChapterCount(value) {
    const target = clampInt(value, 1, MAX_CHAPTERS);
    while (state.chapters.length < target) {
      state.chapters.push({ title: 'Chapter ' + (state.chapters.length + 1), words: [], ppts: [] });
    }
    if (state.chapters.length > target) state.chapters.length = target;
    renderChapterRows();
    invalidatePreview();
  }

  function stepperField(label, key, index, value) {
    const id = key + index;
    const lower = label.toLowerCase();
    return '<div class="field">' +
      '<span class="label-text" id="lbl-' + id + '">' + label + '</span>' +
      '<div class="stepper" role="group" aria-labelledby="lbl-' + id + '">' +
      '<button type="button" class="step-btn" data-count-step="' + key + '" data-index="' + index + '" data-delta="-1" aria-label="Decrease ' + lower + ' in chapter ' + (index + 1) + '">&minus;</button>' +
      '<input id="' + id + '" type="number" min="0" max="' + MAX_FILES + '" value="' + value + '" data-count-input="' + key + '" data-index="' + index + '" aria-labelledby="lbl-' + id + '" inputmode="numeric">' +
      '<button type="button" class="step-btn" data-count-step="' + key + '" data-index="' + index + '" data-delta="1" aria-label="Increase ' + lower + ' in chapter ' + (index + 1) + '">+</button>' +
      '</div></div>';
  }

  function renderChapterRows() {
    $('chapterCount').value = state.chapters.length;
    $('chapterRows').innerHTML = state.chapters.map((ch, i) => {
      const on = ch.include !== false;
      const names = ch.words.concat(ch.ppts).filter(Boolean);
      return '<div class="chapter-row' + (on ? '' : ' excluded') + '">' +
        '<label class="include"><input type="checkbox" data-include="' + i + '"' + (on ? ' checked' : '') +
        ' aria-label="Include chapter ' + (i + 1) + ' in this assignment">Include</label>' +
        '<div class="field"><label for="chTitle' + i + '">Chapter ' + (i + 1) + ' name</label>' +
        '<input id="chTitle' + i + '" type="text" maxlength="120" data-chapter-title="' + i + '" value="' + esc(ch.title) + '"></div>' +
        stepperField('Word files', 'words', i, ch.words.length) +
        stepperField('PowerPoint files', 'ppts', i, ch.ppts.length) +
        (names.length ? '<details class="file-list"><summary>Show ' + names.length + ' file name' + (names.length === 1 ? '' : 's') + '</summary><ul>' +
          names.map((n) => '<li>' + esc(n) + '</li>').join('') + '</ul></details>' : '') +
        '</div>';
    }).join('');
    collapsible($('chapterRows'), 'chapters', 'chapters');
    updateTotals();
  }

  function setFileCount(key, index, value) {
    const list = state.chapters[index][key];
    const target = clampInt(value, 0, MAX_FILES);
    while (list.length < target) list.push('');
    if (list.length > target) list.length = target;
    const input = document.querySelector('[data-count-input="' + key + '"][data-index="' + index + '"]');
    if (input) input.value = target;
    updateTotals();
    invalidatePreview();
  }

  function updateTotals() {
    const inc = included();
    const words = sumBy(inc, 'words');
    const ppts = sumBy(inc, 'ppts');
    $('includeCount').textContent = inc.length + ' of ' + state.chapters.length + ' chapters included';
    countTo($('totalWord'), words);
    countTo($('totalPpt'), ppts);
    countTo($('totalAll'), words + ppts);
    if (words + ppts > 0) setMessage($('courseError'), '');
    updateNav();
  }

  $('chapterRows').addEventListener('click', (e) => {
    const btn = e.target.closest('[data-count-step]');
    if (!btn) return;
    const index = Number(btn.dataset.index);
    const key = btn.dataset.countStep;
    setFileCount(key, index, state.chapters[index][key].length + Number(btn.dataset.delta));
    const input = document.querySelector('[data-count-input="' + key + '"][data-index="' + index + '"]');
    if (input) input.focus();
  });

  $('chapterRows').addEventListener('input', (e) => {
    const t = e.target;
    if (t.matches('[data-chapter-title]')) {
      const index = Number(t.dataset.chapterTitle);
      state.chapters[index].title = t.value.trim() || 'Chapter ' + (index + 1);
      invalidatePreview();
    }
  });

  function setIncluded(index, on) {
    state.chapters[index].include = on;
    const row = document.querySelector('[data-include="' + index + '"]').closest('.chapter-row');
    row.classList.toggle('excluded', !on);
    updateTotals();
    invalidatePreview();
  }

  $('includeAll').addEventListener('click', () => {
    state.chapters.forEach((ch) => { ch.include = true; });
    renderChapterRows();
    invalidatePreview();
  });

  $('excludeAll').addEventListener('click', () => {
    state.chapters.forEach((ch) => { ch.include = false; });
    renderChapterRows();
    invalidatePreview();
  });

  $('chapterRows').addEventListener('change', (e) => {
    const t = e.target;
    if (t.matches('[data-include]')) {
      setIncluded(Number(t.dataset.include), t.checked);
      return;
    }
    if (t.matches('[data-count-input]')) {
      setFileCount(t.dataset.countInput, Number(t.dataset.index), t.value);
    }
  });

  document.querySelectorAll('[data-step-target="chapters"]').forEach((btn) => {
    btn.addEventListener('click', () => setChapterCount(state.chapters.length + Number(btn.dataset.delta)));
  });

  $('chapterCount').addEventListener('change', (e) => setChapterCount(e.target.value));

  $('courseTitle').addEventListener('input', (e) => {
    state.courseTitle = e.target.value;
    state.titleAuto = false;
    invalidatePreview();
  });

  /* ---------- Course information: HTML source analysis (DOMParser) ---------- */

  function fileFromLink(anchor) {
    const href = anchor.getAttribute('href') || '';
    let fromHref = href.split(/[?#]/)[0].split('/').pop() || '';
    try {
      fromHref = decodeURIComponent(fromHref);
    } catch (err) {
      // keep the raw name if it cannot be decoded
    }
    if (FILE_EXT.test(fromHref)) return fromHref;
    let decoded = href;
    try {
      decoded = decodeURIComponent(href);
    } catch (err) {
      // use the raw href
    }
    const inQuery = decoded.match(/[^\/\\=&?#]+\.(?:docx?|pptx?)(?![\w])/i);
    if (inQuery) return inQuery[0];
    const text = cleanText(anchor.textContent);
    if (!FILE_EXT.test(text)) return '';
    // "Check it 9781_X_CH01.docx": keep only the file name, not the words around it.
    const named = text.match(FILE_IN_TEXT);
    return named ? named[0] : text;
  }

  // "Chapter 1" and "Chapter 01" are the same chapter.
  function chapterKey(title) {
    return cleanText(title).toLowerCase().replace(/\b0+(\d)/g, '$1');
  }

  function chapterNumber(title) {
    const m = String(title).match(/\b(?:chapter|unit|module|lesson)\s*[-:.]?\s*(\d+)/i);
    return m ? Number(m[1]) : null;
  }



  // The chapter a file belongs to, read from its name: "CH03-0301" -> 3, "SESx_6-2" -> 6, "CH12" -> 12.
  // With plainNumber, a bare trailing number counts too: "SDRS_10.pptx" -> 10.
  function fileChapterNo(name, plainNumber) {
    const r = nameRef({ file: name });
    if (r) return Number(r.split('-')[0]);
    const m = String(name).match(/ch(?:ap(?:ter)?)?[\s_]*0*(\d+)/i);
    if (m) return Number(m[1]);
    if (plainNumber) {
      const t = String(name).match(/[_\s]0*(\d{1,3})(?:\.[a-z0-9]+)?$/i);
      if (t) return Number(t[1]);
    }
    return null;
  }

  const isUnidentified = (c) => /not\s+identified|unidentified|unknown|uncategori[sz]ed/i.test(c.title);

  // Some chapters also list a different kind of file whose names carry other numbers, e.g. Chapter 12 holding
  // "SESx_2-1 ... SESx_12-3". Those files are not part of that chapter: they become their own group, "SESx files",
  // placed right after it, so the message and the Excel can name them by their real file numbers.
  function splitForeignFiles(list) {
    const kindOf = (name) => String(name).replace(/\.[a-z0-9]+$/i, '').split(/[_\-\s.]+/)
      .find((x) => x && !isNumberish(x) && !/^(?:ch|chap|chapter)\d*$/i.test(x)) || '';
    const noOf = (name) => fileChapterNo(name, false);
    const out = [];
    list.forEach((c) => {
      out.push(c);
      const own = chapterNumber(c.title);
      if (own === null) return;
      const foreign = (name) => { const n = noOf(name); return n !== null && n !== own; };
      const all = c.words.concat(c.ppts);
      // A kind of file is moved out when some of its files carry other chapters' numbers and the chapter also has
      // files of a different kind that really belong to it (LOUT_CH12 beside SESx_2-1). The whole kind moves together.
      const kinds = new Set(all.filter(foreign).map(kindOf).filter(Boolean));
      const moved = new Map();
      kinds.forEach((kind) => {
        const anchored = all.some((n) => !foreign(n) && kindOf(n) !== kind);
        if (!anchored) return;
        moved.set(kind, { title: kind + ' files', words: [], ppts: [], seen: new Set() });
        all.filter((n) => kindOf(n) === kind).forEach((n) => moved.get(kind)[/\.pptx?$/i.test(n) ? 'ppts' : 'words'].push(n));
      });
      moved.forEach((g) => {
        c.words = c.words.filter((n) => !g.words.includes(n));
        c.ppts = c.ppts.filter((n) => !g.ppts.includes(n));
        out.push(g);
      });
    });
    return out;
  }

  // Course pages often list every chapter twice (for example a Word section and a PowerPoint section).
  // Chapters with the same name become one chapter, and numbered chapters are put in number order.
  function mergeChapters(list) {
    const merged = [];
    const byKey = new Map();
    list.forEach((c) => {
      const key = chapterKey(c.title);
      let target = byKey.get(key);
      if (!target) {
        target = { title: c.title, words: [], ppts: [], seen: new Set() };
        byKey.set(key, target);
        merged.push(target);
      }
      [['words', c.words], ['ppts', c.ppts]].forEach(([field, names]) => {
        names.forEach((name) => {
          const k = name.toLowerCase();
          if (target.seen.has(k)) return;
          target.seen.add(k);
          target[field].push(name);
        });
      });
    });
    // Parts in number order: 15-1, 15-2 ... 15-10 (not 15-1, 15-10, 15-2).
    const natural = (x, y) => x.localeCompare(y, undefined, { numeric: true, sensitivity: 'base' });
    merged.forEach((c) => { c.words.sort(natural); c.ppts.sort(natural); });
    // Chapters stay in the order the course lists them, even when the numbering jumps around.
    return merged;
  }

  // The course name, never a chapter heading: the page heading, then the page title, then the title of the browser tab it was copied from.
  let captureTabTitle = '';
  const looksLikeChapter = (t) => /^\s*(chapter|unit|module|lesson|part|section|week)\s*[\divxlc]+\b/i.test(t) || /^\s*(ch|chap)\.?\s*\d+\b/i.test(t) || isUnidentified({ title: t });
  function pickCourseTitle(doc) {
    const site = /\s*[|\u2013\u2014-]\s*(ninja\s*scout|wams|s4carlisle)[^|]*$/i;
    const cands = [];
    doc.querySelectorAll('h1').forEach((h) => cands.push(h.textContent));
    cands.push(doc.title, captureTabTitle);
    const clean = cands.map((t) => cleanText(String(t || '')).replace(site, '').trim()).filter(Boolean);
    return clean.find((t) => !looksLikeChapter(t)) || clean[0] || '';
  }

  function analyseHtml(source, types) {
    types = types || 'both';
    source = String(source || '').replace(new RegExp('^\\s*' + CAPTURE_MARK + '\\s*'), '');
    if (!cleanText(source)) {
      return { error: 'No course page yet. Use the bookmark on the course page, then press Ctrl+V here.' };
    }

    const doc = new DOMParser().parseFromString(String(source), 'text/html');
    const root = doc.body || doc.documentElement;
    const headings = Array.from(root.querySelectorAll('h1, h2, h3, h4, h5, h6')).filter((h) => cleanText(h.textContent));

    // Chapter headings: those named like "Chapter", "Unit"..., otherwise the main (h2) heading level.
    let isChapterHeading;
    if (headings.some((h) => CHAPTER_WORDS.test(h.textContent))) {
      isChapterHeading = (h) => CHAPTER_WORDS.test(h.textContent);
    } else {
      const level = headings.some((h) => h.tagName === 'H2') ? 'H2' : (headings.length ? headings[0].tagName : 'H2');
      isChapterHeading = (h) => h.tagName === level;
    }

    const chapters = [];
    let current = null;
    // Files found before the first chapter heading (menus, "download all" blocks) are only used
    // when the page has no chapter headings at all.
    const loose = { title: 'Course files', words: [], ppts: [], seen: new Set() };

    const startChapter = (title) => {
      const clean = cleanChapterTitle(title).slice(0, 120);
      current = {
        title: isUnidentified({ title: clean }) ? 'Not identified' : clean || 'Chapter ' + (chapters.length + 1),
        words: [],
        ppts: [],
        seen: new Set()
      };
      chapters.push(current);
    };

    const addFile = (rawName) => {
      const name = cleanText(rawName);
      if (!name) return;
      const target = current || loose;
      const key = name.toLowerCase();
      if (target.seen.has(key)) return;
      target.seen.add(key);
      const list = /\.pptx?$/i.test(name) ? target.ppts : target.words;
      list.push(name);
    };

    // Ninja Scout "lanes" page: the Word and PowerPoint lanes hold the real file cards. Other lists on the same
    // page (Next up, files to check ...) repeat the same files, so only the lanes are read.
    const lanes = Array.from(root.querySelectorAll('section.lane'));
    const laneChapters = lanes.length && root.querySelector('section.lane .lane-ch__h, section.lane .fcard') ? lanes : [];
    const laneCheck = [];
    laneChapters.forEach((lane) => {
      const before = chapters.reduce((n, c) => n + c.words.length + c.ppts.length, 0);
      // Everything inside the lane in reading order: a chapter heading starts a chapter, a file card adds a file,
      // wherever the card sits (in progress, complete, folded away ...).
      lane.querySelectorAll('.lane-ch__h, .fcard').forEach((el) => {
        if (el.classList.contains('lane-ch__h')) {
          const link = el.querySelector('a');
          startChapter((link ? link.textContent : el.textContent) || 'Chapter');
        } else {
          if (!current) startChapter('Chapter');
          const a = el.querySelector('.fcard__name') || el.querySelector('a[href*="/file/"]');
          if (a) addFile(fileFromLink(a) || (FILE_EXT.test(cleanText(a.textContent)) ? cleanText(a.textContent) : ''));
        }
      });
      const found = chapters.reduce((n, c) => n + c.words.length + c.ppts.length, 0) - before;
      const said = cleanText((lane.querySelector('.lane-head p') || {}).textContent || '').match(/(\d+)\s+files?/i);
      const label = cleanText((lane.querySelector('h2') || {}).textContent || 'Lane');
      if (said && Number(said[1]) !== found) laneCheck.push('The page says ' + said[1] + ' ' + label + ' files, but ' + found + ' were found in the copied page. Copy the course page again and check the count.');
    });

    // Walk the document in reading order: headings start chapters, links and text name files.
    const walker = doc.createTreeWalker(root, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT);
    let node = laneChapters.length ? null : walker.currentNode;
    while (node) {
      if (node.nodeType === Node.ELEMENT_NODE) {
        if (/^H[1-6]$/.test(node.tagName) && isChapterHeading(node) && cleanText(node.textContent)) {
          startChapter(node.textContent);
        } else if (node.tagName === 'A' && node.hasAttribute('href')) {
          addFile(fileFromLink(node));
        }
      } else if (node.nodeType === Node.TEXT_NODE && node.parentElement &&
                 !node.parentElement.closest('a, script, style, noscript, template')) {
        const found = node.nodeValue.match(FILE_IN_TEXT) || [];
        found.forEach(addFile);
      }
      node = walker.nextNode();
    }

    const withFiles = chapters.filter((c) => c.words.length + c.ppts.length > 0);
    const warnings = laneCheck.slice();
    let usable = mergeChapters(withFiles);
    const unidentified = usable.find(isUnidentified);
    if (unidentified) {
      const n = unidentified.words.length + unidentified.ppts.length;
      warnings.push(n + ' file' + (n === 1 ? ' is' : 's are') + ' listed under "Chapter not identified" on the course page. They stay together as "Not identified", in the page order.');
    }
    usable = splitForeignFiles(usable);
    const looseNames = loose.words.concat(loose.ppts);
    if (usable.length === 0 && looseNames.length > 0) {
      usable = [loose];
      warnings.push('No chapter headings were found, so all ' + looseNames.length + ' files were put in one group, "Course files".');
    } else if (looseNames.length) {
      warnings.push('Ignored ' + looseNames.length + ' file link' + (looseNames.length === 1 ? '' : 's') +
        ' found before the first chapter (usually a menu or "download all" block): ' +
        looseNames.slice(0, 3).join(', ') + (looseNames.length > 3 ? ' and ' + (looseNames.length - 3) + ' more' : '') + '.');
    }
    if (!unidentified && withFiles.length > usable.length) {
      warnings.push('The page lists chapters more than once (for example a Word section and a PowerPoint section). ' +
        withFiles.length + ' chapter headings were combined into ' + usable.length + ' chapters.');
    }
    const where = new Map();
    usable.forEach((c) => c.words.concat(c.ppts).forEach((n) => {
      const k = n.toLowerCase();
      if (!where.has(k)) where.set(k, { name: n, chapters: [] });
      where.get(k).chapters.push(c.title);
    }));
    const repeated = Array.from(where.values()).filter((x) => x.chapters.length > 1);
    if (repeated.length) {
      warnings.push(repeated.length + ' file name' + (repeated.length === 1 ? ' appears' : 's appear') + ' in more than one chapter, e.g. ' +
        repeated[0].name + ' (' + repeated[0].chapters.join(', ') + '). Check these before assigning.');
    }
    const empty = chapters.length - withFiles.length;
    if (empty > 0 && withFiles.length > 0) {
      warnings.push(empty + ' chapter heading' + (empty === 1 ? ' has' : 's have') + ' no Word or PowerPoint files and ' + (empty === 1 ? 'was' : 'were') + ' left out.');
    }
    if (types === 'word' || types === 'ppt') {
      const skipped = sumBy(usable, types === 'word' ? 'ppts' : 'words');
      usable = usable
        .map((c) => ({ title: c.title, words: types === 'ppt' ? [] : c.words, ppts: types === 'word' ? [] : c.ppts }))
        .filter((c) => c.words.length + c.ppts.length > 0);
      if (skipped) {
        warnings.unshift('Skipped ' + skipped + (types === 'word' ? ' PowerPoint' : ' Word') + ' file' + (skipped === 1 ? '' : 's') +
          ' because you chose ' + TYPE_NAMES[types] + '.');
      }
    }
    if (usable.length === 0) {
      const what = types === 'word' ? 'Word (.doc, .docx)' : types === 'ppt' ? 'PowerPoint (.ppt, .pptx)' : 'Word (.doc, .docx) or PowerPoint (.ppt, .pptx)';
      return { error: 'No ' + what + ' file names were found. Check that the copied source contains the file links.' };
    }

    return {
      chapters: usable.map((c) => ({ title: c.title, words: c.words, ppts: c.ppts, include: true })),
      warnings: warnings,
      types: types,
      courseTitle: pickCourseTitle(doc)
    };
  }

  function applyAnalysis(result, label) {
    const info = $('analysisMsg');
    const err = $('analysisErr');
    if (result.error) {
      setMessage(info, '');
      setMessage(err, result.error);
      return;
    }
    state.chapters = result.chapters;
    const list = $('analysisWarnings');
    list.innerHTML = (result.warnings || []).map((w) => '<li>' + esc(w) + '</li>').join('');
    list.hidden = !(result.warnings && result.warnings.length);
    collapsible(list, 'warnings', 'notes');
    if ((!state.courseTitle || state.titleAuto) && result.courseTitle && !(state.courseTitle && looksLikeChapter(result.courseTitle) && !looksLikeChapter(state.courseTitle))) {
      state.courseTitle = result.courseTitle;
      state.titleAuto = true;
      $('courseTitle').value = result.courseTitle;
    }
    setMessage(err, '');
    renderChapterRows();
    invalidatePreview();
    const words = sumBy(state.chapters, 'words');
    const ppts = sumBy(state.chapters, 'ppts');
    const found = result.types === 'word' ? words + ' Word files' : result.types === 'ppt' ? ppts + ' PowerPoint files' : words + ' Word and ' + ppts + ' PowerPoint files';
    setMessage(info, label + ' (' + TYPE_NAMES[result.types] + '): found ' + found + ' in ' +
      state.chapters.length + ' chapters. To check or untick chapters, open Method A above. Otherwise go to the next step.');
  }

  /* Ask Word / PowerPoint / both before every analysis */
  let typeResolve = null;
  let typeLastFocus = null;

  function chooseTypes() {
    return new Promise((resolve) => {
      if (typeResolve) typeResolve(null);
      typeResolve = resolve;
      if ($('typeModal').hidden) typeLastFocus = document.activeElement;
      $('typeModal').hidden = false;
      document.querySelector('#typeModal [data-type="both"]').focus();
    });
  }

  function finishType(value) {
    if ($('typeModal').hidden) return;
    $('typeModal').hidden = true;
    const r = typeResolve;
    typeResolve = null;
    if (typeLastFocus && typeof typeLastFocus.focus === 'function') typeLastFocus.focus();
    if (r) r(value);
  }

  $('typeModal').addEventListener('click', (e) => {
    const b = e.target.closest('[data-type]');
    if (b) finishType(b.dataset.type);
    else if (e.target === $('typeModal')) finishType(null);
  });
  $('typeClose').addEventListener('click', () => finishType(null));

  async function runAnalysis(text, label) {
    if (!cleanText(String(text || '').replace(CAPTURE_MARK, ''))) {
      applyAnalysis(analyseHtml(text), label);
      return;
    }
    const types = await chooseTypes();
    if (!types) {
      setMessage($('analysisErr'), '');
      setMessage($('analysisMsg'), 'Analysis cancelled. Click Choose file types again when you are ready.');
      return;
    }
    applyAnalysis(analyseHtml(text, types), label);
  }

  // Coming back to this tab after copying a course page starts the analysis by itself.
  let lastCapture = '';
  let lastHtml = '';
  try { lastCapture = sessionStorage.getItem('assigningAssistant.lastCapture') || ''; } catch (err) { /* not kept */ }

  function setCaptureStatus(state, text) {
    $('captureStatus').dataset.state = state;
    $('captureText').textContent = text;
  }

  // The bookmark marks what it copies; a page copied with F12 is accepted when it holds Word or PowerPoint file names.
  function courseHtmlFrom(text) {
    if (!text) return '';
    if (text.startsWith(CAPTURE_MARK)) return text.slice(CAPTURE_MARK.length).replace(/^\s+/, '');
    return /<[a-z!]/i.test(text) && /\.(docx?|pptx?)(?![\w])/i.test(text) ? text : '';
  }

  // Handle text that came from the clipboard, by reading it or by Ctrl+V.
  async function takeCapture(text, asked) {
    const html = courseHtmlFrom(text);
    if (!html) {
      if (asked) setCaptureStatus('waiting', 'No course page on the clipboard yet. Use the bookmark on the course page, then come back here.');
      return;
    }
    const key = text.length + ':' + text.slice(-300);
    if (key === lastCapture && !asked) return;
    lastCapture = key;
    try { sessionStorage.setItem('assigningAssistant.lastCapture', key); } catch (err) { /* not kept */ }
    lastHtml = html;
    lastKind = 'page';
    showProgressNote(html);
    $('reanalyse').hidden = false;
    const time = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    setCaptureStatus('ready', 'Course page received at ' + time + ' (' + Math.round(html.length / 1024) + ' KB).');
    // Keep the page order: Details and Team come first. The course waits and the file-type
    // question opens when you reach step 3.
    if (stepDone(1) && stepDone(2)) {
      showStep(3);
      $('captureStatus').scrollIntoView({ block: 'center' });
      await runAnalysis(html, 'Captured course page');
    } else {
      pendingCourse = html;
      showStep(stepDone(1) ? 2 : 1);
      setMessage($('pendingNote'), 'Course page received. Fill in the details and the team, then it opens in step 3.');
    }
  }

  let pendingCourse = '';

  // When you come back to this tab, remind you to press Ctrl+V. The clipboard is never read without it,
  // so Chrome shows no permission pop-up.
  function pasteHint() {
    if (document.visibilityState !== 'visible' || $('captureStatus').dataset.state === 'ready') return;
    const st = $('captureStatus');
    st.classList.remove('nudge');
    void st.offsetWidth;
    st.classList.add('nudge');
  }
  window.addEventListener('focus', pasteHint);

  // Inside the Chrome extension: a page captured with the toolbar logo arrives through extension storage,
  // so no clipboard, bookmark or Ctrl+V is needed.
  const extStore = (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.session) ? chrome.storage.session : null;
  if (extStore) {
    try {
      chrome.tabs.getCurrent((tab) => { if (tab) extStore.set({ appTabId: tab.id }); });
    } catch (err) { /* the logo will open a new tab instead */ }
    const takeFromExtension = async () => {
      const got = await extStore.get(['capture', 'captureError']);
      if (got.captureError) {
        await extStore.remove('captureError');
        setCaptureStatus('blocked', 'That page was too large to send. Copy it with Developer Tools and press Ctrl+V here.');
      }
      if (!got.capture || !got.capture.html) return;
      await extStore.remove('capture');
      captureTabTitle = got.capture.title || '';
      takeCapture(CAPTURE_MARK + '\n' + got.capture.html, true);
    };
    chrome.storage.onChanged.addListener((changes, area) => {
      if (area === 'session' && ((changes.capture && changes.capture.newValue) || (changes.captureError && changes.captureError.newValue))) takeFromExtension();
    });
    takeFromExtension();
  }

  // Ctrl+V anywhere on the page works without any clipboard permission.
  document.addEventListener('paste', (e) => {
    if (e.target.closest && e.target.closest('input, textarea, [contenteditable="true"]')) return;
    const text = e.clipboardData && e.clipboardData.getData('text/plain');
    if (!courseHtmlFrom(text)) return;
    e.preventDefault();
    takeCapture(text, true);
  });


  /* ---------- Method A: course folder as a ZIP file ---------- */
  // Only the list of names inside the zip is read (its central directory); no file is opened or unpacked.

  async function readZipNames(file) {
    const u16 = (v, o) => v.getUint16(o, true);
    const u32 = (v, o) => v.getUint32(o, true);
    const size = file.size;
    if (size < 22) throw new Error('This file is too small to be a ZIP file.');
    const tailLen = Math.min(size, 65557 + 22);
    const tail = new DataView(await file.slice(size - tailLen).arrayBuffer());
    let eocd = -1;
    for (let i = tailLen - 22; i >= 0; i--) {
      if (u32(tail, i) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('This does not look like a ZIP file. Choose the course folder saved as .zip.');
    let count = u16(tail, eocd + 10);
    let cdSize = u32(tail, eocd + 12);
    let cdOffset = u32(tail, eocd + 16);
    if (count === 0xFFFF || cdSize === 0xFFFFFFFF || cdOffset === 0xFFFFFFFF) {
      // ZIP64: the real numbers are in the ZIP64 end record.
      const loc = eocd - 20;
      if (loc < 0 || u32(tail, loc) !== 0x07064b50) throw new Error('This ZIP file could not be read.');
      const recOffset = Number(tail.getBigUint64(loc + 8, true));
      const rec = new DataView(await file.slice(recOffset, recOffset + 56).arrayBuffer());
      if (u32(rec, 0) !== 0x06064b50) throw new Error('This ZIP file could not be read.');
      count = Number(rec.getBigUint64(32, true));
      cdSize = Number(rec.getBigUint64(40, true));
      cdOffset = Number(rec.getBigUint64(48, true));
    }
    const buf = await file.slice(cdOffset, cdOffset + cdSize).arrayBuffer();
    const dv = new DataView(buf);
    const bytes = new Uint8Array(buf);
    const utf8 = new TextDecoder('utf-8');
    const latin = new TextDecoder('windows-1252');
    const names = [];
    let pos = 0;
    while (pos + 46 <= buf.byteLength && u32(dv, pos) === 0x02014b50) {
      const flags = u16(dv, pos + 8);
      const nameLen = u16(dv, pos + 28);
      const extraLen = u16(dv, pos + 30);
      const commentLen = u16(dv, pos + 32);
      const raw = bytes.subarray(pos + 46, pos + 46 + nameLen);
      names.push((flags & 0x800 ? utf8 : latin).decode(raw));
      pos += 46 + nameLen + extraLen + commentLen;
    }
    if (!names.length) throw new Error('This ZIP file is empty.');
    return names;
  }

  // Folder names that only say what kind of file is inside, not which chapter.
  const KIND_FOLDER = /^(word|ppts?|powerpoints?|docs?|documents?|slides?|files?|remediated|remediation|original|originals|source|digital[ _-]?assets?)\b/i;

  function analyseZip(names, types, zipName) {
    types = types || 'both';
    let ignored = 0;
    const entries = [];
    names.forEach((full) => {
      const path = full.replace(/\\/g, '/');
      if (path.endsWith('/')) return;
      const parts = path.split('/').filter(Boolean);
      const file = parts[parts.length - 1];
      if (!file || parts[0] === '__MACOSX' || file.startsWith('~$') || file.startsWith('._')) return;
      if (!FILE_EXT.test(file)) { ignored++; return; }
      entries.push({ file: file, folders: parts.slice(0, -1) });
    });
    if (!entries.length) {
      return { error: 'No Word (.doc, .docx) or PowerPoint (.ppt, .pptx) files were found inside this ZIP file.' };
    }
    // A single wrapper folder around everything is not a chapter.
    while (entries.every((e) => e.folders.length > 0 && e.folders[0] === entries[0].folders[0]) && entries[0].folders.length > 0 &&
           new Set(entries.map((e) => e.folders.join('/'))).size > 1) {
      entries.forEach((e) => e.folders.shift());
    }
    const byFolder = (e) => {
      const useful = e.folders.filter((f) => !KIND_FOLDER.test(f));
      return useful.length ? useful[useful.length - 1] : '';
    };
    const byName = (e) => {
      const m = e.file.match(/(?:^|[^a-z])(?:ch|chap|chapter|unit)[\s_.-]*0*(\d+)/i);
      return m ? 'Chapter ' + m[1] : '';
    };
    const folderKeys = new Set(entries.map(byFolder).filter(Boolean));
    const nameKeys = new Set(entries.map(byName).filter(Boolean));
    let pick = byFolder;
    if (folderKeys.size < 2 && nameKeys.size >= 2) pick = byName;
    else if (folderKeys.size < 1 && nameKeys.size >= 1) pick = byName;
    const groups = [];
    const lookup = new Map();
    entries.forEach((e) => {
      const title = pick(e) || 'Course files';
      let g = lookup.get(title);
      if (!g) { g = { title: title, words: [], ppts: [] }; lookup.set(title, g); groups.push(g); }
      (/\.pptx?$/i.test(e.file) ? g.ppts : g.words).push(e.file);
    });
    let usable = splitForeignFiles(mergeChapters(groups));
    const warnings = [];
    if (ignored) warnings.push(ignored + ' other file' + (ignored === 1 ? ' was' : 's were') + ' ignored because only Word and PowerPoint files are read.');
    if (usable.length === 1 && usable[0].title === 'Course files') {
      warnings.push('No chapter folders or chapter numbers were found, so all files were put in one group, "Course files".');
    }
    if (types === 'word' || types === 'ppt') {
      const skipped = sumBy(usable, types === 'word' ? 'ppts' : 'words');
      usable = usable
        .map((c) => ({ title: c.title, words: types === 'ppt' ? [] : c.words, ppts: types === 'word' ? [] : c.ppts }))
        .filter((c) => c.words.length + c.ppts.length > 0);
      if (skipped) {
        warnings.unshift('Skipped ' + skipped + (types === 'word' ? ' PowerPoint' : ' Word') + ' file' + (skipped === 1 ? '' : 's') +
          ' because you chose ' + TYPE_NAMES[types] + '.');
      }
    }
    if (!usable.length) {
      return { error: 'No ' + (types === 'word' ? 'Word' : 'PowerPoint') + ' files were found inside this ZIP file.' };
    }
    return {
      chapters: usable.map((c) => ({ title: c.title, words: c.words, ppts: c.ppts, include: true })),
      warnings: warnings,
      types: types,
      courseTitle: cleanText(String(zipName || '').replace(/\.zip$/i, '').replace(/[_]+/g, ' '))
    };
  }

  let lastZip = null;
  let lastKind = 'page';

  async function runZip() {
    if (!lastZip) return;
    const types = await chooseTypes();
    if (!types) {
      setMessage($('analysisErr'), '');
      setMessage($('analysisMsg'), 'Analysis cancelled. Click Choose file types again when you are ready.');
      return;
    }
    applyAnalysis(analyseZip(lastZip.names, types, lastZip.name), 'ZIP folder');
  }

  $('zipInput').addEventListener('change', async () => {
    const file = $('zipInput').files && $('zipInput').files[0];
    setMessage($('zipError'), '');
    setMessage($('zipStatus'), '');
    if (!file) return;
    if (!/\.zip$/i.test(file.name)) {
      setMessage($('zipError'), 'Choose a .zip file. Right-click the course folder, then Send to > Compressed (zipped) folder.');
      $('zipInput').value = '';
      return;
    }
    try {
      const names = await readZipNames(file);
      lastZip = { name: file.name, names: names };
      lastKind = 'zip';
      $('reanalyse').hidden = false;
      setMessage($('zipStatus'), file.name + ' read: ' + names.length + ' items inside.');
      $('zipInput').value = '';
      await runZip();
    } catch (err) {
      setMessage($('zipError'), err && err.message ? err.message : 'This ZIP file could not be read.');
      $('zipInput').value = '';
    }
  });

  $('reanalyse').addEventListener('click', () => {
    if (lastKind === 'zip') runZip();
    else if (lastHtml) runAnalysis(lastHtml, 'Captured course page');
  });

  /* One-time guide */
  let introLastFocus = null;

  function openIntro() {
    introLastFocus = document.activeElement;
    $('introModal').hidden = false;
    $('introDone').focus();
  }

  function closeIntro() {
    if ($('introModal').hidden) return;
    $('introModal').hidden = true;
    try { localStorage.setItem(INTRO_KEY, '1'); } catch (err) { /* shown again next time */ }
    if (introLastFocus && typeof introLastFocus.focus === 'function' && introLastFocus !== document.body) introLastFocus.focus();
  }

  $('openIntro').addEventListener('click', openIntro);
  ['introClose', 'introSkip', 'introDone'].forEach((id) => $(id).addEventListener('click', closeIntro));
  $('introModal').addEventListener('click', (e) => { if (e.target === $('introModal')) closeIntro(); });

  /* ---------- Assignment generation ---------- */

  function invalidatePreview() {
    state.assignments = null;
    state.manualEnds = null;
    if (typeof refreshEffortOpt === 'function') { try { refreshEffortOpt(); } catch (err) { /* not ready */ } }
    $('messageBody').hidden = true;
    $('messageEmpty').hidden = false;
    updateNav();
    setMessage($('genError'), '');
    $('previewWrap').hidden = true;
    setMessage($('exportMsg'), '');
  }

  function chapterTasks(ch, ci) {
    const chapter = ch.title || 'Chapter ' + (ci + 1);
    const tasks = [];
    ch.words.forEach((name, k) => tasks.push({ chapter: chapter, file: name || chapter + ' - Word file ' + (k + 1), type: 'Word' }));
    ch.ppts.forEach((name, k) => tasks.push({ chapter: chapter, file: name || chapter + ' - PowerPoint file ' + (k + 1), type: 'PowerPoint' }));
    const mixed = ch.words.length > 0 && ch.ppts.length > 0;
    // Use the part numbers in the names only when every file in the chapter has one; otherwise number by position.
    const named = tasks.every((t) => nameRef(t));
    tasks.forEach((t, k) => { t.idx = k; t.inChapter = tasks.length; t.mixed = mixed; t.named = named; });
    return tasks;
  }

  // Split the chapters, in their order, into one consecutive block per member (member order = selection order).
  // Block sizes are chosen so file totals are as even as possible: first the largest block is made as small
  // as possible, then the blocks are evened out. Chapter order is never changed.
  function consecutiveBlocks(sizes, k) {
    const n = sizes.length;
    k = Math.min(k, n);
    const prefix = [0];
    sizes.forEach((v) => prefix.push(prefix[prefix.length - 1] + v));
    const target = prefix[n] / k;
    const better = (x, y) => x.max < y.max - 1e-9 || (Math.abs(x.max - y.max) <= 1e-9 && x.sq < y.sq - 1e-9);
    // best[j][i]: best way to put the first i chapters into j blocks
    const best = [];
    for (let j = 0; j <= k; j++) best.push(new Array(n + 1).fill(null));
    best[0][0] = { max: 0, sq: 0, cut: -1 };
    for (let j = 1; j <= k; j++) {
      for (let i = j; i <= n - (k - j); i++) {
        for (let c = j - 1; c < i; c++) {
          const prev = best[j - 1][c];
          if (!prev) continue;
          const block = prefix[i] - prefix[c];
          const cand = { max: Math.max(prev.max, block), sq: prev.sq + (block - target) * (block - target), cut: c };
          if (!best[j][i] || better(cand, best[j][i])) best[j][i] = cand;
        }
      }
    }
    const ends = [];
    let i = n;
    for (let j = k; j >= 1; j--) {
      ends.unshift(i);
      i = best[j][i].cut;
    }
    return ends; // ends[j] = index after the last chapter of block j
  }

  // Label each file and number it inside its chapter + label group (used where a chapter is split).
  function numberInGroups(list, labeler) {
    const label = labeler || fileLabeler(list);
    const groups = new Map();
    list.forEach((t) => {
      t.label = label(t);
      const key = t.ci + '|' + t.label;
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(t);
    });
    groups.forEach((g) => {
      const named = g.every((t) => nameRef(t));
      g.forEach((t, i) => { t.gidx = i; t.gsize = g.length; t.gnamed = named; });
    });
  }

  // Chapter-wise: chapter by chapter, split into blocks with equal file counts (differ by at most one).
  // A chapter too big for one person is shared, and the message names where it is split (e.g. 15-1 to 15-7).
  function distributeByChapter(members, chapters, opt) {
    const load = {};
    members.forEach((m) => { load[m] = { word: 0, ppt: 0, chapters: [], parts: [] }; });
    const all = [];
    chapters.forEach((ch, ci) => chapterTasks(ch, ci).forEach((t) => { t.ci = ci; all.push(t); }));
    numberInGroups(all);
    const k = Math.min(members.length, all.length);
    let ends = opt && opt.ends && opt.ends.length === k && opt.ends[k - 1] === all.length ? opt.ends : null;
    if (!ends && opt && opt.effort) ends = consecutiveBlocks(all.map(effortOf), k);
    if (!ends) {
      const base = Math.floor(all.length / Math.max(k, 1));
      const extra = all.length - base * k;
      ends = [];
      let sum = 0;
      for (let j = 0; j < k; j++) { sum += base + (j < extra ? 1 : 0); ends.push(sum); }
    }
    const tasks = [];
    let at = 0;
    for (let j = 0; j < k; j++) {
      const m = members[j];
      const slice = all.slice(at, ends[j]);
      at = ends[j];
      slice.forEach((t) => {
        load[m][t.type === 'Word' ? 'word' : 'ppt'] += 1;
        if (!load[m].chapters.includes(t.chapter)) load[m].chapters.push(t.chapter);
        tasks.push(Object.assign(t, { assignee: m }));
      });
      if (slice.length) load[m].parts = [chapterSpan(slice, true)];
    }
    // Chapter-wise also names the kind of file (LPLN, ALC ...) so the message reads the same.
    const kindOf = fileLabeler(tasks);
    tasks.forEach((t) => { if (!t.label) t.label = kindOf(t); });
    return { tasks: tasks, load: load, ends: ends };
  }

  // Where a file sits: its part number from the name (15-3), or its place in the chapter.
  // Chapter and part from a file name: "CH15-10" -> 15-10, "CH03_0301" -> 3-1, "CH12-1203" -> 12-3
  // (the part repeats the chapter's two digits, which are dropped along with leading zeros).
  function nameRef(t) {
    const m = String(t.file).match(/ch(?:ap(?:ter)?)?[\s_]*(\d+)\s*[-_.]\s*(\d+)(?=\D*$|[_\s.-])/i) ||
      // no CH marker: "_SESx_6-2.docx" -> 6-2 (the file's own numbers)
      String(t.file).match(/[_\s](\d{1,3})\s*-\s*(\d{1,3})(?:\.[a-z0-9]+)?$/i);
    if (!m) return '';
    const ch = String(Number(m[1]));
    let part = m[2];
    const pad = ch.padStart(2, '0');
    if (part.length >= 3 && part.startsWith(pad) && part.length > pad.length) part = part.slice(pad.length);
    part = String(Number(part));
    return ch + '-' + part;
  }

  function partRef(t) {
    return t.named ? nameRef(t) : chapterShort(t.chapter) + '-' + (t.idx + 1);
  }

  // "3 to 12" for whole chapters, "12 to 15-7" or "15-8 to 15-14" where a chapter is shared.
  // A shared chapter with both Word and PowerPoint repeats part numbers, so the type is added:
  // "15-4 to 15-10 ( Word )", "15-18 ( Word ) to 15-1 ( PPT )".
  function chapterSpan(list, words) {
    const first = list[0];
    const last = list[list.length - 1];
    const pre = words ? 'Chapter ' : '';
    const startsWhole = first.idx === 0;
    const endsWhole = last.idx === last.inChapter - 1;
    const sameChapter = first.chapter === last.chapter;
    if (sameChapter && startsWhole && endsWhole) return pre + chapterShort(first.chapter);
    // A group that is not a numbered chapter ("SESx files") is always named by its file numbers.
    const numbered = (c) => chapterShort(c) !== c;
    const fromPart = !startsWhole || !numbered(first.chapter);
    const toPart = !endsWhole || (sameChapter && fromPart) || !numbered(last.chapter);
    const from = pre + (fromPart ? fileRef(first) : chapterShort(first.chapter));
    const to = pre + (toPart ? fileRef(last) : chapterShort(last.chapter));
    // Where a chapter is split, say which kind of file the number belongs to.
    const tagFrom = fromPart ? ' ( ' + first.label + ' )' : '';
    const tagTo = toPart ? ' ( ' + last.label + ' )' : '';
    if (tagFrom && tagFrom === tagTo) return from + ' to ' + to + tagTo;
    return from + tagFrom + ' to ' + to + tagTo;
  }

  // File-wise: every Word file in chapter order, then every PowerPoint file in chapter order,
  // split into consecutive blocks with equal file counts (differ by at most one).
  function distributeByFile(members, chapters, opt) {
    const load = {};
    members.forEach((m) => { load[m] = { word: 0, ppt: 0, chapters: [], parts: [] }; });
    const words = [];
    const ppts = [];
    chapters.forEach((ch, ci) => chapterTasks(ch, ci).forEach((t) => { t.ci = ci; (t.type === 'Word' ? words : ppts).push(t); }));
    // Within each type, files go label by label (e.g. all LOBJ, then all LOUT), each in chapter order.
    const label = fileLabeler(words.concat(ppts));
    [words, ppts].forEach((list) => {
      const order = new Map();
      list.forEach((t) => { const k = label(t); if (!order.has(k)) order.set(k, order.size); });
      list.forEach((t, i) => { t.pos = i; });
      list.sort((x, y) => order.get(label(x)) - order.get(label(y)) || x.ci - y.ci || x.pos - y.pos);
    });
    numberInGroups(words, label);
    numberInGroups(ppts, label);
    words.forEach((t, i) => { t.seq = i + 1; });
    ppts.forEach((t, i) => { t.seq = i + 1; });
    const all = words.concat(ppts);
    const kk = Math.min(members.length, all.length);
    const ends = opt && opt.ends && opt.ends.length === kk && opt.ends[kk - 1] === all.length ? opt.ends : consecutiveBlocks(all.map((t) => (opt && opt.effort ? effortOf(t) : 1)), members.length);
    const tasks = [];
    let start = 0;
    ends.forEach((end, j) => {
      const m = members[j];
      const slice = all.slice(start, end);
      slice.forEach((t) => {
        load[m][t.type === 'Word' ? 'word' : 'ppt'] += 1;
        if (!load[m].chapters.includes(t.chapter)) load[m].chapters.push(t.chapter);
        tasks.push(Object.assign(t, { assignee: m }));
      });
      [['Word', 'Word'], ['PowerPoint', 'PPT']].forEach(([type, short]) => {
        const part = slice.filter((t) => t.type === type);
        if (!part.length) return;
        const first = part[0];
        const last = part[part.length - 1];
        const nums = first.seq === last.seq ? String(first.seq) : first.seq + '\u2013' + last.seq;
        const chs = first.chapter === last.chapter ? first.chapter : first.chapter + ' to ' + last.chapter;
        load[m].parts.push(short + ' ' + nums + ' (' + chs + ')');
      });
      start = end;
    });
    return { tasks: tasks, load: load, ends: ends };
  }

  function rangeText(l) {
    return l.parts ? l.parts.join(' + ') : chapterRange(l.chapters);
  }

  function selectedMethod() {
    const checked = document.querySelector('input[name="method"]:checked');
    return checked && checked.value === 'file' ? 'file' : 'chapter';
  }

  // "Chapter 01 to Chapter 07 (7 chapters)"
  function chapterRange(list) {
    if (list.length === 0) return '';
    if (list.length === 1) return list[0];
    return list[0] + ' to ' + list[list.length - 1] + ' (' + list.length + ' chapters)';
  }

  function renderPreview(light) {
    const a = state.assignments;
    $('summaryGrid').innerHTML = [
      ['Team members', a.members.length],
      ['Word files', a.wordCount],
      ['PowerPoint files', a.pptCount],
      ['Total tasks', a.tasks.length],
      ['Due date', a.dueDate ? formatDate(a.dueDate) : 'No deadline']
    ].map(([label, value]) =>
      '<div class="stat"><span class="total-label">' + esc(label) + '</span><strong>' + esc(value) + '</strong></div>'
    ).join('');

    $('workloadBody').innerHTML = a.members.map((m) => {
      const l = a.load[m];
      return '<tr><td>' + esc(m) + '</td><td>' + (l.word + l.ppt ? esc(shortFiles(a, m)) : '<span class="help">Nothing assigned (more members than items)</span>') + '</td><td class="num">' + l.word + '</td><td class="num">' + l.ppt + '</td><td class="num">' + (l.word + l.ppt) + '</td></tr>';
    }).join('');

    collapsible($('workloadBody'), 'workload', 'members', $('workloadBody').closest('.table-wrap'));
    $('previewWrap').hidden = false;
    updateNav();
    // Motion: numbers count up, rows slide in one after another (not while the split is being adjusted).
    if (!light) {
      $('summaryGrid').querySelectorAll('strong').forEach((el) => countUp(el));
      $('workloadBody').querySelectorAll('tr').forEach((tr, i) => reveal(tr, i));
      $('workloadBody').querySelectorAll('td.num').forEach((el) => countUp(el));
    }
    renderSplit();
    renderForecast();
    renderMessage();
  }

  /* ---------- Message for the team (Teams) ---------- */

  // "Chapter 05" -> "5"; anything else (e.g. "Chapter 00 Front Matter") stays as written.
  function chapterShort(title) {
    const m = String(title).match(/^\s*(?:chapter|unit|module|lesson)\s*[-:.]?\s*0*(\d+)\s*$/i);
    return m ? m[1] : String(title);
  }

  const TYPE_SHORT = { Word: 'Word', PowerPoint: 'PPT' };
  const capitalise = (name) => name.charAt(0).toUpperCase() + name.slice(1);

  // One line per member, e.g. "1 to 6", "13 ( Word ) to 4 ( PPT )", "9 to 14 ( PPT )".
  // A file's label is what is left of its name after removing the parts every file shares (book code,
  // ISBN...), chapter numbers and the extension: "Friis_3e_CH01_LOBJ.docx" -> "LOBJ".
  const splitName = (name) => String(name).replace(/\.[a-z0-9]+$/i, '').split(/[_\-\s.]+/).filter(Boolean);
  const isNumberish = (tok) => /^(?:ch|chap|chapter|c|u|unit|m|mod|module|l|lesson)?0*\d+[a-z]?$/i.test(tok);

  function fileLabeler(tasks) {
    const counts = new Map();
    tasks.forEach((t) => new Set(splitName(t.file).map((x) => x.toLowerCase())).forEach((x) => counts.set(x, (counts.get(x) || 0) + 1)));
    const common = new Set(Array.from(counts).filter(([, n]) => n >= tasks.length * 0.9).map(([x]) => x));
    const label = (t) => {
      const words = splitName(t.file).filter((x) => !isNumberish(x));
      // Words shared by almost every file (a book title) are dropped, unless that would leave nothing: "ALC" stays when most files are ALC.
      const own = words.filter((x) => !common.has(x.toLowerCase()));
      return (own.length ? own : words).join(' ');
    };
    // Each file shows its own kind (LPLN, ALC ...); a missing or very long one falls back to Word / PPT.
    return (t) => { const l = label(t); return l && l.length <= 30 ? l : TYPE_SHORT[t.type]; };
  }

  // One line per member in the team's style: "1 to 6 ( LOBJ )", "13 ( LOBJ ) to 4 ( LOUT )".
  // "_SESx_CH15-10.docx" -> "15-10"; a file with no part number gives its chapter number.
  // File-wise: the part from the name, else the file's place among its chapter's files of the same label.
  function fileRef(t) {
    if (t.gnamed) return nameRef(t);
    return t.gsize > 1 ? chapterShort(t.chapter) + '-' + (t.gidx + 1) : chapterShort(t.chapter);
  }

  // One line per member in the team's style.
  // Chapter-wise: chapters only ("1 to 6"). File-wise: file numbers and labels ("13-1 ( LOBJ ) to 4-2 ( LOUT )").
  function allocation(a, m) {
    const mine = a.tasks.filter((t) => t.assignee === m);
    if (!mine.length) return 'No files this time';
    const first = mine[0];
    const last = mine[mine.length - 1];
    if (a.method !== 'file') return chapterSpan(mine, false);
    const from = fileRef(first);
    const to = fileRef(last);
    const lf = first.label;
    const ll = last.label;
    // The kind of file is named beside every number, so each end reads on its own: "3-3 ( SESx ) to 12-3 ( SESx )".
    if (first === last || (from === to && lf === ll)) return from + ' ( ' + lf + ' )';
    return from + ' ( ' + lf + ' ) to ' + to + ' ( ' + ll + ' )';
  }


  // A file in short form: "CH01_LOUT" -> "1 ( LOUT )", "CH15-3_SESx" -> "15-3 ( SESx )", "SESx_7-1" -> "7-1 ( SESx )".
  function fileShort(t) {
    const label = t.label || TYPE_SHORT[t.type];
    const part = nameRef(t);
    const ch = String(t.file).match(/ch(?:ap(?:ter)?)?[\s_]*0*(\d+)/i);
    if (isUnidentified({ title: t.chapter })) {
      // No chapter to name: the file's own name (without the ISBN and the extension) says exactly which file it is.
      const stem = String(t.file).replace(/\.[a-z0-9]+$/i, '').replace(/^\d{10,}[_\-\s]*/, '').trim();
      // Only the kind and the number: "RPEX_31_The_Well-Read_Patient" -> "RPEX_31", "PFP_Patient_D" -> "PFP_D".
      const toks = stem.split(/[_\s]+/).filter(Boolean);
      const kind = toks.find((x) => !/^\d+$/.test(x)) || label;
      const numTok = toks.slice(toks.indexOf(kind) + 1).find((x) => /^0*\d+$/.test(x));
      const lastTok = toks.length > 1 ? toks[toks.length - 1] : '';
      const id = numTok ? numTok : (lastTok && lastTok.length <= 2 ? lastTok : (t.gidx !== undefined ? String(t.gidx + 1) : ''));
      return 'Not identified ( ' + kind + (id ? '_' + id : '') + ' )';
    }
    const num = part || (ch ? ch[1] : chapterShort(t.chapter));
    return num + ' ( ' + label + ' )';
  }

  function shortFiles(a, m) {
    const mine = a.tasks.filter((t) => t.assignee === m);
    if (!mine.length) return 'No files this time';
    const from = fileShort(mine[0]);
    const to = fileShort(mine[mine.length - 1]);
    return from === to ? from : from + ' - ' + to;
  }

  // The message is a list of lines, so the copy keeps the exact layout and blank lines of the template.
  // kind: 'title' and 'label' are bold, 'alloc' is "Name: range" with a bold name, 'note' is bold red.
  function buildMessage(a, only) {
    const paths = [
      ['Orginal ( For Your Reference )', $('pathOriginal').value.trim()],
      // PowerPoint-only work has no tagging-team folder
      a.wordCount > 0 ? ['From Tagging Team', $('pathTagging').value.trim()] : ['', ''],
      ['To post remediated Files ( For Our Reference )', $('pathRemediated').value.trim()]
    ].filter((p) => p[0] && p[1]);
    const lines = [];
    // What kind of work this is goes beside the title.
    // Word only: integrity check. PowerPoint only: PPT only. Both together: nothing beside the title.
    const tag = a.wordCount > 0 && a.pptCount > 0 ? '' : a.wordCount > 0 ? '( Do integrity check)' : a.pptCount > 0 ? '(PPT only)' : '';
    const head = [a.courseTitle, tag].filter(Boolean).join(' ');
    if (head) lines.push({ kind: 'title', text: head }, { kind: 'blank' });
    paths.forEach((p) => lines.push({ kind: 'label', text: p[0] }, { kind: 'text', text: p[1] }, { kind: 'blank' }));
    lines.push({ kind: 'label', text: 'Chapter Allocation' }, { kind: 'blank' });
    // Each line names the first and last file in short form: "1 ( LOUT ) - 9 ( LOUT )".
    (only ? [only] : a.members).forEach((m) => lines.push({ kind: 'alloc', id: m, name: capitalise(m), text: shortFiles(a, m) }));
        const note = $('teamNote').value.replace(/\s+$/, '');
    if (note.trim()) {
      lines.push({ kind: 'blank' });
      note.split('\n').forEach((t) => lines.push(t.trim() ? { kind: 'note', text: t } : { kind: 'blank' }));
    }
    // Last line: what kind of work this is.
    return lines;
  }

  function messageText(lines) {
    return lines.map((l) => l.kind === 'blank' ? '' : l.kind === 'alloc' ? l.name + ': ' + l.text : l.text).join('\n');
  }

  // Escape, and keep runs of spaces as typed.
  const keepSpaces = (t) => esc(t).replace(/ {2}/g, ' &nbsp;');

  function lineHtml(l) {
    if (l.kind === 'blank') return '';
    if (l.kind === 'title' || l.kind === 'label') return '<b>' + keepSpaces(l.text) + '</b>';
    if (l.kind === 'alloc') return '<b>' + esc(l.name) + ':</b> ' + keepSpaces(l.text);
    if (l.kind === 'note') return '<b><span style="color:#C4314B">' + keepSpaces(l.text) + '</span></b>';
    return keepSpaces(l.text);
  }

  // Teams keeps bold, colour and line breaks from pasted HTML.
  function messageHtml(lines) {
    return '<div>' + lines.map(lineHtml).join('<br>') + '</div>';
  }

  function renderMessage() {
    const a = state.assignments;
    if (!a) return;
    $('pathTaggingField').hidden = a.wordCount === 0;
    const lines = buildMessage(a);
    $('messagePreview').innerHTML = lines.map((l) => {
      const inner = l.kind === 'blank' ? '&nbsp;' : lineHtml(l).replace(' style="color:#C4314B"', ' class="msg-red"');
      return '<div class="ml ml-' + l.kind + '">' + inner + '</div>';
    }).join('');
    // Animate the names only when the message first appears, not on every keystroke.
    if ($('messageBody').hidden) $('messagePreview').querySelectorAll('.ml-alloc').forEach((row, i) => reveal(row, i));
    $('messageBody').hidden = false;
    $('messageEmpty').hidden = true;
  }

  async function copyRich(html, text) {
    try {
      if (navigator.clipboard && window.ClipboardItem) {
        await navigator.clipboard.write([new ClipboardItem({
          'text/html': new Blob([html], { type: 'text/html' }),
          'text/plain': new Blob([text], { type: 'text/plain' })
        })]);
        return true;
      }
    } catch (err) { /* try the next way */ }
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch (err) { /* try the next way */ }
    const box = document.createElement('div');
    box.contentEditable = 'true';
    box.style.cssText = 'position:fixed;left:-9999px;top:0';
    box.innerHTML = html;
    document.body.appendChild(box);
    const range = document.createRange();
    range.selectNodeContents(box);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
    let ok = false;
    try { ok = document.execCommand('copy'); } catch (err) { ok = false; }
    sel.removeAllRanges();
    box.remove();
    return ok;
  }

  async function copyMessage(only) {
    const a = state.assignments;
    if (!a) return;
    const msg = buildMessage(a, only);
    const ok = await copyRich(messageHtml(msg), messageText(msg));
    setMessage($('copyMsg'), ok
      ? (only ? 'Copied the message for ' + capitalise(only) + '.' : 'Copied the message for the whole team.') + ' Paste it into your Teams group with Ctrl+V.'
      : 'Copying was blocked by the browser. Select the preview below and press Ctrl+C instead.');
  }

  // One button: copies the message and downloads the Excel sheet together.
  $('copyAll').addEventListener('click', async () => {
    const sheet = exportExcel();
    await copyMessage();
    if (sheet) $('copyMsg').textContent += ' The Excel sheet was downloaded too.';
  });

  /* ---------- Due date: today or a later day only ---------- */
  const todayISO = () => {
    const d = new Date();
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  };
  // A half-typed year (0002, 0020 ...) is not a date yet: it never blocks or complains while the field is being typed in.
  const dueTyping = () => { const v = $('dueDate').value; return !!v && Number(v.slice(0, 4)) < 1000 && document.activeElement === $('dueDate'); };
  const dueOk = () => { const v = $('dueDate').value; return !v || dueTyping() || v >= todayISO(); };
  // Touching the min attribute while the person is typing makes Chrome restart the year field, so it is set only when it really changes.
  const setDueMin = () => { const t = todayISO(); if ($('dueDate').getAttribute('min') !== t) $('dueDate').min = t; };
  function checkDue(final) {
    setDueMin();
    const ok = dueOk();
    // The message appears only once the date is complete (or the field is left).
    const show = !ok && (final || !dueTyping());
    $('dueDate').setAttribute('aria-invalid', String(!ok));
    setMessage($('dueDate-error'), show ? 'The due date cannot be in the past. Choose today or a later day.' : '');
    return ok;
  }
  setDueMin();
  // While a year is only half typed nothing on the page is touched at all.
  $('dueDate').addEventListener('input', () => { if (dueTyping()) return; checkDue(); updateNav(); });
  $('dueDate').addEventListener('change', () => { checkDue(); updateNav(); });
  $('dueDate').addEventListener('blur', () => { checkDue(true); updateNav(); });
  $('dueDate').addEventListener('focus', setDueMin);

  // Enter in the name or the date moves on to the next step, like pressing Next.
  ['assignedBy', 'dueDate'].forEach((id) => $(id).addEventListener('keydown', (e) => {
    if (e.key !== 'Enter' || e.isComposing) return;
    if (id === 'dueDate' && $('dueDate').validity.badInput) return;
    e.preventDefault();
    const next = $('nextStep');
    if (!next.hidden && !next.disabled) next.click();
  }));

  // Tab in an empty note fills the usual sentence with the deadline from step 1.
  const noteSample = () => {
    const d = dueOk() ? $('dueDate').value : '';
    return 'Please post your files in WAMS' + (d ? ' and the Deadline is ' + formatDate(d) + '.' : '.');
  };
  function refreshNoteHint() {
    $('teamNote').placeholder = 'e.g. ' + noteSample();
  }
  $('teamNote').addEventListener('keydown', (e) => {
    if (e.key === 'Tab' && !e.shiftKey && !e.ctrlKey && !e.altKey && !e.metaKey && $('teamNote').value.trim() === '') {
      e.preventDefault();
      $('teamNote').value = noteSample();
      $('teamNote').dispatchEvent(new Event('input', { bubbles: true }));
    }
  });
  $('dueDate').addEventListener('input', refreshNoteHint);
  $('dueDate').addEventListener('change', refreshNoteHint);
  refreshNoteHint();
  ['pathOriginal', 'pathTagging', 'pathRemediated', 'teamNote'].forEach((id) =>
    $(id).addEventListener('input', () => { setMessage($('copyMsg'), ''); renderMessage(); }));

  function generateAssignments() {
    const assignedBy = $('assignedBy').value.trim();
    rememberAssigner();
    const chapters = included();
    const wordCount = sumBy(chapters, 'words');
    const pptCount = sumBy(chapters, 'ppts');
    const total = wordCount + pptCount;
    const missingName = !assignedBy;
    const badDue = !checkDue();
    const noMembers = state.selected.length === 0;
    const noFiles = total === 0;

    $('assignedBy').setAttribute('aria-invalid', String(missingName));
    setMessage($('assignedBy-error'), missingName ? 'Please enter the name of the person assigning the work.' : '');
    setMessage($('teamError'), noMembers ? 'Select at least one team member before generating assignments.' : '');
    setMessage($('genError'), noFiles ? 'Add at least one Word or PowerPoint file in an included chapter, using manual input or the HTML source.' : '');

    if (missingName || badDue || noMembers || noFiles) {
      invalidatePreview();
      // invalidatePreview clears the general message, so set it again
      setMessage($('genError'), noFiles ? 'Add at least one Word or PowerPoint file in an included chapter, using manual input or the HTML source.' : '');
      if (missingName || badDue) { showStep(1); (missingName ? $('assignedBy') : $('dueDate')).focus(); }
      else if (noMembers) { showStep(2); $('openMembers').focus(); }
      else { showStep(3); setMessage($('courseError'), 'Add at least one Word or PowerPoint file in an included chapter. Open Method A to check the chapters.'); $('manualToggle').focus(); }
      return null;
    }

    const members = state.selected.slice();
    const method = selectedMethod();
    const useEffort = !$('effortOn').disabled && $('effortOn').checked;
    if (useEffort) EFFORT = effortModel();
    const opt = { effort: useEffort, ends: state.manualEnds };
    const dist = method === 'file' ? distributeByFile(members, chapters, opt) : distributeByChapter(members, chapters, opt);
    const manual = !!(opt.ends && dist.ends && opt.ends.join() === dist.ends.join());
    if (!manual) state.manualEnds = null;
    state.assignments = {
      ends: dist.ends,
      manual: manual,
      effort: useEffort,
      effortRates: useEffort ? { word: EFFORT.word, ppt: EFFORT.ppt } : null,
      method: method,
      courseTitle: state.courseTitle.trim(),
      assignedBy: assignedBy,
      dueDate: $('dueDate').value,
      members: members,
      tasks: dist.tasks,
      load: dist.load,
      wordCount: wordCount,
      pptCount: pptCount,
      generatedAt: new Date()
    };
    setMessage($('genError'), '');
    setMessage($('exportMsg'), '');
    renderPreview();
    return state.assignments;
  }

  /* ---------- Excel export (SheetJS) ---------- */

  function buildWorkbook(a) {
    const wb = XLSX.utils.book_new();

    const summary = [
      ['Assigner - Assignment Report'],
      [],
      ['Course title', a.courseTitle || 'Not provided'],
      ['Assigned by', a.assignedBy],
      ['Assigning method', METHOD_NAMES[a.method]],
      ['Due date', a.dueDate ? formatDate(a.dueDate) : 'No deadline set'],
      ['Generated on', a.generatedAt.toLocaleString()],
      ['Team members', a.members.join(', ')],
      ['Word files', a.wordCount],
      ['PowerPoint files', a.pptCount],
      ['Total files', a.wordCount + a.pptCount],
      ['Saved stamp (used by History)', a.generatedAt.toISOString()]
    ];
    const wsSummary = XLSX.utils.aoa_to_sheet(summary);
    wsSummary['!cols'] = [{ wch: 22 }, { wch: 60 }];
    XLSX.utils.book_append_sheet(wb, wsSummary, 'Summary');

    const taskRows = [['No.', 'Chapter', 'File name', 'File reference (as in the Teams message)', 'Task type', 'Assigned to', 'Status']];
    a.tasks.forEach((t, i) => taskRows.push([i + 1, t.chapter, t.file, fileShort(t), t.type, t.assignee, 'Not started']));
    const wsTasks = XLSX.utils.aoa_to_sheet(taskRows);
    wsTasks['!cols'] = [{ wch: 6 }, { wch: 28 }, { wch: 48 }, { wch: 36 }, { wch: 13 }, { wch: 22 }, { wch: 14 }];
    wsTasks['!autofilter'] = { ref: 'A1:G' + taskRows.length };
    XLSX.utils.book_append_sheet(wb, wsTasks, 'Assignments');

    const loadRows = [['Team member', 'Assigned range', 'Word files', 'PowerPoint files', 'Total files']];
    let totalWord = 0;
    let totalPpt = 0;
    a.members.forEach((m) => {
      const l = a.load[m];
      totalWord += l.word;
      totalPpt += l.ppt;
      loadRows.push([m, l.word + l.ppt ? shortFiles(a, m) : 'None', l.word, l.ppt, l.word + l.ppt]);
    });
    loadRows.push(['Total', '', totalWord, totalPpt, totalWord + totalPpt]);
    const wsLoad = XLSX.utils.aoa_to_sheet(loadRows);
    wsLoad['!cols'] = [{ wch: 24 }, { wch: 60 }, { wch: 14 }, { wch: 18 }, { wch: 14 }];
    XLSX.utils.book_append_sheet(wb, wsLoad, 'Workload');

    const byChapter = new Map();
    a.tasks.forEach((t) => {
      if (!byChapter.has(t.chapter)) byChapter.set(t.chapter, { word: 0, ppt: 0, owners: [] });
      if (!byChapter.get(t.chapter).owners.includes(t.assignee)) byChapter.get(t.chapter).owners.push(t.assignee);
      byChapter.get(t.chapter)[t.type === 'Word' ? 'word' : 'ppt'] += 1;
    });
    const chapterRows = [['Chapter', 'Assigned to', 'Word files', 'PowerPoint files', 'Total files']];
    byChapter.forEach((v, k) => chapterRows.push([k, v.owners.join(', '), v.word, v.ppt, v.word + v.ppt]));
    const wsChapters = XLSX.utils.aoa_to_sheet(chapterRows);
    wsChapters['!cols'] = [{ wch: 30 }, { wch: 22 }, { wch: 14 }, { wch: 18 }, { wch: 14 }];
    XLSX.utils.book_append_sheet(wb, wsChapters, 'By Chapter');
    return wb;
  }

  function exportExcel(given) {
    setMessage($('exportMsg'), '');
    if (typeof XLSX === 'undefined') {
      setMessage($('exportMsg'), 'The Excel library did not load. Reinstall Assigner with the setup file.');
      return false;
    }
    const a = given || state.assignments;
    if (!a) {
      setMessage($('exportMsg'), 'Generate the assignments in step 4 first.');
      return false;
    }

    const wb = buildWorkbook(a);

    // Named like the course folder: the course title as it is, without characters Windows does not allow.
    const fileName = (a.courseTitle || 'Course').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120) || 'Course';
    XLSX.writeFile(wb, fileName + '.xlsx');
    setMessage($('exportMsg'), '');
    return true;
  }

  /* ---------- Wire up the remaining controls ---------- */

  $('assignedBy').addEventListener('input', () => {
    if ($('assignedBy').value.trim()) setMessage($('assignedBy-error'), '');
    updateNav();
    invalidatePreview();
  });

  $('dueDate').addEventListener('change', invalidatePreview);
  $('generate').addEventListener('click', () => { state.manualEnds = null; generateAssignments(); });
  document.querySelectorAll('input[name="method"]').forEach((r) => r.addEventListener('change', () => {
    try { localStorage.setItem(METHOD_KEY, selectedMethod()); } catch (err) { /* not saved */ }
    invalidatePreview();
  }));

  /* ---------- Step pages ---------- */

  const STEP_NAMES = ['', 'Details', 'Team', 'Course', 'Assign', 'Message'];
  var currentStep = 1;   // var: read by updateNav before this line runs
  let furthestStep = 1;
  let lastShown = 1;

  // Whether a step is finished, without showing any message.
  function stepDone(n) {
    if (n === 1) return $('assignedBy').value.trim() !== '' && dueOk();
    if (n === 2) return state.selected.length > 0;
    if (n === 3) { const inc = included(); return sumBy(inc, 'words') + sumBy(inc, 'ppts') > 0; }
    if (n === 4) return !!state.assignments;
    return true;
  }

  const STEP_TODO = ['', 'Enter who is assigning the work to continue.', 'Select at least one team member to continue.',
    'Click the logo on the Ninja Scout course page, or add files in Method A, to continue.', 'Click Generate Assignments to continue.', ''];

  // Next appears only when the current step is complete; later tabs unlock the same way.
  // Completed: this assignment is finished, so go back to the home page (step 1) with everything cleared.
  // The saved team list stays.
  $('completeBtn').addEventListener('click', () => {
    saveToHistory();
    try { sessionStorage.removeItem('assigningAssistant.lastCapture'); } catch (err) { /* nothing kept */ }
    const finish = () => location.reload();
    if (extStore) extStore.remove(['capture', 'captureError']).then(finish, finish);
    else finish();
  });

  function updateNav() {
    if (typeof currentStep === 'undefined') return;
    const ready = stepDone(currentStep);
    const next = $('nextStep');
    const wasHidden = next.hidden;
    next.hidden = currentStep === 5 || !ready;
    if (wasHidden && !next.hidden) reveal(next, 0);
    const done = $('completeBtn');
    const wasDoneHidden = done.hidden;
    done.hidden = currentStep !== 5;
    if (wasDoneHidden && !done.hidden) reveal(done, 0);
    $('stepCount').textContent = 'Step ' + currentStep + ' of 5: ' + STEP_NAMES[currentStep] + (ready || currentStep === 5 ? '' : '. ' + STEP_TODO[currentStep]);
    let open = true;
    document.querySelectorAll('.step-tab').forEach((tab) => {
      const k = Number(tab.dataset.go);
      const locked = !open && k !== currentStep;
      tab.disabled = locked;
      tab.toggleAttribute('data-locked', locked);
      if (!stepDone(k)) open = false;
    });
  }

  // Checks a step before moving past it. Shows the reason and returns false when it isn't ready.
  function stepReady(n) {
    if (n === 1) {
      const ok = $('assignedBy').value.trim() !== '';
      $('assignedBy').setAttribute('aria-invalid', String(!ok));
      setMessage($('assignedBy-error'), ok ? '' : 'Please enter the name of the person assigning the work.');
      if (!ok) { $('assignedBy').focus(); return false; }
      if (!checkDue()) { $('dueDate').focus(); return false; }
      return true;
    }
    if (n === 2) {
      const ok = state.selected.length > 0;
      setMessage($('teamError'), ok ? '' : 'Select at least one team member before going on.');
      if (!ok) $('openMembers').focus();
      return ok;
    }
    if (n === 3) {
      const inc = included();
      const ok = sumBy(inc, 'words') + sumBy(inc, 'ppts') > 0;
      setMessage($('courseError'), ok ? '' : 'Add at least one Word or PowerPoint file in an included chapter. Open Method A to check the chapters.');
      if (!ok) $('manualToggle').focus();
      return ok;
    }
    if (n === 4) return !!(state.assignments || generateAssignments());
    return true;
  }


  /* ---------- Assigned by: remembered names, Tab applies the suggestion ---------- */

  /* ---------- History: every completed assignment is kept on this computer ---------- */

  const HISTORY_KEY = 'assigner.history.v1';
  const readHistory = () => { try { const h = JSON.parse(localStorage.getItem(HISTORY_KEY) || '[]'); return Array.isArray(h) ? h : []; } catch (err) { return []; } };
  const writeHistory = (h) => { try { localStorage.setItem(HISTORY_KEY, JSON.stringify(h)); historyChanged(); return true; } catch (err) { return false; } };

  function saveToHistory() {
    const a = state.assignments;
    if (!a) return false;
    const msg = buildMessage(a);
    const rec = {
      id: Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
      savedAt: new Date().toISOString(),
      title: a.courseTitle || 'Course',
      assignedBy: a.assignedBy || '',
      dueDate: a.dueDate || '',
      members: a.members.map((m) => ({ name: m, range: shortFiles(a, m), word: a.load[m].word, ppt: a.load[m].ppt })),
      wordCount: a.wordCount,
      pptCount: a.pptCount,
      messageText: messageText(msg),
      messageHtml: messageHtml(msg),
      assignment: a
    };
    const h = readHistory();
    h.unshift(rec);
    let saved = writeHistory(h.slice(0, 300));
    // If the browser is full, drop the oldest records until it fits.
    for (let n = 150; !saved && n >= 10; n = Math.floor(n / 2)) saved = writeHistory(h.slice(0, n));
    try { sessionStorage.setItem('assigner.justSaved', saved ? rec.title : ''); } catch (err) { /* nothing kept */ }
    return saved;
  }

  const hModal = $('historyModal');
  let histFocus = null;
  const fmtStamp = (iso) => new Date(iso).toLocaleString(undefined, { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' });

  function updateHistCount() {
    const n = readHistory().length;
    $('histCount').textContent = n;
    $('histCount').hidden = n === 0;
  }

  // Sorting works like a file list: press a heading; press it again to reverse.
  const histSort = { key: 'date', dir: 'desc' };
  let histOpenKey = null;
  const titleKey = (t) => String(t || '').toLowerCase().replace(/\s+/g, ' ').trim();

  // One row per course: every time the same title was assigned is kept inside it.
  function courseGroups() {
    const map = new Map();
    readHistory().forEach((r) => {
      const k = titleKey(r.title);
      if (!map.has(k)) map.set(k, { key: k, title: r.title, runs: [] });
      map.get(k).runs.push(r);
    });
    const groups = Array.from(map.values());
    groups.forEach((g) => {
      g.runs.sort((x, y) => new Date(y.savedAt) - new Date(x.savedAt));
      g.title = g.runs[0].title;
      g.latest = g.runs[0].savedAt;
    });
    return groups;
  }

  function sortedGroups() {
    const q = $('histSearch').value.trim().toLowerCase();
    const rows = courseGroups().filter((g) => !q || g.runs.some((r) => (r.title + ' ' + r.assignedBy + ' ' + r.members.map((m) => m.name).join(' ')).toLowerCase().includes(q)));
    const f = histSort.dir === 'asc' ? 1 : -1;
    rows.sort((x, y) => histSort.key === 'title'
      ? f * x.title.localeCompare(y.title, undefined, { numeric: true, sensitivity: 'base' })
      : f * (new Date(x.latest) - new Date(y.latest)));
    return rows;
  }

  function renderHistory() {
    const total = readHistory().length;
    const rows = sortedGroups();
    $('histClear').hidden = total === 0;
    document.querySelectorAll('.hist-table th[data-col]').forEach((th) => {
      const on = th.dataset.col === histSort.key;
      th.setAttribute('aria-sort', on ? (histSort.dir === 'asc' ? 'ascending' : 'descending') : 'none');
      th.querySelector('.arrow').textContent = on ? (histSort.dir === 'asc' ? '\u25B2' : '\u25BC') : '';
    });
    $('histBody').innerHTML = rows.map((g, i) =>
      '<tr><td class="c-no">' + (i + 1) + '</td>' +
      '<td><button type="button" class="link-btn" data-open="' + esc(g.key) + '">' + esc(g.title) + '</button>' +
      (g.runs.length > 1 ? ' <span class="hist-times">' + g.runs.length + ' assignments</span>' : '') + '</td>' +
      '<td>' + esc(fmtStamp(g.latest)) + '</td></tr>').join('');
    $('histEmpty').hidden = rows.length > 0;
    $('histEmpty').textContent = total ? 'Nothing matches your search.' : 'No finished assignments yet. Press Completed on the last step, or add an Excel file made by Assigner.';
  }

  function showHistList() {
    histOpenKey = null;
    $('histDetail').hidden = true;
    $('histListView').hidden = false;
    $('histTitle').textContent = 'History';
    renderHistory();
  }

  const hrs = (n) => String(Math.round(n * 100) / 100);
  const hoursText = (r) => r.hours
    ? 'Word ' + hrs(r.hours.word) + ' h &middot; PPT ' + hrs(r.hours.ppt) + ' h &middot; <b>Total ' + hrs(r.hours.word + r.hours.ppt) + ' h</b>'
    : '<span class="hist-times" style="margin-left:0">Not entered yet</span>';

  function runHtml(r, open) {
    return '<details class="hist-run" data-id="' + esc(r.id) + '"' + (open ? ' open' : '') + '>' +
      '<summary><strong>' + esc(fmtStamp(r.savedAt)) + '</strong> &middot; Assigned by ' + esc(r.assignedBy || '-') + (r.imported ? ' <span class="hist-times">from Excel</span>' : '') + '</summary>' +
      '<table class="hist-info"><tbody>' +
        '<tr><th scope="row">Assigned on</th><td>' + esc(fmtStamp(r.savedAt)) + '</td></tr>' +
        '<tr><th scope="row">Assigned by</th><td>' + esc(r.assignedBy || '-') + '</td></tr>' +
        '<tr><th scope="row">Due date</th><td>' + (r.dueDate ? esc(formatDate(r.dueDate)) : 'No deadline') + '</td></tr>' +
        '<tr><th scope="row">Team</th><td>' + esc(r.members.map((m) => m.name).join(', ')) + '</td></tr>' +
        '<tr><th scope="row">Files</th><td>' + r.wordCount + ' Word, ' + r.pptCount + ' PowerPoint</td></tr>' +
        '<tr><th scope="row">Working hours</th><td>' + hoursText(r) + '</td></tr>' +
        '<tr><th scope="row">Progress</th><td>' + progressHtml(r) + '</td></tr>' +
      '</tbody></table>' +
      '<h4 class="hist-sub">Teams message</h4><div class="hist-msg">' + r.messageHtml + '</div>' +
      '</details>';
  }

  function showHistDetail(key, openId) {
    const g = courseGroups().find((x) => x.key === key);
    if (!g) return showHistList();
    histOpenKey = key;
    $('histTitle').textContent = 'Course details';
    $('histListView').hidden = true;
    const d = $('histDetail');
    d.innerHTML =
      '<div class="hist-bar">' +
        '<button type="button" class="btn small" data-back>&larr; Back to history</button>' +
        '<button type="button" class="btn small" data-h="view">View Excel report</button>' +
        '<button type="button" class="btn small" data-h="excel">Download Excel</button>' +
        '<button type="button" class="btn small" data-h="hours">Working hours</button>' +
        '<button type="button" class="btn small" data-h="remind">Copy reminder</button>' +
        '<button type="button" class="btn small danger" data-h="delete">Delete</button>' +
      '</div>' +
      '<p id="histMsg2" class="notice" role="status" hidden></p>' +
      '<h3 class="hist-name">' + esc(g.title) + '</h3>' +
      '<p class="help">' + g.runs.length + (g.runs.length === 1 ? ' assignment' : ' assignments') + ' of this course, newest first.' + (g.runs.length > 1 ? ' The buttons above work on the assignment that is open.' : '') + '</p>' +
      g.runs.map((r, i) => runHtml(r, openId ? r.id === openId : i === 0)).join('');
    d.hidden = false;
    d.querySelector('[data-back]').focus();
  }

  function openHistory() {
    histFocus = document.activeElement;
    setMessage($('histMsg'), '');
    $('histSearch').value = '';
    showHistList();
    hModal.hidden = false;
    $('histSearch').focus();
  }
  function closeHistory() {
    if (hModal.hidden) return;
    hModal.hidden = true;
    if (histFocus && typeof histFocus.focus === 'function') histFocus.focus();
  }
  $('openHistory').addEventListener('click', openHistory);
  $('histClose').addEventListener('click', closeHistory);
  hModal.addEventListener('click', (e) => { if (e.target === hModal) closeHistory(); });
  // Suggestions while typing: titles that start with what is typed come first, then titles with a word that starts with it, then the rest.
  let sugItems = [];
  let sugActive = -1;
  function hideSuggest() { $('histSuggest').hidden = true; $('histSearch').setAttribute('aria-expanded', 'false'); sugActive = -1; $('histSearch').removeAttribute('aria-activedescendant'); }
  function renderSuggest() {
    const q = $('histSearch').value.trim().toLowerCase();
    if (!q) { hideSuggest(); return; }
    const scored = [];
    courseGroups().forEach((g) => {
      const t = g.title.toLowerCase();
      const i = t.indexOf(q);
      if (i < 0) return;
      const wordStart = i === 0 || /[\s\-:(,]/.test(t[i - 1]);
      scored.push({ g: g, i: i, score: i === 0 ? 0 : wordStart ? 1 : 2 });
    });
    scored.sort((x, y) => x.score - y.score || x.g.title.localeCompare(y.g.title, undefined, { numeric: true, sensitivity: 'base' }));
    sugItems = scored.slice(0, 6);
    if (!sugItems.length) { hideSuggest(); return; }
    $('histSuggest').innerHTML = sugItems.map((x, n) => {
      const t = x.g.title;
      return '<li role="option" id="sug' + n + '" data-key="' + esc(x.g.key) + '">' + esc(t.slice(0, x.i)) + '<mark>' + esc(t.slice(x.i, x.i + q.length)) + '</mark>' + esc(t.slice(x.i + q.length)) +
        (x.g.runs.length > 1 ? ' <span class="hist-times">' + x.g.runs.length + ' assignments</span>' : '') + '</li>';
    }).join('');
    sugActive = -1;
    $('histSuggest').hidden = false;
    $('histSearch').setAttribute('aria-expanded', 'true');
  }
  function setSugActive(n) {
    const lis = $('histSuggest').children;
    Array.from(lis).forEach((li, k) => li.setAttribute('aria-selected', String(k === n)));
    sugActive = n;
    if (n >= 0) $('histSearch').setAttribute('aria-activedescendant', 'sug' + n); else $('histSearch').removeAttribute('aria-activedescendant');
  }
  function pickSuggestion(key) { hideSuggest(); showHistDetail(key); }
  $('histSearch').addEventListener('input', () => { renderHistory(); renderSuggest(); });
  $('histSearch').addEventListener('keydown', (e) => {
    if ($('histSuggest').hidden) return;
    if (e.key === 'ArrowDown') { e.preventDefault(); setSugActive((sugActive + 1) % sugItems.length); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); setSugActive(sugActive <= 0 ? sugItems.length - 1 : sugActive - 1); }
    else if (e.key === 'Enter') { e.preventDefault(); pickSuggestion(sugItems[sugActive >= 0 ? sugActive : 0].g.key); }
    else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); hideSuggest(); }
  });
  $('histSearch').addEventListener('blur', () => setTimeout(hideSuggest, 120));
  $('histSuggest').addEventListener('mousedown', (e) => {
    e.preventDefault();
    const li = e.target.closest('li[data-key]');
    if (li) pickSuggestion(li.dataset.key);
  });

  let clearArmed = null;
  $('histClear').addEventListener('click', () => {
    const btn = $('histClear');
    if (!clearArmed) {
      btn.textContent = 'Click again to delete everything';
      clearArmed = setTimeout(() => { clearArmed = null; btn.textContent = 'Clear all'; }, 4000);
      return;
    }
    clearTimeout(clearArmed); clearArmed = null; btn.textContent = 'Clear all';
    writeHistory([]); updateHistCount(); renderHistory();
    setMessage($('histMsg'), 'History cleared.');
  });

  document.querySelector('.hist-table thead').addEventListener('click', (e) => {
    const b = e.target.closest('[data-sort]');
    if (!b) return;
    const key = b.dataset.sort;
    if (histSort.key === key) histSort.dir = histSort.dir === 'asc' ? 'desc' : 'asc';
    else { histSort.key = key; histSort.dir = key === 'title' ? 'asc' : 'desc'; }
    renderHistory();
  });

  $('histBody').addEventListener('click', (e) => {
    const b = e.target.closest('[data-open]');
    if (b) showHistDetail(b.dataset.open);
  });

  function downloadBlob(bytes, name) {
    const url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    const link = document.createElement('a');
    link.href = url; link.download = name;
    document.body.appendChild(link); link.click(); link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }
  const b64ToBytes = (b64) => { const bin = atob(b64); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; };
  const bytesToB64 = (u) => { let bin = ''; for (let i = 0; i < u.length; i += 0x8000) bin += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(bin); };
  const safeName = (t) => String(t || 'Course').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120) || 'Course';

  const recAssignment = (rec) => Object.assign({}, rec.assignment, { generatedAt: new Date((rec.assignment && rec.assignment.generatedAt) || rec.savedAt) });
  function recWorkbook(rec) {
    if (rec.sheetB64) return XLSX.read(b64ToBytes(rec.sheetB64), { type: 'array' });
    return buildWorkbook(recAssignment(rec));
  }
  function downloadRecExcel(rec) {
    if (rec.sheetB64) { downloadBlob(b64ToBytes(rec.sheetB64), safeName(rec.title) + '.xlsx'); return true; }
    return exportExcel(recAssignment(rec));
  }


  /* ---------- Working hours: total Word and PPT hours done by everyone ---------- */

  const hrModal = $('hoursModal');
  let hoursRec = null;
  let hoursFocus = null;
  const hoursTotalText = () => {
    const w = parseFloat($('hoursWord').value) || 0;
    const p = parseFloat($('hoursPpt').value) || 0;
    $('hoursTotal').textContent = w || p ? 'Total: ' + hrs(w + p) + ' hours' : '';
  };
  function openHours(rec) {
    hoursRec = rec;
    hoursFocus = document.activeElement;
    $('hoursFor').textContent = rec.title + ' \u00B7 ' + fmtStamp(rec.savedAt);
    $('hoursWord').value = rec.hours ? rec.hours.word : '';
    $('hoursPpt').value = rec.hours ? rec.hours.ppt : '';
    setMessage($('hoursError'), '');
    hoursTotalText();
    hrModal.hidden = false;
    $('hoursWord').focus();
  }
  function closeHours() {
    if (hrModal.hidden) return;
    hrModal.hidden = true;
    hoursRec = null;
    if (hoursFocus && typeof hoursFocus.focus === 'function') hoursFocus.focus();
  }
  $('hoursClose').addEventListener('click', closeHours);
  $('hoursCancel').addEventListener('click', closeHours);
  hrModal.addEventListener('click', (e) => { if (e.target === hrModal) closeHours(); });
  $('hoursWord').addEventListener('input', hoursTotalText);
  $('hoursPpt').addEventListener('input', hoursTotalText);
  $('hoursForm').addEventListener('submit', (e) => {
    e.preventDefault();
    const raw = [$('hoursWord').value.trim(), $('hoursPpt').value.trim()];
    const nums = raw.map((v) => (v === '' ? 0 : Number(v)));
    if (raw.every((v) => v === '')) { setMessage($('hoursError'), 'Enter the Word hours, the PPT hours, or both.'); $('hoursWord').focus(); return; }
    if (nums.some((n) => !isFinite(n) || n < 0 || n > 100000)) { setMessage($('hoursError'), 'Hours must be a number that is 0 or more.'); return; }
    const h = readHistory();
    const rec = h.find((r) => hoursRec && r.id === hoursRec.id);
    if (!rec) { closeHours(); return; }
    rec.hours = { word: nums[0], ppt: nums[1] };
    writeHistory(h);
    const id = rec.id;
    closeHours();
    showHistDetail(histOpenKey, id);
    setMessage($('histMsg2'), 'Working hours saved: ' + hrs(nums[0] + nums[1]) + ' hours in total.');
  });

  /* ---------- Check for updates: reads the latest version from GitHub and rewrites the extension folder ---------- */

  const UPDATE_REPO_DEFAULT = 'rsashwin225/Fix-Hyperlink';              // "owner/repository", set when the repository is known
  const UPDATE_REPO_KEY = 'assigner.updateRepo.v1';
  const APP_VERSION = '2.2.0';
  const inExtension = typeof chrome !== 'undefined' && !!(chrome.runtime && chrome.runtime.id);
  const myVersion = () => { try { return inExtension ? chrome.runtime.getManifest().version : APP_VERSION; } catch (err) { return APP_VERSION; } };
  const updModal = $('updateModal');
  let updFocus = null;
  let updInfo = null;
  let updBusy = false;

  const getRepo = () => { try { return localStorage.getItem(UPDATE_REPO_KEY) || UPDATE_REPO_DEFAULT; } catch (err) { return UPDATE_REPO_DEFAULT; } };
  function parseRepo(text) {
    const m = String(text || '').trim().replace(/\s+/g, ' ').match(/^(?:https?:\/\/(?:www\.)?github\.com\/)?([A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?)\/([A-Za-z0-9._ -]+?)(?:\.git)?(?:\/.*)?$/);
    return m ? m[1] + '/' + m[2].trim().replace(/ /g, '-') : '';
  }
  const versionParts = (v) => String(v || '0').split('.').map((n) => parseInt(n, 10) || 0);
  function isNewer(a, b) {
    const x = versionParts(a); const y = versionParts(b);
    for (let i = 0; i < Math.max(x.length, y.length); i++) { if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) > (y[i] || 0); }
    return false;
  }
  const safePath = (f) => typeof f === 'string' && f.length < 200 && /^[A-Za-z0-9_ .-]+(\/[A-Za-z0-9_ .-]+)*$/.test(f) && !f.split('/').some((p) => p === '.' || p === '..');

  function updShow(status, error) {
    setMessage($('updStatus'), status);
    setMessage($('updError'), error);
  }
  function updButtons(opts) {
    $('updDo').hidden = !opts.update;
    $('updAgain').hidden = !opts.again;
    $('updChange').hidden = !opts.change;
    $('updDo').disabled = $('updAgain').disabled = $('updChange').disabled = !!opts.busy;
  }

  async function fetchLatest(repo) {
    let lastErr = null;
    for (const branch of ['assigner-tool', 'main', 'master']) {
      const base = 'https://raw.githubusercontent.com/' + repo + '/' + branch + '/extension/';
      try {
        const res = await fetch(base + 'files.json', { cache: 'no-store' });
        if (res.status === 404) continue;
        if (!res.ok) throw new Error('GitHub answered ' + res.status + '.');
        const info = await res.json();
        if (!info || typeof info.version !== 'string' || !Array.isArray(info.files) || !info.files.length || !info.files.every(safePath) || info.files.indexOf('manifest.json') < 0) throw new Error('The update list on GitHub is not in the expected format.');
        info.base = base;
        return info;
      } catch (err) { lastErr = err; if (err instanceof TypeError) break; }
    }
    throw (lastErr instanceof TypeError || !lastErr)
      ? new Error(lastErr ? 'Could not reach GitHub. Check the internet connection and try again.' : 'Could not find the update on GitHub. Check the repository name, and that the repository is public.')
      : lastErr;
  }

  async function runCheck() {
    if (updBusy) return;
    const repo = getRepo();
    $('updCurrent').textContent = 'You have version ' + myVersion() + (repo ? '  \u00B7  Updates come from github.com/' + repo : '');
    updInfo = null;
    if (!repo) {
      $('updRepoForm').hidden = false;
      updShow('', '');
      updButtons({});
      $('updRepo').focus();
      return;
    }
    $('updRepoForm').hidden = true;
    updBusy = true;
    updButtons({ busy: true, again: true, change: true });
    updShow('Checking GitHub for the latest version...', '');
    try {
      const info = await fetchLatest(repo);
      updInfo = info;
      if (isNewer(info.version, myVersion())) {
        updShow('Version ' + info.version + ' is available. Finish your current assignment first: the tool reloads after the update.', '');
        updButtons({ update: true, again: true, change: true });
      } else {
        updShow('You have the latest version (' + myVersion() + ').', '');
        updButtons({ again: true, change: true });
      }
    } catch (err) {
      updShow('', err.message || 'The check did not work. Try again.');
      updButtons({ again: true, change: true });
    }
    updBusy = false;
    updButtons(updInfo && isNewer(updInfo.version, myVersion()) ? { update: true, again: true, change: true } : { again: true, change: true });
  }

  /* The extension folder: chosen once, then remembered by the browser. */
  const idbRun = (mode, fn) => new Promise((resolve, reject) => {
    const open = indexedDB.open('assigner-update', 1);
    open.onupgradeneeded = () => open.result.createObjectStore('handles');
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const tx = open.result.transaction('handles', mode);
      const req = fn(tx.objectStore('handles'));
      tx.oncomplete = () => resolve(req && req.result);
      tx.onerror = () => reject(tx.error);
    };
  });
  const loadFolder = () => idbRun('readonly', (s) => s.get('extensionFolder')).catch(() => null);
  const saveFolder = (h) => idbRun('readwrite', (s) => s.put(h, 'extensionFolder'));
  const forgetFolder = () => idbRun('readwrite', (s) => s.delete('extensionFolder')).catch(() => {});

  async function isAssignerFolder(dir) {
    try {
      const f = await (await dir.getFileHandle('manifest.json')).getFile();
      const m = JSON.parse(await f.text());
      return m && m.name === 'Assigner';
    } catch (err) { return false; }
  }
  async function getWritableFolder() {
    let dir = await loadFolder();
    if (dir) {
      let perm = 'denied';
      try { perm = (await dir.queryPermission({ mode: 'readwrite' })) === 'granted' ? 'granted' : await dir.requestPermission({ mode: 'readwrite' }); } catch (err) { perm = 'denied'; }
      if (perm === 'granted' && await isAssignerFolder(dir)) return dir;
      await forgetFolder();
    }
    updShow('Choose the Assigner extension folder: the folder that holds manifest.json (usually Documents\\Assigner\\extension), then click "Edit files" or "Select folder" to allow the update.', '');
    dir = await window.showDirectoryPicker({ id: 'assigner-extension', mode: 'readwrite' });
    if (!(await isAssignerFolder(dir))) throw new Error('That is not the Assigner extension folder. Choose the folder that has manifest.json inside it.');
    await saveFolder(dir);
    return dir;
  }
  async function writeFileAt(root, path, data) {
    const parts = path.split('/');
    let dir = root;
    for (let i = 0; i < parts.length - 1; i++) dir = await dir.getDirectoryHandle(parts[i], { create: true });
    const w = await (await dir.getFileHandle(parts[parts.length - 1], { create: true })).createWritable();
    await w.write(data);
    await w.close();
  }
  async function removeFileAt(root, path) {
    try {
      const parts = path.split('/');
      let dir = root;
      for (let i = 0; i < parts.length - 1; i++) dir = await dir.getDirectoryHandle(parts[i]);
      await dir.removeEntry(parts[parts.length - 1]);
    } catch (err) { /* already gone */ }
  }

  async function runUpdate() {
    if (updBusy || !updInfo) return;
    if (!inExtension) { updShow('', 'Updating works inside the installed Chrome extension. This preview can only check for a new version.'); return; }
    if (typeof window.showDirectoryPicker !== 'function') { updShow('', 'This browser cannot update the files by itself. Download the latest files from GitHub and replace the extension folder.'); return; }
    updBusy = true;
    updButtons({ busy: true, update: true, again: true, change: true });
    updShow('', '');
    try {
      const dir = await getWritableFolder();           // first, while the click is still fresh
      const info = updInfo;
      updShow('Downloading version ' + info.version + '...', '');
      const files = [];
      for (const f of info.files) {
        const res = await fetch(info.base + f.split('/').map(encodeURIComponent).join('/'), { cache: 'no-store' });
        if (!res.ok) throw new Error('Could not download ' + f + ' (' + res.status + '). Nothing was changed.');
        files.push({ path: f, data: await res.arrayBuffer() });
      }
      const mf = files.find((x) => x.path === 'manifest.json');
      let newManifest = null;
      try { newManifest = JSON.parse(new TextDecoder().decode(mf.data)); } catch (err) { newManifest = null; }
      if (!newManifest || newManifest.name !== 'Assigner' || newManifest.version !== info.version) throw new Error('The downloaded files do not match version ' + info.version + '. Nothing was changed.');
      let oldList = [];
      try { const r = await fetch(chrome.runtime.getURL('files.json')); if (r.ok) oldList = (await r.json()).files || []; } catch (err) { oldList = []; }
      updShow('Installing version ' + info.version + '...', '');
      const last = ['manifest.json', 'files.json'];
      for (const f of files.filter((x) => last.indexOf(x.path) < 0)) await writeFileAt(dir, f.path, f.data);
      for (const name of last) { const f = files.find((x) => x.path === name); if (f) await writeFileAt(dir, f.path, f.data); }
      for (const old of oldList) { if (safePath(old) && info.files.indexOf(old) < 0) await removeFileAt(dir, old); }
      updShow('Updated to version ' + info.version + '. Assigner is reloading...', '');
      updButtons({ busy: true });
      setTimeout(() => { try { chrome.runtime.reload(); } catch (err) { location.reload(); } }, 1200);
      return;
    } catch (err) {
      const text = err && err.name === 'AbortError' ? 'The update was cancelled. No folder was chosen.' : (err && err.message) || 'The update did not finish.';
      updShow('', text);
    }
    updBusy = false;
    updButtons({ update: true, again: true, change: true });
  }

  function openUpdate() {
    updFocus = document.activeElement;
    updModal.hidden = false;
    runCheck();
    if (!updModal.querySelector('#updRepoForm').hidden) $('updRepo').focus(); else $('updAgain').focus();
  }
  function closeUpdate() {
    if (updModal.hidden || updBusy) return;
    updModal.hidden = true;
    if (updFocus && typeof updFocus.focus === 'function') updFocus.focus();
  }
  $('checkUpdates').addEventListener('click', openUpdate);
  $('updClose').addEventListener('click', closeUpdate);
  $('updDone').addEventListener('click', closeUpdate);
  updModal.addEventListener('click', (e) => { if (e.target === updModal) closeUpdate(); });
  $('updAgain').addEventListener('click', runCheck);
  $('updDo').addEventListener('click', runUpdate);
  $('updChange').addEventListener('click', () => {
    $('updRepoForm').hidden = false;
    $('updRepo').value = getRepo();
    $('updRepo').focus();
  });
  $('updRepoForm').addEventListener('submit', (e) => {
    e.preventDefault();
    const repo = parseRepo($('updRepo').value);
    if (!repo) { updShow('', 'Enter the repository as owner/name, or paste its GitHub link.'); $('updRepo').focus(); return; }
    try { localStorage.setItem(UPDATE_REPO_KEY, repo); } catch (err) { /* kept for this visit only */ }
    $('updRepo').value = '';
    runCheck();
  });


  /* ================= Effort, split bar, estimates, progress, reminders, Teams, dashboard ================= */

  const dayMs = 864e5;
  const isoOf = (d) => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  const store = {
    get: (k) => { try { return localStorage.getItem(k); } catch (err) { return null; } },
    set: (k, v) => { try { localStorage.setItem(k, v); return true; } catch (err) { return false; } }
  };

  /* ---------- Effort: how long a Word file and a PowerPoint file take, from the saved Working hours ---------- */

  let EFFORT = { word: 1, ppt: 1 };
  const effortOf = (t) => (t.type === 'Word' ? EFFORT.word : EFFORT.ppt);
  let effortCache = { raw: null, val: null };
  function effortModel() {
    let raw = null;
    try { raw = localStorage.getItem(HISTORY_KEY); } catch (err) { raw = null; }
    if (effortCache.raw === raw && effortCache.val) return effortCache.val;
    let wh = 0; let wn = 0; let ph = 0; let pn = 0;
    readHistory().forEach((r) => {
      if (!r.hours) return;
      if (r.hours.word > 0 && r.wordCount > 0) { wh += r.hours.word; wn += r.wordCount; }
      if (r.hours.ppt > 0 && r.pptCount > 0) { ph += r.hours.ppt; pn += r.pptCount; }
    });
    effortCache = { raw: raw, val: { word: wn ? wh / wn : 0, ppt: pn ? ph / pn : 0 } };
    return effortCache.val;
  }

  function refreshEffortOpt() {
    const box = $('effortOn');
    const m = effortModel();
    const ch = included();
    const hasBoth = sumBy(ch, 'words') > 0 && sumBy(ch, 'ppts') > 0;
    const usable = m.word > 0 && m.ppt > 0 && hasBoth;
    box.disabled = !usable;
    if (!usable) box.checked = false;
    $('effortHelp').textContent = usable
      ? 'From your history, a Word file takes about ' + hrs(m.word) + ' h and a PowerPoint file about ' + hrs(m.ppt) + ' h, so everyone gets about the same hours.'
      : (m.word > 0 && m.ppt > 0
        ? 'Only matters when the course has both Word and PowerPoint files.'
        : 'Needs Working hours saved for a few past courses that had both Word and PowerPoint files (History, then Working hours).');
  }
  $('effortOn').addEventListener('change', () => { state.manualEnds = null; invalidatePreview(); });

  /* ---------- Balance the split: drag the dividers ---------- */

  const SPLIT_COLORS = ['#4f86e8', '#d99a2b', '#34a98a', '#c7578f', '#8571e0', '#d0653c', '#3fa7c0', '#97ad3c', '#bf4f63'];
  let splitDrag = null;

  const splitWeights = (a) => a.tasks.map((t) => (a.effort && a.effortRates ? (t.type === 'Word' ? a.effortRates.word : a.effortRates.ppt) : 1));

  function splitMemberHours(a, model, m) {
    const l = a.load[m];
    if ((l.word && !(model.word > 0)) || (l.ppt && !(model.ppt > 0))) return null;
    return l.word * model.word + l.ppt * model.ppt;
  }

  function renderSplit() {
    const a = state.assignments;
    const bar = $('splitBar');
    const k = a.ends.length;
    const showHandles = k > 1;
    bar.innerHTML = '';
    for (let j = 0; j < k; j++) {
      const seg = document.createElement('div');
      seg.className = 'split-seg';
      seg.dataset.j = j;
      seg.style.background = SPLIT_COLORS[j % SPLIT_COLORS.length];
      seg.innerHTML = '<span class="split-name"></span><span class="split-count"></span>';
      bar.appendChild(seg);
    }
    if (showHandles) {
      for (let j = 0; j < k - 1; j++) {
        const hnd = document.createElement('button');
        hnd.type = 'button';
        hnd.className = 'split-handle';
        hnd.dataset.j = j;
        hnd.setAttribute('role', 'slider');
        hnd.innerHTML = '<span aria-hidden="true"></span>';
        bar.appendChild(hnd);
      }
    }
    $('splitHelp').hidden = !showHandles;
    layoutSplit(a.ends);
    $('resetSplit').hidden = !a.manual;
  }

  // Sizes and labels for a given set of block ends (used while dragging, before anything is saved).
  function layoutSplit(ends) {
    const a = state.assignments;
    const model = effortModel();
    const w = splitWeights(a);
    const prefix = [0];
    w.forEach((v) => prefix.push(prefix[prefix.length - 1] + v));
    const total = prefix[prefix.length - 1] || 1;
    const bar = $('splitBar');
    let start = 0;
    const parts = [];
    ends.forEach((end, j) => {
      const seg = bar.querySelector('.split-seg[data-j="' + j + '"]');
      if (!seg) return;
      const mine = a.tasks.slice(start, end);
      const word = mine.filter((t) => t.type === 'Word').length;
      const ppt = mine.length - word;
      const hrsText = (!word || model.word > 0) && (!ppt || model.ppt > 0) && (model.word > 0 || model.ppt > 0) ? ' \u00B7 ~' + hrs(word * model.word + ppt * model.ppt) + ' h' : '';
      seg.style.flexGrow = String(Math.max(prefix[end] - prefix[start], 0.0001));
      seg.querySelector('.split-name').textContent = a.members[j];
      seg.querySelector('.split-count').textContent = mine.length + (mine.length === 1 ? ' file' : ' files') + hrsText;
      seg.title = a.members[j] + ': ' + mine.length + ' files (' + word + ' Word, ' + ppt + ' PowerPoint)' + hrsText.replace(' \u00B7', ',');
      parts.push(a.members[j] + ' ' + mine.length);
      const hnd = bar.querySelector('.split-handle[data-j="' + j + '"]');
      if (hnd) {
        hnd.style.left = (prefix[end] / total * 100) + '%';
        hnd.setAttribute('aria-valuemin', String((j ? ends[j - 1] : 0) + 1));
        hnd.setAttribute('aria-valuemax', String(ends[j + 1] - 1));
        hnd.setAttribute('aria-valuenow', String(end));
        hnd.setAttribute('aria-valuetext', a.members[j] + ' ' + mine.length + ' files, ' + a.members[j + 1] + ' ' + (ends[j + 1] - end) + ' files');
        hnd.setAttribute('aria-label', 'Divider between ' + a.members[j] + ' and ' + a.members[j + 1]);
        hnd.title = 'Drag to move work between ' + a.members[j] + ' and ' + a.members[j + 1];
      }
      start = end;
    });
    $('splitInfo').textContent = (a.manual || splitDrag ? 'Your split: ' : 'Recommended split: ') + parts.join(', ') + (a.effort ? ' (bars show hours)' : '') + '.';
  }

  function applyEnds(ends, focusJ) {
    const a = state.assignments;
    if (!a) return;
    const chapters = included();
    const opt = { ends: ends.slice(), effort: !!a.effort };
    if (a.effort && a.effortRates) EFFORT = a.effortRates;
    const dist = a.method === 'file' ? distributeByFile(a.members, chapters, opt) : distributeByChapter(a.members, chapters, opt);
    a.tasks = dist.tasks;
    a.load = dist.load;
    a.ends = dist.ends;
    a.manual = true;
    state.manualEnds = dist.ends.slice();
    renderPreview(true);
    if (focusJ !== undefined) { const f = $('splitBar').querySelector('.split-handle[data-j="' + focusJ + '"]'); if (f) f.focus(); }
  }

  (function wireSplit() {
    const bar = $('splitBar');
    const bounds = (ends, j) => ({ lo: (j ? ends[j - 1] : 0) + 1, hi: ends[j + 1] - 1 });
    bar.addEventListener('pointerdown', (e) => {
      const hnd = e.target.closest('.split-handle');
      if (!hnd || !state.assignments) return;
      e.preventDefault();
      try { hnd.setPointerCapture(e.pointerId); } catch (err) { /* not needed */ }
      splitDrag = { j: Number(hnd.dataset.j), ends: state.assignments.ends.slice(), start: state.assignments.ends.slice() };
      hnd.classList.add('dragging');
      hnd.focus();
    });
    bar.addEventListener('pointermove', (e) => {
      if (!splitDrag) return;
      const a = state.assignments;
      const rect = bar.getBoundingClientRect();
      const w = splitWeights(a);
      const prefix = [0];
      w.forEach((v) => prefix.push(prefix[prefix.length - 1] + v));
      const target = Math.min(1, Math.max(0, (e.clientX - rect.left) / rect.width)) * prefix[prefix.length - 1];
      const { lo, hi } = bounds(splitDrag.ends, splitDrag.j);
      if (hi < lo) return;
      let best = lo;
      for (let i = lo; i <= hi; i++) if (Math.abs(prefix[i] - target) < Math.abs(prefix[best] - target)) best = i;
      if (best === splitDrag.ends[splitDrag.j]) return;
      splitDrag.ends[splitDrag.j] = best;
      layoutSplit(splitDrag.ends);
    });
    const finish = () => {
      if (!splitDrag) return;
      const d = splitDrag;
      splitDrag = null;
      bar.querySelectorAll('.dragging').forEach((x) => x.classList.remove('dragging'));
      if (d.ends.join() !== d.start.join()) applyEnds(d.ends, d.j);
    };
    bar.addEventListener('pointerup', finish);
    bar.addEventListener('pointercancel', finish);
    bar.addEventListener('keydown', (e) => {
      const hnd = e.target.closest('.split-handle');
      if (!hnd || !state.assignments) return;
      const step = e.key === 'ArrowLeft' || e.key === 'ArrowDown' ? -1 : e.key === 'ArrowRight' || e.key === 'ArrowUp' ? 1 : 0;
      if (!step) return;
      e.preventDefault();
      const j = Number(hnd.dataset.j);
      const ends = state.assignments.ends.slice();
      const { lo, hi } = bounds(ends, j);
      const next = Math.min(hi, Math.max(lo, ends[j] + step * (e.shiftKey ? 5 : 1)));
      if (next === ends[j]) return;
      ends[j] = next;
      applyEnds(ends, j);
    });
    $('resetSplit').addEventListener('click', () => {
      state.manualEnds = null;
      generateAssignments();
      const f = $('splitBar').querySelector('.split-handle');
      if (f) f.focus(); else $('resetSplit').blur();
    });
  })();

  /* ---------- Estimated finish ---------- */

  const HPD_KEY = 'assigner.hpd.v1';
  const getHpd = () => { const v = parseFloat(store.get(HPD_KEY)); return v >= 1 && v <= 24 ? v : 6; };
  const toWorkday = (d) => { const x = new Date(d); while (x.getDay() === 0 || x.getDay() === 6) x.setDate(x.getDate() + 1); return x; };
  function readyDate(hours, hpd) {
    let days = Math.max(1, Math.ceil(hours / hpd - 1e-9));
    let d = toWorkday(new Date());
    while (days > 1) { d.setDate(d.getDate() + 1); d = toWorkday(d); days--; }
    return d;
  }
  const fmtDay = (d) => d.toLocaleDateString(undefined, { weekday: 'short', day: 'numeric', month: 'short' });

  function renderForecast() {
    const a = state.assignments;
    const model = effortModel();
    const needW = a.wordCount > 0;
    const needP = a.pptCount > 0;
    const ok = (!needW || model.word > 0) && (!needP || model.ppt > 0);
    $('forecastTable').hidden = !ok;
    $('forecastRow').hidden = !ok;
    $('useSuggested').hidden = true;
    if (!ok) {
      $('forecastNote').textContent = 'Estimates appear once Working hours are saved for past courses with the same kinds of file (History, then Working hours).';
      return;
    }
    const hpd = getHpd();
    $('hoursPerDay').value = hpd;
    let latest = null;
    let late = 0;
    $('forecastBody').innerHTML = a.members.filter((m) => a.load[m].word + a.load[m].ppt > 0).map((m) => {
      const l = a.load[m];
      const hours = l.word * model.word + l.ppt * model.ppt;
      const ready = readyDate(hours, hpd);
      if (!latest || ready > latest) latest = ready;
      const after = a.dueDate && isoOf(ready) > a.dueDate;
      if (after) late++;
      return '<tr><td>' + esc(m) + '</td><td class="num">' + hrs(hours) + '</td><td>' + esc(fmtDay(ready)) + (after ? ' <span class="late">after the due date</span>' : '') + '</td></tr>';
    }).join('');
    let note = 'Based on your history (about ' + (needW ? hrs(model.word) + ' h per Word file' : '') + (needW && needP ? ' and ' : '') + (needP ? hrs(model.ppt) + ' h per PowerPoint file' : '') + '), counting Monday to Friday.';
    if (latest) {
      const iso = isoOf(latest);
      if (!a.dueDate) note += ' Suggested due date: ' + formatDate(iso) + '.';
      else if (late) note += ' ' + late + (late === 1 ? ' member' : ' members') + ' would finish after the due date. Suggested: ' + formatDate(iso) + '.';
      else note += ' Everyone is expected to finish before the due date.';
      const btn = $('useSuggested');
      btn.hidden = !(!a.dueDate || late);
      btn.dataset.iso = iso;
      btn.textContent = 'Use ' + formatDate(iso) + ' as the due date';
    }
    $('forecastNote').textContent = note;
  }
  $('hoursPerDay').addEventListener('change', () => {
    const v = parseFloat($('hoursPerDay').value);
    if (v >= 1 && v <= 24) store.set(HPD_KEY, String(v));
    if (state.assignments) renderForecast();
  });
  $('useSuggested').addEventListener('click', () => {
    const iso = $('useSuggested').dataset.iso;
    if (!iso || !state.assignments) return;
    $('dueDate').value = iso;
    state.assignments.dueDate = iso;
    renderPreview(true);
  });

  /* ---------- Progress: read which files are done from the Ninja Scout course page ---------- */

  function parseProgress(html) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const files = {};
    doc.querySelectorAll('.fcard').forEach((el) => {
      const n = el.querySelector('.fcard__name');
      const name = cleanText(n ? n.textContent : el.getAttribute('data-name'));
      if (!name) return;
      const done = el.getAttribute('data-state') === 'done' || el.classList.contains('fcard--done');
      const who = cleanText((el.querySelector('.fcard__who') || {}).textContent || '').replace(/^completed by\s*/i, '');
      const key = name.toLowerCase();
      if (!files[key] || done) files[key] = { name: name, done: done, by: done ? who : '' };
    });
    return files;
  }

  function progressOf(rec) {
    const tasks = (rec.assignment && rec.assignment.tasks) || [];
    if (!rec.progress || !tasks.length) return null;
    const done = rec.progress.done || {};
    const people = rec.members.map((m) => m.name);
    const per = people.map((name) => {
      const mine = tasks.filter((t) => t.assignee === name);
      const fin = mine.filter((t) => Object.prototype.hasOwnProperty.call(done, String(t.file).toLowerCase()));
      return { name: name, total: mine.length, done: fin.length, pending: mine.filter((t) => fin.indexOf(t) < 0) };
    });
    const total = tasks.length;
    const fin = per.reduce((n, p) => n + p.done, 0);
    return { total: total, done: fin, per: per, at: rec.progress.at };
  }

  // Called with every course page that arrives: updates the newest matching assignment in History.
  function recordProgress(html) {
    const files = parseProgress(html);
    if (!Object.keys(files).length) return null;
    const h = readHistory();
    let best = null;
    h.forEach((r) => {
      const tasks = r.assignment && r.assignment.tasks;
      if (!tasks || !tasks.length) return;
      const hit = tasks.filter((t) => files[String(t.file).toLowerCase()]).length;
      if (hit / tasks.length >= 0.5 && (!best || new Date(r.savedAt) > new Date(best.savedAt))) best = r;
    });
    if (!best) return null;
    const done = {};
    Object.keys(files).forEach((k) => { if (files[k].done) done[k] = files[k].by || ''; });
    best.progress = { at: new Date().toISOString(), done: done };
    writeHistory(h);
    return best;
  }

  let progressRec = null;
  function showProgressNote(html) {
    try {
      const rec = recordProgress(html);
      if (!rec) return;
      const p = progressOf(rec);
      progressRec = rec;
      $('progressText').textContent = 'Progress updated for "' + rec.title + '": ' + p.done + ' of ' + p.total + ' files are done.';
      $('progressNote').hidden = false;
    } catch (err) { /* progress is a bonus, never blocks the page */ }
  }
  $('progressView').addEventListener('click', () => {
    if (!progressRec) return;
    openHistory();
    showHistDetail(titleKey(progressRec.title), progressRec.id);
  });

  const meter = (pct, label) => '<span class="meter" role="progressbar" aria-valuemin="0" aria-valuemax="100" aria-valuenow="' + pct + '" aria-label="' + esc(label) + '"><span style="width:' + pct + '%"></span></span>';

  function progressHtml(r) {
    if (!r.assignment || !r.assignment.tasks) return '<span class="hist-times" style="margin-left:0">Not available for an Excel import</span>';
    const p = progressOf(r);
    if (!p) return '<span class="hist-times" style="margin-left:0">Not checked yet. Open the course page in Ninja Scout and click the Assigner logo.</span>';
    const pct = Math.round(p.done / p.total * 100);
    return '<div class="prog"><div class="prog-line"><strong>' + p.done + ' of ' + p.total + ' done (' + pct + '%)</strong> <span class="hist-times">checked ' + esc(fmtStamp(p.at)) + '</span></div>' +
      meter(pct, 'Overall progress') +
      '<ul class="prog-list">' + p.per.map((m) => {
        const mp = m.total ? Math.round(m.done / m.total * 100) : 0;
        return '<li><span class="prog-name">' + esc(m.name) + '</span>' + meter(mp, m.name + ' progress') + '<span class="prog-n">' + m.done + ' of ' + m.total + '</span></li>';
      }).join('') + '</ul></div>';
  }

  function reminderText(rec) {
    const p = progressOf(rec);
    const due = rec.dueDate ? ' The due date is ' + formatDate(rec.dueDate) + '.' : '';
    const lines = ['Hi team, a gentle reminder about "' + rec.title + '".' + due];
    if (p) {
      const open = p.per.filter((m) => m.pending.length);
      if (!open.length) return 'All files of "' + rec.title + '" are done. Thank you!';
      lines.push('Still pending:');
      open.forEach((m) => lines.push('- ' + m.name + ': ' + m.pending.length + (m.pending.length === 1 ? ' file' : ' files') + ' (' + shortFiles(rec.assignment, m.name) + ')'));
    } else {
      lines.push('Please share the status of your files:');
      rec.members.forEach((m) => lines.push('- ' + m.name + ': ' + m.range));
    }
    lines.push('Thank you!');
    return lines.join('\n');
  }

  /* ---------- Reminders: what is due soon or late ---------- */

  const REMIND_KEY = 'assigner.remind.v1';
  function dueItems() {
    const today = new Date(todayISO() + 'T00:00:00');
    const out = [];
    readHistory().forEach((r) => {
      if (!r.dueDate) return;
      const days = Math.round((new Date(r.dueDate + 'T00:00:00') - today) / dayMs);
      if (days > 1 || days < -14) return;
      const p = progressOf(r);
      if (p && p.done >= p.total) return;
      out.push({ id: r.id, title: r.title, due: r.dueDate, days: days, pending: p ? p.total - p.done : null, total: p ? p.total : r.wordCount + r.pptCount });
    });
    return out.sort((x, y) => x.days - y.days);
  }
  const dueWord = (d) => (d < 0 ? 'overdue by ' + (-d) + (d === -1 ? ' day' : ' days') : d === 0 ? 'due today' : 'due tomorrow');

  function updateDue() {
    const items = dueItems();
    const text = items.slice(0, 3).map((i) => i.title + ' (' + dueWord(i.days) + (i.pending !== null ? ', ' + i.pending + ' of ' + i.total + ' files pending' : '') + ')').join(' \u00B7 ') + (items.length > 3 ? ' \u00B7 and ' + (items.length - 3) + ' more' : '');
    $('dueText').textContent = items.length ? 'Needs attention: ' + text : '';
    $('dueNote').hidden = !items.length;
    if (inExtension && chrome.storage && chrome.storage.local) {
      try { chrome.storage.local.set({ assignerDue: items, assignerRemind: store.get(REMIND_KEY) !== 'off' }); } catch (err) { /* reminders are optional */ }
    }
  }
  $('dueView').addEventListener('click', openHistory);

  // Whenever History is written, the counts, estimates and reminders follow.
  function historyChanged() {
    try { refreshEffortOpt(); updateDue(); } catch (err) { /* not ready yet */ }
  }

  /* ---------- Post to Teams (a workflow web address) ---------- */

  const TEAMS_KEY = 'assigner.teamsHook.v1';
  const teamsModal = $('teamsModal');
  let teamsFocus = null;
  function openTeams() {
    teamsFocus = document.activeElement;
    $('teamsUrl').value = store.get(TEAMS_KEY) || '';
    setMessage($('teamsError'), '');
    teamsModal.hidden = false;
    $('teamsUrl').focus();
  }
  function closeTeams() {
    if (teamsModal.hidden) return;
    teamsModal.hidden = true;
    if (teamsFocus && typeof teamsFocus.focus === 'function') teamsFocus.focus();
  }
  async function saveTeamsUrl() {
    const raw = $('teamsUrl').value.trim();
    let url = null;
    try { url = new URL(raw); } catch (err) { url = null; }
    if (!url || url.protocol !== 'https:') { setMessage($('teamsError'), 'Paste the full web address, starting with https://'); $('teamsUrl').focus(); return false; }
    if (inExtension && chrome.permissions && chrome.permissions.request) {
      let granted = false;
      try { granted = await chrome.permissions.request({ origins: [url.origin + '/*'] }); } catch (err) { granted = false; }
      if (!granted) { setMessage($('teamsError'), 'Chrome needs your permission to send to that address. Try again and choose Allow.'); return false; }
    }
    store.set(TEAMS_KEY, url.href);
    return true;
  }
  async function postToTeams() {
    const a = state.assignments;
    if (!a) return;
    const url = store.get(TEAMS_KEY);
    if (!url) { openTeams(); return; }
    const out = $('exportMsg');
    setMessage(out, 'Posting to Teams...');
    const text = messageText(buildMessage(a));
    const payload = {
      type: 'message',
      attachments: [{
        contentType: 'application/vnd.microsoft.card.adaptive',
        content: {
          $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
          type: 'AdaptiveCard',
          version: '1.4',
          body: text.split('\n').map((line) => ({ type: 'TextBlock', text: line || ' ', wrap: true, spacing: 'Small' }))
        }
      }]
    };
    try {
      if (inExtension) {
        const res = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
        if (!res.ok) throw new Error('Teams answered ' + res.status + '. Check the workflow address.');
        setMessage(out, 'Posted to Teams.');
      } else {
        await fetch(url, { method: 'POST', mode: 'no-cors', headers: { 'Content-Type': 'text/plain' }, body: JSON.stringify(payload) });
        setMessage(out, 'Sent. This preview cannot confirm delivery, so check the Teams channel.');
      }
    } catch (err) {
      setMessage(out, (err && err.message && !/Failed to fetch/i.test(err.message) ? err.message : 'Could not reach Teams. Check the internet connection and the workflow address.'));
    }
  }
  $('postTeams').addEventListener('click', postToTeams);
  $('teamsClose').addEventListener('click', closeTeams);
  $('teamsCancel').addEventListener('click', closeTeams);
  teamsModal.addEventListener('click', (e) => { if (e.target === teamsModal) closeTeams(); });
  $('teamsForget').addEventListener('click', () => { try { localStorage.removeItem(TEAMS_KEY); } catch (err) { /* nothing */ } $('teamsUrl').value = ''; setMessage($('teamsError'), ''); });
  $('teamsSave').addEventListener('click', async () => { if (await saveTeamsUrl()) { closeTeams(); setMessage($('exportMsg'), 'Teams address saved. Press Post to Teams to send the message.'); } });
  $('teamsForm').addEventListener('submit', async (e) => { e.preventDefault(); if (await saveTeamsUrl()) { closeTeams(); postToTeams(); } });

  /* ---------- Dashboard ---------- */

  const dashModal = $('dashModal');
  let dashFocus = null;
  const C_WORD = '#6aa7ff';
  const C_PPT = '#f0a35e';
  const C_DONE = '#4fcf8a';

  function dashData(days) {
    const since = days ? Date.now() - days * dayMs : 0;
    const recs = readHistory().filter((r) => new Date(r.savedAt).getTime() >= since);
    const members = new Map();
    const courses = new Set();
    let word = 0; let ppt = 0; let done = 0; let checked = 0; let overdue = 0;
    const today = todayISO();
    const months = new Map();
    const rows = [];
    recs.forEach((r) => {
      courses.add(titleKey(r.title));
      word += r.wordCount; ppt += r.pptCount;
      const mk = r.savedAt.slice(0, 7);
      const mo = months.get(mk) || { word: 0, ppt: 0 };
      mo.word += r.wordCount; mo.ppt += r.pptCount; months.set(mk, mo);
      const p = progressOf(r);
      r.members.forEach((m) => {
        const e = members.get(m.name) || { name: m.name, word: 0, ppt: 0, runs: 0, assigned: 0, done: 0 };
        e.word += m.word; e.ppt += m.ppt; e.runs += 1;
        members.set(m.name, e);
      });
      if (p) {
        checked += p.total; done += p.done;
        p.per.forEach((m) => { const e = members.get(m.name); if (e) { e.assigned += m.total; e.done += m.done; } });
      }
      const complete = p && p.done >= p.total;
      const late = !!r.dueDate && r.dueDate < today && !complete;
      if (late) overdue++;
      rows.push({ rec: r, p: p, complete: complete, late: late });
    });
    return { recs: recs, members: Array.from(members.values()), courses: courses.size, word: word, ppt: ppt, done: done, checked: checked, overdue: overdue, months: months, rows: rows };
  }

  function statusText(row) {
    const p = row.p;
    let s = !p ? 'Not checked' : row.complete ? 'Complete' : Math.round(p.done / p.total * 100) + '% done';
    if (row.late) s += ', overdue';
    return s;
  }

  function chartMonths(d) {
    const keys = Array.from(d.months.keys()).sort().slice(-8);
    if (!keys.length) return '<p class="help">No assignments in this period.</p>';
    const max = Math.max.apply(null, keys.map((k) => d.months.get(k).word + d.months.get(k).ppt)) || 1;
    const W = 560; const H = 190; const pad = 28; const bw = Math.min(46, (W - pad * 2) / keys.length - 14);
    const step = (W - pad * 2) / keys.length;
    let svg = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="Files assigned per month, Word and PowerPoint">';
    keys.forEach((k, i) => {
      const m = d.months.get(k);
      const x = pad + step * i + (step - bw) / 2;
      const hw = (H - 50) * m.word / max; const hp = (H - 50) * m.ppt / max;
      const base = H - 24;
      const lab = new Date(k + '-01T00:00:00').toLocaleDateString(undefined, { month: 'short', year: '2-digit' });
      svg += '<rect x="' + x + '" y="' + (base - hw) + '" width="' + bw + '" height="' + hw + '" fill="' + C_WORD + '"><title>' + lab + ': ' + m.word + ' Word files</title></rect>' +
        '<rect x="' + x + '" y="' + (base - hw - hp) + '" width="' + bw + '" height="' + hp + '" fill="' + C_PPT + '"><title>' + lab + ': ' + m.ppt + ' PowerPoint files</title></rect>' +
        '<text x="' + (x + bw / 2) + '" y="' + (base - hw - hp - 6) + '" text-anchor="middle" class="ct-val">' + (m.word + m.ppt) + '</text>' +
        '<text x="' + (x + bw / 2) + '" y="' + (H - 6) + '" text-anchor="middle" class="ct-lab">' + esc(lab) + '</text>';
    });
    return svg + '</svg>';
  }

  function chartMembers(d) {
    const list = d.members.slice().sort((x, y) => (y.word + y.ppt) - (x.word + x.ppt)).slice(0, 12);
    if (!list.length) return '<p class="help">No assignments in this period.</p>';
    const max = Math.max.apply(null, list.map((m) => m.word + m.ppt)) || 1;
    const rowH = 26; const left = 120; const W = 560; const H = list.length * rowH + 8;
    let svg = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="Files per team member, Word and PowerPoint">';
    list.forEach((m, i) => {
      const y = 4 + i * rowH; const full = (W - left - 50);
      const ww = full * m.word / max; const pw = full * m.ppt / max;
      svg += '<text x="' + (left - 8) + '" y="' + (y + 16) + '" text-anchor="end" class="ct-lab">' + esc(m.name) + '</text>' +
        '<rect x="' + left + '" y="' + y + '" width="' + ww + '" height="18" fill="' + C_WORD + '"><title>' + esc(m.name) + ': ' + m.word + ' Word files</title></rect>' +
        '<rect x="' + (left + ww) + '" y="' + y + '" width="' + pw + '" height="18" fill="' + C_PPT + '"><title>' + esc(m.name) + ': ' + m.ppt + ' PowerPoint files</title></rect>' +
        '<text x="' + (left + ww + pw + 6) + '" y="' + (y + 14) + '" class="ct-val">' + (m.word + m.ppt) + '</text>';
    });
    return svg + '</svg>';
  }

  function chartDone(d) {
    const list = d.members.filter((m) => m.assigned > 0).sort((x, y) => (y.done / y.assigned) - (x.done / x.assigned));
    if (!list.length) return '<p class="help">No progress read yet. Open a course page in Ninja Scout and click the Assigner logo to read which files are done.</p>';
    const rowH = 26; const left = 120; const W = 560; const H = list.length * rowH + 8; const full = W - left - 130;
    let svg = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="Share of assigned files that are done, per team member">';
    list.forEach((m, i) => {
      const y = 4 + i * rowH; const frac = m.done / m.assigned;
      svg += '<text x="' + (left - 8) + '" y="' + (y + 16) + '" text-anchor="end" class="ct-lab">' + esc(m.name) + '</text>' +
        '<rect x="' + left + '" y="' + y + '" width="' + full + '" height="18" fill="#2b2d31"/>' +
        '<rect x="' + left + '" y="' + y + '" width="' + (full * frac) + '" height="18" fill="' + C_DONE + '"><title>' + esc(m.name) + ': ' + m.done + ' of ' + m.assigned + ' done</title></rect>' +
        '<text x="' + (left + full + 8) + '" y="' + (y + 14) + '" class="ct-val">' + m.done + ' of ' + m.assigned + ' (' + Math.round(frac * 100) + '%)</text>';
    });
    return svg + '</svg>';
  }

  function renderDash() {
    const d = dashData(Number($('dashPeriod').value));
    const pct = d.checked ? Math.round(d.done / d.checked * 100) + '%' : 'n/a';
    const tile = (label, value) => '<div class="stat"><span class="total-label">' + esc(label) + '</span><strong>' + esc(value) + '</strong></div>';
    $('dashBody').innerHTML =
      '<div class="stat-grid">' + tile('Courses', d.courses) + tile('Assignments', d.recs.length) + tile('Files assigned', d.word + d.ppt) + tile('Files done (checked)', pct) + tile('Overdue', d.overdue) + '</div>' +
      '<div class="dash-legend"><span><i style="background:' + C_WORD + '"></i>Word</span><span><i style="background:' + C_PPT + '"></i>PowerPoint</span><span><i style="background:' + C_DONE + '"></i>Done</span></div>' +
      '<div class="dash-grid">' +
        '<section class="dash-card"><h3>Files assigned per month</h3>' + chartMonths(d) + '</section>' +
        '<section class="dash-card"><h3>Files per team member</h3>' + chartMembers(d) + '</section>' +
        '<section class="dash-card dash-wide"><h3>Completion by team member</h3>' + chartDone(d) + '</section>' +
      '</div>' +
      '<h3 class="subhead">Courses</h3>' +
      (d.rows.length ? '<div class="table-wrap"><table><thead><tr><th scope="col">Course</th><th scope="col">Assigned</th><th scope="col">Due</th><th scope="col">Status</th></tr></thead><tbody>' +
        d.rows.map((x) => '<tr><td>' + esc(x.rec.title) + '</td><td>' + esc(fmtStamp(x.rec.savedAt)) + '</td><td>' + (x.rec.dueDate ? esc(formatDate(x.rec.dueDate)) : '-') + '</td><td' + (x.late ? ' class="late"' : '') + '>' + esc(statusText(x)) + '</td></tr>').join('') +
        '</tbody></table></div>' : '<p class="help">No assignments in this period. Press Completed on the last step to add one to History.</p>');
  }

  function dashExcel() {
    if (typeof XLSX === 'undefined') { setMessage($('dashMsg'), 'The Excel library did not load. Reinstall Assigner with the setup file.'); return; }
    const d = dashData(Number($('dashPeriod').value));
    const wb = XLSX.utils.book_new();
    const mem = [['Team member', 'Assignments', 'Word files', 'PowerPoint files', 'Total files', 'Files checked', 'Files done', 'Done %']];
    d.members.sort((x, y) => (y.word + y.ppt) - (x.word + x.ppt)).forEach((m) => mem.push([m.name, m.runs, m.word, m.ppt, m.word + m.ppt, m.assigned || '', m.assigned ? m.done : '', m.assigned ? Math.round(m.done / m.assigned * 100) / 100 : '']));
    const ws1 = XLSX.utils.aoa_to_sheet(mem);
    ws1['!cols'] = [{ wch: 26 }, { wch: 13 }, { wch: 12 }, { wch: 16 }, { wch: 12 }, { wch: 14 }, { wch: 11 }, { wch: 9 }];
    XLSX.utils.book_append_sheet(wb, ws1, 'Team members');
    const cr = [['Course', 'Assigned on', 'Assigned by', 'Due date', 'Word files', 'PowerPoint files', 'Files done', 'Status']];
    d.rows.forEach((x) => cr.push([x.rec.title, fmtStamp(x.rec.savedAt), x.rec.assignedBy || '', x.rec.dueDate || '', x.rec.wordCount, x.rec.pptCount, x.p ? x.p.done : '', statusText(x)]));
    const ws2 = XLSX.utils.aoa_to_sheet(cr);
    ws2['!cols'] = [{ wch: 50 }, { wch: 22 }, { wch: 18 }, { wch: 12 }, { wch: 11 }, { wch: 16 }, { wch: 11 }, { wch: 22 }];
    XLSX.utils.book_append_sheet(wb, ws2, 'Courses');
    XLSX.writeFile(wb, 'Assigner dashboard summary.xlsx');
    setMessage($('dashMsg'), 'Summary downloaded.');
  }

  function openDash() {
    dashFocus = document.activeElement;
    $('remindOn').checked = store.get(REMIND_KEY) !== 'off';
    setMessage($('dashMsg'), '');
    renderDash();
    dashModal.hidden = false;
    $('dashPeriod').focus();
  }
  function closeDash() {
    if (dashModal.hidden) return;
    dashModal.hidden = true;
    if (dashFocus && typeof dashFocus.focus === 'function') dashFocus.focus();
  }
  $('openDash').addEventListener('click', openDash);
  $('dashClose').addEventListener('click', closeDash);
  dashModal.addEventListener('click', (e) => { if (e.target === dashModal) closeDash(); });
  $('dashPeriod').addEventListener('change', renderDash);
  $('dashExcel').addEventListener('click', dashExcel);
  $('remindOn').addEventListener('change', () => { store.set(REMIND_KEY, $('remindOn').checked ? 'on' : 'off'); updateDue(); });

  /* ---------- Read the Excel report inside the tool ---------- */

  const sModal = $('sheetModal');
  let sheetRec = null;
  let sheetFocus = null;

  function sheetTable(wb, name) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '' });
    const cell = (v) => esc(String(v === undefined || v === null ? '' : v));
    if (name === 'Summary') {
      const title = rows.length ? cell(rows[0][0]) : 'Report';
      return '<h3 class="sheet-h">' + title + '</h3><table class="sheet-table sheet-kv"><tbody>' +
        rows.slice(1).filter((r) => r[0] !== '' && !/^saved stamp/i.test(String(r[0]))).map((r) => '<tr><th scope="row">' + cell(r[0]) + '</th><td>' + cell(r[1]) + '</td></tr>').join('') + '</tbody></table>';
    }
    if (!rows.length) return '<p class="help">This sheet is empty.</p>';
    return '<h3 class="sheet-h">' + esc(name) + ' <span class="hist-times">' + (rows.length - 1) + ' rows</span></h3><div class="sheet-scroll"><table class="sheet-table"><thead><tr>' +
      rows[0].map((c) => '<th scope="col">' + cell(c) + '</th>').join('') + '</tr></thead><tbody>' +
      rows.slice(1).map((r) => '<tr' + (String(r[0]).toLowerCase() === 'total' ? ' class="sheet-total"' : '') + '>' + rows[0].map((_, i) => '<td>' + cell(r[i]) + '</td>').join('') + '</tr>').join('') + '</tbody></table></div>';
  }

  function openSheet(rec) {
    if (typeof XLSX === 'undefined') { return; }
    let wb;
    try { wb = recWorkbook(rec); } catch (err) { return; }
    sheetRec = rec;
    sheetFocus = document.activeElement;
    $('sheetFile').textContent = safeName(rec.title) + '.xlsx';
    const names = wb.SheetNames;
    $('sheetTabs').innerHTML = names.map((n, i) => '<button type="button" role="tab" class="pill" data-sheet="' + esc(n) + '" aria-selected="' + (i === 0) + '">' + esc(n) + '</button>').join('');
    sModal._wb = wb;
    $('sheetBody').innerHTML = sheetTable(wb, names[0]);
    sModal.hidden = false;
    $('sheetTabs').querySelector('button').focus();
  }
  function closeSheet() {
    if (sModal.hidden) return;
    sModal.hidden = true;
    sheetRec = null;
    if (sheetFocus && typeof sheetFocus.focus === 'function') sheetFocus.focus();
  }
  $('sheetClose').addEventListener('click', closeSheet);
  sModal.addEventListener('click', (e) => { if (e.target === sModal) closeSheet(); });
  $('sheetDownload').addEventListener('click', () => { if (sheetRec) downloadRecExcel(sheetRec); });
  $('sheetTabs').addEventListener('click', (e) => {
    const b = e.target.closest('[data-sheet]');
    if (!b) return;
    $('sheetTabs').querySelectorAll('.pill').forEach((x) => x.setAttribute('aria-selected', String(x === b)));
    $('sheetBody').innerHTML = sheetTable(sModal._wb, b.dataset.sheet);
    $('sheetBody').scrollTop = 0;
  });

  $('histDetail').addEventListener('toggle', (e) => {
    if (e.target.open && e.target.classList.contains('hist-run')) $('histDetail').querySelectorAll('.hist-run[open]').forEach((d) => { if (d !== e.target) d.open = false; });
  }, true);

  $('histDetail').addEventListener('click', async (e) => {
    if (e.target.closest('[data-back]')) { showHistList(); $('histSearch').focus(); return; }
    const btn = e.target.closest('button[data-h]');
    if (!btn) return;
    const box = $('histDetail').querySelector('.hist-run[open]');
    const say = (t) => setMessage($('histMsg2'), t);
    if (!box) { say('Open an assignment below first.'); return; }
    const h = readHistory();
    const rec = h.find((r) => r.id === box.dataset.id);
    if (!rec) return;
    if (btn.dataset.h === 'hours') {
      openHours(rec);
    } else if (btn.dataset.h === 'view') {
      if (typeof XLSX === 'undefined') say('The Excel library did not load. Reinstall Assigner with the setup file.');
      else openSheet(rec);
    } else if (btn.dataset.h === 'excel') {
      say(downloadRecExcel(rec) ? 'Excel sheet downloaded.' : ($('exportMsg').textContent || 'Could not make the Excel sheet.'));
    } else if (btn.dataset.h === 'remind') {
      const text = reminderText(rec);
      let ok = false;
      try { await navigator.clipboard.writeText(text); ok = true; } catch (err) { ok = false; }
      say(ok ? 'Reminder copied. Paste it into Teams with Ctrl+V.' : 'Copying was blocked by the browser.');
    } else if (btn.dataset.h === 'copy') {
      const ok = await copyRich(rec.messageHtml, rec.messageText);
      say(ok ? 'Message copied. Paste it into Teams with Ctrl+V.' : 'Copying was blocked by the browser.');
    } else if (btn.dataset.h === 'delete') {
      if (btn.dataset.armed !== '1') {
        btn.dataset.armed = '1'; btn.textContent = 'Click again to delete';
        setTimeout(() => { btn.dataset.armed = ''; btn.textContent = 'Delete'; }, 4000);
        return;
      }
      writeHistory(h.filter((r) => r.id !== rec.id));
      updateHistCount();
      if (courseGroups().some((g) => g.key === histOpenKey)) showHistDetail(histOpenKey);
      else { showHistList(); setMessage($('histMsg'), 'Deleted "' + rec.title + '".'); }
    }
  });

  /* ---------- Add an Excel file made by Assigner ---------- */

  function recordFromWorkbook(wb, file, bytes) {
    const need = ['Summary', 'Assignments', 'Workload'];
    if (!need.every((n) => wb.SheetNames.includes(n))) return { error: 'is not an Assigner report (it needs the Summary, Assignments and Workload sheets).' };
    const sum = {};
    XLSX.utils.sheet_to_json(wb.Sheets.Summary, { header: 1, defval: '' }).forEach((r) => { if (r[0]) sum[String(r[0]).trim()] = r[1]; });
    if (!sum['Course title'] && !sum['Assigned by']) return { error: 'is not an Assigner report (the Summary sheet is empty).' };
    const title = String(sum['Course title'] || '').trim();
    const stamp = new Date(sum['Saved stamp (used by History)'] || Date.parse(String(sum['Generated on'] || '')) || file.lastModified);
    const due = Date.parse(String(sum['Due date'] || ''));
    const dueIso = isNaN(due) ? '' : new Date(due).getFullYear() + '-' + String(new Date(due).getMonth() + 1).padStart(2, '0') + '-' + String(new Date(due).getDate()).padStart(2, '0');
    const members = [];
    XLSX.utils.sheet_to_json(wb.Sheets.Workload, { header: 1, defval: '' }).slice(1).forEach((r) => {
      if (!r[0] || String(r[0]).toLowerCase() === 'total') return;
      members.push({ name: String(r[0]), range: String(r[1] === 'None' ? '' : r[1]), word: Number(r[2]) || 0, ppt: Number(r[3]) || 0 });
    });
    if (!members.length) return { error: 'has no team members in its Workload sheet.' };
    const word = Number(sum['Word files']) || members.reduce((n, m) => n + m.word, 0);
    const ppt = Number(sum['PowerPoint files']) || members.reduce((n, m) => n + m.ppt, 0);
    const tag = word > 0 && ppt > 0 ? '' : word > 0 ? '( Do integrity check)' : ppt > 0 ? '(PPT only)' : '';
    const lines = [];
    const head = [title, tag].filter(Boolean).join(' ');
    if (head) lines.push({ kind: 'title', text: head }, { kind: 'blank' });
    lines.push({ kind: 'label', text: 'Chapter Allocation' }, { kind: 'blank' });
    members.forEach((m) => lines.push({ kind: 'alloc', name: capitalise(m.name), text: m.range || 'No files this time' }));
    return { rec: {
      id: 'x' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
      savedAt: stamp.toISOString(), title: title || safeName(file.name.replace(/\.xlsx$/i, '')),
      assignedBy: String(sum['Assigned by'] || ''), dueDate: dueIso,
      members: members, wordCount: word, pptCount: ppt,
      messageText: messageText(lines), messageHtml: messageHtml(lines),
      imported: true, sheetB64: bytesToB64(bytes), assignment: null
    } };
  }

  $('histAdd').addEventListener('click', () => $('histFile').click());
  $('histFile').addEventListener('change', async () => {
    const files = Array.from($('histFile').files || []);
    $('histFile').value = '';
    if (!files.length) return;
    if (typeof XLSX === 'undefined') { setMessage($('histMsg'), 'The Excel library did not load. Reinstall Assigner with the setup file.'); return; }
    const h = readHistory();
    const notes = [];
    let added = 0;
    for (const f of files) {
      try {
        const bytes = new Uint8Array(await f.arrayBuffer());
        const wb = XLSX.read(bytes, { type: 'array' });
        const got = recordFromWorkbook(wb, f, bytes);
        if (got.error) { notes.push('"' + f.name + '" ' + got.error); continue; }
        const dup = h.some((r) => titleKey(r.title) === titleKey(got.rec.title) && r.savedAt === got.rec.savedAt && r.assignedBy === got.rec.assignedBy);
        if (dup) { notes.push('"' + f.name + '" is already in History.'); continue; }
        h.unshift(got.rec); added++;
      } catch (err) {
        notes.push('"' + f.name + '" could not be read as an Excel file.');
      }
    }
    if (added) { if (!writeHistory(h.slice(0, 300))) notes.push('The browser storage is full, so the file could not be kept.'); updateHistCount(); }
    showHistList();
    setMessage($('histMsg'), (added ? added + (added === 1 ? ' Excel file added to History.' : ' Excel files added to History.') : '') + (notes.length ? ' ' + notes.join(' ') : ''));
  });

  updateHistCount();
  try {
    const just = sessionStorage.getItem('assigner.justSaved');
    sessionStorage.removeItem('assigner.justSaved');
    if (just !== null) {
      const note = $('pendingNote');
      note.textContent = just ? 'Saved to History: ' + just + '.' : 'The assignment could not be saved to History (browser storage is full or blocked).';
      note.hidden = false;
      setTimeout(() => { note.hidden = true; }, 6000);
    }
  } catch (err) { /* nothing kept */ }

  const ASSIGNERS_KEY = 'assigner.assignedBy.v1';
  const loadAssigners = () => {
    try {
      const v = JSON.parse(localStorage.getItem(ASSIGNERS_KEY) || '[]');
      return Array.isArray(v) ? v.filter((n) => typeof n === 'string' && n.trim()) : [];
    } catch (err) { return []; }
  };
  function rememberAssigner() {
    const name = cleanText($('assignedBy').value);
    if (!name) return;
    const list = loadAssigners().filter((n) => n.toLowerCase() !== name.toLowerCase());
    list.unshift(name);
    try { localStorage.setItem(ASSIGNERS_KEY, JSON.stringify(list.slice(0, 8))); } catch (err) { /* not saved */ }
  }
  // The most recent saved name that starts with what is typed (any saved name when the box is empty).
  function suggestedAssigner() {
    const typed = $('assignedBy').value;
    const list = loadAssigners();
    if (!typed.trim()) return list[0] || '';
    const low = typed.toLowerCase();
    return list.find((n) => n.toLowerCase().startsWith(low) && n.toLowerCase() !== low) || '';
  }
  function showAssignerGhost() {
    const typed = $('assignedBy').value;
    const sug = suggestedAssigner();
    const ghost = $('assignedByGhost');
    if (!sug) { ghost.innerHTML = ''; return; }
    ghost.innerHTML = '<span style="visibility:hidden">' + esc(typed) + '</span><span class="rest">' + esc(sug.slice(typed.length)) + '</span>';
  }
  $('assignedBy').addEventListener('input', showAssignerGhost);
  $('assignedBy').addEventListener('keydown', (e) => {
    if (e.key !== 'Tab' || e.shiftKey || e.ctrlKey || e.altKey || e.metaKey) return;
    const sug = suggestedAssigner();
    if (!sug) return;
    e.preventDefault();
    $('assignedBy').value = sug;
    $('assignedBy').dispatchEvent(new Event('input', { bubbles: true }));
  });
  $('assignedBy').addEventListener('blur', rememberAssigner);
  showAssignerGhost();

  /* ---------- Recommended assigning method ---------- */
  // Looks at the file count and the shape of the course: how evenly the chapters would split between the
  // team, whether one group holds most of the files, and whether Word and PowerPoint are mixed.
  function recommendMethod() {
    const chapters = included();
    const members = state.selected.slice();
    const total = sumBy(chapters, 'words') + sumBy(chapters, 'ppts');
    if (!members.length || !total) return null;
    if (members.length === 1) return { method: 'chapter', why: 'There is one member, so the whole course goes to them in course order.' };
    const sizes = chapters.map((c) => c.words.length + c.ppts.length);
    const biggest = chapters[sizes.indexOf(Math.max.apply(null, sizes))];
    const big = Math.max.apply(null, sizes);
    if (chapters.length === 1 || big / total > 0.4) {
      return { method: 'file', why: big + ' of ' + total + ' files sit in one group (' + biggest.title + '), so splitting by chapter would not be even.' };
    }
    const dist = distributeByChapter(members, chapters);
    const owners = {};
    dist.tasks.forEach((t) => { (owners[t.ci] = owners[t.ci] || new Set()).add(t.assignee); });
    const shared = Object.keys(owners).filter((k) => owners[k].size > 1).length;
    if (shared <= 1) {
      return { method: 'chapter', why: 'The ' + chapters.length + ' chapters split cleanly between ' + members.length + ' members' +
        (shared ? ' (only 1 chapter is shared).' : ', with no chapter shared.') };
    }
    // Plenty of chapters for the team: the hand-overs fall close to chapter boundaries, so chapter-wise reads best.
    if (chapters.length >= members.length * 3) {
      return { method: 'chapter', why: chapters.length + ' chapters for ' + members.length + ' members: each person gets whole chapters, and only ' + shared + ' ' + (shared === 1 ? 'chapter is' : 'chapters are') + ' shared at the hand-overs.' };
    }
    const hand = members.length - 1;
    if (shared <= hand / 2) return { method: 'chapter', why: 'Most hand-overs fall on a chapter boundary (' + shared + ' of ' + hand + ' chapters shared).' };
    return { method: 'file', why: shared + ' chapters would be shared between members, so file-wise gives cleaner blocks.' };
  }

  function showRecommendation() {
    const rec = recommendMethod();
    document.querySelectorAll('.rec-badge').forEach((b) => { b.hidden = !rec || b.dataset.rec !== rec.method; });
    if (!rec) { setMessage($('methodHint'), ''); return; }
    setMessage($('methodHint'), 'Recommended: ' + (rec.method === 'file' ? 'File-wise' : 'Chapter-wise') + '. ' + rec.why);
  }

  function showStep(n) {
    currentStep = Math.max(1, Math.min(5, n));
    if (currentStep === 3) refreshEffortOpt();
    if (currentStep === 3 && pendingCourse) {
      const html = pendingCourse;
      pendingCourse = '';
      setMessage($('pendingNote'), '');
      setTimeout(() => runAnalysis(html, 'Captured course page'), 420);   // after the page slides in
    }
    furthestStep = Math.max(furthestStep, currentStep);
    document.querySelectorAll('.step-page').forEach((sec) => {
      const show = Number(sec.dataset.step) === currentStep;
      if (show && sec.hidden) {
        sec.style.setProperty('--from', currentStep >= lastShown ? '36px' : '-36px');
        sec.classList.remove('page-in');
        void sec.offsetWidth;   // restart the animation
        sec.classList.add('page-in');
      }
      sec.hidden = !show;
    });
    lastShown = currentStep;
    if (currentStep === 4) showRecommendation();
    $('stepsBar').style.width = ((currentStep - 1) / 4 * 100) + '%';
    document.querySelectorAll('.step-tab').forEach((tab) => {
      const k = Number(tab.dataset.go);
      if (k === currentStep) tab.setAttribute('aria-current', 'step'); else tab.removeAttribute('aria-current');
      tab.toggleAttribute('data-done', k < furthestStep && k !== currentStep);
    });
    $('prevStep').hidden = currentStep === 1;
    $('nextStep').textContent = 'Next: ' + STEP_NAMES[Math.min(5, currentStep + 1)];
    updateNav();
    window.scrollTo(0, 0);
    const heading = document.querySelector('.step-page[data-step="' + currentStep + '"] h2');
    if (heading) heading.focus({ preventScroll: true });
  }

  // Going forward checks every step on the way; going back is always allowed.
  function goTo(n) {
    for (let k = currentStep; k < n; k++) {
      if (!stepReady(k)) {
        if (k !== currentStep && k !== 4) {
          showStep(k);
          stepReady(k);   // again, so focus lands on the field that needs attention
        }
        return;
      }
    }
    showStep(n);
  }

  $('nextStep').addEventListener('click', () => goTo(currentStep + 1));
  $('prevStep').addEventListener('click', () => showStep(currentStep - 1));
  document.querySelectorAll('.step-tab').forEach((tab) => tab.addEventListener('click', () => goTo(Number(tab.dataset.go))));

  /* ---------- Start up ---------- */

  function init() {
    try {
      const saved = localStorage.getItem(METHOD_KEY);
      const radio = document.querySelector('input[name="method"][value="' + (saved === 'file' ? 'file' : 'chapter') + '"]');
      if (radio) radio.checked = true;
    } catch (err) { /* default: chapter-wise */ }
    let introSeen = false;
    try { introSeen = localStorage.getItem(INTRO_KEY) === '1'; } catch (err) { introSeen = false; }
    if (!introSeen) setTimeout(openIntro, 300);
    state.members = loadMembers();
    sortMembers();
    renderTeam();
    renderChapterRows();
    invalidatePreview();
    showStep(1);
  }

  init();

  /* ---------- Small touches of motion ---------- */
  const calmMotion = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  if (!calmMotion) {
    // Ripple from the click point on buttons.
    document.addEventListener('pointerdown', (e) => {
      const b = e.target.closest('.btn, .pill');
      if (!b || b.disabled) return;
      const r = b.getBoundingClientRect();
      const size = Math.max(r.width, r.height) * 2;
      const dot = document.createElement('span');
      dot.className = 'ripple';
      dot.style.cssText = 'width:' + size + 'px;height:' + size + 'px;left:' + (e.clientX - r.left - size / 2) + 'px;top:' + (e.clientY - r.top - size / 2) + 'px';
      b.appendChild(dot);
      setTimeout(() => dot.remove(), 650);
    });
    // The background logo drifts a little with the pointer.
    const wm = document.querySelector('.watermark');
    let raf = 0;
    window.addEventListener('pointermove', (e) => {
      if (!wm || raf) return;
      raf = requestAnimationFrame(() => {
        raf = 0;
        const x = (e.clientX / window.innerWidth - .5) * 18;
        const y = (e.clientY / window.innerHeight - .5) * 12;
        wm.style.transform = 'translate(calc(-50% + ' + x.toFixed(1) + 'px), calc(-50% + ' + y.toFixed(1) + 'px))';
      });
    }, { passive: true });
  }
  refreshEffortOpt();
  updateDue();
})();
