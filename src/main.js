import './style.css';
import { saveAs } from 'file-saver';
import JSZip from 'jszip';
import { readWorkbook, extractSheet, parseAmount, formatAmount } from './excel.js';
import { FIELDS, REQUIRED_KEYS, autoMap } from './fields.js';
import { buildSingleDoc, buildSingleAvisDoc } from './docx.js';

const STEP_LABELS = [
  'Importer le fichier',
  'Associer les colonnes',
  'Choisir les abonnés',
  'Générer les avis',
];

const state = {
  step: 1,
  fileName: '',
  workbook: null,
  sheetNames: [],
  selectedSheet: '',
  headers: [],
  rows: [],
  mapping: {},
  selected: new Set(),
  filters: { min: '', max: '', facture: '', search: '' },
  outputMode: 'single',
};

const appEl = document.getElementById('app');
const stepsEl = document.getElementById('steps');

/* ---------- helpers ---------- */
function el(tag, attrs = {}, children = []) {
  const node = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (k === 'class') node.className = v;
    else if (k === 'html') node.innerHTML = v;
    else if (k.startsWith('on') && typeof v === 'function') {
      node.addEventListener(k.slice(2).toLowerCase(), v);
    } else if (v !== null && v !== undefined && v !== false) {
      node.setAttribute(k, v);
    }
  }
  const kids = Array.isArray(children) ? children : [children];
  for (const c of kids) {
    if (c === null || c === undefined || c === false) continue;
    node.appendChild(typeof c === 'string' ? document.createTextNode(c) : c);
  }
  return node;
}

function fieldValue(row, key) {
  const header = state.mapping[key];
  return header ? row[header] : '';
}

function goTo(step) {
  state.step = step;
  render();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

/* ---------- step navigation ---------- */
function renderSteps() {
  stepsEl.innerHTML = '';
  STEP_LABELS.forEach((label, i) => {
    const n = i + 1;
    const cls =
      'step' +
      (n === state.step ? ' step--active' : '') +
      (n < state.step ? ' step--done' : '');
    const node = el('div', { class: cls }, [
      el('span', { class: 'step__num' }, String(n)),
      el('span', { class: 'step__label' }, label),
    ]);
    if (n < state.step) node.addEventListener('click', () => goTo(n));
    stepsEl.appendChild(node);
  });
}

/* ---------- step 1 : import ---------- */
function renderStep1() {
  const card = el('section', { class: 'card' });
  card.appendChild(el('h2', {}, '1. Importer la liste de coupure'));
  card.appendChild(
    el(
      'p',
      { class: 'muted' },
      'Déposez le fichier Excel (.xls / .xlsx) contenant la liste des abonnés à relancer — par exemple « LISTE DE COUPURE DATE.xls ».'
    )
  );

  const input = el('input', {
    type: 'file',
    accept: '.xlsx,.xls',
    class: 'hidden-input',
    id: 'fileInput',
  });
  input.addEventListener('change', (e) => {
    if (e.target.files && e.target.files[0]) handleFile(e.target.files[0]);
  });

  const drop = el('label', { class: 'dropzone', for: 'fileInput' }, [
    el('div', { class: 'dropzone__icon' }, '📂'),
    el('div', { class: 'dropzone__main' }, 'Cliquez ou glissez le fichier Excel ici'),
    el(
      'div',
      { class: 'dropzone__hint' },
      '.xlsx, .xls — la première ligne doit contenir les en-têtes de colonnes'
    ),
    input,
  ]);
  drop.addEventListener('dragover', (e) => {
    e.preventDefault();
    drop.classList.add('dropzone--over');
  });
  drop.addEventListener('dragleave', () => drop.classList.remove('dropzone--over'));
  drop.addEventListener('drop', (e) => {
    e.preventDefault();
    drop.classList.remove('dropzone--over');
    if (e.dataTransfer.files && e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]);
  });
  card.appendChild(drop);

  if (state.fileName) {
    card.appendChild(
      el('p', { class: 'file-ok' }, `✓ Fichier chargé : ${state.fileName}`)
    );

    const sheetSel = el(
      'select',
      { class: 'select', onchange: (e) => selectSheet(e.target.value) },
      state.sheetNames.map((name) =>
        el('option', { value: name, selected: name === state.selectedSheet }, name)
      )
    );
    card.appendChild(
      el('div', { class: 'field-row' }, [
        el('label', { class: 'field-label' }, 'Feuille à utiliser :'),
        sheetSel,
      ])
    );
    card.appendChild(
      el(
        'p',
        { class: 'muted' },
        `${state.rows.length} ligne(s) détectée(s), ${state.headers.length} colonne(s).`
      )
    );

    card.appendChild(
      el('div', { class: 'actions' }, [
        el(
          'button',
          {
            class: 'btn btn--primary',
            disabled: state.rows.length === 0,
            onclick: () => goTo(2),
          },
          'Continuer →'
        ),
      ])
    );
  }

  appEl.innerHTML = '';
  appEl.appendChild(card);
}

async function handleFile(file) {
  try {
    const wb = await readWorkbook(file);
    state.workbook = wb;
    state.fileName = file.name;
    state.sheetNames = wb.SheetNames;
    state.selectedSheet = wb.SheetNames[0];
    loadSheet();
    state.mapping = autoMap(state.headers);
    state.selected = new Set();
    render();
  } catch (err) {
    alert('Impossible de lire le fichier Excel : ' + err.message);
  }
}

function selectSheet(name) {
  state.selectedSheet = name;
  loadSheet();
  state.mapping = autoMap(state.headers);
  state.selected = new Set();
  render();
}

function loadSheet() {
  const { headers, rows } = extractSheet(state.workbook, state.selectedSheet);
  state.headers = headers;
  state.rows = rows;
}

/* ---------- step 2 : mapping ---------- */
function renderStep2() {
  const card = el('section', { class: 'card' });
  card.appendChild(el('h2', {}, "2. Associer les colonnes du tableau aux champs de l'avis"));
  card.appendChild(
    el(
      'p',
      { class: 'muted' },
      "Indiquez quelle colonne Excel correspond à chaque information de l'إعذار. Les champs marqués * sont obligatoires."
    )
  );

  const grid = el('div', { class: 'map-grid' });
  for (const field of FIELDS) {
    const select = el(
      'select',
      {
        class: 'select',
        onchange: (e) => {
          if (e.target.value) state.mapping[field.key] = e.target.value;
          else delete state.mapping[field.key];
          updateMappingValidity();
        },
      },
      [
        el('option', { value: '' }, '— Ignorer —'),
        ...state.headers.map((h) =>
          el('option', { value: h, selected: state.mapping[field.key] === h }, h)
        ),
      ]
    );
    grid.appendChild(
      el('div', { class: 'map-row' }, [
        el('label', { class: 'field-label' }, [
          field.label,
          field.required ? el('span', { class: 'req' }, ' *') : null,
        ]),
        select,
      ])
    );
  }
  card.appendChild(grid);

  const warn = el('p', { class: 'warn', id: 'mapWarn' });
  card.appendChild(warn);

  card.appendChild(
    el('div', { class: 'actions' }, [
      el('button', { class: 'btn', onclick: () => goTo(1) }, '← Retour'),
      el(
        'button',
        { class: 'btn btn--primary', id: 'mapNext', onclick: () => tryGoToStep3() },
        'Continuer →'
      ),
    ])
  );

  appEl.innerHTML = '';
  appEl.appendChild(card);
  updateMappingValidity();
}

function missingRequired() {
  return REQUIRED_KEYS.filter((k) => !state.mapping[k]).map(
    (k) => FIELDS.find((f) => f.key === k).label
  );
}

function updateMappingValidity() {
  const missing = missingRequired();
  const warn = document.getElementById('mapWarn');
  const next = document.getElementById('mapNext');
  if (!warn || !next) return;
  if (missing.length) {
    warn.textContent = 'Champs obligatoires non associés : ' + missing.join(', ');
    next.disabled = true;
  } else {
    warn.textContent = '';
    next.disabled = false;
  }
}

function tryGoToStep3() {
  if (missingRequired().length) return;
  // par défaut, tout sélectionner
  if (state.selected.size === 0) {
    state.rows.forEach((_, i) => state.selected.add(i));
  }
  goTo(3);
}

/* ---------- step 3 : selection ---------- */
function filteredIndexes() {
  const { min, max, facture, search } = state.filters;
  const minN = min !== '' ? parseFloat(min) : null;
  const maxN = max !== '' ? parseFloat(max) : null;
  const fac = facture.trim().toLowerCase();
  const srch = search.trim().toLowerCase();

  return state.rows
    .map((_, i) => i)
    .filter((i) => {
      const row = state.rows[i];
      const montant = parseAmount(fieldValue(row, 'montant'));
      if (minN !== null && montant < minN) return false;
      if (maxN !== null && montant > maxN) return false;
      if (fac && !String(fieldValue(row, 'numFacture')).toLowerCase().includes(fac)) return false;
      if (srch && !String(fieldValue(row, 'nom')).toLowerCase().includes(srch)) return false;
      return true;
    });
}

function renderStep3() {
  const card = el('section', { class: 'card' });
  card.appendChild(el('h2', {}, '3. Choisir les abonnés à relancer'));
  card.appendChild(
    el(
      'p',
      { class: 'muted' },
      "Cochez les abonnés pour lesquels un avis de coupure doit être généré. Vous pouvez filtrer par montant, par n° de facture ou rechercher un nom."
    )
  );

  // filtres
  const filters = el('div', { class: 'filters' }, [
    el('div', { class: 'filter' }, [
      el('span', {}, 'Montant entre'),
      el('input', {
        class: 'input input--sm',
        type: 'number',
        value: state.filters.min,
        placeholder: 'min',
        oninput: (e) => {
          state.filters.min = e.target.value;
          refreshTable();
        },
      }),
      el('span', {}, 'et'),
      el('input', {
        class: 'input input--sm',
        type: 'number',
        value: state.filters.max,
        placeholder: 'max',
        oninput: (e) => {
          state.filters.max = e.target.value;
          refreshTable();
        },
      }),
      el('span', {}, 'DA'),
    ]),
    el('div', { class: 'filter' }, [
      el('span', {}, 'N° facture'),
      el('input', {
        class: 'input input--sm',
        type: 'text',
        value: state.filters.facture,
        oninput: (e) => {
          state.filters.facture = e.target.value;
          refreshTable();
        },
      }),
    ]),
    el('div', { class: 'filter' }, [
      el('span', {}, 'Rechercher un nom'),
      el('input', {
        class: 'input input--sm',
        type: 'text',
        value: state.filters.search,
        oninput: (e) => {
          state.filters.search = e.target.value;
          refreshTable();
        },
      }),
    ]),
  ]);
  card.appendChild(filters);

  // actions de sélection
  card.appendChild(
    el('div', { class: 'select-actions' }, [
      el('button', { class: 'btn btn--sm', onclick: () => bulkSelect(true) }, 'Tout cocher'),
      el('button', { class: 'btn btn--sm', onclick: () => bulkSelect(false) }, 'Tout décocher'),
      el('button', { class: 'btn btn--sm', onclick: () => invertSelection() }, 'Inverser'),
      el('span', { class: 'counter', id: 'counter' }, ''),
    ])
  );

  // table
  const tableWrap = el('div', { class: 'table-wrap', id: 'tableWrap' });
  card.appendChild(tableWrap);

  card.appendChild(
    el('div', { class: 'actions' }, [
      el('button', { class: 'btn', onclick: () => goTo(2) }, '← Retour'),
      el(
        'button',
        { class: 'btn btn--primary', id: 'selNext', onclick: () => goTo(4) },
        'Continuer →'
      ),
    ])
  );

  appEl.innerHTML = '';
  appEl.appendChild(card);
  refreshTable();
}

function bulkSelect(on) {
  for (const i of filteredIndexes()) {
    if (on) state.selected.add(i);
    else state.selected.delete(i);
  }
  refreshTable();
}

function invertSelection() {
  for (const i of filteredIndexes()) {
    if (state.selected.has(i)) state.selected.delete(i);
    else state.selected.add(i);
  }
  refreshTable();
}

function refreshTable() {
  const wrap = document.getElementById('tableWrap');
  if (!wrap) return;
  const idxs = filteredIndexes();

  const headRow = el('tr', {}, [
    el('th', { class: 'col-check' }, ''),
    el('th', {}, 'Nom'),
    el('th', {}, "N° abonné"),
    el('th', {}, 'N° facture'),
    el('th', { class: 'num' }, 'Montant (DA)'),
  ]);

  const body = idxs.map((i) => {
    const row = state.rows[i];
    const checked = state.selected.has(i);
    const cb = el('input', { type: 'checkbox', checked: checked ? 'checked' : false });
    cb.checked = checked;
    cb.addEventListener('change', () => {
      if (cb.checked) state.selected.add(i);
      else state.selected.delete(i);
      updateCounter();
    });
    return el('tr', { class: checked ? 'row--sel' : '' }, [
      el('td', { class: 'col-check' }, cb),
      el('td', { class: 'cell-name', dir: 'auto' }, String(fieldValue(row, 'nom') || '—')),
      el('td', {}, String(fieldValue(row, 'numAbonne') || '')),
      el('td', {}, String(fieldValue(row, 'numFacture') || '')),
      el('td', { class: 'num' }, formatAmount(parseAmount(fieldValue(row, 'montant')))),
    ]);
  });

  wrap.innerHTML = '';
  const table = el('table', { class: 'data-table' }, [
    el('thead', {}, headRow),
    el('tbody', {}, body.length ? body : el('tr', {}, el('td', { colspan: '5', class: 'muted' }, 'Aucune ligne ne correspond aux filtres.'))),
  ]);
  wrap.appendChild(table);
  updateCounter();
}

function updateCounter() {
  const counter = document.getElementById('counter');
  if (counter) counter.textContent = `${state.selected.size} sélectionné(s)`;
  const next = document.getElementById('selNext');
  if (next) next.disabled = state.selected.size === 0;
}

/* ---------- step 4 : generate ---------- */
function selectedRecords() {
  return [...state.selected]
    .sort((a, b) => a - b)
    .map((i) => {
      const row = state.rows[i];
      const rec = {};
      for (const field of FIELDS) rec[field.key] = fieldValue(row, field.key);
      return rec;
    });
}

function renderStep4() {
  const records = selectedRecords();
  const total = records.reduce((s, r) => s + parseAmount(r.montant), 0);
  const dateStr = new Date().toLocaleDateString('fr-FR');

  const card = el('section', { class: 'card' });
  card.appendChild(el('h2', {}, '4. Générer les avis Word'));
  card.appendChild(
    el(
      'p',
      { class: 'muted' },
      "Vérifiez le récapitulatif puis lancez la génération. Chaque avis reprend la mise en page officielle (إعذار), avec saut de page entre chaque abonné."
    )
  );

  card.appendChild(
    el('div', { class: 'recap' }, [
      el('div', { class: 'recap__card' }, [
        el('div', { class: 'recap__num' }, String(records.length)),
        el('div', { class: 'recap__lbl' }, 'Avis à générer'),
      ]),
      el('div', { class: 'recap__card' }, [
        el('div', { class: 'recap__num' }, formatAmount(total)),
        el('div', { class: 'recap__lbl' }, 'Montant total (DA)'),
      ]),
      el('div', { class: 'recap__card' }, [
        el('div', { class: 'recap__num' }, dateStr),
        el('div', { class: 'recap__lbl' }, 'Date du jour'),
      ]),
    ])
  );

  const opt = (mode, title, desc) => {
    const o = el('label', { class: 'opt' + (state.outputMode === mode ? ' opt--active' : '') }, [
      el('input', {
        type: 'radio',
        name: 'outmode',
        checked: state.outputMode === mode ? 'checked' : false,
        onchange: () => {
          state.outputMode = mode;
          renderStep4();
        },
      }),
      el('div', {}, [el('strong', {}, title), el('div', { class: 'muted' }, desc)]),
    ]);
    return o;
  };

  card.appendChild(
    el('div', { class: 'options' }, [
      opt(
        'single',
        'Un seul document Word',
        'Tous les avis sélectionnés dans un seul fichier .docx, séparés par un saut de page (idéal pour l\'impression en lot).'
      ),
      opt(
        'zip',
        'Un fichier par abonné (ZIP)',
        'Génère un .docx individuel pour chaque abonné, regroupés dans une archive .zip.'
      ),
    ])
  );

  const progress = el('div', { class: 'progress', id: 'progress' });
  card.appendChild(progress);

  card.appendChild(
    el('div', { class: 'actions' }, [
      el('button', { class: 'btn', onclick: () => goTo(3) }, '← Retour'),
      el(
        'button',
        {
          class: 'btn btn--primary',
          id: 'genBtn',
          disabled: records.length === 0,
          onclick: () => generate(records),
        },
        '⬇ Générer les avis'
      ),
    ])
  );

  appEl.innerHTML = '';
  appEl.appendChild(card);
}

function setProgress(html, cls = '') {
  const p = document.getElementById('progress');
  if (p) {
    p.className = 'progress ' + cls;
    p.innerHTML = html;
  }
}

async function generate(records) {
  const btn = document.getElementById('genBtn');
  if (btn) btn.disabled = true;
  const stamp = new Date().toISOString().slice(0, 10);

  try {
    if (state.outputMode === 'single') {
      setProgress('Préparation du document…');
      const blob = await buildSingleDoc(records);
      saveAs(blob, `avis_coupure_${stamp}.docx`);
    } else {
      const zip = new JSZip();
      const used = new Set();
      for (let i = 0; i < records.length; i++) {
        setProgress(`Génération ${i + 1} / ${records.length}…`);
        const rec = records[i];
        const blob = await buildSingleAvisDoc(rec);
        let name = String(rec.nom || `abonne_${i + 1}`)
          .replace(/[\\/:*?"<>|]/g, '_')
          .trim()
          .slice(0, 60) || `abonne_${i + 1}`;
        let finalName = name;
        let n = 2;
        while (used.has(finalName)) finalName = `${name}_${n++}`;
        used.add(finalName);
        zip.file(`${finalName}.docx`, blob);
      }
      setProgress('Compression de l\'archive…');
      const content = await zip.generateAsync({ type: 'blob' });
      saveAs(content, `avis_coupure_${stamp}.zip`);
    }

    setProgress(
      '<div class="success"><div class="success__check">✓</div>' +
        '<h3>Avis générés avec succès</h3>' +
        '<p>Le fichier a été téléchargé dans votre dossier de téléchargements.</p>' +
        '</div>',
      'progress--ok'
    );
  } catch (err) {
    setProgress('Erreur lors de la génération : ' + err.message, 'progress--err');
  } finally {
    if (btn) btn.disabled = false;
  }
}

/* ---------- root render ---------- */
function render() {
  renderSteps();
  if (state.step === 1) renderStep1();
  else if (state.step === 2) renderStep2();
  else if (state.step === 3) renderStep3();
  else renderStep4();
}

render();
