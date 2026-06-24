import * as XLSX from 'xlsx';

// Lit un fichier Excel et retourne le classeur (workbook).
export async function readWorkbook(file) {
  const data = await file.arrayBuffer();
  return XLSX.read(data, { type: 'array', cellDates: true });
}

// Extrait les en-têtes (1re ligne) et les lignes de données d'une feuille.
// Retourne { headers: string[], rows: Array<Record<string, any>> }.
export function extractSheet(workbook, sheetName) {
  const ws = workbook.Sheets[sheetName];
  if (!ws) return { headers: [], rows: [] };

  const matrix = XLSX.utils.sheet_to_json(ws, {
    header: 1,
    blankrows: false,
    defval: '',
    raw: false,
  });

  if (matrix.length === 0) return { headers: [], rows: [] };

  // Première ligne non vide = en-têtes
  const rawHeaders = matrix[0].map((h, i) => {
    const label = String(h ?? '').trim();
    return label || `Colonne ${i + 1}`;
  });

  // Dédoublonnage des en-têtes
  const seen = new Map();
  const headers = rawHeaders.map((h) => {
    if (!seen.has(h)) {
      seen.set(h, 1);
      return h;
    }
    const n = seen.get(h) + 1;
    seen.set(h, n);
    return `${h} (${n})`;
  });

  const rows = [];
  for (let r = 1; r < matrix.length; r++) {
    const arr = matrix[r];
    if (!arr || arr.every((c) => String(c ?? '').trim() === '')) continue;
    const obj = {};
    headers.forEach((h, i) => {
      obj[h] = arr[i] ?? '';
    });
    rows.push(obj);
  }

  return { headers, rows };
}

// Convertit une valeur "montant" en nombre (gère espaces, virgules, "DA").
export function parseAmount(value) {
  if (value === null || value === undefined) return 0;
  if (typeof value === 'number') return value;
  const cleaned = String(value)
    .replace(/[^\d.,-]/g, '')
    .replace(/\s/g, '')
    .replace(/\.(?=\d{3}(\D|$))/g, '') // séparateur de milliers "."
    .replace(',', '.');
  const n = parseFloat(cleaned);
  return Number.isFinite(n) ? n : 0;
}

export function formatAmount(n) {
  return new Intl.NumberFormat('fr-FR', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(n || 0);
}
