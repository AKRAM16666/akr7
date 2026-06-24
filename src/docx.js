import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  ImageRun,
  Header,
  AlignmentType,
  BorderStyle,
  PageBreak,
  Table,
  TableRow,
  TableCell,
  WidthType,
  VerticalAlign,
} from 'docx';
import { formatAmount, parseAmount } from './excel.js';
import logoUrl from './assets/logo.png';

const FONT = 'Times New Roman';
const ACCENT = '0A6E6E';

let logoCache = null;
async function loadLogo() {
  if (logoCache) return logoCache;
  const res = await fetch(logoUrl);
  logoCache = new Uint8Array(await res.arrayBuffer());
  return logoCache;
}

function fr(text, opts = {}) {
  return new TextRun({ text, font: FONT, ...opts });
}

function ar(text, opts = {}) {
  return new TextRun({ text, font: FONT, rightToLeft: true, ...opts });
}

// Détecte la présence de caractères arabes.
function hasArabic(text) {
  return /[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]/.test(String(text));
}

// Rend une valeur saisie (ex. nom) en respectant son sens d'écriture :
// arabe -> droite à gauche, latin -> gauche à droite.
function value(text, opts = {}) {
  return hasArabic(text) ? ar(text, opts) : fr(text, opts);
}

// En-tête de page : logo ADE + raison sociale.
function buildHeader(logoData) {
  return new Header({
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 60 },
        children: [
          new ImageRun({
            data: logoData,
            transformation: { width: 78, height: 95 },
          }),
        ],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [fr('ALGÉRIENNE DES EAUX', { bold: true, size: 22, color: ACCENT })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 40 },
        children: [fr('Unité de Tlemcen — Agence commerciale de Mansourah', { size: 18 })],
      }),
      new Paragraph({
        spacing: { after: 0 },
        border: {
          bottom: { style: BorderStyle.SINGLE, size: 6, color: ACCENT },
        },
        children: [fr('')],
      }),
    ],
  });
}

function detailRow(label, val) {
  return new TableRow({
    children: [
      new TableCell({
        width: { size: 35, type: WidthType.PERCENTAGE },
        verticalAlign: VerticalAlign.CENTER,
        children: [new Paragraph({ children: [fr(label, { bold: true, size: 20 })] })],
      }),
      new TableCell({
        width: { size: 65, type: WidthType.PERCENTAGE },
        verticalAlign: VerticalAlign.CENTER,
        children: [new Paragraph({ children: [value(val, { size: 20 })] })],
      }),
    ],
  });
}

// Construit les paragraphes d'un avis pour un abonné.
function buildAvis(record, dateStr) {
  const nom = record.nom || '—';
  const montant = formatAmount(parseAmount(record.montant));

  const children = [];

  // Date / lieu
  children.push(
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { before: 200, after: 120 },
      children: [fr(`Tlemcen, le ${dateStr}`, { size: 20 })],
    })
  );

  // Titre bilingue
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40 },
      children: [ar('إعـــذار بقطـــع المـــاء', { bold: true, size: 30, color: ACCENT })],
    })
  );
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 },
      children: [fr("AVIS DE COUPURE D'EAU", { bold: true, size: 26, color: ACCENT })],
    })
  );

  // Destinataire
  children.push(
    new Paragraph({
      spacing: { after: 60 },
      children: [
        fr("À l'attention de : ", { bold: true, size: 22 }),
        value(nom, { size: 22 }),
      ],
    })
  );

  // Tableau des détails
  const detailRows = [];
  if (record.numAbonne) detailRows.push(detailRow("N° d'abonné (police)", String(record.numAbonne)));
  if (record.adresse) detailRows.push(detailRow('Adresse', String(record.adresse)));
  if (record.numFacture) detailRows.push(detailRow('N° de facture', String(record.numFacture)));
  if (record.periode) detailRows.push(detailRow('Période / trimestre', String(record.periode)));
  if (record.echeance) detailRows.push(detailRow("Date d'échéance", String(record.echeance)));
  detailRows.push(detailRow('Montant dû', `${montant} DA`));

  children.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: detailRows,
    })
  );

  // Corps — français
  children.push(
    new Paragraph({
      spacing: { before: 240, after: 120 },
      alignment: AlignmentType.JUSTIFIED,
      children: [
        fr(
          `Nous vous informons que votre compte présente un solde impayé de ${montant} DA. ` +
            "Sauf règlement de cette créance dans un délai de huit (08) jours à compter de la réception du présent avis, " +
            "nous serons contraints de procéder à la coupure de votre alimentation en eau potable, " +
            "conformément à la réglementation en vigueur, sans nouvel avertissement.",
          { size: 22 }
        ),
      ],
    })
  );

  // Corps — arabe (RTL)
  children.push(
    new Paragraph({
      bidirectional: true,
      alignment: AlignmentType.JUSTIFIED,
      spacing: { after: 200 },
      children: [
        ar(
          `نعلمكم أن حسابكم يسجل مبلغاً غير مسدد قدره ${montant} دج. ` +
            'وفي حالة عدم تسوية هذا الدين خلال أجل ثمانية (08) أيام ابتداءً من تاريخ استلام هذا الإعذار، ' +
            'سنضطر إلى قطع التزويد بالماء الشروب طبقاً للتنظيم المعمول به دون إشعار آخر.',
          { size: 22 }
        ),
      ],
    })
  );

  // Formule de politesse
  children.push(
    new Paragraph({
      spacing: { after: 240 },
      alignment: AlignmentType.JUSTIFIED,
      children: [
        fr(
          "Pour éviter cette mesure, nous vous invitons à vous rapprocher de notre agence muni du présent avis. " +
            "Veuillez agréer nos salutations distinguées.",
          { size: 22 }
        ),
      ],
    })
  );

  // Signature
  children.push(
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { before: 240 },
      children: [fr("Le Chef d'Agence", { bold: true, size: 22 })],
    })
  );

  return children;
}

function todayStr() {
  return new Date().toLocaleDateString('fr-FR', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
  });
}

function baseDocOptions() {
  return {
    styles: {
      default: {
        document: { run: { font: FONT } },
      },
    },
  };
}

// Génère un document unique contenant tous les avis (saut de page entre chaque).
export async function buildSingleDoc(records) {
  const logoData = await loadLogo();
  const dateStr = todayStr();

  const children = [];
  records.forEach((rec, idx) => {
    if (idx > 0) {
      children.push(new Paragraph({ children: [new PageBreak()] }));
    }
    children.push(...buildAvis(rec, dateStr));
  });

  const doc = new Document({
    ...baseDocOptions(),
    sections: [
      {
        properties: { page: { margin: { top: 1440, bottom: 1000, left: 1000, right: 1000 } } },
        headers: { default: buildHeader(logoData) },
        children,
      },
    ],
  });

  return Packer.toBlob(doc);
}

// Génère un document pour un seul abonné.
export async function buildSingleAvisDoc(record) {
  const logoData = await loadLogo();
  const doc = new Document({
    ...baseDocOptions(),
    sections: [
      {
        properties: { page: { margin: { top: 1440, bottom: 1000, left: 1000, right: 1000 } } },
        headers: { default: buildHeader(logoData) },
        children: buildAvis(record, todayStr()),
      },
    ],
  });
  return Packer.toBlob(doc);
}
