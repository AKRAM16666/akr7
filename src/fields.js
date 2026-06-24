// Champs de l'avis de coupure (إعذار) à associer aux colonnes du fichier Excel.
// `key`      : identifiant interne
// `label`    : libellé affiché (FR)
// `labelAr`  : libellé arabe (utilisé dans le document Word)
// `required` : champ obligatoire pour générer un avis
// `type`     : 'text' | 'amount' | 'date'  (sert au filtrage / formatage)
export const FIELDS = [
  { key: 'nom', label: "Nom et prénom de l'abonné", labelAr: 'الاسم واللقب', required: true, type: 'text' },
  { key: 'numAbonne', label: "N° d'abonné (police)", labelAr: 'رقم الاشتراك', required: false, type: 'text' },
  { key: 'adresse', label: 'Adresse', labelAr: 'العنوان', required: false, type: 'text' },
  { key: 'numFacture', label: 'N° de facture', labelAr: 'رقم الفاتورة', required: false, type: 'text' },
  { key: 'periode', label: 'Période / trimestre', labelAr: 'الفترة', required: false, type: 'text' },
  { key: 'montant', label: 'Montant dû (DA)', labelAr: 'المبلغ المستحق', required: true, type: 'amount' },
  { key: 'echeance', label: "Date d'échéance", labelAr: 'تاريخ الاستحقاق', required: false, type: 'date' },
];

export const REQUIRED_KEYS = FIELDS.filter((f) => f.required).map((f) => f.key);

// Tentative d'association automatique entre les en-têtes Excel et les champs,
// par mots-clés (insensible à la casse / aux accents).
const HINTS = {
  nom: ['nom', 'prenom', 'prénom', 'abonne', 'abonné', 'client', 'الاسم', 'اللقب'],
  numAbonne: ['police', 'abonne', 'abonné', 'contrat', 'reference', 'référence', 'compteur', 'الاشتراك'],
  adresse: ['adresse', 'address', 'rue', 'cite', 'cité', 'العنوان'],
  numFacture: ['facture', 'invoice', 'numfact', 'n_fact', 'الفاتورة'],
  periode: ['periode', 'période', 'trimestre', 'mois', 'الفترة'],
  montant: ['montant', 'somme', 'total', 'dette', 'creance', 'créance', 'da', 'المبلغ', 'دين'],
  echeance: ['echeance', 'échéance', 'date', 'limite', 'الاستحقاق'],
};

function normalize(s) {
  return String(s)
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim();
}

export function autoMap(headers) {
  const mapping = {};
  const used = new Set();
  for (const field of FIELDS) {
    const hints = HINTS[field.key] || [];
    let best = null;
    for (const h of headers) {
      if (used.has(h)) continue;
      const nh = normalize(h);
      if (hints.some((hint) => nh.includes(normalize(hint)))) {
        best = h;
        break;
      }
    }
    if (best) {
      mapping[field.key] = best;
      used.add(best);
    }
  }
  return mapping;
}
