// Décodage ciblé des apostrophes issues d'anciens libellés HTML-encodés.
// Ne pas décoder les autres entités ni interpréter de HTML libre.
export function decodeLegacyApostrophes(value) {
  return String(value ?? "").replace(/&(?:amp;)*(?:#0*39|#x0*27|apos);/gi, "'");
}

// À utiliser uniquement lors de l'insertion de libellés dans du HTML affiché.
// On décode d'abord l'apostrophe héritée, puis on protège tous les caractères HTML.
export function escapeDisplayText(value) {
  return decodeLegacyApostrophes(value).replace(/[&<>"']/g, char => ({
    '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;'
  }[char]));
}
