/* Gristionnaire - suivi des résultats : indexation en mémoire, filtres et pagination.
 * Ce module est sans accès Grist et sans écriture ; toutes les valeurs restent dans le navigateur.
 */
export const SUIVI_PAGE_SIZE = 50;

export function creerIndexIdentites({responses=[], elements=[], values=[], selections=[], questions=[], codeOf, isDeleted=Boolean}) {
  const byAlias = (rows, codeField) => {
    const index = new Map();
    for (const row of rows) {
      for (const key of [row.id, codeOf(row[codeField])]) {
        const k = String(key ?? '');
        if (k && k !== '0' && !index.has(k)) index.set(k, row);
      }
    }
    return index;
  };
  const responseRefs = byAlias(responses, 'Reponse_Code');
  const questionRefs = byAlias(questions, 'Question_Code');
  const elementRefs = byAlias(elements, 'Element_Code');
  const valueRefs = byAlias(values, 'Valeur_Code');
  const selectionsByValue = new Map();
  for (const selection of selections) {
    const value = valueRefs.get(String(codeOf(selection.Valeur_Code)));
    if (!value) continue;
    const key = String(value.id);
    if (!selectionsByValue.has(key)) selectionsByValue.set(key, []);
    selectionsByValue.get(key).push(selection);
  }
  const byResponseQuestion = new Map();
  for (const value of values) {
    const element = elementRefs.get(String(codeOf(value.Element_Code)));
    if (!element || String(element.Type_element || '').toLowerCase() !== 'principal' || isDeleted(element.Supprime_logiquement)) continue;
    const response = responseRefs.get(String(codeOf(element.Reponse_Code)));
    const question = questionRefs.get(String(codeOf(value.Question_Code)));
    if (!response || !question) continue;
    const key = `${response.id}\u001f${question.id}`;
    if (!byResponseQuestion.has(key)) byResponseQuestion.set(key, []);
    byResponseQuestion.get(key).push({value, selections: selectionsByValue.get(String(value.id)) || []});
  }
  return {
    get(response, question) {
      if (!response || !question) return [];
      return byResponseQuestion.get(`${response.id}\u001f${question.id}`) || [];
    },
    indexedValues: byResponseQuestion.size,
  };
}

export function creerIndexPeriodes({elements=[],codeOf,isDeleted=Boolean}) {
  const present = new Set();
  for (const element of elements) {
    if (isDeleted(element.Supprime_logiquement)) continue;
    const period = String(codeOf(element.Periode_Code) || '');
    const response = String(codeOf(element.Reponse_Code) || '');
    if (period && response) present.add(`${response}\u001f${period}`);
  }
  return {
    has(response, periodCode) {
      if (!response || !periodCode) return false;
      const period = String(periodCode);
      return present.has(`${response.id}\u001f${period}`) ||
             present.has(`${codeOf(response.Reponse_Code)}\u001f${period}`);
    },
  };
}

export function filtrerSuivi(items, {status='all', search=''}={}) {
  const needle = String(search ?? '').trim().toLocaleLowerCase('fr');
  return items.filter(item => {
    if (status !== 'all' && item.st !== status && !(status === 'in-progress' && item.st === 'review')) return false;
    if (!needle) return true;
    const haystack = item.searchText ?? [item.label, item.value, item.detail].map(x => String(x ?? '')).join(' ').toLocaleLowerCase('fr');
    return haystack.includes(needle);
  });
}

export function pageSuivi(items, page=1, size=SUIVI_PAGE_SIZE) {
  const pageSize = [25,50,100].includes(Number(size)) ? Number(size) : SUIVI_PAGE_SIZE;
  const pages = Math.max(1, Math.ceil(items.length/pageSize));
  const current = Math.min(Math.max(1,Math.trunc(Number(page)||1)),pages);
  return {items: items.slice((current-1)*pageSize, current*pageSize), page:current, pages, total:items.length, pageSize};
}

export function debounceSuivi(callback, delay=180) {
  let handle;
  const run = (...args) => {clearTimeout(handle);handle=setTimeout(()=>callback(...args),delay);};
  run.cancel = () => clearTimeout(handle);
  return run;
}
