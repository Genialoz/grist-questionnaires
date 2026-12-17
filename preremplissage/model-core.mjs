/**
 * Génération du modèle de préremplissage en suivant l'ordre métier
 * des pages, sections, types de fiches et questions du Concepteur.
 * Aucun accès à Grist, aucune mutation des données.
 */
import {codeOf} from "../shared/grist-common.js";

const str = value => String(value ?? "").trim();
const rank = row => {
  const raw = row?.Ordre;
  if(raw === undefined || raw === null || str(raw) === "") return Number.MAX_SAFE_INTEGER;
  const result = Number(raw);
  return Number.isFinite(result) ? result : Number.MAX_SAFE_INTEGER;
};
const ordered = rows => (rows||[]).map((row,idx)=>({row,idx}))
  .sort((a,b)=>rank(a.row)-rank(b.row)||a.idx-b.idx).map(entry=>entry.row);
const identity = (row,column) => [str(row?.id), codeOf(row?.[column])].filter(Boolean);
const matchesRef = (reference,row,column) => {
  const wanted=codeOf(reference);
  return !!wanted && identity(row,column).includes(wanted);
};

/** Conserve un ordre stable si certains rangs ou rattachements sont manquants. */
export function orderQuestionsForPrefill(questions=[],{pages=[],sections=[],ficheTypes=[]}={}){
  const sortedPages=ordered(pages),sortedSections=ordered(sections),sortedTypes=ordered(ficheTypes);
  const locate=(ref,items,column)=>items.find(row=>matchesRef(ref,row,column));
  const entries=(questions||[]).map((question,index)=>{
    const section=locate(question.Section_Code,sortedSections,"Section_Code");
    const page=locate(question.Page_Code,sortedPages,"Page_Code")||locate(section?.Page_Code,sortedPages,"Page_Code");
    const type=locate(question.TypeFiche_Code,sortedTypes,"TypeFiche_Code");
    return {question,index,
      page:page?sortedPages.indexOf(page):Number.MAX_SAFE_INTEGER,
      section:section?sortedSections.indexOf(section):Number.MAX_SAFE_INTEGER,
      type:type?sortedTypes.indexOf(type):Number.MAX_SAFE_INTEGER,
      rank:rank(question)};
  });
  entries.sort((a,b)=>a.page-b.page||a.section-b.section||a.type-b.type||a.rank-b.rank||a.index-b.index);
  return entries.map(item=>item.question);
}

/**
 * Le modèle complet est une aide à la saisie : l'import accepte déjà
 * un sous-ensemble des colonnes et des feuilles proposées.
 */
export function buildPrefillTemplateSheets({identifierColumn="IDENTIFIANT",questions=[],ficheTypes=[],pages=[],sections=[]}={}){
  const id=str(identifierColumn)||"IDENTIFIANT";
  const allQuestions=orderQuestionsForPrefill(questions,{pages,sections,ficheTypes});
  const typeById=new Map(ficheTypes.map(t=>[str(t.id),t]));
  const hasParent=type=>{
    const parent=codeOf(type.Parent_Code);
    return !!parent && (typeById.has(parent)||ficheTypes.some(t=>codeOf(t.TypeFiche_Code)===parent));
  };
  const roots=ficheTypes.filter(t=>!hasParent(t)),children=ficheTypes.filter(hasParent);
  const firstRoot=ordered(roots)[0]||ordered(ficheTypes)[0];
  const firstChild=ordered(children)[0];
  const questionCodesFor=types=>{
    const refs=new Set(types.flatMap(t=>identity(t,"TypeFiche_Code")));
    return [...new Set(allQuestions.filter(q=>!q.Est_ligne_matrice&&refs.has(codeOf(q.TypeFiche_Code)))
      .map(q=>str(q.Question_Code)).filter(Boolean))];
  };
  const principal=[...new Set(allQuestions.filter(q=>!codeOf(q.TypeFiche_Code)&&!q.Est_ligne_matrice)
    .map(q=>str(q.Question_Code)).filter(Boolean))];
  const fiche=questionCodesFor(roots.length?roots:ficheTypes),subfiche=questionCodesFor(children);
  return [
    {name:"REPONSES",rows:[[id,...principal.flatMap(q=>[q,`${q}__LECTURE_SEULE`])],
      ["EXEMPLE_001",...principal.flatMap(()=>["","Non"])]]},
    {name:"FICHES",rows:[[id,"TYPE_FICHE","CODE_FICHE","LECTURE_SEULE_FICHE",...fiche.flatMap(q=>[q,`${q}__LECTURE_SEULE`])],
      ["EXEMPLE_001",firstRoot?.TypeFiche_Code||"TYPE_FICHE","F001","Non",...fiche.flatMap(()=>["","Non"])]]},
    {name:"SOUS_FICHES",rows:[[id,"TYPE_FICHE","CODE_FICHE","CODE_PARENT","LECTURE_SEULE_FICHE",...subfiche.flatMap(q=>[q,`${q}__LECTURE_SEULE`])],
      ["EXEMPLE_001",firstChild?.TypeFiche_Code||"TYPE_SOUS_FICHE","SF001","F001","Non",...subfiche.flatMap(()=>["","Non"])]]}
  ];
}
