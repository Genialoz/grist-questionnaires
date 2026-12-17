/** Tri de PRESENTATION des fiches. Ne modifie jamais les fiches originales ni leurs indices. */
const MODES=new Set(["recent","oldest","title_asc","title_desc"]);
const NATURAL_FR=new Intl.Collator("fr",{numeric:true,sensitivity:"base"});
export function normalizeDisplaySort(value){
  const mode=String(value??"").trim();
  return MODES.has(mode)?mode:"recent";
}
export function sortFicheRows(rows=[],mode="recent",titleForFiche){
  const selected=normalizeDisplaySort(mode);
  const copy=[...rows];
  if(selected==="oldest")return copy.sort((a,b)=>a.index-b.index);
  if(selected==="recent")return copy.sort((a,b)=>b.index-a.index);
  const direction=selected==="title_desc"?-1:1;
  return copy.sort((a,b)=>{
    const aTitle=String(titleForFiche?.(a.fiche,a.index)??"");
    const bTitle=String(titleForFiche?.(b.fiche,b.index)??"");
    return direction*NATURAL_FR.compare(aTitle,bTitle) || a.index-b.index;
  });
}
