/**
 * Badges du sommaire. Les anciennes valeurs « automatique » et « question »
 * gardent leurs règles ; « question_prioritaire » est un choix explicite.
 * Ce module est indépendant du DOM et des accès Grist pour être testable.
 */
const codeOf=value=>Array.isArray(value)&&value[0]==="Ref"?String(value[1]??""):String(value??"");
const enabled=value=>value===true||value===1||String(value??"").toLowerCase()==="true";
export const completionMode=holder=>String(holder?.Mode_badge_completion||"automatique").trim().toLowerCase();

export function completionFromConfirmation(holder,base,questions=[],answers={}){
  if(!base)return null;
  const mode=completionMode(holder);
  if(mode!=="question"&&mode!=="question_prioritaire")return base;
  // Compatibilité : dans le mode historique les champs obligatoires priment.
  if(mode==="question"&&base.hasRequired&&base.state==="pending")return base;
  const qCode=String(holder?.Question_badge_completion_Code||"").trim();
  const cCode=String(holder?.Choix_badge_completion_Code||"").trim();
  const q=questions.find(x=>codeOf(x?.Question_Code)===qCode);
  if(!qCode||!cCode||!q)return {state:"pending",label:"En attente",hasRequired:base.hasRequired};
  const value=answers[qCode];
  const selected=Array.isArray(value)?value.some(x=>codeOf(x)===cCode):codeOf(value)===cCode;
  return {state:selected?"complete":"pending",label:selected?"Complété":"En attente",hasRequired:base.hasRequired};
}

/** Déclencher le rendu du sommaire sur « change », sans sur-rendu à la frappe. */
export function hasCompletionBadges(definition={}){
  return [...(definition.pages??[]),...(definition.sections??[])].some(holder=>enabled(holder?.Afficher_badge_completion));
}
