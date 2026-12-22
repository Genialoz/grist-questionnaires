// Affichage facultatif des sous-fiches de type « indicateur ».
// Aucune modification du stockage des réponses : elles restent dans ELEMENTS_REPONSE / VALEURS_REPONSE.
const code = v => String(v ?? "").trim();
const refCode = (reference, questions=[]) => {
  const key=code(reference);
  if(!key)return "";
  const row=questions.find(q=>code(q.Question_Code)===key || code(q.id)===key);
  return row ? code(row.Question_Code) : "";
};
export function indicatorSubficheConfig(type, questions=type?.questions??[]) {
  if (!type?.parentCode || ![true,1,"true","1"].includes(type.indicatorCompact)) return null;
  const title=refCode(type.titleQuestionCode,questions);
  const value=refCode(type.indicatorValueQuestion,questions);
  const unit=refCode(type.indicatorUnitQuestion,questions);
  // En cas de configuration incomplète, ne pas masquer les sous-fiches : présentation classique.
  if(!title||!value||title===value||(unit&&(unit===title||unit===value)))return null;
  return {titleCode:title,valueCode:value,unitCode:unit};
}
export function indicatorDraftKey(typeCode,parentElementId,elementId){
  return `${code(typeCode)}:${code(parentElementId)}:${code(elementId)}`;
}
export function indicatorAnswersForSave(fiche,valueCode,value){
  return {...(fiche?.answers??{}),[valueCode]:value};
}
