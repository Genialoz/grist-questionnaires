// Filtrage explicite des déclarations négatives. Ne jamais déduire une réponse de l'absence de fiches.
// Aucun accès Grist : fonctions pures testables en isolation.
export function matchesNoDeclaration(answers={},rules=[],choiceLabelsForQuestion=()=>new Map()) {
  return (Array.isArray(rules)?rules:[]).some(rule=>{
    const qc=String(rule?.question||''),choice=String(rule?.choice||'');
    if(!qc||!choice)return false;
    const answer=answers?.[qc];
    if(answer==null||answer===''||(Array.isArray(answer)&&answer.length===0))return false;
    const labels=choiceLabelsForQuestion(qc);
    const expected=labels instanceof Map?(labels.get(choice)||choice):choice;
    return (Array.isArray(answer)?answer:[answer]).some(value=>{
      const raw=String(value??'');
      return raw===choice||raw===expected||((labels instanceof Map)&&labels.get(raw)===expected);
    });
  });
}
export function selectedNoDeclarationHydrated(hydrated=[],rules=[],choiceLabelsForQuestion=()=>new Map()) {
  // Fail closed: sans règle, ne pas afficher toutes les réponses par inadvertance.
  if(!Array.isArray(rules)||!rules.some(rule=>rule?.question&&rule?.choice))return [];
  return hydrated.filter(h=>matchesNoDeclaration(h?.principalAnswers,rules,choiceLabelsForQuestion));
}
