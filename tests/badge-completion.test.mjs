import test from "node:test";
import assert from "node:assert/strict";
import {completionFromConfirmation,hasCompletionBadges} from "../questionnaire/badge-completion.mjs";

const questions=[{Question_Code:"Q_VALIDATION"}];
const mandatoryPending={state:"pending",label:"En attente",hasRequired:true};
const mandatoryComplete={state:"complete",label:"Complété",hasRequired:true};
const config=mode=>({Mode_badge_completion:mode,Question_badge_completion_Code:"Q_VALIDATION",Choix_badge_completion_Code:"OUI"});

test("question prioritaire : choix radio validé malgré des champs obligatoires manquants",()=>{
  assert.deepEqual(completionFromConfirmation(config("question_prioritaire"),mandatoryPending,questions,{Q_VALIDATION:"OUI"}),{state:"complete",label:"Complété",hasRequired:true});
});
test("question prioritaire : réponse négative conserve En attente",()=>{
  assert.equal(completionFromConfirmation(config("question_prioritaire"),mandatoryComplete,questions,{Q_VALIDATION:"NON"}).state,"pending");
});
test("question prioritaire : case à cocher sélectionnée",()=>{
  assert.equal(completionFromConfirmation(config("question_prioritaire"),mandatoryPending,questions,{Q_VALIDATION:["NON","OUI"]}).state,"complete");
});
test("question historique : champs obligatoires toujours prioritaires",()=>{
  assert.strictEqual(completionFromConfirmation(config("question"),mandatoryPending,questions,{Q_VALIDATION:"OUI"}),mandatoryPending);
  assert.equal(completionFromConfirmation(config("question"),mandatoryComplete,questions,{Q_VALIDATION:"OUI"}).state,"complete");
});
test("automatique : statut inchangé",()=>{
  assert.strictEqual(completionFromConfirmation(config("automatique"),mandatoryPending,questions,{Q_VALIDATION:"OUI"}),mandatoryPending);
});
test("sélection manquante ou question absente : pas de faux Complété",()=>{
  assert.equal(completionFromConfirmation({...config("question_prioritaire"),Choix_badge_completion_Code:""},mandatoryComplete,questions,{Q_VALIDATION:"OUI"}).state,"pending");
  assert.equal(completionFromConfirmation(config("question_prioritaire"),mandatoryComplete,[],{Q_VALIDATION:"OUI"}).state,"pending");
});
test("aucune question disponible : badge de section non affiché",()=>{
  assert.equal(completionFromConfirmation(config("question_prioritaire"),null,questions,{Q_VALIDATION:"OUI"}),null);
});
test("détection des badges configurés",()=>{
  assert.equal(hasCompletionBadges({pages:[{Afficher_badge_completion:true}]}),true);
  assert.equal(hasCompletionBadges({sections:[{Afficher_badge_completion:1}]}),true);
  assert.equal(hasCompletionBadges({pages:[{Afficher_badge_completion:false}]}),false);
});

test("raccordement du Concepteur et actualisation sur change",async()=>{
  const fs=await import('node:fs');
  const a=fs.readFileSync(new URL('../questionnaire/app.js',import.meta.url),'utf8');
  const c=fs.readFileSync(new URL('../concepteur/app.js',import.meta.url),'utf8');
  assert.match(a,/e\.type==="change"&&hasCompletionBadges\(state\.definition\)/);
  assert.match(a,/completionFromConfirmation\(holder,base,questions,state\.answers\)/);
  assert.match(c,/\["question","question_prioritaire"\]\.includes\(ch\.Mode_badge_completion\)/);
  assert.match(c,/Question de confirmation prioritaire/);
});
