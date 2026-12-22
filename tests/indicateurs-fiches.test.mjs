import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {indicatorSubficheConfig,indicatorDraftKey,indicatorAnswersForSave} from '../questionnaire/indicateurs-fiches.mjs';
import {analyzeSheets} from '../preremplissage/import-core.js';

const questions=[
 {id:101,Question_Code:'LIB_INDICATEUR',TypeFiche_Code:20,Type_question:'Texte'},
 {id:102,Question_Code:'VALEUR_INDICATEUR',TypeFiche_Code:20,Type_question:'Texte'},
 {id:103,Question_Code:'UNITE_INDICATEUR',TypeFiche_Code:20,Type_question:'Texte'}
];
const type={code:'INDICATEUR',parentCode:'MESURE',indicatorCompact:true,titleQuestionCode:'LIB_INDICATEUR',indicatorValueQuestion:'VALEUR_INDICATEUR',indicatorUnitQuestion:'UNITE_INDICATEUR',questions};

test('mode indicateurs désactivé pour les sous-fiches historiques',()=>{
 assert.equal(indicatorSubficheConfig({...type,indicatorCompact:false}),null);
 assert.equal(indicatorSubficheConfig({...type,parentCode:''}),null);
 assert.equal(indicatorSubficheConfig({...type,indicatorCompact:undefined}),null);
});
test('configuration complète explicite pour les trois champs distincts',()=>{
 assert.deepEqual(indicatorSubficheConfig(type),{titleCode:'LIB_INDICATEUR',valueCode:'VALEUR_INDICATEUR',unitCode:'UNITE_INDICATEUR'});
 assert.deepEqual(indicatorSubficheConfig({...type,indicatorUnitQuestion:''}),{titleCode:'LIB_INDICATEUR',valueCode:'VALEUR_INDICATEUR',unitCode:''});
});
test('référence manquante ou doublonnée ne masque jamais la présentation classique',()=>{
 assert.equal(indicatorSubficheConfig({...type,indicatorValueQuestion:'INCONNUE'}),null);
 assert.equal(indicatorSubficheConfig({...type,indicatorValueQuestion:'LIB_INDICATEUR'}),null);
 assert.equal(indicatorSubficheConfig({...type,indicatorUnitQuestion:'VALEUR_INDICATEUR'}),null);
});
test('clefs de saisie indépendantes par mesure et sous-fiche',()=>{
 assert.notEqual(indicatorDraftKey('IND','mesure1','elt1'),indicatorDraftKey('IND','mesure2','elt1'));
 assert.notEqual(indicatorDraftKey('IND','mesure1','elt1'),indicatorDraftKey('IND','mesure1','elt2'));
});
test('écriture limitée à la valeur avec conservation des libellés, unités et autres réponses',()=>{
 const old={answers:{LIB_INDICATEUR:'Agents formés',UNITE_INDICATEUR:'agents',VALEUR_INDICATEUR:'15',COMMENTAIRE:'Note'}};
 const newAnswers=indicatorAnswersForSave(old,'VALEUR_INDICATEUR','25');
 assert.deepEqual(newAnswers,{LIB_INDICATEUR:'Agents formés',UNITE_INDICATEUR:'agents',VALEUR_INDICATEUR:'25',COMMENTAIRE:'Note'});
 assert.equal(old.answers.VALEUR_INDICATEUR,'15');
});
test('fichier Excel allégé : une mesure avec 3 indicateurs, une autre avec 1',()=>{
 const sheets=[
  {name:'FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE'],['A','MESURE','M10'],['A','MESURE','M20']]},
  {name:'SOUS_FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE','CODE_PARENT','LIB_INDICATEUR','UNITE_INDICATEUR'],
   ['A','INDICATEUR','I1','M10','Agents formés','agents'],
   ['A','INDICATEUR','I2','M10','Taux de participation','%'],
   ['A','INDICATEUR','I3','M10','Sessions organisées','nombre'],
   ['A','INDICATEUR','I4','M20','Bilan qualitatif','']]}];
 const result=analyzeSheets(sheets,{questions,ficheTypes:[{id:10,TypeFiche_Code:'MESURE',Parent_Code:0},{id:20,TypeFiche_Code:'INDICATEUR',Parent_Code:10}],identifierColumn:'IDENTIFIANT',expectedIdentifiers:['A']});
 assert.deepEqual(result.errors,[]);
 assert.equal(result.stats.ficheCount,2);
 assert.equal(result.stats.subCount,4);
 assert.equal(result.parsed.filter(x=>x.kind==='SOUS_FICHES'&&x.parentCode==='M10').length,3);
 assert.equal(result.parsed.filter(x=>x.kind==='SOUS_FICHES'&&x.parentCode==='M20').length,1);
});
test('l’affichage compact conserve les protections, le stockage et le rendu historique',()=>{
 const src=readFileSync(new URL('../questionnaire/app.js',import.meta.url),'utf8');
 assert.match(src,/if\(compact!==null\)return compact/);
 assert.match(src,/parentFiche\.readOnlyImport\|\|fiche\.readOnlyImport/);
 assert.match(src,/assertRevision\(fiche\.revision,el\.Revision\)/);
 assert.match(src,/const answers=indicatorAnswersForSave/);
 assert.match(src,/questionCodes:\[cfg\.valueCode\]/);
 assert.match(src,/await writeAnswers\(el,writeQuestions,editor\.answers\)/);
});
