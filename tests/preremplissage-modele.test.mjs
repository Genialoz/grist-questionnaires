import test from 'node:test';
import assert from 'node:assert/strict';
import {buildPrefillTemplateSheets,orderQuestionsForPrefill} from '../preremplissage/model-core.mjs';
import {analyzeSheets} from '../preremplissage/import-core.js';

const pages=[{id:1,Page_Code:'P1',Ordre:1},{id:2,Page_Code:'P2',Ordre:2}];
const sections=[{id:10,Section_Code:'S1',Page_Code:1,Ordre:1},{id:20,Section_Code:'S2',Page_Code:2,Ordre:1}];
const ficheTypes=[{id:100,TypeFiche_Code:'MESURE',Ordre:1,Parent_Code:0},{id:200,TypeFiche_Code:'DETAIL',Parent_Code:100,Ordre:2}];
const question=(id,code,page,section,type,order)=>({id,Question_Code:code,Page_Code:page,Section_Code:section,TypeFiche_Code:type,Ordre:order});
const questions=[
  question(3,'Q_AJOUTEE',1,10,0,2),
  question(7,'Q_PAGE_2',2,20,0,1),
  question(1,'Q_PREMIERE',1,10,0,1),
  question(4,'Q_FICHE_FIN',2,20,100,10),
  question(5,'Q_FICHE_DEBUT',2,20,100,2),
  question(6,'Q_SOUS_FICHE',2,20,200,1)
];

test('la maquette respecte les pages, sections et Ordre des questions, et non leur date de création',()=>{
  const result=buildPrefillTemplateSheets({questions,pages,sections,ficheTypes,identifierColumn:'IDENTIFIANT'});
  assert.deepEqual(result[0].rows[0].filter(x=>!String(x).endsWith('__LECTURE_SEULE')),['IDENTIFIANT','Q_PREMIERE','Q_AJOUTEE','Q_PAGE_2']);
  assert.deepEqual(result[1].rows[0].filter(x=>!String(x).endsWith('__LECTURE_SEULE')),['IDENTIFIANT','TYPE_FICHE','CODE_FICHE','LECTURE_SEULE_FICHE','Q_FICHE_DEBUT','Q_FICHE_FIN']);
  assert.deepEqual(result[2].rows[0].filter(x=>!String(x).endsWith('__LECTURE_SEULE')),['IDENTIFIANT','TYPE_FICHE','CODE_FICHE','CODE_PARENT','LECTURE_SEULE_FICHE','Q_SOUS_FICHE']);
  for(const sheet of result)assert.equal(sheet.rows[0].length,sheet.rows[1].length);
});
test('les questions de sections sur une même page sont dans le bon ordre',()=>{
  const p=[{id:1,Page_Code:'P',Ordre:1}],s=[{id:4,Section_Code:'A',Page_Code:1,Ordre:2},{id:5,Section_Code:'B',Page_Code:1,Ordre:1}];
  const qs=[question(1,'DERNIERE',1,4,0,1),question(2,'PREMIERE',1,5,0,2)];
  assert.deepEqual(orderQuestionsForPrefill(qs,{pages:p,sections:s}).map(x=>x.Question_Code),['PREMIERE','DERNIERE']);
});
test('le modèle accepte les références Grist par identifiant ou code métier',()=>{
  const qs=[question(1,'B',1,10,100,2),question(2,'A','P1','S1','MESURE',1)];
  const columns=buildPrefillTemplateSheets({questions:qs,pages,sections,ficheTypes})[1].rows[0];
  assert.deepEqual(columns.slice(4),['A','A__LECTURE_SEULE','B','B__LECTURE_SEULE']);
});
test('l’import allégé REPONSES ne nécessite pas les autres questions ni les autres feuilles',()=>{
  const sheets=[{name:'REPONSES',rows:[['IDENTIFIANT','Q_AJOUTEE'],['DGRH','Oui']]}];
  const result=analyzeSheets(sheets,{questions,ficheTypes,identifierColumn:'IDENTIFIANT',expectedIdentifiers:['DGRH']});
  assert.deepEqual(result.errors,[]);
  assert.equal(result.parsed[0].values.length,1);
  assert.equal(result.parsed[0].values[0].question.Question_Code,'Q_AJOUTEE');
});
test('l’import allégé FICHES accepte seulement une variable de la fiche sans __LECTURE_SEULE',()=>{
  const sheets=[{name:'FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE','Q_FICHE_DEBUT'],['DGRH','MESURE','F1','Texte']]}];
  const result=analyzeSheets(sheets,{questions,ficheTypes,identifierColumn:'IDENTIFIANT',expectedIdentifiers:['DGRH']});
  assert.deepEqual(result.errors,[]);assert.deepEqual(result.warnings,[]);
  assert.equal(result.parsed[0].values[0].raw,'Texte');
});
test('l’import allégé SOUS_FICHES garde le contrôle du parent',()=>{
  const sheets=[{name:'FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE'],['DGRH','MESURE','F1']]},
    {name:'SOUS_FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE','CODE_PARENT','Q_SOUS_FICHE'],['DGRH','DETAIL','S1','F1','Detail']]}];
  const result=analyzeSheets(sheets,{questions,ficheTypes,identifierColumn:'IDENTIFIANT',expectedIdentifiers:['DGRH']});
  assert.deepEqual(result.errors,[]);assert.equal(result.parsed[1].values.length,1);
});
test('la maquette conserve les colonnes de lecture seule facultatives du modèle complet',()=>{
 const result=buildPrefillTemplateSheets({questions,pages,sections,ficheTypes});
 assert.ok(result[0].rows[0].includes('Q_PREMIERE__LECTURE_SEULE'));
 assert.ok(result[1].rows[0].includes('Q_FICHE_DEBUT__LECTURE_SEULE'));
});
