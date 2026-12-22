import test from 'node:test';
import assert from 'node:assert/strict';
import {subfichePlacement} from '../questionnaire/position-sous-fiches.mjs';

const questions=[{Question_Code:'Q1'},{Question_Code:'Q2'},{Question_Code:'Q3'}];
test('ancien questionnaire : sous-fiches à la fin',()=>{
 const types=[{code:'S1'},{code:'S2',positionAfterQuestion:''}];
 const result=subfichePlacement(types,questions);
 assert.deepEqual(result.end,types);
 assert.deepEqual(result.start,[]);
 assert.equal(result.after.size,0);
});
test('insérer les indicateurs après une question précise',()=>{
 const child={code:'IND',positionAfterQuestion:'Q2'};
 const result=subfichePlacement([child],questions);
 assert.deepEqual(result.after.get('Q2'),[child]);
 assert.deepEqual(result.end,[]);
});
test('au début, après question, à la fin, sans déplacement de données',()=>{
 const children=[{code:'S1',positionAfterQuestion:'__debut__'},
 {code:'S2',positionAfterQuestion:'Q1'},
 {code:'S3',positionAfterQuestion:'Q1'},
 {code:'S4'}];
 const result=subfichePlacement(children,questions);
 assert.equal(result.start[0],children[0]);
 assert.deepEqual(result.after.get('Q1'),children.slice(1,3));
 assert.deepEqual(result.end,[children[3]]);
 assert.deepEqual(children.map(c=>c.code),['S1','S2','S3','S4']);
});
test('question masquée ou supprimée : repli à la fin',()=>{
 const child={code:'S',positionAfterQuestion:'Q2'};
 const result=subfichePlacement([child],[{Question_Code:'Q1'}]);
 assert.deepEqual(result.end,[child]);
});
test('ancre appartenant à une autre fiche : ne pas exposer ses questions',()=>{
 const child={code:'S',positionAfterQuestion:'Q_AUTRE'};
 const result=subfichePlacement([child],questions);
 assert.deepEqual(result.end,[child]);
});

import {renderRepeatableType} from '../questionnaire/app.js';
function renderNewMeasure(anchor,hideSecond=false){
 const questions=[
  {Question_Code:'Q1',Type_question:'Description',Libelle:'Texte de la première question',Ordre:1},
  {Question_Code:'Q2',Type_question:'Description',Libelle:'Texte de la dernière question',Ordre:2,...(hideSecond?{Masquee:true}:{})}
 ];
 const type={code:'MESURE',labelSingular:'Mesure',labelPlural:'Mesures',questions,
  children:[{code:'INDICATEUR',positionAfterQuestion:anchor,labelSingular:'Indicateur',labelPlural:'Liste des indicateurs',minimum:0}],
  filterThreshold:5,defaultSort:'recent',minimum:0,maximum:null,allowAdd:true};
 const def={questions,ficheTypes:[],choices:[],conditions:[],rules:[],referentialValues:[],referentials:[],matrixColumns:[],pages:[],sections:[]};
 const state={fiches:{MESURE:[]},ficheEditor:{typeCode:'MESURE',index:null,answers:{}},answers:{},ficheListUi:{},periodConfig:null,selectedPeriod:''};
 return renderRepeatableType(type,state,def);
}
test('rendu réel : groupe au milieu des questions de la fiche',()=>{
 const html=renderNewMeasure('Q1');
 const first=html.indexOf('Texte de la première question');
 const middle=html.indexOf('Liste des indicateurs');
 const last=html.indexOf('Texte de la dernière question');
 assert.ok(first>=0 && first<middle && middle<last);
});
test('rendu réel : ancienne fiche conserve les sous-fiches à la fin',()=>{
 const html=renderNewMeasure('');
 assert.ok(html.indexOf('Texte de la dernière question')<html.indexOf('Liste des indicateurs'));
});
test('rendu réel : question d’ancrage masquée provoque le repli en fin de fiche',()=>{
 const html=renderNewMeasure('Q2',true);
 assert.ok(html.indexOf('Texte de la première question')<html.indexOf('Liste des indicateurs'));
 assert.equal(html.includes('Texte de la dernière question'),false);
});
