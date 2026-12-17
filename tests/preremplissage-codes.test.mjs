import test from 'node:test';
import assert from 'node:assert/strict';
import {proposeUniqueFicheCodes,analyzeSheets} from '../preremplissage/import-core.js';
const ctx={identifierColumn:'IDENTIFIANT',questions:[],ficheTypes:[{id:10,TypeFiche_Code:'B'},{id:20,TypeFiche_Code:'C'}],expectedIdentifiers:['DGRH','A2']};
const example=()=>[{name:'FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE'],['DGRH','B','F001'],['DGRH','B','F002'],['DGRH','B','F003'],['DGRH','C','F001'],['DGRH','C','F002'],['DGRH','C','F003']]}];
test('doublons sur deux types corrigés sans toucher aux premiers codes',()=>{
 const source=example(),r=proposeUniqueFicheCodes(source,'IDENTIFIANT');
 assert.deepEqual(r.blocked,[]); assert.deepEqual(r.changes.map(x=>x.newCode),['F004','F005','F006']);
 assert.deepEqual(r.sheets[0].rows.slice(4).map(x=>x[2]),['F004','F005','F006']);
 assert.equal(source[0].rows[4][2],'F001');
 assert.deepEqual(analyzeSheets(r.sheets,ctx).errors,[]);
});
test('codes différents identiques pour deux répondants acceptés',()=>{
 const x=[{name:'FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE'],['DGRH','B','F001'],['A2','B','F001']]}];
 const r=proposeUniqueFicheCodes(x);assert.equal(r.changes.length,0);
});
test('sous-fiches : codes de parents conservés et références inchangées',()=>{
 const x=[{name:'FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE'],['DGRH','B','F001']]},{name:'SOUS_FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE','CODE_PARENT'],['DGRH','C','SF001','F001'],['DGRH','C','SF001','F001']]}];
 const r=proposeUniqueFicheCodes(x);assert.equal(r.changes.length,1);assert.equal(r.changes[0].newCode,'SF002');
 assert.deepEqual(r.sheets[1].rows.slice(1).map(x=>x[3]),['F001','F001']);
});
test('doublon utilisé comme CODE_PARENT : refuse toute correction ambiguë',()=>{
 const x=[{name:'FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE'],['DGRH','B','F001'],['DGRH','C','F001']]},{name:'SOUS_FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE','CODE_PARENT'],['DGRH','C','SF001','F001']]}];
 const r=proposeUniqueFicheCodes(x);assert.equal(r.changes.length,0);assert.equal(r.blocked.length,1);
});
test('code vide : génère un code jamais utilisé',()=>{
 const x=[{name:'FICHES',rows:[['IDENTIFIANT','TYPE_FICHE','CODE_FICHE'],['DGRH','B',''],['DGRH','C','F001']]}];
 const r=proposeUniqueFicheCodes(x);assert.equal(r.changes[0].newCode,'F002');
});
test('codes déjà valides : aucun changement',()=>{const x=example();x[0].rows[4][2]='F004';x[0].rows[5][2]='F005';x[0].rows[6][2]='F006';const r=proposeUniqueFicheCodes(x);assert.deepEqual(r.changes,[])});
test('autres feuilles et cellules intactes',()=>{
 const x=[{name:'REPONSES',rows:[['IDENTIFIANT','REMARQUE'],['DGRH','Ne pas toucher']]},...example()];
 const r=proposeUniqueFicheCodes(x);assert.deepEqual(r.sheets[0],x[0]);
});
