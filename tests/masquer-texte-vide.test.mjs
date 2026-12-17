import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import {isPlainTextQuestionType,hasTextValue,shouldHideEmptyReadOnlyText} from "../shared/masquer-texte-vide.mjs";
import {visibleFicheQuestions,buildViewModel,validateFiche} from "../questionnaire/app.js";

const base={Question_Code:"Q_MES_C",Type_question:"Texte long",Lecture_seule:true,Masquer_si_vide_lecture_seule:true};
const fiche={id:1,TypeFiche_Code:"F_C",questions:[base]};
const definition={questions:[{...base,TypeFiche_Code:1,Actif:true}],ficheTypes:[fiche],pages:[],sections:[],conditions:[],rules:[],choices:[],referentials:[],referentialValues:[]};

test("questions Texte / Texte long seulement",()=>{
 for(const t of ["Texte","Texte court","Texte long","text"])assert.equal(isPlainTextQuestionType(t),true);
 for(const t of ["Nombre","Montant","Radio","Liste déroulante","Description","Matrice_texte"])assert.equal(isPlainTextQuestionType(t),false);
});
test("réponses vides, espaces et 0",()=>{
 for(const value of [null,undefined,"","  ","\u00a0\n "])assert.equal(hasTextValue(value),false);
 for(const value of ["Mesure 3",0,"0",false])assert.equal(hasTextValue(value),true);
});
test("masquage facultatif réservé au texte en lecture seule",()=>{
 assert.equal(shouldHideEmptyReadOnlyText(base,{}),true);
 assert.equal(shouldHideEmptyReadOnlyText(base,{Q_MES_C:" \n"}),true);
 assert.equal(shouldHideEmptyReadOnlyText(base,{Q_MES_C:"Une valeur"}),false);
 assert.equal(shouldHideEmptyReadOnlyText({...base,Lecture_seule:false},{}),false);
 assert.equal(shouldHideEmptyReadOnlyText({...base,Masquer_si_vide_lecture_seule:false},{}),false);
 assert.equal(shouldHideEmptyReadOnlyText({...base,Type_question:"Nombre"},{}),false);
});
test("fiche : n’affiche pas le texte vide, conserve le texte renseigné",()=>{
 assert.deepEqual(visibleFicheQuestions(fiche,definition,{}).map(q=>q.Question_Code),[]);
 assert.deepEqual(visibleFicheQuestions(fiche,definition,{Q_MES_C:"Mesure 6"}).map(q=>q.Question_Code),["Q_MES_C"]);
 assert.deepEqual(validateFiche(fiche,definition,{},{}),{});
});
test("conditions indépendantes et toujours respectées",()=>{
 const condition={Condition_Code:"COND",Operateur_logique:"AND"};
 const def={...definition,conditions:[condition],rules:[{Condition_Code:"COND",Question_source_Code:"Q_MES_B",Operateur:"=",Valeur_comparaison:"Oui"}],questions:[{...definition.questions[0],Condition_affichage_Code:"COND"}]};
 assert.equal(visibleFicheQuestions(fiche,def,{Q_MES_B:"Oui"}).length,0);
 assert.equal(visibleFicheQuestions(fiche,def,{Q_MES_B:"Oui",Q_MES_C:"Valeur"}).length,1);
 assert.equal(visibleFicheQuestions(fiche,def,{Q_MES_B:"Non",Q_MES_C:"Valeur"}).length,0);
});
test("questions générales : même option, sans toucher aux autres",()=>{
 const def={...definition,pages:[{id:5,Page_Code:"P",Active:true}],sections:[{id:6,Section_Code:"S",Page_Code:5,Active:true}],questions:[{...base,TypeFiche_Code:null,Section_Code:6,Active:true},{Question_Code:"Q_SAISIE",Type_question:"Texte",Section_Code:6,Active:true}]};
 const qs=a=>buildViewModel(def,a).pages[0].sections[0].questions.map(q=>q.Question_Code);
 assert.deepEqual(qs({}),["Q_SAISIE"]);
 assert.deepEqual(qs({Q_MES_C:"0"}),["Q_MES_C","Q_SAISIE"]);
});
test("Concepteur : option et création de colonne uniquement si activée",()=>{
 const code=fs.readFileSync(new URL("../concepteur/app.js",import.meta.url),"utf8");
 assert.match(code,/Masquer cette question si la réponse est vide/);
 assert.match(code,/data-hide-empty-readonly-setting/);
 assert.match(code,/writeHideEmptyReadOnlyTextConfig\(row,f,ch\)/);
 assert.match(code,/\["AddColumn","QUESTIONS",HIDE_EMPTY_READONLY_COLUMN,\{type:"Bool"\}\]/);
 assert.match(code,/bindHideEmptyReadOnlyTextOption\(form\)/);
});
