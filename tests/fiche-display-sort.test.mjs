import test from "node:test";
import assert from "node:assert/strict";
import {sortFicheRows,normalizeDisplaySort} from "../questionnaire/fiche-display-sort.mjs";
const rows=[
 {index:0,fiche:{elementId:101,answers:{TITLE:"Mesure 9"}}},
 {index:1,fiche:{elementId:102,answers:{TITLE:"Mesure 6"}}},
 {index:2,fiche:{elementId:103,answers:{TITLE:"Mesure 3"}}},
 {index:3,fiche:{elementId:104,answers:{TITLE:"Mesure 10"}}},
];
const getTitle=f=>f.answers.TITLE;
const names=r=>r.map(x=>getTitle(x.fiche));
test("règle historique pour anciennes fiches",()=>{
 assert.equal(normalizeDisplaySort(undefined),"recent");
 assert.deepEqual(names(sortFicheRows(rows)),["Mesure 10","Mesure 3","Mesure 6","Mesure 9"]);
 assert.deepEqual(names(sortFicheRows(rows,"oldest")),["Mesure 9","Mesure 6","Mesure 3","Mesure 10"]);
});
test("tri naturel par titre croissant",()=>{
 const sorted=sortFicheRows(rows,"title_asc",getTitle);
 assert.deepEqual(names(sorted),["Mesure 3","Mesure 6","Mesure 9","Mesure 10"]);
 assert.deepEqual(sorted.map(r=>r.index),[2,1,0,3]);
});
test("tri décroissant par titre",()=>{
 assert.deepEqual(names(sortFicheRows(rows,"title_desc",getTitle)),["Mesure 10","Mesure 9","Mesure 6","Mesure 3"]);
});
test("tri ne modifie ni les données ni les indices techniques",()=>{
 const before=JSON.stringify(rows),sorted=sortFicheRows(rows,"title_asc",getTitle);
 assert.equal(JSON.stringify(rows),before);
 assert.notEqual(sorted,rows);
 for(const row of sorted)assert.equal(rows[row.index].fiche,row.fiche);
});
test("tri stable sur les titres égaux et valeurs vides",()=>{
 const same=[{index:3,fiche:{a:1}},{index:1,fiche:{a:2}}];
 assert.deepEqual(sortFicheRows(same,"title_asc",()=>"Mesure 3").map(x=>x.index),[1,3]);
 assert.deepEqual(sortFicheRows(same,"title_desc").map(x=>x.index),[1,3]);
 assert.equal(normalizeDisplaySort("nouveau-mode-inconnu"),"recent");
});
test("raccordement Concepteur / fiches et sous-fiches / actions index",async()=>{
 const {readFileSync}=await import("node:fs");
 const q=readFileSync(new URL("../questionnaire/app.js",import.meta.url),"utf8");
 const c=readFileSync(new URL("../concepteur/app.js",import.meta.url),"utf8");
 assert.match(c,/Tri_affichage_defaut/);
 assert.match(c,/Tri par défaut à l’affichage/);
 assert.match(q,/defaultSort:normalizeDisplaySort\(type.Tri_affichage_defaut\)/);
 assert.match(q,/const displayRows=filterAndSortFiches\(list/);
 assert.match(q,/data-sub-index="\$\{index\}"/);
 assert.match(q,/data-index="\$\{index\}"/);
});

test("Masquer le tri : option par type et compatibilité des questionnaires antérieurs",async()=>{
 const {readFileSync}=await import("node:fs");
 const c=readFileSync(new URL("../concepteur/app.js",import.meta.url),"utf8");
 const q=readFileSync(new URL("../questionnaire/app.js",import.meta.url),"utf8");
 assert.match(c,/name="fiche-show-sort-control"/);
 assert.match(c,/Masquer_selecteur_tri/);
 assert.match(c,/ch\.Masquer_selecteur_tri=hideSortControl/);
 assert.match(c,/if\(hideSortControl\|\|Object\.prototype\.hasOwnProperty\.call\(row,"Masquer_selecteur_tri"\)\)/);
 assert.match(q,/showSortControl:!isTrue\(type\.Masquer_selecteur_tri\)/);
 assert.match(q,/const showSortControl=type\.showSortControl!==false/);
 assert.match(q,/const showTools=showSearchTools \|\| \(list\.length>=2 && showSortControl\)/);
 assert.match(q,/const sortControl=showSortControl \?/);
 assert.match(q,/\$\{sortControl\}/);
 assert.match(q,/sort:selectedSort,/);
});
test("Sous-fiches : le tri par défaut est transmis au moteur de tri",async()=>{
 const {readFileSync}=await import("node:fs");
 const q=readFileSync(new URL("../questionnaire/app.js",import.meta.url),"utf8");
 assert.match(q,/const displayRows=filterAndSortFiches\(list, \{/);
 assert.match(q,/defaultSort:type\.defaultSort,/);
 assert.deepEqual(sortFicheRows(rows,"title_asc",getTitle).map(x=>x.index),[2,1,0,3]);
});

test("rendu réel : tri appliqué sans afficher le menu, indices techniques intacts",async()=>{
 const {renderRepeatableType}=await import("../questionnaire/app.js");
 const type={code:"F",labelSingular:"Mesure",labelPlural:"Mesures",defaultSort:"title_asc",showSortControl:false,filterThreshold:5,questions:[{Question_Code:"Q_TITLE",Type_question:"Texte"}],titleQuestionCode:"Q_TITLE",summaryQuestionCodes:[],children:[],allowAdd:false,allowDelete:false,minimum:0,maximum:null};
 const st={fiches:{F:[{answers:{Q_TITLE:"Mesure 9"},elementId:101},{answers:{Q_TITLE:"Mesure 6"},elementId:102},{answers:{Q_TITLE:"Mesure 3"},elementId:103}]},ficheListUi:{},periodConfig:{enabled:false},selectedPeriod:"",answers:{},ficheEditor:null};
 const def={questions:[],ficheTypes:[],choices:[],conditions:[],conditionRules:[]};
 const names=html=>[...html.matchAll(/class="fiche-title">([^<]+)/g)].map(x=>x[1]);
 const html=renderRepeatableType(type,st,def,true);
 assert.deepEqual(names(html),["Mesure 3","Mesure 6","Mesure 9"]);
 assert.doesNotMatch(html,/data-fiche-sort=/);
 assert.doesNotMatch(html,/fiche-list-tools/);
 assert.deepEqual([...html.matchAll(/data-edit-fiche="F" data-index="(\d+)"/g)].map(x=>Number(x[1])),[2,1,0]);
 // Ancienne sélection en mémoire : le tri imposé par le Concepteur reste prioritaire si le sélecteur est masqué.
 st.ficheListUi.F={sort:"recent"};
 assert.deepEqual(names(renderRepeatableType(type,st,def,true)),["Mesure 3","Mesure 6","Mesure 9"]);
 // Affichage facultatif : le sélecteur reste fonctionnel pour les autres types de fiches.
 type.showSortControl=true;
 st.ficheListUi.F={sort:"oldest"};
 assert.match(renderRepeatableType(type,st,def,true),/data-fiche-sort="F"/);
 assert.deepEqual(names(renderRepeatableType(type,st,def,true)),["Mesure 3","Mesure 6","Mesure 9"].reverse());
 delete type.showSortControl;
 assert.match(renderRepeatableType(type,st,def,true),/data-fiche-sort="F"/);
 // La recherche doit rester disponible au-delà du seuil, même quand le tri est masqué.
 type.showSortControl=false;
 type.filterThreshold=3;
 const searchable=renderRepeatableType(type,st,def,true);
 assert.match(searchable,/data-fiche-search="F"/);
 assert.doesNotMatch(searchable,/data-fiche-sort="F"/);
});
