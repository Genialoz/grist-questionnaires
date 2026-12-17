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
