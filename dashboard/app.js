import {ficheIdentifier} from "../shared/fiche-identifiant.js";
import {matchesNoDeclaration, selectedNoDeclarationHydrated} from "./filtre-declaration.mjs";
import {rowsFromTable,sortByOrder,codeOf,isTrue} from "../shared/grist-common.js";
import {hydrateResponse} from "../questionnaire/persistence.js";
const TABLES=["DASHBOARDS","CAMPAGNES","VERSIONS_QUESTIONNAIRES","PAGES","SECTIONS","QUESTIONS","TYPES_FICHES","CHOIX_QUESTIONS","REFERENTIELS","VALEURS_REFERENTIELS","STRUCTURES","REPONSES","ELEMENTS_REPONSE","VALEURS_REPONSE","SELECTIONS_REPONSE","COLONNES_MATRICE","BIBLIOTHEQUE_REGROUPEMENTS","PARTICIPATIONS","DESTINATAIRES_CAMPAGNE","PERIODES_QUESTIONNAIRE","QUESTIONNAIRES"];
const state={dashboard:null,campaigns:[],definition:null,responses:[],hydrated:[],tab:"global",selected:null,mode:"view",responseScope:"real",loaded:null,config:null,periodCode:"",periods:[],compareCodes:[],compareReference:"",compareEnabled:false,compareChartEnabled:false,compareChartType:"bar",periodDashboardId:""};
const DASHBOARD_SHARE_STORAGE_KEY="gristionnaire.dashboardShareGrant";
const DASHBOARD_SHARE_MAX_AGE_MS=120000;
function consumeDashboardShareGrant(){try{const raw=localStorage.getItem(DASHBOARD_SHARE_STORAGE_KEY);if(!raw)return null;localStorage.removeItem(DASHBOARD_SHARE_STORAGE_KEY);const x=JSON.parse(raw);const token=String(x?.token||"").trim(),ts=Number(x?.ts||0);if(!token||!ts||Date.now()-ts>DASHBOARD_SHARE_MAX_AGE_MS)return null;return {token,ts}}catch(_){return null}}
function loadAdminModuleNav(){if(document.querySelector('.gristionnaire-module-nav')||document.querySelector('script[data-module-nav-loader]'))return;const css=document.createElement('link');css.rel='stylesheet';css.href='../shared/module-nav.css';document.head.appendChild(css);const script=document.createElement('script');script.src='../shared/module-nav.js';script.defer=true;script.dataset.moduleNavLoader='1';document.head.appendChild(script)}
function removeAdminModuleNav(){document.querySelectorAll('.gristionnaire-module-nav').forEach(x=>x.remove())}
function active(r){const v=Object.prototype.hasOwnProperty.call(r??{},"Actif")?r.Actif:r?.Active;return v===undefined||v===null||v===""||isTrue(v)}
function dashboardCampaignAvailable(c){const status=String(c?.Statut||"").trim().toLowerCase();if(status==="supprimée"||status==="supprimee")return false;if(status)return true;return active(c)}
function first(row,names,fallback=""){for(const n of names)if(row?.[n]!=null&&row[n]!=="")return row[n];return fallback}
function escapeHtml(v=""){return String(v).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]))}
function resolveRefCode(value,rows,codeColumn){const raw=codeOf(value);if(!raw)return"";const byId=(rows??[]).find(r=>String(r.id)===String(raw));return byId?codeOf(byId[codeColumn]):raw}
function labelStyle(){return""}
function param(name){for(const raw of [globalThis.location?.href,globalThis.document?.referrer].filter(Boolean)){try{const v=String(new URL(raw).searchParams.get(name)||"").trim();if(v)return v}catch{}}return""}
async function fetch(name){return rowsFromTable(await grist.docApi.fetchTable(name))}
async function fetchDashboardTable(){
  try{return await fetch("DASHBOARDS")}catch(firstError){
    try{
      const meta=await fetch("_grist_Tables");
      const ids=meta.map(r=>String(r.tableId||"")).filter(Boolean);
      const exact=ids.find(id=>id.toUpperCase()==="DASHBOARDS");
      const candidates=ids.filter(id=>id.toUpperCase().startsWith("DASHBOARDS"));
      const tableId=exact||(candidates.length===1?candidates[0]:"");
      if(tableId)return await fetch(tableId);
      const hint=candidates.length?` Tables proches détectées : ${candidates.join(", ")}.`:"";
      throw new Error(`La table DASHBOARDS est introuvable dans Grist.${hint}`);
    }catch(metaError){
      if(metaError?.message?.startsWith("La table DASHBOARDS"))throw metaError;
      throw new Error(`Impossible d’accéder à la table DASHBOARDS. Vérifiez son identifiant technique dans Données brutes. (${firstError?.message||firstError})`);
    }
  }
}
function sameRef(v,row,col){const raw=codeOf(v);return raw===String(row?.id)||raw===codeOf(row?.[col])}
function campaignGroup(c){return String(c?.Groupe_Campagne_Code||codeOf(c?.Campagne_Code)||c?.id||"")}
function questionLabel(q){return first(q,["Libelle","Libellé","Titre","Question"],codeOf(q?.Question_Code))}
function ficheLabel(f){return first(f,["Libelle_singulier","Libellé_singulier","Libelle","Nom"],codeOf(f?.TypeFiche_Code))}
function indicatorQuestionCodes(q){try{const x=JSON.parse(q?.Indicateurs_Questions||"[]");return Array.isArray(x)?x.map(String):[]}catch{return []}}
function indicatorConfig(q){try{const x=JSON.parse(q?.Indicateurs_Config||"{}");return x&&typeof x==="object"&&!Array.isArray(x)?x:{}}catch{return {}}}
function indicatorLegacyStats(q){return String(q?.Indicateurs_Stats||"count,percent,sum,mean,min,max").split(",").map(x=>x.trim()).filter(Boolean)}
function indicatorSourceConfig(q,token,kind){const c=indicatorConfig(q)[token];if(c&&Array.isArray(c.stats))return {stats:new Set(c.stats.map(String)),chart:String(c.chart||"none").toLowerCase(),display:String(c.display||"both").toLowerCase(),groupBy:String(c.groupBy||"")};const legacy=new Set(indicatorLegacyStats(q));return {stats:kind==="f"?new Set(["total"]):legacy,chart:String(q?.Indicateurs_Graphique||"none").toLowerCase(),display:"both",groupBy:""}}
// V4.0 : filtre non destructif par période, appliqué avant les calculs du Dashboard.
// Un code vide conserve exactement la vue globale historique.
function dashboardPeriodQuestionnaireCode(){
 const version=state.definition?.version,raw=codeOf(version?.Questionnaire_Code)||codeOf(state.campaigns?.[0]?.Questionnaire_Code);
 const rows=state.loaded?.QUESTIONNAIRES||[];
 return resolveRefCode(raw,rows,"Questionnaire_Code");
}
function dashboardAvailablePeriods(){
 const qcode=dashboardPeriodQuestionnaireCode();
 if(!qcode)return[];
 return (state.loaded?.PERIODES_QUESTIONNAIRE||[]).filter(p=>{
  const candidate=resolveRefCode(p.Questionnaire_Code,state.loaded?.QUESTIONNAIRES||[],"Questionnaire_Code");
  return candidate&&candidate===qcode;
 }).sort((a,b)=>String(a.Date_debut||a.Libelle||"").localeCompare(String(b.Date_debut||b.Libelle||""),"fr"));
}
function dashboardPeriodSettings(){const cfg=dashboardConfig(state.dashboard);return {selection:cfg.periodSelectionEnabled!==false,comparison:cfg.periodComparisonEnabled!==false,defaultMode:cfg.periodDefaultMode==='specific'?'specific':'latest',defaultCode:String(cfg.periodDefaultCode||'')}}
function dashboardDefaultPeriodCode(){const settings=dashboardPeriodSettings(),codes=state.periods.map(p=>codeOf(p.Periode_Code));return settings.defaultMode==='specific'&&codes.includes(settings.defaultCode)?settings.defaultCode:(codes.at(-1)||'')}
function dashboardPeriodControl(){
 if(!state.periods.length||state.mode!=="view"||!dashboardPeriodSettings().selection)return"";
 return `<label class="dashboard-period-control">Période <select data-dashboard-period aria-label="Filtrer le tableau de bord par période">${state.periods.map(p=>`<option value="${escapeHtml(codeOf(p.Periode_Code))}" ${state.periodCode===codeOf(p.Periode_Code)?"selected":""}>${escapeHtml(p.Libelle||codeOf(p.Periode_Code))}${String(p.Statut||"").toLowerCase().includes("clôt")?" · Clôturée":""}</option>`).join("")}</select></label>`;
}
function dashboardApplyPeriod(){
 state.periods=dashboardAvailablePeriods();
 if(!state.periods.some(p=>codeOf(p.Periode_Code)===state.periodCode))state.periodCode=dashboardDefaultPeriodCode();
 if(!state.periodCode){return;}
 const tables={REPONSES:state.loaded.REPONSES,ELEMENTS_REPONSE:state.loaded.ELEMENTS_REPONSE,VALEURS_REPONSE:state.loaded.VALEURS_REPONSE,SELECTIONS_REPONSE:state.loaded.SELECTIONS_REPONSE};
 const records=state.loaded.ELEMENTS_REPONSE||[];
 const selected=state.periodCode;
 state.responses=state.responses.filter(r=>records.some(e=>
   (String(codeOf(e.Reponse_Code))===String(r.id)||String(codeOf(e.Reponse_Code))===String(codeOf(r.Reponse_Code)))&&
   String(e.Periode_Code||"")===selected&&!isTrue(e.Supprime_logiquement)));
 state.hydrated=state.responses.map(r=>{
  const h=hydrateResponse(tables,state.definition,codeOf(r.Reponse_Code)||String(r.id),selected);
  for(const [type,fiches] of Object.entries(h.fiches||{}))h.fiches[type]=fiches.filter(f=>f.periodeCode===selected);
  return h;
 }).filter(h=>h.response);
}
// V4.1 TEST : comparaison en lecture seule, calculée sur un jeu de réponses distinct par période.
function comparisonOptions(){
 if(state.mode!=="view"||state.periods.length<2||!dashboardPeriodSettings().comparison)return "";
 const codes=new Set(state.compareCodes);
 return `<details class="dashboard-comparison" ${state.compareEnabled?'open':''}><summary>${state.compareEnabled?'Comparaison des périodes · activée':'Comparer plusieurs périodes'}</summary><div class="dashboard-comparison-options"><label><input type="checkbox" data-compare-enabled ${state.compareEnabled?'checked':''}> Activer la comparaison</label><div class="dashboard-comparison-list">${state.periods.map(p=>{const code=codeOf(p.Periode_Code);return `<label><input type="checkbox" data-compare-code="${escapeHtml(code)}" ${codes.has(code)?'checked':''}> ${escapeHtml(p.Libelle||code)}</label>`}).join('')}</div><label>Période de référence <select data-compare-reference>${state.periods.filter(p=>codes.has(codeOf(p.Periode_Code))).map(p=>`<option value="${escapeHtml(codeOf(p.Periode_Code))}" ${state.compareReference===codeOf(p.Periode_Code)?'selected':''}>${escapeHtml(p.Libelle||codeOf(p.Periode_Code))}</option>`).join('')}</select></label><div class="help">Sélectionnez au moins deux périodes. Les écarts sont calculés par rapport à la période de référence. Les statistiques restent liées à chaque période.</div></div></details>`;
}
function comparisonHydrated(code){
 const selected=String(code),records=state.loaded?.ELEMENTS_REPONSE||[],ids=new Set((state.loaded?.CAMPAGNES||[]).filter(c=>state.campaigns.some(x=>String(x.id)===String(c.id))).flatMap(c=>[String(c.id),codeOf(c.Campagne_Code)]));
 const responses=scopedCampaignResponses(ids).filter(r=>records.some(e=>(String(codeOf(e.Reponse_Code))===String(r.id)||String(codeOf(e.Reponse_Code))===String(codeOf(r.Reponse_Code)))&&String(e.Periode_Code||'')===selected&&!isTrue(e.Supprime_logiquement)));
 const tables={REPONSES:state.loaded.REPONSES,ELEMENTS_REPONSE:records,VALEURS_REPONSE:state.loaded.VALEURS_REPONSE,SELECTIONS_REPONSE:state.loaded.SELECTIONS_REPONSE};
 const hydrated=responses.map(r=>{const h=hydrateResponse(tables,state.definition,codeOf(r.Reponse_Code)||String(r.id),selected);for(const [type,rows] of Object.entries(h.fiches||{}))h.fiches[type]=rows.filter(f=>String(f.periodeCode||'')===selected);return h}).filter(h=>h.response);
 return {responses,hydrated};
}
function comparisonPeriodName(code){const p=state.periods.find(x=>codeOf(x.Periode_Code)===code);return String(p?.Libelle||code)}
function comparisonNumeric(raw){const str=String(raw??'').trim().replace(/[\s\u00a0\u202f]/g,'').replace('%','').replace(',','.');if(!str||!/^[-+]?\d+(?:\.\d+)?$/.test(str))return null;const n=Number(str);return Number.isFinite(n)?n:null}
function comparisonFormat(n){return Number.isFinite(n)?n.toLocaleString('fr-FR',{maximumFractionDigits:2}):'—'}
function comparisonExtractMetrics(fragment){
 // Lire les deux formats de blocs : indicateurs réutilisés ET indicateurs créés dans le Dashboard.
 const metrics=new Map();
 const add=(key,label,value)=>{
  const number=comparisonNumeric(value);
  if(key&&number!==null)metrics.set(key,{label,value:number});
 };
 const panels=[...fragment.querySelectorAll('[data-view-tab-panel]')];
 const scopes=panels.length?panels:[fragment];
 scopes.forEach((panel,panelIndex)=>{
  const tabKey=panel.dataset.viewTabPanel||`vue-${panelIndex}`;
  const cards=[...panel.querySelectorAll('.indicator-card')];
  cards.forEach((card,cardIndex)=>{
   const wrapper=card.closest('.content-indicators');
   const title=card.querySelector(':scope > h3,:scope > h4')?.textContent?.trim()||`Indicateur ${cardIndex+1}`;
   const base=`${tabKey}/${wrapper?.dataset.displayBlock||''}/${cardIndex}`;
   const sections=[...card.querySelectorAll('.indicator-part')];
   const groups=sections.length?sections:[card];
   groups.forEach((group,groupIndex)=>{
    const heading=group===card?'':group.querySelector(':scope > h4')?.textContent?.trim()||'';
    const prefix=[title,heading].filter(Boolean).join(' — ');
    const groupKey=`${base}/${groupIndex}`;
    // Indicateurs KPI (sommes, moyennes, nombres de fiches...), indépendamment du style CSS.
    group.querySelectorAll('small').forEach((label,labelIndex)=>{
     const next=label.nextElementSibling;
     if(!next||!next.matches('div,strong,span'))return;
     const name=label.textContent.trim();
     add(`${groupKey}/kpi/${name}`,`${prefix} — ${name}`,next.textContent.trim());
    });
    // Modalités présentées sous forme de lignes (choix radio, cases à cocher).
    group.querySelectorAll('.metric-table > div').forEach((line,lineIndex)=>{
     const label=line.querySelector('span')?.textContent?.trim();
     const value=line.querySelector('strong')?.textContent?.trim();
     // Une cellule telle que « 7 (25 %) » représente 7 réponses, pas 725.
     const leading=value?.match(/^\s*([-+]?\d[\d\s\u00a0\u202f]*(?:[,.]\d+)?)/)?.[1];
     if(label&&leading)add(`${groupKey}/modalite/${label}`,`${prefix} — ${label}`,leading);
    });
    group.querySelectorAll('table').forEach((table,tableIndex)=>{
     const headers=[...table.querySelectorAll('thead tr:last-child th')].map(th=>th.textContent.trim());
     table.querySelectorAll('tbody tr, tfoot tr').forEach(tr=>{
      const cells=[...tr.children].map(td=>td.textContent.trim());
      if(cells.length<2)return;
      for(let i=1;i<cells.length;i++){
       const col=headers[i]||`Colonne ${i+1}`;
       add(`${groupKey}/table/${tableIndex}/${cells[0]}/${col}`,`${prefix} — ${cells[0]} — ${col}`,cells[i]);
      }
     });
    });
   });
  });
  // Les blocs « Répondants » sont de vrais indicateurs chiffrés du Dashboard.
  panel.querySelectorAll('.dash-kpi').forEach((k,i)=>{
   const label=k.querySelector('span')?.textContent?.trim()||'Répondants';
   add(`${tabKey}/repondants/${i}`,label,k.querySelector('strong')?.textContent?.trim());
  });
 });
 return metrics;
}
// Présentation des comparaisons : séparer question, modalité et statistique.
// Les identifiants techniques des métriques restent inchangés pour la correspondance entre périodes.
function comparisonPresentation(key,label){
 const parts=String(label||'').split(' — ').map(x=>x.trim()).filter(Boolean);
 const withoutPath=value=>String(value||'').split(/\s*›\s*/).pop().trim();
 const withoutCode=value=>withoutPath(value).replace(/\s*\([^()]*\)\s*$/,'').trim();
 const statisticNames=new Set(['Moyenne','Somme','Nombre','Minimum','Maximum','Médiane','Total','Nombre total','Valeurs renseignées','Valeurs distinctes','Total des sélections','Sélections moyennes','Moyenne par répondant','Répondants avec au moins une fiche']);
 let statistic='';
 if(parts.length&&statisticNames.has(parts[parts.length-1]))statistic=parts.pop();
 // Le titre de question est affiché UNE fois, dans l'en-tête de groupe.
 // Les intitulés des blocs peuvent répéter le chemin de la question : les écarter des lignes.
 const ventilationAt=parts.findIndex(x=>/^Ventilation par\b/i.test(x));
 const pre=ventilationAt>=0?parts.slice(0,ventilationAt):parts.slice(0,1);
 const question=pre.findLast?.(x=>/\s›\s/.test(x)||/\([^()]+\)\s*$/.test(x))||pre[0]||'Indicateur';
 const title=withoutCode(question)||'Indicateur';
 const candidateParts=ventilationAt>=0?parts.slice(ventilationAt+1):parts.slice(1);
 const useful=candidateParts.filter(x=>x!=='Global'&&!/^Ventilation par\b/i.test(x))
  .map(withoutPath).filter(x=>x&&withoutCode(x)!==title);
 let rowLabel=useful.join(' — ');
 if(!rowLabel){const tail=String(key).split('/');if(tail.includes('modalite'))rowLabel=tail[tail.length-1];else if(tail.includes('kpi'))rowLabel='Global';else rowLabel='Ensemble';}
 return {title,rowLabel,statistic};
}
// V4.2 : graphiques comparatifs SVG sans dépendance externe. Aucune modification des valeurs sources.
function comparisonChartSvg(group,samples,kind){
 const entries=group.rows.filter(r=>samples.some(s=>Number.isFinite(s.metrics.get(r.key)?.value)));
 if(!entries.length)return '';
 const series=entries.slice(0,12), labels=samples.map(s=>s.label);
 const values=series.map(r=>samples.map(s=>s.metrics.get(r.key)?.value??null));
 const stacked=kind==='stacked';
 if(stacked&&(series.length<2||values.some(row=>row.some(v=>v!==null&&v<0))))return '';
 const width=760,height=315,left=68,right=20,top=22,bottom=77,plotW=width-left-right,plotH=height-top-bottom;
 const n=labels.length,all=values.flat().filter(Number.isFinite);
 if(!all.length)return '';
 const totals=labels.map((_,j)=>values.reduce((sum,row)=>sum+(Number.isFinite(row[j])?row[j]:0),0));
 const max=Math.max(0,...(stacked?totals:all)),min=stacked?0:Math.min(0,...all);
 const lo=min===max?Math.min(0,min-1):min,hi=min===max?max+1:max;
 const sx=j=>left+(j+.5)*plotW/n;
 const sy=v=>top+(hi-v)*plotH/(hi-lo);
 const colors=['#2563eb','#e87928','#10a37f','#9333ea','#e11d48','#0891b2','#a16207','#64748b','#db2777','#16a34a','#4f46e5','#dc2626'];
 const parts=[];
 for(let tick=0;tick<=4;tick++){
  const v=lo+(hi-lo)*tick/4,y=sy(v);
  parts.push(`<line x1="${left}" y1="${y.toFixed(1)}" x2="${width-right}" y2="${y.toFixed(1)}" stroke="#dde4eb"/>`);
  parts.push(`<text x="${left-9}" y="${(y+4).toFixed(1)}" text-anchor="end" font-size="11" fill="#475569">${escapeHtml(comparisonFormat(v))}</text>`);
 }
 labels.forEach((label,j)=>parts.push(`<text x="${sx(j).toFixed(1)}" y="${height-bottom+19}" text-anchor="middle" font-size="11" fill="#334155">${escapeHtml(label.length>20?label.slice(0,19)+'…':label)}</text>`));
 if(kind==='line'){
  values.forEach((row,i)=>{
   let segment=[];
   function flush(){if(segment.length>1)parts.push(`<polyline points="${segment.join(' ')}" fill="none" stroke="${colors[i%colors.length]}" stroke-width="2.6" stroke-linejoin="round"/>`);segment=[];}
   row.forEach((v,j)=>{if(!Number.isFinite(v)){flush();return;}const x=sx(j),y=sy(v);segment.push(`${x.toFixed(1)},${y.toFixed(1)}`);parts.push(`<circle cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="3.5" fill="${colors[i%colors.length]}"><title>${escapeHtml(`${series[i].label} · ${labels[j]} : ${comparisonFormat(v)}`)}</title></circle>`)});
   flush();
  });
 }else if(stacked){
  labels.forEach((label,j)=>{let running=0;values.forEach((row,i)=>{const v=row[j];if(!Number.isFinite(v)||v===0)return;const y=sy(running+v),h=sy(running)-y;parts.push(`<rect x="${(sx(j)-Math.min(55,plotW/n*.30)).toFixed(1)}" y="${y.toFixed(1)}" width="${(2*Math.min(55,plotW/n*.30)).toFixed(1)}" height="${Math.max(.5,h).toFixed(1)}" fill="${colors[i%colors.length]}"><title>${escapeHtml(`${series[i].label} · ${label} : ${comparisonFormat(v)}`)}</title></rect>`);running+=v;});});
 }else{
  const gap=plotW/n,barW=Math.max(2,Math.min(32,gap*.72/series.length));
  values.forEach((row,i)=>row.forEach((v,j)=>{if(!Number.isFinite(v))return;const x=sx(j)+(i-(series.length-1)/2)*barW,y=Math.min(sy(v),sy(0)),h=Math.max(1,Math.abs(sy(v)-sy(0)));parts.push(`<rect x="${(x-barW*.42).toFixed(1)}" y="${y.toFixed(1)}" width="${(barW*.84).toFixed(1)}" height="${h.toFixed(1)}" fill="${colors[i%colors.length]}"><title>${escapeHtml(`${series[i].label} · ${labels[j]} : ${comparisonFormat(v)}`)}</title></rect>`)}));
 }
 const legend=series.map((r,i)=>`<span class="dashboard-compare-legend-item"><span class="dashboard-compare-dot" style="background:${colors[i%colors.length]}"></span>${escapeHtml(r.label)}</span>`).join('');
 const note=entries.length>12?'<div class="help">Graphique limité aux 12 premières lignes ; toutes restent visibles dans le tableau.</div>':'';
 return `<div class="dashboard-compare-chart"><h3>${escapeHtml(group.title)}</h3><div class="dashboard-compare-svg-wrap"><svg viewBox="0 0 ${width} ${height}" role="img" aria-label="Graphique comparatif : ${escapeHtml(group.title)}" xmlns="http://www.w3.org/2000/svg">${parts.join('')}</svg></div><div class="dashboard-compare-legend">${legend}</div>${note}</div>`;
}
function comparisonCharts(groups,samples){
 if(!state.compareChartEnabled)return '';
 const kind=state.compareChartType;
 const valid=groups.map(group=>({group,svg:comparisonChartSvg(group,samples,kind)})).filter(x=>x.svg);
 return `<div class="dashboard-compare-charts">${valid.length?valid.map(x=>x.svg).join(''):'<div class="status-info">Aucun graphique disponible avec ce type pour les indicateurs sélectionnés. Essayez les barres ou les courbes.</div>'}</div>`;
}
function comparisonRender(){
 const codes=state.compareCodes.filter(code=>state.periods.some(p=>codeOf(p.Periode_Code)===code));
 if(codes.length<2)return '<div class="status-info">Sélectionnez au moins deux périodes pour lancer la comparaison.</div>';
 const previous={responses:state.responses,hydrated:state.hydrated,periodCode:state.periodCode};
 const samples=[];
 try{
  for(const code of codes){
   const data=comparisonHydrated(code);
   state.responses=data.responses;state.hydrated=data.hydrated;state.periodCode=code;
   const fragment=document.createElement('div');fragment.innerHTML=renderGlobal();
   samples.push({code,label:comparisonPeriodName(code),count:data.responses.length,metrics:comparisonExtractMetrics(fragment)});
  }
 }finally{state.responses=previous.responses;state.hydrated=previous.hydrated;state.periodCode=previous.periodCode;}
 const ref=samples.find(x=>x.code===state.compareReference)||samples[0];
 const keys=[...new Set(samples.flatMap(x=>[...x.metrics.keys()]))];
 const heading=['Modalité / structure','Statistique',...samples.map(x=>x.label),...samples.filter(x=>x!==ref).map(x=>`Écart ${x.label} / ${ref.label}`),...samples.filter(x=>x!==ref).map(x=>`Évolution ${x.label} / ${ref.label}`)];
 let lastGroup='';
 const chartGroups=[];
 const rows=keys.map(key=>{
  const entry=samples.map(x=>x.metrics.get(key)).find(Boolean);
  const info=comparisonPresentation(key,entry?.label||key);
  // Le regroupement repose sur la position stable du bloc, et non sur son titre (potentiellement dupliqué).
  const groupId=key.split('/').slice(0,3).join('/');
  if(!chartGroups.length||chartGroups[chartGroups.length-1].id!==groupId)chartGroups.push({id:groupId,title:info.title,rows:[]});
  chartGroups[chartGroups.length-1].rows.push({key,label:[info.rowLabel,info.statistic].filter(x=>x&&x!=='—').join(' · ')});
  const titleRow=groupId!==lastGroup?`<tr class="dashboard-compare-group"><th colspan="${heading.length}" scope="colgroup">${escapeHtml(info.title)}</th></tr>`:'';
  lastGroup=groupId;
  const base=ref.metrics.get(key)?.value;
  const values=samples.map(x=>`<td>${x.metrics.has(key)?comparisonFormat(x.metrics.get(key).value):'—'}</td>`).join('');
  const deltas=samples.filter(x=>x!==ref).map(x=>{const value=x.metrics.get(key)?.value;return `<td>${value!==undefined&&base!==undefined?comparisonFormat(value-base):'—'}</td>`}).join('');
  const changes=samples.filter(x=>x!==ref).map(x=>{const value=x.metrics.get(key)?.value;return `<td>${value!==undefined&&base!==undefined&&base!==0?`${comparisonFormat((value-base)/Math.abs(base)*100)} %`:'—'}</td>`}).join('');
  return `${titleRow}<tr><th scope="row">${escapeHtml(info.rowLabel)}</th><td>${escapeHtml(info.statistic||'—')}</td>${values}${deltas}${changes}</tr>`;
 }).join('');
 const table=keys.length?`<div class="dash-table-wrap"><table class="dash-table dashboard-compare-table"><thead><tr>${heading.map(h=>`<th scope="col">${escapeHtml(h)}</th>`).join('')}</tr></thead><tbody>${rows}</tbody></table></div>`:'<div class="status-info">Aucun résultat numérique comparable n’a été trouvé pour les indicateurs sélectionnés.</div>';
 return `<section class="dashboard-comparison-results"><h2>Comparaison multi-périodes</h2><p class="help">Tableau comparatif unique · Référence : ${escapeHtml(ref.label)}. Les cellules « — » correspondent à une donnée absente ou non calculable. Les évolutions ne sont pas calculées lorsque la référence vaut zéro.</p>${table}${keys.length?`<div class="dashboard-compare-graph-controls"><label><input type="checkbox" data-compare-chart-enabled ${state.compareChartEnabled?'checked':''}> Afficher les graphiques comparatifs</label><label>Type de graphique <select data-compare-chart-type ${state.compareChartEnabled?'':'disabled'}><option value="bar" ${state.compareChartType==='bar'?'selected':''}>Barres</option><option value="line" ${state.compareChartType==='line'?'selected':''}>Courbes</option><option value="stacked" ${state.compareChartType==='stacked'?'selected':''}>Barres empilées</option></select></label></div>${comparisonCharts(chartGroups,samples)}`:''}</section>`;
}

function bindComparison(){
 document.querySelector('[data-compare-enabled]')?.addEventListener('change',e=>{state.compareEnabled=e.target.checked;render()});
 document.querySelectorAll('[data-compare-code]').forEach(input=>input.addEventListener('change',e=>{const code=e.target.dataset.compareCode;state.compareCodes=e.target.checked?[...new Set([...state.compareCodes,code])]:state.compareCodes.filter(x=>x!==code);if(!state.compareCodes.includes(state.compareReference))state.compareReference=state.compareCodes[0]||'';render()}));
 document.querySelector('[data-compare-reference]')?.addEventListener('change',e=>{state.compareReference=e.target.value;render()});
 document.querySelector('[data-compare-chart-enabled]')?.addEventListener('change',e=>{state.compareChartEnabled=e.target.checked;render()});
 document.querySelector('[data-compare-chart-type]')?.addEventListener('change',e=>{state.compareChartType=e.target.value;render()});
}
function responseScopeLabel(){return {real:"Réponses réelles",test:"Simulations",all:"Toutes les réponses (avec simulations)"}[state.responseScope]||"Réponses réelles"}
function responseScopeControl(){return `<label>Périmètre <select data-response-scope>${["real","test","all"].map(scope=>`<option value="${scope}" ${state.responseScope===scope?"selected":""}>${escapeHtml({real:"Réponses réelles",test:"Simulations",all:"Toutes les réponses (avec simulations)"}[scope])}</option>`).join("")}</select></label>`}
function scopedCampaignResponses(ids){return (state.loaded?.REPONSES||[]).filter(r=>!isTrue(r.Supprime_logiquement)&&ids.has(codeOf(r.Campagne_Code))&&(state.responseScope==="all"||(state.responseScope==="test"?isTrue(r.Est_test):!isTrue(r.Est_test))))}
function bindResponseScope(){document.querySelectorAll('[data-response-scope]').forEach(select=>select.onchange=async()=>{state.responseScope=["real","test","all"].includes(select.value)?select.value:"real";state.selected=null;if(state.mode==="builder")await previewBuilderDashboard();else await loadViewer(String(state.dashboard?.id||""))})}
function indicatorResponses(){return state.responses}
function indicatorHasCampaign(){return Boolean(state.dashboard)}
function indicatorHydratedResponses(){return state.hydrated}
// Conserver l'ordre du Concepteur, y compris après ajout ou déplacement de modalités.
function dashboardOrderedModalities(rows,structures=false){
 const rank=(row)=>{
  const n=Number(row?.Ordre);
  if(row?.Ordre!==null&&row?.Ordre!==undefined&&String(row.Ordre).trim()!==""&&Number.isFinite(n)&&(!structures||n>0))return n;
  if(structures){const fallback=Number(row?.manualSort);return Number.isFinite(fallback)?fallback:Number.MAX_SAFE_INTEGER;}
  return Number.MAX_SAFE_INTEGER;
 };
 return [...(rows||[])].sort((a,b)=>rank(a)-rank(b));
}
function questionChoiceLabels(q){
  const out=new Map(),def=state.definition||{},qc=String(codeOf(q?.Question_Code)||"");
  for(const c of dashboardOrderedModalities(def.choices||[])){
    if(String(resolveRefCode(c.Question_Code,def.questions||[],"Question_Code"))!==qc)continue;
    const k=String(codeOf(c.Choix_Code)||"");
    if(k)out.set(k,String(first(c,["Libelle","Libellé","Valeur","Choix_Code"],k)));
  }
  const rc=resolveRefCode(q?.Referentiel_Code,def.referentials||[],"Referentiel_Code");
  if(rc){
    const ref=(def.referentials||[]).find(r=>String(codeOf(r.Referentiel_Code))===String(rc));
    const source=String(ref?.Type_source||"VALEURS_REFERENTIELS").trim().toUpperCase();
    if(source==="STRUCTURES"){
      for(const r of dashboardOrderedModalities(def.structures||[],true)){const k=String(codeOf(r.Structure_Code)||"");if(k)out.set(k,String(first(r,["Nom","Libelle","Libellé","Structure_Code"],k)));}
    }else{
      for(const r of dashboardOrderedModalities(def.referentialValues||[])){
        if(String(resolveRefCode(r.Referentiel_Code,def.referentials||[],"Referentiel_Code"))!==String(rc))continue;
        const k=String(codeOf(r.ValeurRef_Code)||"");
        if(k)out.set(k,String(first(r,["Libelle","Libellé","Valeur","ValeurRef_Code"],k)));
      }
    }
  }
  return out;
}
function dashboardNativeLabelOrder(q){return [...questionChoiceLabels(q).values()].map(v=>String(v))}
function dashboardSortRows(rows,mode="auto",nativeOrder=[],valueKey=""){
 const list=[...(rows||[])],m=String(mode||"auto");
 const byLabel=(a,b)=>String(a.label).localeCompare(String(b.label),"fr",{numeric:true});
 if(m==="auto"&&nativeOrder?.length){const pos=new Map(nativeOrder.map((v,i)=>[String(v),i]));return list.sort((a,b)=>{const ai=pos.has(String(a.label))?pos.get(String(a.label)):Number.MAX_SAFE_INTEGER,bi=pos.has(String(b.label))?pos.get(String(b.label)):Number.MAX_SAFE_INTEGER;return ai-bi||byLabel(a,b)})}
 if(m==="reverse")return list.reverse();
 if(m==="alpha_asc")return list.sort(byLabel);
 if(m==="alpha_desc")return list.sort((a,b)=>byLabel(b,a));
 if(m==="frequency_desc"||m==="frequency_asc")return list.sort((a,b)=>{const av=Number(a.__freq??a.n??a.count??0),bv=Number(b.__freq??b.n??b.count??0);return (m==="frequency_desc"?bv-av:av-bv)||byLabel(a,b)});
 if(m==="value_asc"||m==="value_desc"){
  const metric=(row)=>{if(valueKey){const v=Number(row[valueKey]);if(Number.isFinite(v))return v}
   for(const k of ["__value","sum","total","n","count","mean","median","min","max","distinct","withAny","__freq"]){const v=Number(row[k]);if(Number.isFinite(v))return v}
   return Number.NaN};
  return list.sort((a,b)=>{const av=metric(a),bv=metric(b),hasA=Number.isFinite(av),hasB=Number.isFinite(bv);if(hasA!==hasB)return hasA?-1:1;if(!hasA)return byLabel(a,b);const diff=m==="value_asc"?av-bv:bv-av;return diff||byLabel(a,b)})
 }
 return list
}
function dashboardVentNativeOrder(vent){if(vent?.kind==="grouping")return (vent.grouping?.groups||[]).map(g=>String(g?.label||"").trim()).filter(Boolean);return dashboardNativeLabelOrder(vent?.q)}
function dashboardSeedVentilationGroups(vent,groups,factory){for(const label of dashboardVentNativeOrder(vent)){const l=String(label||"").trim();if(l&&!groups.has(l))groups.set(l,factory())}}
function indicatorQuestionType(q){return String(first(q,["Type_question","Type_reponse","Type","Format"],"")).toLowerCase()}
function indicatorNumeric(q){return /nombre|montant|num|decimal|décimal|entier|float|currency/.test(indicatorQuestionType(q))}
function indicatorMatrix(q){return indicatorQuestionType(q).includes("matrice")}
function indicatorMatrixNumeric(q){const t=indicatorQuestionType(q);return t.includes("matrice")&&(t.includes("nombre")||t.includes("numérique")||t.includes("numerique"))}
function indicatorMatrixText(q){const t=indicatorQuestionType(q);return t.includes("matrice")&&t.includes("texte")}
function indicatorMatrixCategorical(q){const t=indicatorQuestionType(q);return t.includes("matrice")&&(t.includes("radio")||t.includes("checkbox")||t.includes("case"))}
function indicatorMulti(q){const t=indicatorQuestionType(q);return t.includes("case")||t.includes("checkbox")||((t.includes("liste")||t.includes("déroul")||t.includes("deroul"))&&isTrue(q?.Selection_multiple))||t.includes("matrice_checkbox")}
function indicatorDate(q){return indicatorQuestionType(q).includes("date")}
function indicatorBoolean(q){const t=indicatorQuestionType(q);return t.includes("bool")||t.includes("oui/non")}
function indicatorHasChoices(q){return questionChoiceLabels(q).size>0||indicatorBoolean(q)}
function indicatorTextual(q){return !indicatorNumeric(q)&&!indicatorMatrix(q)&&!indicatorDate(q)&&!indicatorHasChoices(q)}
function indicatorChoiceLabels(q){const out=questionChoiceLabels(q);if(!out.size&&indicatorBoolean(q)){out.set("true","Oui");out.set("false","Non");out.set("1","Oui");out.set("0","Non")}return out}
function dashboardItemKey(item){const rid=codeOf(item?.h?.response?.Reponse_Code)||String(item?.h?.response?.id||"");const fid=item?.f?(item.f.elementCode||item.f.elementId||""):"principal";return `${rid}::${fid}`}
function matrixRowsForQuestion(q){const all=state.definition?.questions||[],raw=String(q?.id??""),qc=String(codeOf(q?.Question_Code)||"");return all.filter(r=>isTrue(r.Est_ligne_matrice)&&(()=>{const p=codeOf(r.Question_parente_Code);return String(p)===raw||String(p)===qc})()).sort((a,b)=>Number(a.Ordre||a.manualSort||0)-Number(b.Ordre||b.manualSort||0))}
function matrixColumnsForQuestion(q){const all=state.definition?.matrixColumns||[],raw=String(q?.id??""),qc=String(codeOf(q?.Question_Code)||"");return all.filter(c=>{const p=codeOf(c.Question_Code);return String(p)===raw||String(p)===qc}).sort((a,b)=>Number(a.Ordre||a.manualSort||0)-Number(b.Ordre||b.manualSort||0))}
function matrixRowLabel(r){return String(first(r,["Libelle","Libellé","Titre","Question"],codeOf(r.Question_Code)))}
function matrixColumnLabel(c){return String(first(c,["Libelle","Libellé","Titre"],codeOf(c.ColonneMatrice_Code)))}
function flattenNumericValues(v){const out=[];const walk=x=>{if(Array.isArray(x)){for(const y of x)walk(y);return}if(x&&typeof x==="object"){for(const y of Object.values(x))walk(y);return}const n=Number(x);if(Number.isFinite(n)&&x!=="")out.push(n)};walk(v);return out}
function answeredUnitCount(items){return new Set((items||[]).map(dashboardItemKey)).size}
function indicatorBar(items,total,showPercent){const max=Math.max(1,...items.map(x=>x.n));return `<div class="indicator-chart indicator-bars">${items.map(x=>`<div style="display:grid;grid-template-columns:minmax(100px,1fr) 3fr auto;gap:8px;align-items:center;margin:7px 0"><span>${escapeHtml(x.label)}</span><span style="height:12px;background:#eef1f4;border-radius:999px;overflow:hidden"><span style="display:block;height:100%;width:${Math.max(2,100*x.n/max)}%;background:currentColor;opacity:.55"></span></span><strong>${x.n}${showPercent&&total?` (${(100*x.n/total).toFixed(1)} %)` : ""}</strong></div>`).join("")}</div>`}
function indicatorPie(items,total){if(!total)return "";let acc=0;const stops=items.map((x,i)=>{const a=acc,b=acc+100*x.n/total;acc=b;return `hsl(${(i*67)%360} 55% 62%) ${a}% ${b}%`}).join(",");return `<div class="indicator-chart indicator-pie" style="display:flex;gap:18px;align-items:center;flex-wrap:wrap"><div style="width:130px;height:130px;border-radius:50%;background:conic-gradient(${stops})"></div><div>${items.map(x=>`<div>${escapeHtml(x.label)} — <strong>${x.n}</strong> (${(100*x.n/total).toFixed(1)} %)</div>`).join("")}</div></div>`}
function indicatorKpis(parts){return `<div style="display:flex;gap:10px;flex-wrap:wrap">${parts.map(([l,v])=>`<div style="padding:10px 14px;border:1px solid #d9dee5;border-radius:8px"><small>${escapeHtml(l)}</small><div style="font-size:1.25rem;font-weight:700">${typeof v==="number"&&!Number.isInteger(v)?v.toLocaleString(undefined,{maximumFractionDigits:2}):escapeHtml(String(v))}</div></div>`).join("")}</div>`}
function indicatorNumericBlock(vals,stats,title){const nums=vals.map(Number).filter(Number.isFinite).sort((a,b)=>a-b),parts=[];if(stats.has("count"))parts.push(["Valeurs renseignées",nums.length]);if(nums.length){if(stats.has("sum"))parts.push(["Somme",nums.reduce((a,b)=>a+b,0)]);if(stats.has("mean"))parts.push(["Moyenne",nums.reduce((a,b)=>a+b,0)/nums.length]);if(stats.has("median")){const m=Math.floor(nums.length/2);parts.push(["Médiane",nums.length%2?nums[m]:(nums[m-1]+nums[m])/2])}if(stats.has("min"))parts.push(["Minimum",nums[0]]);if(stats.has("max"))parts.push(["Maximum",nums[nums.length-1]])}return `<div class="indicator-card"><h4>${escapeHtml(title)}</h4>${indicatorKpis(parts)}</div>`}
function indicatorCategoricalBlock(src,vals,stats,chart,title){const labels=indicatorChoiceLabels(src),counts=new Map();for(const v of vals){const arr=Array.isArray(v)?v:[v];for(const z of arr){const k=String(codeOf(z)||z);counts.set(k,(counts.get(k)||0)+1)}}const items=dashboardSortRows([...counts].map(([k,n])=>({label:labels.get(k)||k,n})),"auto",[...labels.values()]),total=vals.length,showPercent=stats.has("percent");let graph="";if(chart==="pie")graph=indicatorPie(items,total);else if(chart==="bar")graph=indicatorBar(items,total,showPercent);const table=(stats.has("count")||showPercent)?`<div>${items.map(x=>`<div>${escapeHtml(x.label)}${stats.has("count")?` : <strong>${x.n}</strong>`:""}${showPercent&&total?` (${(100*x.n/total).toFixed(1)} %)` : ""}</div>`).join("")}</div>`:"";return `<div class="indicator-card"><h4>${escapeHtml(title)}</h4>${graph}${table}</div>`}
function indicatorFicheType(code){return (state.definition?.ficheTypes||[]).find(ft=>String(codeOf(ft.TypeFiche_Code))===String(code))}
function indicatorFicheQuestion(code,typeCode){return (state.definition?.questions||[]).find(x=>String(codeOf(x.Question_Code))===String(code)&&String(resolveRefCode(x.TypeFiche_Code,state.definition?.ficheTypes||[],"TypeFiche_Code"))===String(typeCode))}
function indicatorFicheParentTypeCode(typeCode){const ft=indicatorFicheType(typeCode);return ft?String(resolveRefCode(ft.Parent_Code,state.definition?.ficheTypes||[],"TypeFiche_Code")||""):""}
function indicatorIsDescendantFicheType(childCode,parentCode){let cur=String(childCode||"");const target=String(parentCode||"");const seen=new Set;while(cur&&!seen.has(cur)){if(cur===target)return true;seen.add(cur);cur=indicatorFicheParentTypeCode(cur)}return false}
function indicatorFicheGroupSpec(raw,targetTypeCode){const v=String(raw||"");if(!v)return null;if(v.startsWith("q:"))return{kind:"main",questionCode:v.slice(2)};if(v.startsWith("fq:")){const rest=v.slice(3),i=rest.indexOf(":");if(i<0)return null;const typeCode=rest.slice(0,i),questionCode=rest.slice(i+1);if(typeCode!==String(targetTypeCode)&&!indicatorIsDescendantFicheType(typeCode,targetTypeCode))return null;return{kind:typeCode===String(targetTypeCode)?"same":"desc",typeCode,questionCode}}return{kind:"main",questionCode:v}}
function dashboardFicheQuestion(questionCode,typeCode){return (state.definition?.questions||[]).find(q=>String(codeOf(q.Question_Code))===String(questionCode)&&String(resolveRefCode(q.TypeFiche_Code,state.definition?.ficheTypes||[],"TypeFiche_Code"))===String(typeCode))||null}
function dashboardEffectiveFicheGroupValue(h,f,questionCode,typeCode){const q=dashboardFicheQuestion(questionCode,typeCode),src={kind:"fq",typeCode:String(typeCode),q};return q?dashboardEffectiveFicheValue(src,{h,f},f?.answers?.[questionCode]):f?.answers?.[questionCode]}
function indicatorFicheCountGroupData(h,targetTypeCode,spec){
 const targetRows=h.fiches?.[targetTypeCode]||[];
 if(!spec)return[];
 if(spec.kind==="main")return [[h.principalAnswers?.[spec.questionCode],targetRows.length]];
 if(spec.kind==="same"){
  const counts=new Map;
  for(const f of targetRows){
   const raw=dashboardEffectiveFicheGroupValue(h,f,spec.questionCode,targetTypeCode);
   for(const g of(Array.isArray(raw)?raw:[raw]))if(g!==undefined&&g!==null&&g!=="")counts.set(String(g),(counts.get(String(g))||0)+1);
  }
  return [...counts].map(([g,n])=>[g,n]);
 }
 const counts=new Map,q=dashboardFicheQuestion(spec.questionCode,spec.typeCode);
 for(const parent of targetRows){
  const values=new Set;
  for(const child of(h.fiches?.[spec.typeCode]||[])){
   let pid=String(child.parentElementId??""),belongs=false;
   while(pid){
    if(pid===String(parent.elementId??"")){belongs=true;break}
    let owner=null;for(const rows of Object.values(h.fiches||{})){owner=(rows||[]).find(x=>String(x.elementId??"")===pid);if(owner)break}
    pid=String(owner?.parentElementId??"");
   }
   if(!belongs)continue;
   const raw=dashboardEffectiveFicheGroupValue(h,child,spec.questionCode,spec.typeCode);
   for(const g of(Array.isArray(raw)?raw:[raw]))if(g!==undefined&&g!==null&&g!=="")values.add(String(g));
  }
  if(!values.size&&q&&dashboardQuestionUsesStructures(q)){const fallback=dashboardParticipantStructure(h);if(fallback)values.add(String(fallback))}
  for(const g of values)counts.set(g,(counts.get(g)||0)+1);
 }
 return [...counts].map(([g,n])=>[g,n]);
}
function indicatorGroupLabel(q,value){const labels=indicatorChoiceLabels(q);const k=String(codeOf(value)||value||"");return labels.get(k)||k||"(Non renseigné)"}
function indicatorCrossRows(src,groupSrc,pairs,stats){const groups=new Map();for(const [g,v] of pairs){if(g===undefined||g===null||g===""||v===undefined||v===null||v==="")continue;const values=Array.isArray(g)?g:[g];for(const gv of values){const key=indicatorGroupLabel(groupSrc,gv);if(!groups.has(key))groups.set(key,[]);groups.get(key).push(v)}}const rows=[];for(const [label,vals] of groups){if(indicatorNumeric(src)){const nums=vals.map(Number).filter(Number.isFinite).sort((a,b)=>a-b),r={label};if(stats.has("count"))r.count=nums.length;if(nums.length){if(stats.has("sum"))r.sum=nums.reduce((a,b)=>a+b,0);if(stats.has("mean"))r.mean=nums.reduce((a,b)=>a+b,0)/nums.length;if(stats.has("median")){const m=Math.floor(nums.length/2);r.median=nums.length%2?nums[m]:(nums[m-1]+nums[m])/2}if(stats.has("min"))r.min=nums[0];if(stats.has("max"))r.max=nums[nums.length-1]}rows.push(r)}else{const flat=vals.flatMap(v=>Array.isArray(v)?v:[v]);rows.push({label,count:flat.length})}}return rows.sort((a,b)=>String(a.label).localeCompare(String(b.label),"fr"))}
function indicatorFicheCountCrossBlock(ft,groupSrc,pairs,stats,title){const groups=new Map();for(const [g,n] of pairs){if(g===undefined||g===null||g==="")continue;for(const gv of (Array.isArray(g)?g:[g])){const label=indicatorGroupLabel(groupSrc,gv);if(!groups.has(label))groups.set(label,[]);groups.get(label).push(Number(n)||0)}}const rows=[...groups].map(([label,counts])=>{const total=counts.reduce((a,b)=>a+b,0),r={label,total};if(stats.has("withAny"))r.withAny=counts.filter(n=>n>0).length;if(stats.has("mean"))r.mean=counts.length?total/counts.length:0;if(stats.has("min"))r.min=counts.length?Math.min(...counts):0;if(stats.has("max"))r.max=counts.length?Math.max(...counts):0;return r}).sort((a,b)=>String(a.label).localeCompare(String(b.label),"fr"));if(!rows.length)return `<div class="indicator-card"><h4>${escapeHtml(title)}</h4><div class="help">Aucune donnée ventilée disponible.</div></div>`;const cols=[["total",resolveRefCode(ft.Parent_Code,state.definition?.ficheTypes||[],"TypeFiche_Code")?"Nombre de sous-fiches":"Nombre de fiches"],["withAny","Répondants avec au moins une fiche"],["mean","Moyenne par répondant"],["min","Minimum par répondant"],["max","Maximum par répondant"]].filter(([k])=>k==="total"?stats.has("total"):stats.has(k));const totals={total:rows.reduce((a,r)=>a+(r.total||0),0),withAny:rows.reduce((a,r)=>a+(r.withAny||0),0)};const allCounts=pairs.map(([,n])=>Number(n)||0);totals.mean=allCounts.length?allCounts.reduce((a,b)=>a+b,0)/allCounts.length:0;totals.min=allCounts.length?Math.min(...allCounts):0;totals.max=allCounts.length?Math.max(...allCounts):0;const fmt=v=>typeof v==="number"&&!Number.isInteger(v)?v.toLocaleString(undefined,{maximumFractionDigits:2}):escapeHtml(String(v??""));return `<div class="indicator-card"><h4>${escapeHtml(title)} — par ${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],codeOf(groupSrc.Question_Code)))}</h4><div style="overflow:auto"><table style="width:100%;border-collapse:collapse"><thead><tr><th style="text-align:left;padding:6px">${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],"Groupe"))}</th>${cols.map(([,l])=>`<th style="text-align:right;padding:6px">${escapeHtml(l)}</th>`).join("")}</tr></thead><tbody>${rows.map(r=>`<tr><td style="padding:6px;border-top:1px solid #e5e7eb">${escapeHtml(r.label)}</td>${cols.map(([k])=>`<td style="text-align:right;padding:6px;border-top:1px solid #e5e7eb">${fmt(r[k])}</td>`).join("")}</tr>`).join("")}<tr style="font-weight:700"><td style="padding:6px;border-top:2px solid #cbd5e1">Total</td>${cols.map(([k])=>`<td style="text-align:right;padding:6px;border-top:2px solid #cbd5e1">${fmt(totals[k])}</td>`).join("")}</tr></tbody></table></div></div>`}
function indicatorCrossBlock(src,groupSrc,pairs,stats,chart,title){const rows=indicatorCrossRows(src,groupSrc,pairs,stats);if(!rows.length)return `<div class="indicator-card"><h4>${escapeHtml(title)}</h4><div class="help">Aucune donnée croisée disponible.</div></div>`;if(!indicatorNumeric(src)){const srcLabels=indicatorChoiceLabels(src);if(srcLabels.size){const groups=new Map;for(const [g,v] of pairs){if(g===undefined||g===null||g===""||v===undefined||v===null||v==="")continue;for(const gv of(Array.isArray(g)?g:[g])){const gl=indicatorGroupLabel(groupSrc,gv);if(!groups.has(gl))groups.set(gl,{units:0,counts:new Map,total:0});const row=groups.get(gl);row.units++;for(const sv of(Array.isArray(v)?v:[v])){const key=String(codeOf(sv)||sv||"");if(!key)continue;row.counts.set(key,(row.counts.get(key)||0)+1);row.total++}}}const codes=[...new Set([...srcLabels.keys(),...Array.from(groups.values()).flatMap(x=>[...x.counts.keys()])])],groupOrder=dashboardNativeLabelOrder(groupSrc),groupRows=dashboardSortRows([...groups].map(([label,g])=>({label,g,__freq:g.units})),"auto",groupOrder),table=`<div class="dash-table-wrap"><table class="dash-table compact"><thead><tr><th>${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],"Ventilation"))}</th>${codes.map(c=>`<th>${escapeHtml(srcLabels.get(c)||c)}</th>`).join("")}</tr></thead><tbody>${groupRows.map(r=>`<tr><td>${escapeHtml(r.label)}</td>${codes.map(c=>{const n=r.g.counts.get(c)||0;return `<td>${stats.has("count")?n:""}${stats.has("percent")&&r.g.units?` (${(100*n/r.g.units).toFixed(1)} %)`:""}</td>`}).join("")}</tr>`).join("")}</tbody></table></div>`,graph=chart==="none"?"":groupRows.map(r=>`<div class="indicator-subgroup"><strong>${escapeHtml(r.label)}</strong>${chart==="pie"?indicatorPie(codes.map(c=>({label:srcLabels.get(c)||c,n:r.g.counts.get(c)||0})).filter(x=>x.n),r.g.total):indicatorBar(codes.map(c=>({label:srcLabels.get(c)||c,n:r.g.counts.get(c)||0})).filter(x=>x.n),r.g.units,stats.has("percent"))}</div>`).join("");return `<div class="indicator-card"><h4>${escapeHtml(title)} — par ${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],codeOf(groupSrc.Question_Code)))}</h4>${graph}${table}</div>`}const total=rows.reduce((a,r)=>a+(r.count||0),0),items=rows.map(r=>({label:r.label,n:r.count||0}));const graph=chart==="pie"?indicatorPie(items,total):chart==="bar"?indicatorBar(items,total,stats.has("percent")):"";return `<div class="indicator-card"><h4>${escapeHtml(title)} — par ${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],codeOf(groupSrc.Question_Code)))}</h4>${graph}<div>${items.map(x=>`<div>${escapeHtml(x.label)}${stats.has("count")?` : <strong>${x.n}</strong>`:""}${stats.has("percent")&&total?` (${(100*x.n/total).toFixed(1)} %)` : ""}</div>`).join("")}</div></div>`}const cols=[["count","Valeurs renseignées"],["sum","Somme"],["mean","Moyenne"],["median","Médiane"],["min","Minimum"],["max","Maximum"]].filter(([k])=>stats.has(k));const metric=cols.find(([k])=>k!=="count")?.[0]||cols[0]?.[0];const graph=chart==="bar"&&metric?indicatorBar(rows.filter(r=>Number.isFinite(r[metric])).map(r=>({label:r.label,n:r[metric]})),1,false):"";return `<div class="indicator-card"><h4>${escapeHtml(title)} — par ${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],codeOf(groupSrc.Question_Code)))}</h4>${graph}<div style="overflow:auto"><table style="width:100%;border-collapse:collapse"><thead><tr><th style="text-align:left;padding:6px">${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],"Groupe"))}</th>${cols.map(([,l])=>`<th style="text-align:right;padding:6px">${escapeHtml(l)}</th>`).join("")}</tr></thead><tbody>${rows.map(r=>`<tr><td style="padding:6px;border-top:1px solid #e5e7eb">${escapeHtml(r.label)}</td>${cols.map(([k])=>`<td style="text-align:right;padding:6px;border-top:1px solid #e5e7eb">${r[k]===undefined?"":(typeof r[k]==="number"&&!Number.isInteger(r[k])?r[k].toLocaleString(undefined,{maximumFractionDigits:2}):escapeHtml(String(r[k])))}</td>`).join("")}</tr>`).join("")}<tr style="font-weight:700"><td style="padding:6px;border-top:2px solid #cbd5e1">Total</td>${cols.map(([k])=>{const all=pairs.map(([,v])=>v),nums=all.map(Number).filter(Number.isFinite).sort((a,b)=>a-b);let v="";if(k==="count")v=nums.length;else if(k==="sum")v=nums.reduce((a,b)=>a+b,0);else if(k==="mean")v=nums.length?nums.reduce((a,b)=>a+b,0)/nums.length:"";else if(k==="median"&&nums.length){const m=Math.floor(nums.length/2);v=nums.length%2?nums[m]:(nums[m-1]+nums[m])/2}else if(k==="min"&&nums.length)v=nums[0];else if(k==="max"&&nums.length)v=nums[nums.length-1];return `<td style="text-align:right;padding:6px;border-top:2px solid #cbd5e1">${typeof v==="number"&&!Number.isInteger(v)?v.toLocaleString(undefined,{maximumFractionDigits:2}):escapeHtml(String(v))}</td>`}).join("")}</tr></tbody></table></div></div>`}

function indicatorCompositeBlock(q,id,hydrated){const group=indicatorConfig(q).__composites?.[id];if(!group||!Array.isArray(group.members))return "";const rows=[];let grand=0,any=false;for(const token of group.members){const isFiche=token.startsWith("fq:"),parts=token.split(":"),fc=isFiche?parts[1]:"",qc=isFiche?parts[2]:parts[1],questions=state.definition?.questions||[],src=questions.find(x=>String(codeOf(x.Question_Code))===String(qc));if(!src)continue;const ft=isFiche?indicatorFicheType(fc):null;let total=0,count=0;for(const h of hydrated){const values=isFiche?(h.fiches?.[fc]||[]).map(f=>f.answers?.[qc]):[h.principalAnswers?.[qc]];for(const value of values){if(value===null||value===undefined||String(value).trim()==="")continue;const n=Number(String(value).replace(/\s/g,"").replace(",","."));if(Number.isFinite(n)){total+=n;count++}}}if(count){grand+=total;any=true}const labelText=String(group.labels?.[token]||"").trim()||(ft?`${first(ft,["Libelle_singulier","Libellé_singulier","Libelle","Nom"],fc)} — `:"")+first(src,["Libelle","Libellé","Titre"],qc);rows.push(`<tr><td style="padding:7px;border-bottom:1px solid #e5e7eb">${escapeHtml(labelText)}</td><td style="padding:7px;text-align:right;border-bottom:1px solid #e5e7eb">${count?escapeHtml(total.toLocaleString("fr-FR",{maximumFractionDigits:2})):"—"}</td></tr>`)}const sum=group.sum?`<tr><th style="padding:9px;text-align:left">Total</th><th style="padding:9px;text-align:right">${any?escapeHtml(grand.toLocaleString("fr-FR",{maximumFractionDigits:2})):"—"}</th></tr>`:"";return `<div class="indicator-card"><h4>${escapeHtml(group.title||"Indicateur regroupé")}</h4><table style="width:100%;border-collapse:collapse"><thead><tr><th style="text-align:left">Montant / variable</th><th style="text-align:right">Somme</th></tr></thead><tbody>${rows.join("")}${sum}</tbody></table></div>`}
function renderIndicators(q){const tokens=indicatorQuestionCodes(q),hydrated=indicatorHydratedResponses(),title=first(q,["Libelle","Libellé","Titre"],"Indicateurs"),blocks=[];if(!indicatorHasCampaign())return `<section class="content-indicators" id="indicator-${escapeHtml(codeOf(q.Question_Code))}" data-display-block="${escapeHtml(codeOf(q.Question_Code))}"><h3 style="${escapeHtml(labelStyle(q))}">📊 ${escapeHtml(title)}</h3><div class="help">Aucune campagne n’est identifiable dans cet aperçu. Les indicateurs ne mélangent pas automatiquement les données de plusieurs campagnes. Ouvrez un lien de campagne pour afficher ses résultats.</div></section>`;for(const raw of tokens){if(raw.startsWith("g:")){const html=indicatorCompositeBlock(q,raw.slice(2),hydrated);if(html)blocks.push(html);continue}let kind="q",typeCode="",qc=raw;if(raw.startsWith("f:")){kind="f";typeCode=raw.slice(2)}else if(raw.startsWith("fq:")){kind="fq";const rest=raw.slice(3),i=rest.indexOf(":");if(i<0)continue;typeCode=rest.slice(0,i);qc=rest.slice(i+1)}else if(raw.startsWith("q:"))qc=raw.slice(2);const cfg=indicatorSourceConfig(q,raw,kind);if(kind==="f"){const ft=indicatorFicheType(typeCode);if(!ft)continue;const counts=hydrated.map(h=>(h.fiches?.[typeCode]||[]).length),total=counts.reduce((a,b)=>a+b,0),withAny=counts.filter(n=>n>0).length,parts=[];if(cfg.stats.has("total"))parts.push([resolveRefCode(ft.Parent_Code,state.definition?.ficheTypes||[],"TypeFiche_Code")?"Nombre total de sous-fiches":"Nombre total de fiches",total]);if(cfg.stats.has("withAny"))parts.push(["Répondants avec au moins une fiche",withAny]);if(counts.length&&cfg.stats.has("mean"))parts.push(["Nombre moyen de fiches par répondant",total/counts.length]);if(counts.length&&cfg.stats.has("min"))parts.push(["Nombre minimum de fiches par répondant",Math.min(...counts)]);if(counts.length&&cfg.stats.has("max"))parts.push(["Nombre maximum de fiches par répondant",Math.max(...counts)]);const ficheTitle=first(ft,["Libelle_pluriel","Libellé_pluriel","Libelle_singulier","Libellé_singulier","Libelle","Nom"],typeCode);if(cfg.groupBy){const spec=indicatorFicheGroupSpec(cfg.groupBy,typeCode),groupSrc=spec?.kind==="main"?(state.definition?.questions||[]).find(x=>String(codeOf(x.Question_Code))===String(spec.questionCode)&&!resolveRefCode(x.TypeFiche_Code,state.definition?.ficheTypes||[],"TypeFiche_Code")):spec?indicatorFicheQuestion(spec.questionCode,spec.typeCode):null;if(groupSrc){const pairs=hydrated.flatMap(h=>indicatorFicheCountGroupData(h,typeCode,spec));blocks.push(indicatorFicheCountCrossBlock(ft,groupSrc,pairs,cfg.stats,ficheTitle));continue}}blocks.push(`<div class="indicator-card"><h4>${escapeHtml(ficheTitle)}</h4>${indicatorKpis(parts)}</div>`);continue}let src,vals,pairs=[];if(kind==="fq"){src=indicatorFicheQuestion(qc,typeCode);if(!src)continue;const rows=hydrated.flatMap(h=>(h.fiches?.[typeCode]||[]));vals=rows.map(f=>f.answers?.[qc]).filter(v=>v!==undefined&&v!==null&&v!==""&&!(Array.isArray(v)&&!v.length));if(cfg.groupBy)pairs=rows.map(f=>[f.answers?.[cfg.groupBy],f.answers?.[qc]])}else{src=(state.definition?.questions||[]).find(x=>String(codeOf(x.Question_Code))===String(qc)&&!resolveRefCode(x.TypeFiche_Code,state.definition?.ficheTypes||[],"TypeFiche_Code"));if(!src)continue;vals=hydrated.map(h=>h.principalAnswers?.[qc]).filter(v=>v!==undefined&&v!==null&&v!==""&&!(Array.isArray(v)&&!v.length));if(cfg.groupBy)pairs=hydrated.map(h=>[h.principalAnswers?.[cfg.groupBy],h.principalAnswers?.[qc]])}const ft=kind==="fq"?indicatorFicheType(typeCode):null,labelText=`${kind==="fq"&&ft?`${first(ft,["Libelle_singulier","Libellé_singulier","Libelle","Nom"],typeCode)} — `:""}${first(src,["Libelle","Libellé","Titre"],qc)}`;if(cfg.groupBy){const groupSrc=kind==="fq"?indicatorFicheQuestion(cfg.groupBy,typeCode):(state.definition?.questions||[]).find(x=>String(codeOf(x.Question_Code))===String(cfg.groupBy)&&!resolveRefCode(x.TypeFiche_Code,state.definition?.ficheTypes||[],"TypeFiche_Code"));if(groupSrc){blocks.push(indicatorCrossBlock(src,groupSrc,pairs,cfg.stats,cfg.chart,labelText));continue}}blocks.push(indicatorNumeric(src)?indicatorNumericBlock(vals,cfg.stats,labelText):indicatorCategoricalBlock(src,vals,cfg.stats,cfg.chart,labelText))}return `<section class="content-indicators" id="indicator-${escapeHtml(codeOf(q.Question_Code))}" data-display-block="${escapeHtml(codeOf(q.Question_Code))}"><h3 style="${escapeHtml(labelStyle(q))}">📊 ${escapeHtml(title)}</h3><div style="display:grid;gap:14px">${blocks.join("")||'<div class="help">Aucune donnée disponible pour les indicateurs sélectionnés dans cette campagne.</div>'}</div></section>`}

function configuredIndicatorBlocks(){return (state.definition?.questions||[]).filter(q=>String(first(q,["Type_question","Type_reponse","Type","Format"],"")).trim().toLowerCase()==="indicateurs"&&active(q))}
function responseLabel(h,i){const r=h.response||{};const c=state.campaigns.find(x=>sameRef(r.Campagne_Code,x,"Campagne_Code"));return String(c?.Valeur_personnalisation_Libelle||c?.Valeur_personnalisation||r.Nom_repondant||r.Repondant||`Réponse ${i+1}`)}
function scalarDisplay(v,q){if(Array.isArray(v))return v.map(x=>indicatorGroupLabel(q,x)).join(", ");if(v==null||v==="")return"—";return indicatorNumeric(q)?String(v):indicatorGroupLabel(q,v)}
function selectedTokens(){const out=[];for(const b of configuredIndicatorBlocks())for(const t of indicatorQuestionCodes(b))if(!out.includes(t))out.push(t);return out}
function tokenTitle(t){if(t.startsWith("f:")){const f=indicatorFicheType(t.slice(2));return f?`Nb ${ficheLabel(f)}`:t}if(t.startsWith("fq:")){const r=t.slice(3),i=r.indexOf(":"),fc=r.slice(0,i),qc=r.slice(i+1),q=indicatorFicheQuestion(qc,fc);return q?questionLabel(q):t}const qc=t.startsWith("q:")?t.slice(2):t,q=(state.definition?.questions||[]).find(x=>codeOf(x.Question_Code)===qc);return q?questionLabel(q):t}
function responseTokenValue(h,t){if(t.startsWith("f:"))return (h.fiches?.[t.slice(2)]||[]).length;if(t.startsWith("fq:")){const r=t.slice(3),i=r.indexOf(":"),fc=r.slice(0,i),qc=r.slice(i+1),q=indicatorFicheQuestion(qc,fc),vals=(h.fiches?.[fc]||[]).map(x=>x.answers?.[qc]).filter(v=>v!==undefined&&v!==null&&v!=="");if(!vals.length)return"—";if(q&&indicatorNumeric(q))return vals.map(Number).filter(Number.isFinite).reduce((a,b)=>a+b,0);return [...new Set(vals.flatMap(v=>Array.isArray(v)?v:[v]).map(v=>indicatorGroupLabel(q,v)))].join(", ")}const qc=t.startsWith("q:")?t.slice(2):t,q=(state.definition?.questions||[]).find(x=>codeOf(x.Question_Code)===qc);return scalarDisplay(h.principalAnswers?.[qc],q)}
function renderHeader(){const d=state.dashboard,c=state.campaigns[0],sharedView=state.mode==="view";return `<div class="dash-head"><div><h1>${escapeHtml(d?.Nom||"Tableau de bord")}</h1><div class="muted">${escapeHtml(c?.Nom||"Campagne")}${sharedView?"":` · ${escapeHtml(responseScopeLabel())}`}</div></div><div class="dashboard-view-actions">${sharedView?"":responseScopeControl()}${dashboardPeriodControl()}<button type="button" data-print-current>Imprimer / PDF cet onglet</button><button type="button" data-print-all>Imprimer / PDF tout le Dashboard</button><button type="button" data-export-dashboard>Exporter Excel (.xlsx)</button></div></div>`}
function renderGlobal(){const blocks=configuredIndicatorBlocks();return `<div class="dash-kpis"><div class="dash-kpi"><span>Réponses</span><strong>${state.responses.length}</strong></div><div class="dash-kpi"><span>Blocs d’indicateurs</span><strong>${blocks.length}</strong></div></div><div class="dash-grid" style="margin-top:14px">${blocks.map(renderIndicators).join("")||'<div class="dash-card">Aucun bloc Indicateurs n’est configuré dans cette version.</div>'}</div>`}
// Pour les questionnaires permanents, distinguer activité de saisie et validation globale.
function periodActivityLabel(h){
 if(!state.periodCode)return String(h.response?.Statut||"—");
 const answers=h.principalAnswers||{};
 const hasPrincipal=Object.values(answers).some(v=>v!==null&&v!==undefined&&String(v).trim()!=="");
 const hasFiches=Object.values(h.fiches||{}).some(rows=>Array.isArray(rows)&&rows.some(f=>String(f.periodeCode||"")===state.periodCode));
 return hasPrincipal||hasFiches?"Saisie enregistrée":"Aucune saisie";
}
function renderParticipants(){const tokens=selectedTokens();return `<div class="dash-table-wrap"><table class="dash-table"><thead><tr><th>Répondant</th><th>Statut</th>${tokens.map(t=>`<th>${escapeHtml(tokenTitle(t))}</th>`).join("")}</tr></thead><tbody>${state.hydrated.map((h,i)=>`<tr data-response="${i}"><td><strong>${escapeHtml(responseLabel(h,i))}</strong></td><td>${escapeHtml(periodActivityLabel(h))}</td>${tokens.map(t=>`<td>${escapeHtml(String(responseTokenValue(h,t)))}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`}
function renderDetail(i){const h=state.hydrated[i];if(!h)return"";const main=(state.definition?.questions||[]).filter(q=>active(q)&&!resolveRefCode(q.TypeFiche_Code,state.definition?.ficheTypes||[],"TypeFiche_Code")&&!['description','sommaire','indicateurs','tableau_donnees'].includes(String(first(q,["Type_question","Type"],"")).toLowerCase()));const ficheCards=(state.definition?.ficheTypes||[]).map(ft=>{const fc=codeOf(ft.TypeFiche_Code),rows=h.fiches?.[fc]||[];if(!rows.length)return"";return `<div class="dash-card"><h3>${escapeHtml(ficheLabel(ft))} (${rows.length})</h3>${rows.map((r,n)=>`<div style="margin:10px 0;padding-top:8px;border-top:1px solid #eee">${!String(ft.Prefixe_identifiant??"").trim() && !ft.Masquer_identifiant?`<strong>#${n+1}</strong>`:ficheIdentifier(ft,n,{subfiche:Boolean(resolveRefCode(ft.Parent_Code,state.definition?.ficheTypes||[],"TypeFiche_Code"))})?`<strong>${escapeHtml(ficheIdentifier(ft,n,{subfiche:Boolean(resolveRefCode(ft.Parent_Code,state.definition?.ficheTypes||[],"TypeFiche_Code"))}))}</strong>`:""}${(state.definition.questions||[]).filter(q=>resolveRefCode(q.TypeFiche_Code,state.definition.ficheTypes,"TypeFiche_Code")===fc).map(q=>`<div class="answer-row"><strong>${escapeHtml(questionLabel(q))}</strong>${escapeHtml(scalarDisplay(r.answers?.[codeOf(q.Question_Code)],q))}</div>`).join("")}</div>`).join("")}</div>`}).join("");return `<button class="back-btn" data-back>← Retour aux répondants</button><h2>${escapeHtml(responseLabel(h,i))}</h2><div class="participant-detail-grid"><div class="dash-card"><h3>Réponse principale</h3>${main.map(q=>`<div class="answer-row"><strong>${escapeHtml(questionLabel(q))}</strong>${escapeHtml(scalarDisplay(h.principalAnswers?.[codeOf(q.Question_Code)],q))}</div>`).join("")}</div>${ficheCards}</div>`}
// Export Excel natif : nombres réels, caractères Unicode et bordures (aucune requête externe).
function dashboardExcelNumber(value){
 const raw=String(value??'').trim();
 if(!raw||/^0\d/.test(raw)||/[\n\r]/.test(raw))return null;
 const clean=raw.replace(/[\u00a0\u202f\u2009\u2007\u2008\s]/g,'').replace(/\u2212/g,'-').replace(/[€$£]/g,'');
 if(!/^[+-]?(?:\d+(?:[.,]\d+)?|[.,]\d+)$/.test(clean))return null;
 if(clean.includes(',')&&clean.includes('.'))return null;
 const n=Number(clean.replace(',','.'));return Number.isFinite(n)?n:null;
}
function dashboardExcelXml(value){return String(value??'').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;')}
function dashboardExcelColumn(n){let s='';for(let i=n+1;i;i=Math.floor((i-1)/26))s=String.fromCharCode(65+(i-1)%26)+s;return s}
function dashboardExcelChartRows(chart){
 if(chart.classList.contains('indicator-bars'))return [...chart.children].map(line=>{
  const label=line.querySelector(':scope > span:first-child')?.textContent?.trim()||'';
  const raw=line.querySelector(':scope > strong:last-child')?.textContent?.trim()||'';
  const number=dashboardExcelNumber(raw.replace(/\s*\([^)]*\)\s*$/,''));
  return label&&number!==null?[label,number]:null;
 }).filter(Boolean);
 if(chart.classList.contains('indicator-pie')){
  const legend=chart.children[1];if(!legend)return [];
  return [...legend.children].map(line=>{
   const text=line.textContent?.trim()||'',label=text.split(/\s+[—–]\s+/)[0]||'',number=dashboardExcelNumber(line.querySelector('strong')?.textContent);
   return label&&number!==null?[label,number]:null;
  }).filter(Boolean);
 }
 return [];
}
// Certains tableaux placent « Total général » dans le tbody sans classe CSS particulière.
// Ne pas se fier uniquement à <tfoot> : identifier le libellé de la première cellule.
function dashboardExcelIsTotalRow(cells){
 const label=String(cells?.[0]??'').replace(/[\u00a0\u202f]/g,' ').replace(/\s+/g,' ').trim();
 return /^total(?: général)?$/i.test(label);
}
function dashboardExcelCollect(){
 const sheets=[],root=document.querySelector('#root'),panels=[...root.querySelectorAll('[data-view-tab-panel]')];
 const targets=panels.length?panels:[root];
 const used=new Set();
 for(let pi=0;pi<targets.length;pi++){
  const panel=targets[pi],tabId=panel.dataset?.viewTabPanel||'';
  // Les réponses individuelles disposent de leur export PDF dédié.
  const tabButton=tabId?root.querySelector(`[data-view-tab="${CSS.escape(tabId)}"]`):null;
  const title=tabButton?.textContent?.trim()||`Onglet ${pi+1}`;
  if(/r[eé]ponses individuelles/i.test(title))continue;
  let name=title.replace(/[\\/*?:\[\]]/g,' ').trim().slice(0,31)||`Onglet ${pi+1}`;
  let suffix=2,original=name;
  while(used.has(name.toLowerCase()))name=original.slice(0,31-String(suffix).length-1)+' '+suffix++;
  used.add(name.toLowerCase());
  const rows=[],push=(cells,kind='data')=>rows.push({cells:[...cells],kind});
  push([state.dashboard?.Nom||'Tableau de bord'],'title');
  push([title],'section');
  push([]);
  panel.querySelectorAll('.dash-kpi').forEach(k=>push([k.querySelector('span')?.textContent?.trim()||'Indicateur',k.querySelector('strong')?.textContent?.trim()||''],'metadata'));
  const cards=[...panel.querySelectorAll('.indicator-card,.dash-card,.dashboard-configured-block,.dashboard-comparison-results')].filter(el=>!el.parentElement?.closest('.indicator-card,.dash-card,.dashboard-configured-block,.dashboard-comparison-results'));
  const sections=cards.length?cards:[panel];
  for(const card of sections){
   const heading=card.querySelector('h3,h4,h2')?.textContent?.trim();if(heading)push([heading],'section');
   // Les graphiques avec tableau affiché exportent les valeurs du tableau (pas deux fois les mêmes données).
   const tables=[...card.querySelectorAll('table')];
   for(const table of tables){
    for(const tr of table.rows){
     const cells=[...tr.cells].map(td=>td.textContent.trim());
     push(cells,tr.closest('thead')?'header':tr.closest('tfoot')||tr.classList.contains('dash-total-row')||dashboardExcelIsTotalRow(cells)?'total':'data');
    }
    push([]);
   }
   const metricTables=[...card.querySelectorAll('.metric-table')];
   for(const table of metricTables){
    push(['Modalité','Valeur'],'header');
    for(const line of table.children)push([...line.children].map(x=>x.textContent.trim()));
    push([]);
   }
   // Les blocs en mode graphique seulement n'ont aucune table : extraire directement les nombres du graphique.
   for(const chart of card.querySelectorAll('.indicator-chart')){
    const section=chart.closest('.indicator-part,.indicator-subgroup')||card;
    if(section.querySelector('table,.metric-table'))continue;
    const data=dashboardExcelChartRows(chart);
    if(!data.length)continue;
    const subtitle=chart.closest('.indicator-subgroup')?.querySelector(':scope > strong')?.textContent?.trim()||chart.closest('.indicator-part')?.querySelector('h4')?.textContent?.trim();
    if(subtitle)push([subtitle],'section');
    push(['Modalité','Effectif'],'header');data.forEach(row=>push(row));push([]);
   }
   // Indicateurs clés sans tableau.
   if(!tables.length&&!metricTables.length){
    for(const k of card.querySelectorAll('.indicator-part small')){
     const value=k.nextElementSibling?.textContent?.trim();if(value)push([k.textContent.trim(),value]);
    }
   }
   push([]);
  }
  sheets.push({name,rows});
 }
 return sheets;
}
async function exportDashboardData(){
 try{
  if(typeof JSZip==='undefined')throw new Error('Bibliothèque ZIP indisponible');
  const sheets=dashboardExcelCollect();
  if(!sheets.length)throw new Error('Aucun onglet statistique à exporter');
  const zip=new JSZip();
  const types=['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">','<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>','<Default Extension="xml" ContentType="application/xml"/>','<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>','<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'];
  sheets.forEach((_,i)=>types.push(`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`));
  zip.file('[Content_Types].xml',types.join('')+'</Types>');
  zip.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  const sheetEntries=sheets.map((s,i)=>`<sheet name="${dashboardExcelXml(s.name)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('');
  zip.file('xl/workbook.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheetEntries}</sheets></workbook>`);
  const rels=sheets.map((_,i)=>`<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('');
  zip.file('xl/_rels/workbook.xml.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}<Relationship Id="rId${sheets.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
  // Style 0 : standard ; 1 : titre ; 2 : section ; 3 : en-tête ; 4 : données bordées ; 5 : total.
  zip.file('xl/styles.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="12"/><color rgb="FF17324D"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEDF3FA"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF264B70"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFBCC9D5"/></left><right style="thin"><color rgb="FFBCC9D5"/></right><top style="thin"><color rgb="FFBCC9D5"/></top><bottom style="thin"><color rgb="FFBCC9D5"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyBorder="1" applyFill="1" applyFont="1"/></cellXfs></styleSheet>');
  for(let si=0;si<sheets.length;si++){
   const sheet=sheets[si],width=Math.max(2,...sheet.rows.map(r=>r.cells.length)),columns=Array.from({length:Math.min(width,32)},(_,c)=>`<col min="${c+1}" max="${c+1}" width="${c===0?43:23}" customWidth="1"/>`).join('');
   const rowXml=sheet.rows.map((row,ri)=>{
    const style=row.kind==='title'?1:row.kind==='section'?2:row.kind==='header'?3:row.kind==='total'?5:4;
    const cells=row.cells.map((val,ci)=>{
     const ref=dashboardExcelColumn(ci)+(ri+1),str=String(val??'');
     const num=dashboardExcelNumber(str);
     if(num!==null&&row.kind!=='title'&&row.kind!=='section'&&row.kind!=='header')return `<c r="${ref}" s="${style}"><v>${num}</v></c>`;
     return `<c r="${ref}" s="${style}" t="inlineStr"><is><t xml:space="preserve">${dashboardExcelXml(str)}</t></is></c>`;
    }).join('');
    // Les en-têtes longs passent sur plusieurs lignes, sans élargir les colonnes.
    // La hauteur est calculée sur les largeurs fixes de l'export (43 et 23 caractères).
    const headerHeight=row.kind==='header'?Math.min(105,Math.max(24,15*Math.max(1,...row.cells.map((value,ci)=>{
     const charsPerLine=ci===0?37:19;
     return String(value??'').split(/\r?\n/).reduce((count,line)=>count+Math.max(1,Math.ceil(line.length/charsPerLine)),0);
    })))):null;
    return `<row r="${ri+1}"${headerHeight!==null?` ht="${headerHeight}" customHeight="1"`:''}>${cells}</row>`;
   }).join('');
   zip.file(`xl/worksheets/sheet${si+1}.xml`,`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="16"/><cols>${columns}</cols><sheetData>${rowXml}</sheetData></worksheet>`);
  }
  const blob=await zip.generateAsync({type:'blob',compression:'DEFLATE'}),url=URL.createObjectURL(blob),a=document.createElement('a');
  const name=String(state.dashboard?.Nom||'dashboard').replace(/[<>:"/\\|?*]+/g,'_').trim()||'dashboard';
  a.href=url;a.download=`${name}.xlsx`;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);
 }catch(err){console.error('Export Excel du Dashboard',err);alert(`Export Excel impossible : ${err.message||err}`)}
}
function printDashboard(all=false){document.body.classList.toggle('dashboard-print-all',all);const done=()=>{document.body.classList.remove('dashboard-print-all');window.removeEventListener('afterprint',done)};window.addEventListener('afterprint',done);window.print()}
function bind(){bindResponseScope();bindComparison();document.querySelector('[data-dashboard-period]')?.addEventListener('change',async e=>{state.periodCode=String(e.target.value||'');state.compareEnabled=false;state.selected=null;try{await loadViewer(String(state.dashboard?.id||''))}catch(err){document.querySelector('#status').innerHTML=`<div class="status-error">${escapeHtml(err?.message||err)}</div>`}});document.querySelector('[data-print-current]')?.addEventListener('click',()=>printDashboard(false));document.querySelector('[data-print-all]')?.addEventListener('click',()=>printDashboard(true));document.querySelector('[data-export-dashboard]')?.addEventListener('click',exportDashboardData);document.querySelectorAll('[data-response]').forEach(r=>r.onclick=()=>{state.selected=Number(r.dataset.response);render()});document.querySelector('[data-back]')?.addEventListener('click',()=>{state.selected=null;render()})}
function render(){const root=document.querySelector('#root');const periodNote=state.periodCode&&!state.responses.length
 ? '<div class="status-info" role="status">Aucune réponse enregistrée n’a été trouvée pour cette période dans la campagne et le périmètre sélectionnés.</div>'
 : "";root.innerHTML=renderHeader()+comparisonOptions()+(state.compareEnabled?'':periodNote)+(state.selected!=null?renderDetail(state.selected):state.compareEnabled?comparisonRender():renderGlobal());bind()}
function renderDashboardChooser(rows){const root=document.querySelector('#root');root.innerHTML=`<div class="dash-head"><div><h1>Choisir un tableau de bord</h1><div class="muted">Plusieurs tableaux de bord sont disponibles. Sélectionnez celui que vous souhaitez consulter.</div></div></div><div class="dash-grid" style="margin-top:14px">${rows.map(d=>`<button type="button" class="dash-card" data-dashboard-choice="${escapeHtml(String(d.id))}" style="text-align:left;cursor:pointer"><h3>${escapeHtml(d.Nom||d.Dashboard_Code||`Dashboard ${d.id}`)}</h3><div class="muted">Ouvrir ce tableau de bord</div></button>`).join("")}</div>`;root.querySelectorAll('[data-dashboard-choice]').forEach(btn=>btn.addEventListener('click',async()=>{try{document.querySelector('#status').innerHTML='<div class="status-info">Chargement du tableau de bord…</div>';await loadViewer(String(btn.dataset.dashboardChoice||""))}catch(e){document.querySelector('#status').innerHTML=`<div class="status-error">${escapeHtml(e?.message||e)}</div>`}}))}
async function loadViewer(selectedDashboardId="",tokenOverride="",strictShared=false){const loaded={};for(const t of TABLES){if(t==="DASHBOARDS")loaded[t]=await fetchDashboardTable();else if(t==="PERIODES_QUESTIONNAIRE"||t==="QUESTIONNAIRES"||t==="PAGES"||t==="SECTIONS"){try{loaded[t]=await fetch(t)}catch{loaded[t]=[]}}else loaded[t]=await fetch(t)}state.loaded=loaded;const token=String(tokenOverride||param('Dashboard_')||"").trim(),availableDashboards=loaded.DASHBOARDS.filter(active);if(state.mode==="view"&&availableDashboards.length===1){document.body.classList.add("dashboard-shared-mode");removeAdminModuleNav()}let d=selectedDashboardId?availableDashboards.find(x=>String(x.id)===String(selectedDashboardId)):token?availableDashboards.find(x=>String(x.Jeton_acces||x.Jeton_dashboard||"")===token):null;if(!d&&!token&&!strictShared&&availableDashboards.length===1)d=availableDashboards[0];if(!d&&!token&&!strictShared&&availableDashboards.length>1){document.body.classList.remove("dashboard-shared-mode");loadAdminModuleNav();state.dashboard=null;state.campaigns=[];state.definition=null;state.responses=[];state.hydrated=[];document.querySelector('#status').innerHTML='';renderDashboardChooser(availableDashboards);return false}if(!d)throw new Error(strictShared?'Ce lien de tableau de bord n’est plus valide ou le tableau de bord n’est plus accessible.':'Tableau de bord introuvable ou non autorisé.');if(state.periodDashboardId!==String(d.id)){state.periodCode="";state.compareEnabled=false;state.compareCodes=[];state.compareReference="";state.periodDashboardId=String(d.id)}state.dashboard=d;const campaignRaw=codeOf(d.Campagne_Code);const directCampaign=loaded.CAMPAGNES.find(c=>dashboardCampaignAvailable(c)&&(String(c.id)===String(campaignRaw)||String(codeOf(c.Campagne_Code))===String(campaignRaw)));const groupRaw=directCampaign?campaignGroup(directCampaign):String(campaignRaw||"");state.campaigns=loaded.CAMPAGNES.filter(c=>dashboardCampaignAvailable(c)&&(campaignGroup(c)===groupRaw||String(c.id)===String(campaignRaw)||String(codeOf(c.Campagne_Code))===String(campaignRaw)));if(!state.campaigns.length)throw new Error('La campagne associée à ce tableau de bord est inaccessible. Vérifiez DASHBOARDS.Campagne_Code avec le Code campagne (groupe) affiché dans le Concepteur.');const vraw=codeOf(state.campaigns[0].Version_Code),version=loaded.VERSIONS_QUESTIONNAIRES.find(v=>String(v.id)===vraw||codeOf(v.Version_Code)===vraw);if(!version)throw new Error('Version du questionnaire inaccessible.');const vc=codeOf(version.Version_Code),byVersion=rows=>rows.filter(r=>!('Version_Code' in r)||resolveRefCode(r.Version_Code,loaded.VERSIONS_QUESTIONNAIRES,'Version_Code')===vc);state.definition={version,questions:byVersion(loaded.QUESTIONS).filter(active),ficheTypes:byVersion(loaded.TYPES_FICHES).filter(active),choices:loaded.CHOIX_QUESTIONS.filter(active),referentials:loaded.REFERENTIELS.filter(active),referentialValues:loaded.VALEURS_REFERENTIELS.filter(active),structures:loaded.STRUCTURES.filter(active),responses:loaded.REPONSES,responseElements:loaded.ELEMENTS_REPONSE,responseValues:loaded.VALEURS_REPONSE,responseSelections:loaded.SELECTIONS_REPONSE,matrixColumns:(loaded.COLONNES_MATRICE||[]).filter(active)};const ids=new Set(state.campaigns.flatMap(c=>[String(c.id),codeOf(c.Campagne_Code)]));state.responses=scopedCampaignResponses(ids);const tables={REPONSES:loaded.REPONSES,ELEMENTS_REPONSE:loaded.ELEMENTS_REPONSE,VALEURS_REPONSE:loaded.VALEURS_REPONSE,SELECTIONS_REPONSE:loaded.SELECTIONS_REPONSE};state.hydrated=state.responses.map(r=>hydrateResponse(tables,state.definition,codeOf(r.Reponse_Code)||String(r.id))).filter(h=>h.response);dashboardApplyPeriod();if(!dashboardPeriodSettings().comparison)state.compareEnabled=false;if(!state.compareCodes.length&&state.periods.length>=2)state.compareCodes=state.periods.slice(-2).map(p=>codeOf(p.Periode_Code));state.compareCodes=state.compareCodes.filter(code=>state.periods.some(p=>codeOf(p.Periode_Code)===code));if(!state.compareCodes.includes(state.compareReference))state.compareReference=state.compareCodes[0]||"";document.querySelector('#status').innerHTML='';render();return true}

function dashboardConfig(row){try{const x=JSON.parse(String(row?.Configuration_JSON||"{}"));return x&&typeof x==="object"&&!Array.isArray(x)?x:{blocks:[]}}catch{return{blocks:[]}}}
function dashboardGroupRows(rows){const m=new Map;for(const c of rows.filter(dashboardCampaignAvailable)){const g=campaignGroup(c);if(!g)continue;if(!m.has(g))m.set(g,[]);m.get(g).push(c)}return [...m].map(([code,rows])=>({code,rows,first:rows[0],name:String(first(rows[0],["Nom","Libelle","Libellé"],code))})).sort((a,b)=>a.name.localeCompare(b.name,"fr"))}
function uid(prefix){return `${prefix}_${Date.now().toString(36).toUpperCase()}_${Math.random().toString(36).slice(2,7).toUpperCase()}`}
async function ensureDashboardConfigColumn(){try{await grist.docApi.applyUserActions([["AddColumn","DASHBOARDS","Configuration_JSON",{type:"Text"}]])}catch(e){const m=String(e?.message||e).toLowerCase();if(!/exist|duplicate|already|column/.test(m))throw e}}
async function reloadDashboardRows(){state.loaded.DASHBOARDS=await fetchDashboardTable()}
function builderCampaignVersion(group){const c=group?.first;if(!c)return null;const raw=codeOf(c.Version_Code);return (state.loaded.VERSIONS_QUESTIONNAIRES||[]).find(v=>String(v.id)===String(raw)||String(codeOf(v.Version_Code))===String(raw))||null}
function versionQuestions(group){const v=builderCampaignVersion(group);if(!v)return[];const vc=codeOf(v.Version_Code);return (state.loaded.QUESTIONS||[]).filter(q=>active(q)&&resolveRefCode(q.Version_Code,state.loaded.VERSIONS_QUESTIONNAIRES||[],"Version_Code")===vc)}
function versionFicheTypes(group){const v=builderCampaignVersion(group);if(!v)return[];const vc=codeOf(v.Version_Code);return (state.loaded.TYPES_FICHES||[]).filter(f=>active(f)&&resolveRefCode(f.Version_Code,state.loaded.VERSIONS_QUESTIONNAIRES||[],"Version_Code")===vc)}
function builderIndicatorBlocks(group){return versionQuestions(group).filter(q=>String(first(q,["Type_question","Type_reponse","Type","Format"],"")).trim().toLowerCase()==="indicateurs")}
function builderRow(id){return (state.loaded.DASHBOARDS||[]).find(r=>String(r.id)===String(id))}
function questionnaireKeyFromCampaign(c){if(!c)return"";return resolveRefCode(c.Questionnaire_Code,state.loaded.QUESTIONNAIRES||[],"Questionnaire_Code")||codeOf(c.Questionnaire_Code)}
function dashboardAssociatedCampaignRows(d){const raw=String(d?.Campagne_Code||"").trim();if(!raw)return[];return (state.loaded.CAMPAGNES||[]).filter(c=>campaignGroup(c)===raw||String(c.id)===raw||String(codeOf(c.Campagne_Code))===raw)}
function dashboardAssociatedQuestionnaireKey(d){const rows=dashboardAssociatedCampaignRows(d);return questionnaireKeyFromCampaign(rows[0])}
function reassignableCampaignGroups(d){const qk=dashboardAssociatedQuestionnaireKey(d);const groups=dashboardGroupRows(state.loaded.CAMPAGNES||[]);if(!qk)return groups;return groups.filter(g=>questionnaireKeyFromCampaign(g.first)===qk)}
async function reassignBuilderDashboardCampaign(){const sel=document.querySelector('#builder-dashboard');if(!sel||sel.value==='new'){alert('Sélectionnez d’abord un Dashboard existant.');return}const d=builderRow(sel.value);if(!d)return;const groups=reassignableCampaignGroups(d);if(!groups.length){alert('Aucune campagne disponible pour ce questionnaire.');return}const current=String(d.Campagne_Code||'');const options=groups.map((g,i)=>`${i+1}. ${g.name}${g.code===current?' (actuelle)':''}`).join('\n');const answer=prompt(`Réaffecter « ${d.Nom||d.Dashboard_Code||'ce Dashboard'} » à quelle campagne ?\n\n${options}\n\nSaisissez le numéro de la campagne.`);if(answer===null)return;const idx=Number(String(answer).trim())-1;if(!Number.isInteger(idx)||idx<0||idx>=groups.length){alert('Choix invalide.');return}const target=groups[idx];if(target.code===current){alert('Ce Dashboard est déjà associé à cette campagne.');return}const oldRows=dashboardAssociatedCampaignRows(d),oldVersion=oldRows[0]?resolveRefCode(oldRows[0].Version_Code,state.loaded.VERSIONS_QUESTIONNAIRES||[],"Version_Code"):"",newVersion=target.first?resolveRefCode(target.first.Version_Code,state.loaded.VERSIONS_QUESTIONNAIRES||[],"Version_Code"):"";let msg=`Réaffecter ce Dashboard à la campagne « ${target.name} » ?\n\nLa configuration du Dashboard (onglets, indicateurs, regroupements et mise en page) sera conservée.`;if(oldVersion&&newVersion&&oldVersion!==newVersion)msg+=`\n\nAttention : la nouvelle campagne utilise une autre version du questionnaire (${oldVersion} → ${newVersion}). Vérifiez ensuite que les variables utilisées par les indicateurs existent toujours.`;if(!confirm(msg))return;await grist.docApi.applyUserActions([["UpdateRecord","DASHBOARDS",d.id,{Campagne_Code:target.code}]]);await reloadDashboardRows();renderBuilder();const dashSel=document.querySelector('#builder-dashboard');if(dashSel){dashSel.value=String(d.id);dashSel.dispatchEvent(new Event('change'))}document.querySelector('#status').innerHTML='<div class="status-info">Campagne réaffectée. La configuration du Dashboard a été conservée.</div>';setTimeout(()=>document.querySelector('#status').innerHTML='',2600)}
// Dupliquer la configuration enregistrée d’un Dashboard sans reprendre son jeton ni son URL de partage.
// Les identifiants internes des blocs et regroupements restent locaux à chaque JSON : les conserver
// évite de casser les références croisées vers les regroupements dans la configuration copiée.
async function duplicateBuilderDashboard(){
 const sel=document.querySelector('#builder-dashboard');
 if(!sel||sel.value==='new')return alert('Sélectionnez d’abord un Dashboard existant.');
 const source=builderRow(sel.value);
 if(!source)return alert('Dashboard source introuvable.');
 const existingNames=new Set((state.loaded.DASHBOARDS||[]).map(r=>String(r.Nom||'').trim().toLocaleLowerCase('fr')));
 const base=String(source.Nom||'Dashboard').trim()+' (copie)';
 let name=base,number=2;
 while(existingNames.has(name.toLocaleLowerCase('fr')))name=`${base} ${number++}`;
 const entered=prompt('Nom du nouveau Dashboard :',name);
 if(entered===null)return;
 name=String(entered).trim();
 if(!name)return alert('Le nom ne peut pas être vide.');
 if(existingNames.has(name.toLocaleLowerCase('fr')))return alert('Ce nom est déjà utilisé. Choisissez un autre nom.');
 if(!confirm(`Dupliquer « ${source.Nom||'Dashboard'} » sous le nom « ${name} » ?\n\nLes onglets, indicateurs et regroupements seront copiés. Un nouveau lien sera généré. Les éventuelles modifications non enregistrées dans le formulaire ne seront pas copiées.`))return;
 const sourceConfig=dashboardConfig(source);
 const code=uid('DASH'),token=`Dashboard_${uid('ACCES').replace(/^ACCES_/,"")}`;
 const values={Dashboard_Code:code,Nom:name,Campagne_Code:String(source.Campagne_Code||''),Jeton_acces:token,URL_dashboard:shareUrlForToken(token),Configuration_JSON:JSON.stringify(sourceConfig),Actif:true,Date_creation:Date.now()/1000};
 await grist.docApi.applyUserActions([["AddRecord","DASHBOARDS",null,values]]);
 await reloadDashboardRows();
 renderBuilder();
 const copy=(state.loaded.DASHBOARDS||[]).find(r=>String(r.Dashboard_Code||'')===code);
 if(copy){rememberLastDashboard(copy);const choose=document.querySelector('#builder-dashboard');choose.value=String(copy.id);choose.dispatchEvent(new Event('change'))}
 document.querySelector('#status').innerHTML='<div class="status-info">Dashboard dupliqué : la copie dispose de son propre lien de consultation.</div>';
}
function usableQuestion(q){return !["description","sommaire","indicateurs","tableau_donnees"].includes(indicatorQuestionType(q))}
function dashboardQuestionLocation(q){const sections=state.loaded.SECTIONS||[],pages=state.loaded.PAGES||[],sc=resolveRefCode(q.Section_Code,sections,"Section_Code"),sec=sections.find(x=>String(codeOf(x.Section_Code))===String(sc)),pc=sec?resolveRefCode(sec.Page_Code,pages,"Page_Code"):"",page=pages.find(x=>String(codeOf(x.Page_Code))===String(pc));return [page?String(first(page,["Titre","Nom","Libelle","Page_Code"],"")):"",sec?String(first(sec,["Titre","Nom","Libelle","Section_Code"],"")):""].filter(Boolean).join(" › ")}
function dashboardSourceLabel(q){const loc=dashboardQuestionLocation(q);return `${loc?loc+" › ":""}${questionLabel(q)} (${codeOf(q.Question_Code)})`}
function sourceOptions(group){const qs=versionQuestions(group).filter(usableQuestion),fts=versionFicheTypes(group),out=[{token:"track:participants",label:"Suivi de campagne — Participants ciblés",kind:"tracking",metric:"participants"},{token:"track:respondents",label:"Suivi de campagne — Répondants",kind:"tracking",metric:"respondents"},{token:"track:nonrespondents",label:"Suivi de campagne — Non-répondants",kind:"tracking",metric:"nonrespondents"},{token:"track:inprogress",label:"Suivi de campagne — En cours / Brouillon",kind:"tracking",metric:"inprogress"},{token:"track:validated",label:"Suivi de campagne — Validés",kind:"tracking",metric:"validated"},{token:"track:responseRate",label:"Suivi de campagne — Taux de réponse",kind:"tracking",metric:"responseRate"},{token:"track:validationRate",label:"Suivi de campagne — Taux de validation",kind:"tracking",metric:"validationRate"}];for(const q of qs){const fc=resolveRefCode(q.TypeFiche_Code,fts,"TypeFiche_Code");const qc=codeOf(q.Question_Code);if(!qc)continue;out.push({token:fc?`fq:${fc}:${qc}`:`q:${qc}`,label:fc?`${ficheLabel(fts.find(f=>codeOf(f.TypeFiche_Code)===fc)||{})} — ${dashboardSourceLabel(q)}`:dashboardSourceLabel(q),q,kind:fc?"fq":"q",typeCode:fc})}for(const ft of fts){const fc=codeOf(ft.TypeFiche_Code);if(fc)out.push({token:`f:${fc}`,label:`Nombre de ${first(ft,["Libelle_pluriel","Libellé_pluriel","Libelle_singulier","Libellé_singulier","Libelle","Nom"],fc)}`,ft,kind:"f",typeCode:fc})}return out.sort((a,b)=>a.label.localeCompare(b.label,"fr"))}
function sourceByToken(group,token){return sourceOptions(group).find(x=>x.token===token)||null}
function ventilationOptions(group,sourceToken){const all=sourceOptions(group),src=all.find(x=>x.token===sourceToken);if(!src)return[];if(src.kind==="tracking")return[{token:"track:structure",label:"Structure / destinataire",kind:"trackingVent"}];const questions=all.filter(x=>x.kind==="q"||x.kind==="fq");if(src.kind==="q")return questions;if(src.kind==="fq")return questions.filter(x=>x.kind==="q"||x.typeCode===src.typeCode||indicatorIsDescendantFicheType(x.typeCode,src.typeCode)||indicatorIsDescendantFicheType(src.typeCode,x.typeCode));if(src.kind==="f")return questions.filter(x=>x.kind==="q"||(x.kind==="fq"&&(x.typeCode===src.typeCode||indicatorIsDescendantFicheType(x.typeCode,src.typeCode))));return[]}
function defaultStatsForSource(src){if(src?.kind==="tracking")return["value"];if(src?.kind==="f")return["total"];if(src?.q&&indicatorMatrixNumeric(src.q))return["count","mean"];if(src?.q&&indicatorMatrixText(src.q))return["count"];if(src?.q&&indicatorMatrixCategorical(src.q))return["count","percent"];if(src?.q&&indicatorNumeric(src.q))return["count","sum","mean"];if(src?.q&&indicatorTextual(src.q))return["count","distinct"];return["count","percent"]}
function statChoices(src){if(src?.kind==="f")return [["total","Nombre total"],["withAny","Répondants avec au moins une fiche"],["mean","Moyenne par répondant"],["min","Minimum"],["max","Maximum"]];if(src?.q&&indicatorMatrixNumeric(src.q))return [["count","Nombre de cellules renseignées"],["sum","Somme"],["mean","Moyenne"],["median","Médiane"],["min","Minimum"],["max","Maximum"]];if(src?.q&&indicatorMatrixText(src.q))return [["count","Nombre de cellules renseignées"],["distinct","Valeurs distinctes"]];if(src?.q&&indicatorMatrixCategorical(src.q))return [["count","Nombre de sélections"],["percent","% des lignes/réponses concernées"]];if(src?.q&&indicatorNumeric(src.q))return [["count","Nombre de valeurs"],["sum","Somme"],["mean","Moyenne"],["median","Médiane"],["min","Minimum"],["max","Maximum"]];if(src?.q&&indicatorTextual(src.q))return [["count","Nombre de réponses renseignées"],["distinct","Valeurs distinctes"]];if(src?.q&&indicatorMulti(src.q))return [["count","Nombre de sélections par modalité"],["percent","% des répondants/fiches ayant sélectionné la modalité"],["totalSelections","Nombre total de sélections"],["meanSelections","Sélections moyennes par répondant/fiche"]];return [["count","Nombre de réponses par modalité"],["percent","Pourcentage des réponses"]]}
function builderBlockFromElement(el,i){const type=el.dataset.blockType,b={id:el.dataset.blockId,type,order:i+1,title:el.querySelector('[data-block-title]')?.value||""};if(type==="text")b.text=el.querySelector('[data-block-text]')?.value||"";else if(type==="reuse"){b.indicatorCode=el.querySelector('[data-block-indicator]')?.value||"";b.display=el.querySelector('[data-block-display]')?.value||"inherit"}else if(type==="numeric_group"){b.numericMembers=[...el.querySelectorAll('[data-numeric-member]:checked')].map(input=>{const row=input.closest('[data-numeric-row]');return {token:input.value,label:row?.querySelector('[data-numeric-label]')?.value?.trim()||"",metric:row?.querySelector('[data-numeric-metric]')?.value||"",includeTotal:Boolean(row?.querySelector('[data-numeric-include-total]')?.checked)}});b.numericScope=el.querySelector('[data-numeric-scope]')?.value||"structure";b.numericView=el.querySelector('[data-numeric-view]')?.value||"detail";b.numericShowTotal=Boolean(el.querySelector('[data-numeric-total]')?.checked);b.numericGroupBy=el.querySelector('[data-numeric-group-by]')?.value||"";b.numericVentilationLabel=el.querySelector('[data-numeric-ventilation-label]')?.value||"";b.numericHideVentilationLabel=Boolean(el.querySelector('[data-numeric-hide-ventilation-label]')?.checked);b.numericShowGrandTotal=Boolean(el.querySelector('[data-numeric-grand-total]')?.checked);b.numericShowZeroRows=Boolean(el.querySelector('[data-numeric-show-zero-rows]')?.checked);b.numericSortOrder=el.querySelector('[data-numeric-sort-order]')?.value||"auto"}else if(type==="text_responses"){b.source=el.querySelector('[data-text-source]')?.value||"";b.textMode=el.querySelector('[data-text-mode]')?.value||"list";b.textLimit=el.querySelector('[data-text-limit]')?.value||"10";b.textShowStructure=Boolean(el.querySelector('[data-text-structure]')?.checked);b.textShowEmpty=Boolean(el.querySelector('[data-text-empty]')?.checked)}else if(type==="indicator"){b.source=el.querySelector('[data-source]')?.value||"";b.scope=el.querySelector('[data-scope]')?.value||"global";b.groupBy=el.querySelector('[data-group-by]')?.value||"";b.display=el.querySelector('[data-block-display]')?.value||"both";b.chart=el.querySelector('[data-chart]')?.value||"bar";b.globalLabel=el.querySelector('[data-global-label]')?.value||"";b.ventilationLabel=el.querySelector('[data-ventilation-label]')?.value||"";b.hideVentilationLabel=Boolean(el.querySelector('[data-hide-ventilation-label]')?.checked);b.showTotalRow=Boolean(el.querySelector('[data-show-total-row]')?.checked);b.showUnitColumn=Boolean(el.querySelector('[data-show-unit-column]')?.checked);b.unitColumnLabel=el.querySelector('[data-unit-column-label]')?.value||"";b.showEmptyGroups=Boolean(el.querySelector('[data-show-empty-groups]')?.checked);b.showPrecisions=Boolean(el.querySelector('[data-indicator-precisions]')?.checked);b.onlyNoDeclaration=Boolean(el.querySelector('[data-only-no-declaration]')?.checked);b.sortOrder=el.querySelector('[data-sort-order]')?.value||"auto";b.stats=[...el.querySelectorAll('[data-stat]:checked')].map(x=>x.value)}return b}
function normalizeDashboardTabs(config={}){if(Array.isArray(config.tabs)&&config.tabs.length)return config.tabs.map((t,i)=>({id:t.id||uid('TAB'),title:t.title||`Onglet ${i+1}`,order:t.order||i+1,blocks:Array.isArray(t.blocks)?t.blocks:[]}));return[{id:uid('TAB'),title:"Vue globale",order:1,blocks:Array.isArray(config.blocks)?config.blocks:[]}]}
function builderConfigFromForm(){const tabs=[...document.querySelectorAll('[data-dashboard-tab]')].map((tab,i)=>({id:tab.dataset.tabId,title:tab.querySelector('[data-tab-title]')?.value||`Onglet ${i+1}`,order:i+1,blocks:[...tab.querySelectorAll('[data-builder-block]')].map(builderBlockFromElement)}));return{version:4,groupings:builderGroupingsFromForm(),tabs,showIndividualResponses:Boolean(document.querySelector("#builder-individual-responses")?.checked),individualNoDeclarationRules:[...document.querySelectorAll("[data-no-declaration-rule]")].map(row=>({question:String(row.querySelector("[data-no-declaration-question]")?.value||""),choice:String(row.querySelector("[data-no-declaration-choice]")?.value||"")})).filter(rule=>rule.question&&rule.choice),individualDefaultFilter:String(document.querySelector("#builder-individual-default-filter")?.value||"all"),individualFicheLabel:String(document.querySelector("#builder-individual-fiche-label")?.value||"").trim(),individualIdentityMain:String(document.querySelector("#builder-individual-identity-main")?.value||""),individualIdentityDetail:String(document.querySelector("#builder-individual-identity-detail")?.value||""),periodSelectionEnabled:document.querySelector('#builder-period-selection')?.checked!==false,periodComparisonEnabled:document.querySelector('#builder-period-comparison')?.checked!==false,periodDefaultMode:String(document.querySelector('#builder-period-default-mode')?.value||'latest'),periodDefaultCode:String(document.querySelector('#builder-period-default-code')?.value||'')}}
function optionHtml(items,value,placeholder="— Sélectionner —"){return `<option value="">${placeholder}</option>${items.map(x=>`<option value="${escapeHtml(x.token??x.value)}" ${String(value||"")===String(x.token??x.value)?"selected":""}>${escapeHtml(x.label)}</option>`).join("")}`}
function defaultUnitColumnLabel(src,group){if(src?.kind==="tracking")return"Participants";if(src?.kind==="q")return"Répondants";if(src?.kind==="fq"){const ft=versionFicheTypes(group).find(f=>String(codeOf(f.TypeFiche_Code))===String(src.typeCode||""));return ft&&String(codeOf(ft.Parent_Code)||"").trim()?"Sous-fiches":"Fiches"}return"Unités"}
// Utiliser les mêmes ventilations que les autres indicateurs, et leurs regroupements enregistrés.
// Seules les ventilations compatibles avec toutes les questions sélectionnées sont proposées.
function numericGroupVentOptions(group,members,groupings=builderGroupingsFromForm()){
 const tokens=(members||[]).map(m=>typeof m==="string"?m:m?.token).filter(Boolean);
 const candidates=tokens.length?tokens:sourceOptions(group).filter(x=>(x.kind==="q"||x.kind==="fq")&&x.q&&indicatorNumeric(x.q)&&!indicatorMatrix(x.q)).map(x=>x.token);
 const shared=candidates.map(t=>new Set(ventilationOptions(group,t).map(x=>x.token)));
 const allowed=t=>shared.every(set=>set.has(t));
 const choices=sourceOptions(group).filter(x=>(x.kind==="q"||x.kind==="fq")&&allowed(x.token));
 const groupOpts=(groupings||[]).filter(g=>g.source&&allowed(g.source)&&g.groups?.length).map(g=>({token:`grp:${g.id}`,label:`Regroupement : ${g.name||'Sans nom'}`}));
 return [...choices,...groupOpts];
}
function refreshNumericGroupVentilations(){
 const group=builderCurrentGroup();
 document.querySelectorAll('[data-builder-block][data-block-type="numeric_group"]').forEach(el=>{
  const sel=el.querySelector('[data-numeric-group-by]');if(!sel)return;
  const current=sel.value;
  const members=[...el.querySelectorAll('[data-numeric-member]:checked')].map(x=>x.value);
  const options=numericGroupVentOptions(group,members);
  sel.innerHTML=optionHtml(options,current);
  if([...sel.options].some(x=>x.value===current))sel.value=current;
 });
}
function builderBlockHtml(b,group){const type=b.type||"text",id=b.id||uid('B'),head=type==="text"?"Texte":type==="respondents"?"Répondants":type==="reuse"?"Indicateur existant":type==="numeric_group"?"Indicateurs numériques regroupés":type==="text_responses"?"Réponses textuelles":"Indicateur Dashboard",summary=String(b.title||head),common=`<div class="builder-block-head"><strong>${head}</strong><div><button type="button" data-move-up>↑</button><button type="button" data-move-down>↓</button><button type="button" data-remove-block>Supprimer</button></div></div><label>Titre du bloc<input data-block-title value="${escapeHtml(b.title||"")}"></label>`;let body="";if(type==="respondents")body=`<div class="help">Affiche le nombre de réponses consolidées de la campagne.</div>`;else if(type==="text")body=`<label>Texte<textarea data-block-text rows="5">${escapeHtml(b.text||"")}</textarea></label>`;else if(type==="text_responses"){
 const choices=sourceOptions(group).filter(x=>(x.kind==="q"||x.kind==="fq")&&x.q&&indicatorTextual(x.q));
 body=`<div class="help">Affiche les textes des questions ouvertes, y compris les questions conditionnelles « Autre, précisez ». Les réponses suivent le périmètre et la période du Dashboard.</div><div class="builder-indicator-grid"><label>Question texte / précision<select data-text-source>${optionHtml(choices,b.source)}</select></label><label>Présentation<select data-text-mode><option value="list" ${!b.textMode||b.textMode==="list"?"selected":""}>Liste des réponses</option><option value="frequency" ${b.textMode==="frequency"?"selected":""}>Regrouper les réponses identiques</option><option value="table" ${b.textMode==="table"?"selected":""}>Tableau détaillé</option></select></label><label>Réponses visibles initialement<select data-text-limit>${["5","10","20","all"].map(v=>`<option value="${v}" ${String(b.textLimit||"10")===v?"selected":""}>${v==="all"?"Toutes":v}</option>`).join("")}</select></label></div><label class="check"><input type="checkbox" data-text-structure ${b.textShowStructure!==false?"checked":""}> Afficher la structure / le répondant</label><label class="check"><input type="checkbox" data-text-empty ${b.textShowEmpty===true?"checked":""}> Inclure les réponses vides</label><div class="help">Au-delà de la limite choisie, « Voir toutes les réponses » permet de déplier le reste. Dans un Dashboard partagé, les textes peuvent contenir des informations sensibles : vérifiez les autorisations.</div>`;
 }else if(type==="numeric_group"){const sources=sourceOptions(group).filter(x=>x.kind==="f"||((x.kind==="q"||x.kind==="fq")&&x.q&&!indicatorMatrix(x.q)));const chosen=new Map((b.numericMembers||[]).map(m=>[typeof m==="string"?m:m.token,m]));body=`<div class="help">Combinez des sommes numériques, des nombres de réponses et des nombres de fiches. Réorganisez les indicateurs avec les flèches. Seules les colonnes cochées « Total » seront additionnées ; évitez de mélanger euros et effectifs.</div><div class="builder-indicator-grid"><label>Présentation<select data-numeric-scope><option value="structure" ${b.numericScope!=="global"?"selected":""}>Par structure</option><option value="global" ${b.numericScope==="global"?"selected":""}>Synthèse globale (sans structure)</option><option value="ventilation" ${b.numericScope==="ventilation"?"selected":""}>Ventilation par variable ou regroupement</option></select></label><label>Valeurs affichées<select data-numeric-view><option value="detail" ${b.numericView!=="total"?"selected":""}>Détail des valeurs</option><option value="total" ${b.numericView==="total"?"selected":""}>Total uniquement</option></select></label><label>Ordre d’affichage<select data-numeric-sort-order><option value="auto" ${!b.numericSortOrder||b.numericSortOrder==="auto"?"selected":""}>Automatique (libellé A → Z)</option><option value="reverse" ${b.numericSortOrder==="reverse"?"selected":""}>Ordre inverse</option><option value="alpha_asc" ${b.numericSortOrder==="alpha_asc"?"selected":""}>Alphabétique A → Z</option><option value="alpha_desc" ${b.numericSortOrder==="alpha_desc"?"selected":""}>Alphabétique Z → A</option><option value="frequency_desc" ${b.numericSortOrder==="frequency_desc"?"selected":""}>Fréquence décroissante</option><option value="frequency_asc" ${b.numericSortOrder==="frequency_asc"?"selected":""}>Fréquence croissante</option><option value="value_asc" ${b.numericSortOrder==="value_asc"?"selected":""}>Valeur croissante</option><option value="value_desc" ${b.numericSortOrder==="value_desc"?"selected":""}>Valeur décroissante</option></select></label></div><label class="group-field"><span>Ventilation par</span><select data-numeric-group-by>${optionHtml(numericGroupVentOptions(group,b.numericMembers||[]),b.numericGroupBy||"")}</select></label><label>Libellé de la colonne de ventilation<input data-numeric-ventilation-label placeholder="Libellé automatique" value="${escapeHtml(b.numericVentilationLabel||"")}"></label><label class="check"><input type="checkbox" data-numeric-hide-ventilation-label ${b.numericHideVentilationLabel===true?"checked":""}> Ne pas afficher le libellé de la ventilation</label><label class="check"><input type="checkbox" data-numeric-total ${b.numericShowTotal!==false?"checked":""}> Ajouter une colonne Total des indicateurs sélectionnés</label><label class="check"><input type="checkbox" data-numeric-grand-total ${b.numericShowGrandTotal!==false?"checked":""}> Afficher le total général</label><label class="check"><input type="checkbox" data-numeric-show-zero-rows ${b.numericShowZeroRows===true?"checked":""}> Afficher les structures ou catégories dont toutes les valeurs sont à 0</label><div class="help">Pour une ventilation multisélection, un même montant peut être compté dans plusieurs catégories. Le total général ne déduplique pas les montants entre questions.</div><div class="help">Sélectionnez les variables, choisissez « Somme » ou « Nombre », leur libellé et leur contribution au total.</div><div class="dashboard-numeric-members" style="max-height:360px;overflow:auto;border:1px solid #e5e7eb;border-radius:8px;padding:6px 10px">${[...sources].sort((a,z)=>{const ia=(b.numericMembers||[]).findIndex(m=>(typeof m==="string"?m:m.token)===a.token),iz=(b.numericMembers||[]).findIndex(m=>(typeof m==="string"?m:m.token)===z.token);return ia>=0&&iz>=0?ia-iz:ia>=0?-1:iz>=0?1:0}).map(x=>{const selected=chosen.get(x.token),label=typeof selected==="object"?selected.label||"":"",canSum=x.q&&indicatorNumeric(x.q),metric=typeof selected==="object"&&selected.metric|| (canSum?"sum":"count"),included=typeof selected==="object"&&Object.hasOwn(selected,"includeTotal")?selected.includeTotal:metric==="sum";return `<div data-numeric-row style="display:grid;grid-template-columns:minmax(0,2fr) minmax(115px,1fr) 94px 58px 58px;gap:6px;align-items:center;padding:7px 0;border-bottom:1px solid #e5e7eb"><label class="check"><input type="checkbox" data-numeric-member value="${escapeHtml(x.token)}" ${selected?"checked":""}> ${escapeHtml(x.label)}</label><input data-numeric-label placeholder="Libellé court" aria-label="Libellé personnalisé de ${escapeHtml(x.label)}" value="${escapeHtml(label)}"><select data-numeric-metric aria-label="Calcul de ${escapeHtml(x.label)}">${canSum?`<option value="sum" ${metric==="sum"?"selected":""}>Somme</option>`:""}<option value="count" ${metric==="count"?"selected":""}>Nombre</option></select><label class="check" title="Inclure dans la colonne Total"><input data-numeric-include-total type="checkbox" ${included?"checked":""}>Total</label><span style="white-space:nowrap"><button type="button" data-numeric-up title="Remonter" aria-label="Remonter ${escapeHtml(x.label)}">↑</button><button type="button" data-numeric-down title="Descendre" aria-label="Descendre ${escapeHtml(x.label)}">↓</button></span></div>`}).join("")||'<div class="help">Aucune question ou type de fiche disponible.</div>'}</div>`}else if(type==="reuse"){const inds=builderIndicatorBlocks(group);body=`<label>Indicateur du questionnaire<select data-block-indicator><option value="">— Sélectionner —</option>${inds.map(q=>`<option value="${escapeHtml(codeOf(q.Question_Code))}" ${String(b.indicatorCode||"")===String(codeOf(q.Question_Code))?"selected":""}>${escapeHtml(dashboardSourceLabel(q))}</option>`).join("")}</select></label><label>Affichage<select data-block-display><option value="inherit" ${b.display==="inherit"||!b.display?"selected":""}>Réglage de l’indicateur</option><option value="both" ${b.display==="both"?"selected":""}>Tableau + graphique</option><option value="chart" ${b.display==="chart"?"selected":""}>Graphique uniquement</option><option value="table" ${b.display==="table"?"selected":""}>Tableau uniquement</option></select></label>`}else{const sources=sourceOptions(group),src=sourceByToken(group,b.source),vents=[...ventilationOptions(group,b.source),...dashboardGroupingOptions(group,b.source)],stats=statChoices(src),chosen=new Set(b.stats?.length?b.stats:defaultStatsForSource(src));body=`<div class="builder-indicator-grid"><label>Question / donnée analysée<select data-source>${optionHtml(sources,b.source)}</select></label><label>Résultat<select data-scope><option value="global" ${b.scope==="global"||!b.scope?"selected":""}>Global uniquement</option><option value="ventilation" ${b.scope==="ventilation"?"selected":""}>Ventilation uniquement</option><option value="both" ${b.scope==="both"?"selected":""}>Global + ventilation</option></select></label><label class="group-field">Ventilation par<select data-group-by>${optionHtml(vents,b.groupBy)}</select></label><label>Affichage<select data-block-display><option value="both" ${b.display==="both"||!b.display?"selected":""}>Tableau + graphique</option><option value="chart" ${b.display==="chart"?"selected":""}>Graphique uniquement</option><option value="table" ${b.display==="table"?"selected":""}>Tableau uniquement</option></select></label><label>Graphique<select data-chart><option value="bar" ${b.chart==="bar"||!b.chart?"selected":""}>Barres</option><option value="pie" ${b.chart==="pie"?"selected":""}>Camembert</option><option value="none" ${b.chart==="none"?"selected":""}>Aucun</option></select></label><label>Ordre d’affichage<select data-sort-order><option value="auto" ${b.sortOrder==="auto"||!b.sortOrder?"selected":""}>Automatique (regroupement / modalités)</option><option value="reverse" ${b.sortOrder==="reverse"?"selected":""}>Ordre inverse</option><option value="alpha_asc" ${b.sortOrder==="alpha_asc"?"selected":""}>Alphabétique A → Z</option><option value="alpha_desc" ${b.sortOrder==="alpha_desc"?"selected":""}>Alphabétique Z → A</option><option value="frequency_desc" ${b.sortOrder==="frequency_desc"?"selected":""}>Fréquence décroissante</option><option value="frequency_asc" ${b.sortOrder==="frequency_asc"?"selected":""}>Fréquence croissante</option><option value="value_asc" ${b.sortOrder==="value_asc"?"selected":""}>Valeur croissante</option><option value="value_desc" ${b.sortOrder==="value_desc"?"selected":""}>Valeur décroissante</option></select></label><label>Libellé du résultat global<input data-global-label placeholder="Global" value="${escapeHtml(b.globalLabel||"")}"></label><label>Libellé de la ventilation<input data-ventilation-label placeholder="Automatique si vide" value="${escapeHtml(b.ventilationLabel||"")}"></label><label class="check"><input type="checkbox" data-hide-ventilation-label ${b.hideVentilationLabel===true?"checked":""}> Ne pas afficher le libellé de la ventilation</label></div><label class="check"><input type="checkbox" data-only-no-declaration ${b.onlyNoDeclaration===true?"checked":""}> Limiter cet indicateur aux répondants ayant coché « Rien à déclarer »</label><div class="help">Utilise les modalités configurées dans « Classement des réponses individuelles » (au moins une règle cochée). Une case décochée ne compte jamais. Les autres indicateurs restent inchangés.</div>${src&&indicatorHasChoices(src.q)&&dashboardPrecisionSources(group,src).length?`<label class="check"><input type="checkbox" data-indicator-precisions ${b.showPrecisions===true?"checked":""}> Afficher les réponses « Autre, précisez » sous cet indicateur</label>`:""}<div class="stats-box"><strong>Calculs</strong><div class="stats-checks">${stats.map(([v,l])=>`<label><input type="checkbox" data-stat value="${v}" ${chosen.has(v)?"checked":""}> ${escapeHtml(l)}</label>`).join("")||'<span class="help">Choisissez d’abord une question.</span>'}</div><label class="check"><input type="checkbox" data-show-total-row ${b.showTotalRow?"checked":""}> Afficher une ligne Total dans le tableau</label><label class="check"><input type="checkbox" data-show-unit-column ${b.showUnitColumn!==false?"checked":""}> Afficher la colonne de base de calcul</label><label>Libellé de la colonne de base<input data-unit-column-label placeholder="${escapeHtml(defaultUnitColumnLabel(src,group))}" value="${escapeHtml(b.unitColumnLabel||"")}"></label><label class="check"><input type="checkbox" data-show-empty-groups ${b.showEmptyGroups?"checked":""}> Afficher les catégories sans réponse</label></div>`}return `<details class="builder-block" data-builder-block data-block-id="${escapeHtml(id)}" data-block-type="${escapeHtml(type)}"><summary class="builder-collapse-summary"><span><strong data-block-summary-title>${escapeHtml(summary)}</strong><small>${escapeHtml(head)}</small></span><span class="dashboard-disclosure">▾</span></summary><div class="builder-block-body">${common}${body}</div></details>`}
const DASHBOARD_CONSULTATION_PAGE="https://grist.numerique.gouv.fr/o/docs/wquFLHYyyedo/Gristionnaire/p/50?style=singlePage";
function shareUrlForToken(token){if(!token)return"";try{const u=new URL(DASHBOARD_CONSULTATION_PAGE);u.searchParams.set("Dashboard_",token);return u.toString()}catch{return""}}
function currentDashboardShareUrl(row){if(!row)return"";const token=String(row.Jeton_acces||row.Jeton_dashboard||"").trim();if(!token)return"";return shareUrlForToken(token)||String(row.URL_dashboard||"").trim()}
function renderShare(row){const url=currentDashboardShareUrl(row);if(!row)return'<div class="share-card muted">Enregistrez d’abord le Dashboard pour obtenir son lien de partage.</div>';return `<div class="share-card"><div><strong>Partage</strong><div class="help">Lien de consultation du Dashboard</div></div><input id="share-url" readonly value="${escapeHtml(url||"Lien indisponible")}"><button type="button" id="copy-dashboard-link" ${url?"":"disabled"}>Copier le lien</button><button type="button" id="open-dashboard-preview" ${url?"":"disabled"}>Ouvrir la consultation</button></div>`}
const LAST_DASHBOARD_STORAGE_KEY="gristionnaire.dashboard.lastDashboardCode";
function rememberLastDashboard(row){try{const code=String(row?.Dashboard_Code||"").trim();if(code)localStorage.setItem(LAST_DASHBOARD_STORAGE_KEY,code)}catch(_){}}
function restoreLastDashboardSelection(){let code="";try{code=String(localStorage.getItem(LAST_DASHBOARD_STORAGE_KEY)||"").trim()}catch(_){}if(!code)return;const row=(state.loaded.DASHBOARDS||[]).filter(active).find(r=>String(r.Dashboard_Code||"").trim()===code);const sel=document.querySelector('#builder-dashboard');if(row&&sel){sel.value=String(row.id);sel.dispatchEvent(new Event('change'))}}
// La déclaration négative est définie explicitement par Dashboard, jamais déduite de l'absence de fiche.
function individualNoDeclarationQuestions(){
 const group=dashboardGroupRows(state.loaded?.CAMPAGNES||[]).find(g=>g.code===String(document.querySelector('#builder-campaign')?.value||''));
 const version=group?builderCampaignVersion(group):null;
 if(!version)return [];
 const vc=codeOf(version.Version_Code),versions=state.loaded?.VERSIONS_QUESTIONNAIRES||[],ficheTypes=state.loaded?.TYPES_FICHES||[];
 return (state.loaded?.QUESTIONS||[]).filter(q=>active(q)&&resolveRefCode(q.Version_Code,versions,'Version_Code')===vc&&!resolveRefCode(q.TypeFiche_Code,ficheTypes,'TypeFiche_Code')&&questionChoiceLabelsForBuilder(q).size);
}
function questionChoiceLabelsForBuilder(q){
 // Les listes et référentiels doivent être résolus dans le contexte de la campagne choisie.
 const group=dashboardGroupRows(state.loaded?.CAMPAGNES||[]).find(g=>g.code===String(document.querySelector('#builder-campaign')?.value||''));
 if(!group)return new Map();
 const def=state.definition, campaigns=state.campaigns;
 try{
  const version=builderCampaignVersion(group),vc=codeOf(version?.Version_Code),byVersion=rows=>(rows||[]).filter(r=>!('Version_Code' in r)||resolveRefCode(r.Version_Code,state.loaded?.VERSIONS_QUESTIONNAIRES||[],'Version_Code')===vc);
  state.definition={questions:byVersion(state.loaded?.QUESTIONS),choices:(state.loaded?.CHOIX_QUESTIONS||[]).filter(active),referentials:(state.loaded?.REFERENTIELS||[]).filter(active),referentialValues:(state.loaded?.VALEURS_REFERENTIELS||[]).filter(active),structures:(state.loaded?.STRUCTURES||[]).filter(active)};
  return questionChoiceLabels(q);
 }finally{state.definition=def;state.campaigns=campaigns;}
}
// Compatibilité avec les Dashboards V4.3.8 (une seule question) et les règles multiples.
function individualNoDeclarationRules(cfg={}){
 if(Array.isArray(cfg.individualNoDeclarationRules))return cfg.individualNoDeclarationRules.filter(r=>r&&r.question&&r.choice);
 const question=String(cfg.individualNoDeclarationQuestion||''),choice=String(cfg.individualNoDeclarationChoice||'');
 return question&&choice?[{question,choice}]:[];
}
// Deux questions générales de la campagne, dont la seconde peut être conditionnelle.
// Ne jamais utiliser une question appartenant à une autre version ou à une fiche répétée.
function individualIdentityQuestions(){
 const group=dashboardGroupRows(state.loaded?.CAMPAGNES||[]).find(g=>g.code===String(document.querySelector('#builder-campaign')?.value||''));
 if(!group)return [];
 const ficheTypes=state.loaded?.TYPES_FICHES||[];
 return versionQuestions(group).filter(q=>active(q)&&!resolveRefCode(q.TypeFiche_Code,ficheTypes,'TypeFiche_Code')&&!['description','sommaire','indicateurs','tableau_donnees'].includes(String(first(q,['Type_question','Type'],'')).toLowerCase()));
}
function refreshIndividualIdentityConfig(cfg={}){
 const main=document.querySelector('#builder-individual-identity-main'),detail=document.querySelector('#builder-individual-identity-detail');if(!main||!detail)return;
 const questions=individualIdentityQuestions(),option=q=>`<option value="${escapeHtml(codeOf(q.Question_Code))}">${escapeHtml(questionLabel(q))} (${escapeHtml(codeOf(q.Question_Code))})</option>`;
 const markup='<option value="">— Aucune variable —</option>'+questions.map(option).join('');main.innerHTML=markup;detail.innerHTML=markup;
 const mainCode=String(cfg.individualIdentityMain||''),detailCode=String(cfg.individualIdentityDetail||'');
 main.value=questions.some(q=>codeOf(q.Question_Code)===mainCode)?mainCode:'';
 detail.value=questions.some(q=>codeOf(q.Question_Code)===detailCode)?detailCode:'';
}
function individualIdentityQuestionLabel(code){const q=(state.definition?.questions||[]).find(q=>String(codeOf(q.Question_Code))===String(code));return q?questionLabel(q):code}
function individualIdentityValue(h,code){
 if(!code)return '';
 const q=(state.definition?.questions||[]).find(q=>String(codeOf(q.Question_Code))===String(code)&&!resolveRefCode(q.TypeFiche_Code,state.definition?.ficheTypes||[],'TypeFiche_Code'));
 if(!q)return '';
 const raw=h?.principalAnswers?.[code];if(raw===null||raw===undefined||(typeof raw==='string'&&!raw.trim())||(Array.isArray(raw)&&!raw.length))return '';
 const text=scalarDisplay(raw,q);return text==='—'?'':String(text);
}
function refreshIndividualNoDeclarationConfig(cfg={}){
 const host=document.querySelector('#builder-no-declaration-rules'),filter=document.querySelector('#builder-individual-default-filter');if(!host)return;
 const questions=individualNoDeclarationQuestions(),rules=individualNoDeclarationRules(cfg);
 host.innerHTML='';
 const add=(rule={})=>{
  const row=document.createElement('div');row.setAttribute('data-no-declaration-rule','');row.style.cssText='display:grid;grid-template-columns:minmax(160px,1fr) minmax(160px,1fr) auto;gap:10px;align-items:end;margin:8px 0';
  row.innerHTML=`<label>Question<select data-no-declaration-question><option value="">— Choisir une question —</option>${questions.map(q=>`<option value="${escapeHtml(codeOf(q.Question_Code))}">${escapeHtml(questionLabel(q))} (${escapeHtml(codeOf(q.Question_Code))})</option>`).join('')}</select></label><label>Modalité « Rien à déclarer »<select data-no-declaration-choice><option value="">— Choisir une modalité —</option></select></label><button type="button" data-remove-no-declaration-rule title="Retirer cette règle">Retirer</button>`;
  host.appendChild(row);
  const qselect=row.querySelector('[data-no-declaration-question]'),cselect=row.querySelector('[data-no-declaration-choice]');
  const syncChoice=(choiceValue='')=>{
   const q=questions.find(q=>codeOf(q.Question_Code)===qselect.value),choices=q?questionChoiceLabelsForBuilder(q):new Map();
   cselect.innerHTML=`<option value="">— Choisir une modalité —</option>`+[...choices].map(([code,label])=>`<option value="${escapeHtml(code)}">${escapeHtml(label)}</option>`).join('');
   cselect.value=choices.has(choiceValue)?choiceValue:'';cselect.disabled=!q;
  };
  qselect.value=questions.some(q=>codeOf(q.Question_Code)===String(rule.question||''))?String(rule.question):'';
  syncChoice(String(rule.choice||''));qselect.onchange=()=>syncChoice();
  row.querySelector('[data-remove-no-declaration-rule]').onclick=()=>row.remove();
 };
 rules.forEach(add);
 document.querySelector('#builder-add-no-declaration-rule').onclick=()=>add();
 if(filter)filter.value=['all','with','declared','other'].includes(cfg.individualDefaultFilter)?cfg.individualDefaultFilter:'all';
 const ficheLabelInput=document.querySelector('#builder-individual-fiche-label');if(ficheLabelInput)ficheLabelInput.value=String(cfg.individualFicheLabel||'');
}

function builderPeriodOptions(group){
 const questionnaire=questionnaireKeyFromCampaign(group?.first),rows=state.loaded?.QUESTIONNAIRES||[];
 if(!questionnaire)return[];
 return (state.loaded?.PERIODES_QUESTIONNAIRE||[]).filter(p=>resolveRefCode(p.Questionnaire_Code,rows,'Questionnaire_Code')===questionnaire).sort((a,b)=>String(a.Date_debut||a.Libelle||'').localeCompare(String(b.Date_debut||b.Libelle||''),'fr'));
}
function refreshBuilderPeriodConfig(cfg={}){
 const host=document.querySelector('#builder-period-fields'),panel=document.querySelector('#builder-period-panel');if(!host)return;
 const periods=builderPeriodOptions(builderCurrentGroup());panel.hidden=periods.length===0;
 if(!periods.length){host.innerHTML='';return}
 const selection=cfg.periodSelectionEnabled!==false,comparison=cfg.periodComparisonEnabled!==false;
 const mode=cfg.periodDefaultMode==='specific'?'specific':'latest',current=String(cfg.periodDefaultCode||'');
 host.innerHTML=`<div class="dashboard-period-settings"><label class="dashboard-period-check"><input type="checkbox" id="builder-period-selection" ${selection?'checked':''}> Autoriser le choix de la période dans la consultation</label><div class="dashboard-period-default-grid"><label>À l’ouverture du Dashboard<select id="builder-period-default-mode"><option value="latest" ${mode==='latest'?'selected':''}>Dernière période disponible (automatique)</option><option value="specific" ${mode==='specific'?'selected':''}>Période définie par l’administrateur</option></select></label><label data-period-specific>Période choisie<select id="builder-period-default-code">${periods.map(p=>`<option value="${escapeHtml(codeOf(p.Periode_Code))}" ${current===codeOf(p.Periode_Code)?'selected':''}>${escapeHtml(p.Libelle||codeOf(p.Periode_Code))}</option>`).join('')}</select></label></div><label class="dashboard-period-check"><input type="checkbox" id="builder-period-comparison" ${comparison?'checked':''}> Autoriser la comparaison de plusieurs périodes</label><p class="help">À l’ouverture, les indicateurs de la période par défaut sont affichés. La comparaison ne s’active que sur demande.</p></div>`;
 const modeField=host.querySelector('#builder-period-default-mode'),specific=host.querySelector('[data-period-specific]');const sync=()=>specific.hidden=modeField.value!=='specific';modeField.addEventListener('change',sync);sync();
}
function renderBuilder(){const root=document.querySelector('#root'),groups=dashboardGroupRows(state.loaded.CAMPAGNES||[]),rows=(state.loaded.DASHBOARDS||[]).filter(active);root.innerHTML=`<div class="builder-shell"><div class="dash-head builder-page-head"><div><h1>Constructeur de Dashboard</h1><div class="muted">Configurez le tableau de bord, préparez vos regroupements puis construisez les onglets de restitution.</div></div><div class="builder-main-actions"><button type="button" id="delete-dashboard" class="danger" disabled>Supprimer</button><button type="button" id="reassign-dashboard-campaign" disabled>Réaffecter la campagne</button><button type="button" id="duplicate-dashboard" disabled>Dupliquer</button><button type="button" id="preview-dashboard">Aperçu</button><button type="button" class="primary" id="save-dashboard">Enregistrer</button></div></div><section class="builder-section builder-config-section"><div class="builder-section-heading"><span class="builder-step">1</span><div><h2>Configuration</h2><div class="help">Choisissez le Dashboard et la campagne auxquels vous souhaitez travailler.</div></div></div><div class="builder-toolbar builder-config-grid"><label>Dashboard<select id="builder-dashboard"><option value="new">+ Nouveau Dashboard</option>${rows.map(r=>`<option value="${r.id}">${escapeHtml(r.Nom||r.Dashboard_Code||`Dashboard ${r.id}`)}</option>`).join("")}</select></label><label>Nom du Dashboard<input id="builder-name" placeholder="Ex. Tableau de bord FDP"></label><label>Campagne<select id="builder-campaign"><option value="">— Sélectionner —</option>${groups.map(g=>`<option value="${escapeHtml(g.code)}">${escapeHtml(g.name)}</option>`).join("")}</select></label></div><label class="check" style="display:flex;align-items:center;gap:8px;margin-top:12px"><input type="checkbox" id="builder-individual-responses"> Ajouter un onglet « Réponses individuelles » (consultation uniquement)</label><div class="help">Cet onglet présente les réponses par répondant, y compris les fiches. Il est propre à ce Dashboard et ne donne pas de droit de modification.</div><details class="builder-panel" style="margin-top:14px"><summary><span><strong>Classement des réponses individuelles</strong><small>Questions « Rien à déclarer », libellé des fiches et affichage par défaut</small></span><span class="dashboard-disclosure">▾</span></summary><div class="builder-panel-body"><div class="help">Optionnel : associez une ou plusieurs questions à leurs modalités « Rien à déclarer ». Une seule règle vérifiée suffit pour classer la réponse dans cette catégorie (OU).</div><div id="builder-no-declaration-rules" style="margin-top:10px"></div><button type="button" id="builder-add-no-declaration-rule" style="margin:6px 0 10px">+ Ajouter une question</button><div class="builder-config-grid" style="margin:12px 0"><label>Variable principale d’identification<select id="builder-individual-identity-main"><option value="">— Aucune variable —</option></select></label><label>Variable de détail (facultative, y compris conditionnelle)<select id="builder-individual-identity-detail"><option value="">— Aucune variable —</option></select></label></div><div class="help">Les valeurs seront affichées dans le tableau des réponses individuelles. La seconde reste vide si la question conditionnelle n’a pas été renseignée.</div><div class="builder-config-grid"><label>Libellé des fiches dans la consultation<input type="text" id="builder-individual-fiche-label" placeholder="Fiche (par défaut)" maxlength="80"></label><label>Catégorie affichée par défaut<select id="builder-individual-default-filter"><option value="all">Toutes les réponses</option><option value="with">Avec fiches</option><option value="declared">Rien à déclarer</option><option value="other">Autres réponses</option></select></label></div></div></details><details class="builder-panel dashboard-period-builder" id="builder-period-panel" style="margin-top:14px"><summary><span><strong>Gestion des périodes</strong><small>Période par défaut et comparaison facultative</small></span><span class="dashboard-disclosure">▾</span></summary><div class="builder-panel-body"><div id="builder-period-fields"></div></div></details></section><div class="builder-secondary-grid"><details class="builder-panel"><summary><span><strong>Partage</strong><small>Lien de consultation du Dashboard</small></span><span class="dashboard-disclosure">▾</span></summary><div class="builder-panel-body" id="builder-share">${renderShare(null)}</div></details><details class="builder-panel"><summary><span><strong>Regroupements</strong><small>Préparez les ventilations personnalisées</small></span><span class="dashboard-disclosure">▾</span></summary><div class="builder-panel-body" id="builder-groupings"></div></details></div><section class="builder-section builder-design-section"><div class="builder-section-heading builder-design-heading"><span class="builder-step">2</span><div><h2>Conception du Dashboard</h2><div class="help">Organisez votre restitution en onglets puis ajoutez les indicateurs et contenus nécessaires.</div></div><button type="button" id="add-dashboard-tab">+ Ajouter un onglet</button></div><div id="builder-tabs"></div></section><div id="builder-preview" class="builder-preview" hidden></div></div>`;bindBuilder()}

function normalizeDashboardGroupings(config={}){return Array.isArray(config.groupings)?config.groupings.map((g,i)=>({id:g.id||uid('GRP'),name:g.name||`Regroupement ${i+1}`,source:g.source||"",fallbackSource:g.fallbackSource||"",groups:Array.isArray(g.groups)?g.groups.map((x,j)=>({id:x.id||uid('VAL'),label:x.label||`Groupe ${j+1}`,values:Array.isArray(x.values)?x.values.map(String):[]})):[]})):[]}
function groupingSourceOptions(group){return sourceOptions(group).filter(x=>x.kind==="q"||x.kind==="fq")}
function builderQuestionChoiceLabels(group,q){const out=new Map(),questions=versionQuestions(group),qc=String(codeOf(q?.Question_Code)||"");for(const c of dashboardOrderedModalities(state.loaded.CHOIX_QUESTIONS||[])){if(!active(c))continue;if(String(resolveRefCode(c.Question_Code,questions,"Question_Code"))!==qc)continue;const k=String(codeOf(c.Choix_Code)||"");if(k)out.set(k,String(first(c,["Libelle","Libellé","Valeur","Choix_Code"],k)))}const allRefs=state.loaded.REFERENTIELS||[],rc=resolveRefCode(q?.Referentiel_Code,allRefs,"Referentiel_Code");if(rc){const rawRef=codeOf(q?.Referentiel_Code),ref=allRefs.find(r=>String(r.id)===String(rawRef)||String(codeOf(r.Referentiel_Code))===String(rc)),source=String(ref?.Type_source||"VALEURS_REFERENTIELS").trim().toUpperCase();if(source==="STRUCTURES"){for(const r of dashboardOrderedModalities((state.loaded.STRUCTURES||[]).filter(active),true)){const k=String(codeOf(r.Structure_Code)||"");if(k)out.set(k,String(first(r,["Nom","Libelle","Libellé","Structure_Code"],k)))}}else{for(const r of dashboardOrderedModalities((state.loaded.VALEURS_REFERENTIELS||[]).filter(active))){if(String(resolveRefCode(r.Referentiel_Code,allRefs,"Referentiel_Code"))!==String(rc))continue;const k=String(codeOf(r.ValeurRef_Code)||"");if(k)out.set(k,String(first(r,["Libelle","Libellé","Valeur","ValeurRef_Code"],k)))}}}return out}
function groupingSourceValues(group,sourceToken){const src=sourceByToken(group,sourceToken);if(!src?.q)return[];const labels=builderQuestionChoiceLabels(group,src.q),values=new Map(labels);/* La définition de la question est la source principale : choix, référentiel ou STRUCTURES. */if(!values.size){try{for(const item of valuesForSource(src))for(const raw of nonEmptyGroups(item.value)){const key=String(codeOf(raw)||raw);if(key&&!values.has(key))values.set(key,key)}}catch(_){}}return [...values].map(([value,label])=>({value,label}))}
function groupingEditorGroupHtml(g,sourceValues){const selected=new Set((g.values||[]).map(String)),known=new Set((sourceValues||[]).map(x=>String(x.value))),allValues=[...(sourceValues||[]),...[...selected].filter(v=>!known.has(v)).map(v=>({value:v,label:v}))],label=String(g.label||"Nouveau groupe"),count=selected.size;return `<details class="dashboard-group-row" data-grouping-group data-group-id="${escapeHtml(g.id||uid('VAL'))}"><summary><span><strong data-group-summary-label>${escapeHtml(label)}</strong><small>${count} valeur${count>1?"s":""}</small></span><span class="dashboard-disclosure">▾</span></summary><div class="dashboard-group-row-body"><label>Nom du groupe<input data-group-label value="${escapeHtml(g.label||"")}"></label><div class="dashboard-group-values"><label>Valeurs / structures à regrouper<input type="search" data-group-values-search placeholder="Rechercher une valeur…"></label><div class="dashboard-group-values-list" data-group-values-list>${allValues.map(x=>`<label class="dashboard-group-value" data-group-value-label="${escapeHtml(String(x.label).toLowerCase())}"><input type="checkbox" data-group-value value="${escapeHtml(x.value)}" ${selected.has(String(x.value))?"checked":""}><span>${escapeHtml(x.label)}</span></label>`).join("")}</div></div><div class="dashboard-group-order-actions"><button type="button" data-group-up>↑ Monter</button><button type="button" data-group-down>↓ Descendre</button><button type="button" data-remove-group>Supprimer ce groupe</button></div></div></details>`}
function groupingEditorHtml(g,group){const sources=groupingSourceOptions(group),vals=groupingSourceValues(group,g.source),src=sourceByToken(group,g.source),fallbacks=sourceOptions(group).filter(x=>x.kind==="q"),name=String(g.name||"Nouveau regroupement"),sourceLabel=src?.label||"Variable non sélectionnée",n=(g.groups||[]).length;return `<details class="dashboard-grouping-card" data-dashboard-grouping data-grouping-id="${escapeHtml(g.id||uid('GRP'))}"><summary class="dashboard-grouping-summary"><span><strong data-grouping-summary-name>${escapeHtml(name)}</strong><small>${escapeHtml(sourceLabel)} · ${n} groupe${n>1?"s":""}</small></span><span class="dashboard-disclosure">▾</span></summary><div class="dashboard-grouping-body"><div class="builder-block-head"><strong>Paramètres du regroupement</strong><div><button type="button" data-duplicate-grouping>Dupliquer</button><button type="button" data-remove-grouping>Supprimer le regroupement</button></div></div><div class="builder-indicator-grid"><label>Nom du regroupement<input data-grouping-name placeholder="Ex. Services" value="${escapeHtml(g.name||"")}"></label><label>Variable à regrouper<select data-grouping-source>${optionHtml(sources,g.source)}</select></label>${src?.kind==="fq"?`<label>Valeur de repli si la fiche est vide<select data-grouping-fallback><option value="">— Aucun repli —</option>${fallbacks.map(x=>`<option value="${escapeHtml(x.token)}" ${String(g.fallbackSource||"")===String(x.token)?"selected":""}>${escapeHtml(x.label)}</option>`).join("")}</select></label>`:""}</div><div class="help">Créez vos groupes puis sélectionnez les valeurs qui doivent être consolidées ensemble.</div><div data-grouping-groups>${(g.groups||[]).map(x=>groupingEditorGroupHtml(x,vals)).join("")}</div><button type="button" data-add-group>+ Ajouter un groupe</button></div></details>`}
function groupingFromElement(el){return{id:el.dataset.groupingId||uid('GRP'),name:el.querySelector('[data-grouping-name]')?.value||"",source:el.querySelector('[data-grouping-source]')?.value||"",fallbackSource:el.querySelector('[data-grouping-fallback]')?.value||"",groups:[...el.querySelectorAll('[data-grouping-group]')].map(x=>({id:x.dataset.groupId||uid('VAL'),label:x.querySelector('[data-group-label]')?.value||"",values:[...x.querySelectorAll('[data-group-value]:checked')].map(o=>o.value)}))}}
function builderGroupingsFromForm(){return[...document.querySelectorAll('[data-dashboard-grouping]')].map(groupingFromElement)}
function cloneDashboardGrouping(g,nameSuffix=""){return{id:uid('GRP'),name:`${g?.name||'Regroupement'}${nameSuffix}`,source:g?.source||"",fallbackSource:g?.fallbackSource||"",groups:(g?.groups||[]).map(x=>({id:uid('VAL'),label:x.label||"",values:Array.isArray(x.values)?x.values.map(String):[]}))}}
function dashboardGroupingLibrary(){const out=[];for(const row of(state.loaded.DASHBOARDS||[]).filter(active)){const cfg=dashboardConfig(row);for(const g of normalizeDashboardGroupings(cfg)){if(!g.groups?.length)continue;out.push({key:`dashboard:${row.id}:${g.id}`,origin:"dashboard",label:row.Nom||row.Dashboard_Code||`Dashboard ${row.id}`,grouping:g})}}return out}
function savedGroupingLibrary(){const out=[];for(const row of(state.loaded.BIBLIOTHEQUE_REGROUPEMENTS||[]).filter(active)){let cfg={};try{cfg=JSON.parse(row.Configuration_JSON||"{}")||{}}catch{continue}const normalized=normalizeDashboardGroupings({groupings:[{...cfg,name:cfg.name||row.Nom||"Regroupement",source:cfg.source||row.Source||""}]})[0];if(!normalized?.groups?.length)continue;out.push({key:`library:${row.id}`,origin:"library",label:row.Nom||normalized.name||`Regroupement ${row.id}`,grouping:normalized})}return out}
function groupingLibraryItems(){return[...savedGroupingLibrary(),...dashboardGroupingLibrary()]}
function groupingLibraryOptions(){const lib=savedGroupingLibrary(),dash=dashboardGroupingLibrary();return`${lib.length?`<optgroup label="Bibliothèque">${lib.map(x=>`<option value="${escapeHtml(x.key)}">${escapeHtml(x.label)}</option>`).join("")}</optgroup>`:""}${dash.length?`<optgroup label="Autres Dashboards">${dash.map(x=>`<option value="${escapeHtml(x.key)}">${escapeHtml(x.label)} — ${escapeHtml(x.grouping.name||"Sans nom")}</option>`).join("")}</optgroup>`:""}`}
function importDashboardGrouping(key){const item=groupingLibraryItems().find(x=>x.key===key);if(!item)return null;return cloneDashboardGrouping(item.grouping,item.origin==="library"?"":" (copie)")}
function refreshBuilderGroupings(config={}){const host=document.querySelector('#builder-groupings');if(!host)return;const group=builderCurrentGroup(),items=normalizeDashboardGroupings(config);const library=groupingLibraryOptions();host.innerHTML=`<div class="dashboard-groupings-head"><div><h2>Regroupements</h2><div class="help">Créez des regroupements personnalisés utilisables ensuite dans « Ventilation par ». Vous pouvez aussi importer une copie depuis la bibliothèque ou reprendre un regroupement enregistré dans un autre Dashboard.</div></div><button type="button" id="add-dashboard-grouping">+ Regroupement</button></div>${library?`<div class="dashboard-grouping-library"><label>Réutiliser un regroupement existant<select id="grouping-library-select"><option value="">— Choisir un regroupement —</option>${library}</select></label><button type="button" id="import-dashboard-grouping">Importer une copie</button></div>`:""}<div data-groupings-list>${items.map(g=>groupingEditorHtml(g,group)).join("")}</div>`;bindBuilderGroupings()}
function bindBuilderGroupings(){const host=document.querySelector('#builder-groupings');if(!host)return;const importBtn=host.querySelector('#import-dashboard-grouping');if(importBtn)importBtn.onclick=()=>{const sel=host.querySelector('#grouping-library-select'),g=importDashboardGrouping(sel?.value||"");if(!g){alert('Sélectionnez un regroupement à importer.');return}const list=host.querySelector('[data-groupings-list]');list.insertAdjacentHTML('beforeend',groupingEditorHtml(g,builderCurrentGroup()));list.lastElementChild?.setAttribute('open','');bindBuilderGroupings();refreshAllGroupingVentilations()};const addGroupingBtn=host.querySelector('#add-dashboard-grouping');if(addGroupingBtn)addGroupingBtn.onclick=()=>{const list=host.querySelector('[data-groupings-list]'),group=builderCurrentGroup(),g={id:uid('GRP'),name:'Nouveau regroupement',source:'',groups:[]};list.insertAdjacentHTML('beforeend',groupingEditorHtml(g,group));list.lastElementChild?.setAttribute('open','');bindBuilderGroupings()};host.querySelectorAll('[data-duplicate-grouping]').forEach(btn=>btn.onclick=()=>{const el=btn.closest('[data-dashboard-grouping]'),g=cloneDashboardGrouping(groupingFromElement(el),' (copie)');el.insertAdjacentHTML('afterend',groupingEditorHtml(g,builderCurrentGroup()));el.nextElementSibling?.setAttribute('open','');bindBuilderGroupings();refreshAllGroupingVentilations()});host.querySelectorAll('[data-remove-grouping]').forEach(btn=>btn.onclick=()=>{btn.closest('[data-dashboard-grouping]')?.remove();refreshAllGroupingVentilations()});host.querySelectorAll('[data-grouping-source]').forEach(sel=>sel.onchange=()=>{const el=sel.closest('[data-dashboard-grouping]'),g=groupingFromElement(el);g.source=sel.value;el.outerHTML=groupingEditorHtml(g,builderCurrentGroup());bindBuilderGroupings();refreshAllGroupingVentilations()});host.querySelectorAll('[data-add-group]').forEach(btn=>btn.onclick=()=>{const el=btn.closest('[data-dashboard-grouping]'),src=el.querySelector('[data-grouping-source]')?.value||"",vals=groupingSourceValues(builderCurrentGroup(),src),list=el.querySelector('[data-grouping-groups]');list.insertAdjacentHTML('beforeend',groupingEditorGroupHtml({id:uid('VAL'),label:'',values:[]},vals));list.lastElementChild?.setAttribute('open','');bindBuilderGroupings()});host.querySelectorAll('[data-group-up]').forEach(btn=>btn.onclick=()=>{const e=btn.closest('[data-grouping-group]'),p=e.previousElementSibling;if(p?.matches('[data-grouping-group]'))e.parentNode.insertBefore(e,p)});host.querySelectorAll('[data-group-down]').forEach(btn=>btn.onclick=()=>{const e=btn.closest('[data-grouping-group]'),n=e.nextElementSibling;if(n?.matches('[data-grouping-group]'))e.parentNode.insertBefore(n,e)});host.querySelectorAll('[data-remove-group]').forEach(btn=>btn.onclick=()=>{btn.closest('[data-grouping-group]')?.remove()});host.querySelectorAll('[data-group-values-search]').forEach(input=>input.oninput=()=>{const q=String(input.value||'').trim().toLowerCase(),row=input.closest('[data-grouping-group]');row?.querySelectorAll('[data-group-value-label]').forEach(el=>{el.hidden=!!q&&!String(el.dataset.groupValueLabel||'').includes(q)})});host.querySelectorAll('[data-grouping-name]').forEach(el=>el.oninput=()=>{const card=el.closest('[data-dashboard-grouping]'),label=card?.querySelector('[data-grouping-summary-name]');if(label)label.textContent=el.value||'Nouveau regroupement';refreshAllGroupingVentilations()});host.querySelectorAll('[data-group-label]').forEach(el=>el.oninput=()=>{const row=el.closest('[data-grouping-group]'),label=row?.querySelector('[data-group-summary-label]');if(label)label.textContent=el.value||'Nouveau groupe';refreshAllGroupingVentilations()});host.querySelectorAll('[data-grouping-fallback],[data-group-value]').forEach(el=>el.onchange=()=>refreshAllGroupingVentilations())}
function dashboardGroupingOptions(group,sourceToken,groupings=builderGroupingsFromForm()){const allowed=new Set(ventilationOptions(group,sourceToken).map(x=>x.token));return (groupings||[]).filter(g=>g.source&&allowed.has(g.source)&&g.groups?.length).map(g=>({token:`grp:${g.id}`,label:`Regroupement : ${g.name||'Sans nom'}`,kind:'grouping',grouping:g,q:sourceByToken(group,g.source)?.q}))}
function refreshAllGroupingVentilations(){const group=builderCurrentGroup();document.querySelectorAll('[data-builder-block][data-block-type="indicator"]').forEach(el=>{const sel=el.querySelector('[data-group-by]'),source=el.querySelector('[data-source]')?.value||"",old=sel?.value||"";if(!sel)return;const opts=[...ventilationOptions(group,source),...dashboardGroupingOptions(group,source)];sel.innerHTML=optionHtml(opts,old);if([...sel.options].some(o=>o.value===old))sel.value=old});refreshNumericGroupVentilations()}
function builderCurrentGroup(){const code=document.querySelector('#builder-campaign')?.value||"";return dashboardGroupRows(state.loaded.CAMPAGNES||[]).find(g=>g.code===code)||null}
function builderTabHtml(tab,group){const title=String(tab.title||"Onglet"),count=(tab.blocks||[]).length;return `<details class="builder-tab" data-dashboard-tab data-tab-id="${escapeHtml(tab.id||uid('TAB'))}"><summary class="builder-collapse-summary builder-tab-summary"><span><strong data-tab-summary-title>${escapeHtml(title)}</strong><small>${count} bloc${count>1?"s":""}</small></span><span class="dashboard-disclosure">▾</span></summary><div class="builder-tab-body"><div class="builder-block-head"><label style="flex:1">Nom de l’onglet<input data-tab-title value="${escapeHtml(title)}"></label><div><button type="button" data-tab-up>↑ Onglet</button><button type="button" data-tab-down>↓ Onglet</button><button type="button" data-remove-tab>Supprimer l’onglet</button></div></div><div class="builder-actions"><button type="button" data-add-text>+ Texte</button><button type="button" data-add-respondents>+ Répondants</button><button type="button" data-add-indicator>+ Indicateur Dashboard</button><button type="button" data-add-reuse>+ Indicateur existant</button><button type="button" data-add-numeric-group>+ Indicateurs numériques regroupés</button><button type="button" data-add-text-responses>+ Réponses textuelles</button></div><div class="builder-blocks" data-tab-blocks>${(tab.blocks||[]).map(b=>builderBlockHtml(b,group)).join("")||'<div class="dash-card muted" data-empty-tab>Aucun bloc dans cet onglet.</div>'}</div></div></details>`}
function refreshBuilderTabs(config={}){const host=document.querySelector('#builder-tabs'),group=builderCurrentGroup(),tabs=normalizeDashboardTabs(config);host.innerHTML=tabs.sort((a,b)=>(a.order||0)-(b.order||0)).map(t=>builderTabHtml(t,group)).join("");bindBuilderTabs()}
function rebuildBlock(el){const type=el.dataset.blockType,b=builderBlockFromElement(el,0),group=builderCurrentGroup(),wasOpen=el.open;if(type==="indicator"){b.source=el.querySelector('[data-source]')?.value||b.source;b.stats=defaultStatsForSource(sourceByToken(group,b.source));b.groupBy=""}const html=builderBlockHtml(b,group);el.insertAdjacentHTML('afterend',html);const replacement=el.nextElementSibling;if(wasOpen&&replacement?.matches('[data-builder-block]'))replacement.setAttribute('open','');el.remove();bindBuilderTabs()}
function bindBuilderBlocks(){bindBuilderTabs()}
function bindBuilderTabs(){document.querySelectorAll('[data-tab-title]').forEach(el=>el.oninput=()=>{const tab=el.closest('[data-dashboard-tab]'),label=tab?.querySelector('[data-tab-summary-title]');if(label)label.textContent=el.value||'Onglet'});document.querySelectorAll('[data-block-title]').forEach(el=>el.oninput=()=>{const block=el.closest('[data-builder-block]'),label=block?.querySelector('[data-block-summary-title]'),type=block?.dataset.blockType||'text',fallback=type==='text'?'Texte':type==='respondents'?'Répondants':type==='reuse'?'Indicateur existant':'Indicateur Dashboard';if(label)label.textContent=el.value||fallback});document.querySelectorAll('[data-remove-tab]').forEach(btn=>btn.onclick=()=>{const tab=btn.closest('[data-dashboard-tab]');if(document.querySelectorAll('[data-dashboard-tab]').length<=1){alert('Le Dashboard doit conserver au moins un onglet.');return}tab.remove()});document.querySelectorAll('[data-tab-up]').forEach(btn=>btn.onclick=()=>{const e=btn.closest('[data-dashboard-tab]'),p=e.previousElementSibling;if(p?.matches('[data-dashboard-tab]'))e.parentNode.insertBefore(e,p)});document.querySelectorAll('[data-tab-down]').forEach(btn=>btn.onclick=()=>{const e=btn.closest('[data-dashboard-tab]'),n=e.nextElementSibling;if(n?.matches('[data-dashboard-tab]'))e.parentNode.insertBefore(n,e)});document.querySelectorAll('[data-add-text]').forEach(btn=>btn.onclick=()=>addBlockToTab(btn.closest('[data-dashboard-tab]'),{id:uid('TXT'),type:'text'}));document.querySelectorAll('[data-add-respondents]').forEach(btn=>btn.onclick=()=>addBlockToTab(btn.closest('[data-dashboard-tab]'),{id:uid('RESP'),type:'respondents',title:'Répondants'}));document.querySelectorAll('[data-add-indicator]').forEach(btn=>btn.onclick=()=>addBlockToTab(btn.closest('[data-dashboard-tab]'),{id:uid('IND'),type:'indicator',scope:'global',display:'both',chart:'bar'}));document.querySelectorAll('[data-add-reuse]').forEach(btn=>btn.onclick=()=>addBlockToTab(btn.closest('[data-dashboard-tab]'),{id:uid('REUSE'),type:'reuse',display:'inherit'}));document.querySelectorAll('[data-add-text-responses]').forEach(btn=>btn.onclick=()=>addBlockToTab(btn.closest('[data-dashboard-tab]'),{id:uid('TEXTREP'),type:'text_responses',textMode:'list',textLimit:'10',textShowStructure:true}));document.querySelectorAll('[data-add-numeric-group]').forEach(btn=>btn.onclick=()=>addBlockToTab(btn.closest('[data-dashboard-tab]'),{id:uid('NUM'),type:'numeric_group',numericMembers:[],numericScope:'structure',numericView:'detail',numericShowTotal:true}));document.querySelectorAll('[data-remove-block]').forEach(btn=>btn.onclick=()=>{const el=btn.closest('[data-builder-block]'),host=el.parentElement;el.remove();if(!host.querySelector('[data-builder-block]'))host.innerHTML='<div class="dash-card muted" data-empty-tab>Aucun bloc dans cet onglet.</div>'});document.querySelectorAll('[data-move-up]').forEach(btn=>btn.onclick=()=>{const e=btn.closest('[data-builder-block]'),p=e.previousElementSibling;if(p?.matches('[data-builder-block]'))e.parentNode.insertBefore(e,p)});document.querySelectorAll('[data-move-down]').forEach(btn=>btn.onclick=()=>{const e=btn.closest('[data-builder-block]'),n=e.nextElementSibling;if(n?.matches('[data-builder-block]'))e.parentNode.insertBefore(n,e)});document.querySelectorAll('[data-source]').forEach(sel=>sel.onchange=()=>rebuildBlock(sel.closest('[data-builder-block]')));document.querySelectorAll('[data-numeric-member]').forEach(ch=>ch.onchange=refreshNumericGroupVentilations);document.querySelectorAll('[data-numeric-up]').forEach(btn=>btn.onclick=()=>{const row=btn.closest('[data-numeric-row]'),prev=row?.previousElementSibling;if(prev?.matches('[data-numeric-row]'))row.parentNode.insertBefore(row,prev)});document.querySelectorAll('[data-numeric-down]').forEach(btn=>btn.onclick=()=>{const row=btn.closest('[data-numeric-row]'),next=row?.nextElementSibling;if(next?.matches('[data-numeric-row]'))row.parentNode.insertBefore(next,row)});document.querySelectorAll('[data-numeric-metric]').forEach(sel=>sel.onchange=()=>{const row=sel.closest('[data-numeric-row]'),checkbox=row?.querySelector('[data-numeric-include-total]');if(checkbox)checkbox.checked=sel.value==='sum'});document.querySelectorAll('[data-numeric-scope]').forEach(sel=>{const update=()=>{const field=sel.closest('[data-builder-block]')?.querySelector('[data-numeric-group-by]')?.closest('label');if(field)field.style.display=sel.value==='ventilation'?'grid':'none'};sel.onchange=update;update()});document.querySelectorAll('[data-scope]').forEach(sel=>sel.onchange=()=>{const group=sel.closest('[data-builder-block]')?.querySelector('.group-field');if(group)group.style.display=sel.value==="global"?"none":"grid"});document.querySelectorAll('[data-scope]').forEach(sel=>sel.dispatchEvent(new Event('change')))}
function addBlockToTab(tab,b){if(!builderCurrentGroup()&&b.type!=="text"){alert('Sélectionnez d’abord une campagne.');return}const h=tab.querySelector('[data-tab-blocks]');h.querySelector('[data-empty-tab]')?.remove();h.insertAdjacentHTML('beforeend',builderBlockHtml(b,builderCurrentGroup()));h.lastElementChild?.setAttribute('open','');tab.setAttribute('open','');bindBuilderTabs()}
function addDashboardTab(){const host=document.querySelector('#builder-tabs'),n=host.querySelectorAll('[data-dashboard-tab]').length+1;host.insertAdjacentHTML('beforeend',builderTabHtml({id:uid('TAB'),title:`Onglet ${n}`,blocks:[]},builderCurrentGroup()));host.lastElementChild?.setAttribute('open','');bindBuilderTabs()}
function addBlock(b){const tab=document.querySelector('[data-dashboard-tab]');if(tab)addBlockToTab(tab,b)}
function bindShare(row){const copy=document.querySelector('#copy-dashboard-link'),open=document.querySelector('#open-dashboard-preview'),url=currentDashboardShareUrl(row);if(copy)copy.onclick=async()=>{try{await navigator.clipboard.writeText(url);const old=copy.textContent;copy.textContent='✓ Copié';setTimeout(()=>copy.textContent=old,1200)}catch{alert('Copie impossible. Sélectionnez le lien et copiez-le manuellement.')}};if(open)open.onclick=()=>window.open(url,'_blank','noopener')}
async function deleteBuilderDashboard(){const sel=document.querySelector('#builder-dashboard');if(!sel||sel.value==="new")return;const row=builderRow(sel.value);if(!row)return;const name=row.Nom||row.Dashboard_Code||`Dashboard ${row.id}`;if(!confirm(`Supprimer le Dashboard « ${name} » ?\n\nCette action supprime uniquement ce Dashboard. Elle ne supprime ni la campagne ni les réponses.`))return;await grist.docApi.applyUserActions([["RemoveRecord","DASHBOARDS",row.id]]);await reloadDashboardRows();renderBuilder();document.querySelector('#status').innerHTML='<div class="status-info">Dashboard supprimé.</div>';setTimeout(()=>document.querySelector('#status').innerHTML='',1800)}
function bindBuilder(){const sel=document.querySelector('#builder-dashboard'),camp=document.querySelector('#builder-campaign'),del=document.querySelector('#delete-dashboard'),reassign=document.querySelector('#reassign-dashboard-campaign'),duplicate=document.querySelector('#duplicate-dashboard');const syncActions=()=>{const isNew=sel.value==='new';if(del)del.disabled=isNew;if(reassign)reassign.disabled=isNew;if(duplicate)duplicate.disabled=isNew};camp.onchange=()=>{const cfg={groupings:[],tabs:[{id:uid('TAB'),title:'Vue globale',blocks:[]}]};refreshBuilderGroupings(cfg);refreshBuilderTabs(cfg);refreshIndividualNoDeclarationConfig(cfg);refreshIndividualIdentityConfig(cfg);refreshBuilderPeriodConfig(cfg);document.querySelector('#builder-preview').hidden=true};sel.onchange=()=>{syncActions();if(sel.value==="new"){document.querySelector("#builder-individual-responses").checked=false;document.querySelector('#builder-name').value="";camp.value="";document.querySelector('#builder-share').innerHTML=renderShare(null);const cfg={groupings:[],tabs:[{id:uid('TAB'),title:'Vue globale',blocks:[]}]};refreshBuilderGroupings(cfg);refreshBuilderTabs(cfg);refreshIndividualNoDeclarationConfig(cfg);refreshIndividualIdentityConfig(cfg);refreshBuilderPeriodConfig(cfg);return}const r=builderRow(sel.value);rememberLastDashboard(r);document.querySelector('#builder-name').value=r?.Nom||"";camp.value=String(r?.Campagne_Code||"");document.querySelector('#builder-share').innerHTML=renderShare(r);bindShare(r);const cfg=dashboardConfig(r);document.querySelector("#builder-individual-responses").checked=cfg.showIndividualResponses===true;refreshBuilderGroupings(cfg);refreshBuilderTabs(cfg);refreshIndividualNoDeclarationConfig(cfg);refreshIndividualIdentityConfig(cfg);refreshBuilderPeriodConfig(cfg)};document.querySelector('#add-dashboard-tab').onclick=()=>addDashboardTab();document.querySelector('#save-dashboard').onclick=()=>saveBuilderDashboard().catch(e=>showBuilderError(e));if(del)del.onclick=()=>deleteBuilderDashboard().catch(e=>showBuilderError(e));if(reassign)reassign.onclick=()=>reassignBuilderDashboardCampaign().catch(e=>showBuilderError(e));if(duplicate)duplicate.onclick=()=>duplicateBuilderDashboard().catch(e=>showBuilderError(e));syncActions();document.querySelector('#preview-dashboard').onclick=()=>previewBuilderDashboard().catch(e=>showBuilderError(e));const cfg={groupings:[],tabs:[{id:uid('TAB'),title:'Vue globale',blocks:[]}]};refreshBuilderGroupings(cfg);refreshBuilderTabs(cfg);refreshIndividualNoDeclarationConfig(cfg);refreshIndividualIdentityConfig(cfg);refreshBuilderPeriodConfig(cfg);restoreLastDashboardSelection()}
function prepareCampaignData(groupCode){const loaded=state.loaded,groups=dashboardGroupRows(loaded.CAMPAGNES||[]),group=groups.find(g=>g.code===groupCode);if(!group)throw new Error('Campagne introuvable.');state.campaigns=group.rows;const version=builderCampaignVersion(group);if(!version)throw new Error('Version du questionnaire inaccessible.');const vc=codeOf(version.Version_Code),byVersion=rows=>rows.filter(r=>!('Version_Code' in r)||resolveRefCode(r.Version_Code,loaded.VERSIONS_QUESTIONNAIRES,'Version_Code')===vc);state.definition={version,questions:byVersion(loaded.QUESTIONS).filter(active),ficheTypes:byVersion(loaded.TYPES_FICHES).filter(active),choices:loaded.CHOIX_QUESTIONS.filter(active),referentials:loaded.REFERENTIELS.filter(active),referentialValues:loaded.VALEURS_REFERENTIELS.filter(active),structures:loaded.STRUCTURES.filter(active),responses:loaded.REPONSES,responseElements:loaded.ELEMENTS_REPONSE,responseValues:loaded.VALEURS_REPONSE,responseSelections:loaded.SELECTIONS_REPONSE,matrixColumns:(loaded.COLONNES_MATRICE||[]).filter(active)};const ids=new Set(group.rows.flatMap(c=>[String(c.id),codeOf(c.Campagne_Code)]));state.responses=scopedCampaignResponses(ids);const tables={REPONSES:loaded.REPONSES,ELEMENTS_REPONSE:loaded.ELEMENTS_REPONSE,VALEURS_REPONSE:loaded.VALEURS_REPONSE,SELECTIONS_REPONSE:loaded.SELECTIONS_REPONSE};state.hydrated=state.responses.map(r=>hydrateResponse(tables,state.definition,codeOf(r.Reponse_Code)||String(r.id))).filter(h=>h.response);return group}
function fmt(v){return typeof v==="number"&&!Number.isInteger(v)?v.toLocaleString("fr-FR",{maximumFractionDigits:2}):String(v??"")}
function dashboardQuestionUsesStructures(q){if(!q)return false;const refs=state.definition?.referentials||[],rc=resolveRefCode(q.Referentiel_Code,refs,"Referentiel_Code");if(!rc)return false;const ref=refs.find(r=>String(codeOf(r.Referentiel_Code))===String(rc));return String(ref?.Type_source||"VALEURS_REFERENTIELS").trim().toUpperCase()==="STRUCTURES"}
function dashboardParticipantStructure(h){const campaigns=state.campaigns||[],r=h?.response;if(!r)return"";const rawCamp=codeOf(r.Campagne_Code),c=campaigns.find(x=>String(x.id)===String(rawCamp)||String(codeOf(x.Campagne_Code))===String(rawCamp));const raw=String(c?.Valeur_personnalisation??"").trim();if(!raw)return"";const valid=(state.definition?.structures||[]).some(x=>String(codeOf(x.Structure_Code))===raw);return valid?raw:""}
function dashboardEffectiveFicheValue(src,item,raw){if(raw!==undefined&&raw!==null&&raw!=="")return raw;if(src?.kind==="fq"&&dashboardQuestionUsesStructures(src.q))return dashboardParticipantStructure(item?.h);return raw}
function valuesForSource(src,hydrated=state.hydrated){if(src.kind==="q"){const qc=src.token.slice(2);return hydrated.map(h=>({h,value:h.principalAnswers?.[qc]})).filter(x=>x.value!==undefined&&x.value!==null&&x.value!=="")}if(src.kind==="fq"){const qc=src.token.split(':').slice(2).join(':');return hydrated.flatMap(h=>(h.fiches?.[src.typeCode]||[]).map(f=>{const item={h,f,value:f.answers?.[qc]};item.value=dashboardEffectiveFicheValue(src,item,item.value);return item})).filter(x=>x.value!==undefined&&x.value!==null&&x.value!=="")}return hydrated.map(h=>({h,value:(h.fiches?.[src.typeCode]||[]).length}))}
function groupValueForItem(item,vent){if(!vent)return undefined;if(vent.kind==="q")return item.h.principalAnswers?.[vent.token.slice(2)];if(vent.kind==="fq"&&item.f&&vent.typeCode===String(item.f.typeCode||vent.typeCode)){const qc=vent.token.split(':').slice(2).join(':');return dashboardEffectiveFicheValue(vent,item,item.f.answers?.[qc])}return undefined}
function categoricalStatsForItems(src,items){
 const counts=new Map,seenByUnit=new Map;for(const item of items){const unit=dashboardItemKey(item)||`item:${seenByUnit.size}`,vals=Array.isArray(item.value)?item.value:[item.value],seen=new Set;for(const z of vals){const k=String(codeOf(z)||z||"");if(!k||k==="[object Object]"||seen.has(k))continue;seen.add(k);counts.set(k,(counts.get(k)||0)+1)}seenByUnit.set(unit,seen)}return{counts,total:seenByUnit.size,totalSelections:[...counts.values()].reduce((a,b)=>a+b,0)}
}
function statsForValues(src,values,stats){
 if(src.kind==="f"||src.q&&indicatorNumeric(src.q)&&!indicatorMatrix(src.q)){const nums=values.map(Number).filter(Number.isFinite).sort((a,b)=>a-b),o={};if(src.kind==="f"&&stats.has('total'))o.total=nums.reduce((a,b)=>a+b,0);if(stats.has('count'))o.count=nums.length;if(src.kind==="f"&&stats.has('withAny'))o.withAny=nums.filter(n=>n>0).length;if(nums.length){if(stats.has('sum'))o.sum=nums.reduce((a,b)=>a+b,0);if(stats.has('mean'))o.mean=nums.reduce((a,b)=>a+b,0)/nums.length;if(stats.has('median')){const m=Math.floor(nums.length/2);o.median=nums.length%2?nums[m]:(nums[m-1]+nums[m])/2}if(stats.has('min'))o.min=nums[0];if(stats.has('max'))o.max=nums[nums.length-1]}return o}
 if(src.q&&indicatorMatrixNumeric(src.q)){const nums=values.flatMap(flattenNumericValues).sort((a,b)=>a-b),o={};if(stats.has('count'))o.count=nums.length;if(nums.length){if(stats.has('sum'))o.sum=nums.reduce((a,b)=>a+b,0);if(stats.has('mean'))o.mean=nums.reduce((a,b)=>a+b,0)/nums.length;if(stats.has('median')){const m=Math.floor(nums.length/2);o.median=nums.length%2?nums[m]:(nums[m-1]+nums[m])/2}if(stats.has('min'))o.min=nums[0];if(stats.has('max'))o.max=nums[nums.length-1]}return o}
 if(src.q&&indicatorTextual(src.q)){const flat=values.flatMap(v=>Array.isArray(v)?v:[v]).map(v=>String(v??'').trim()).filter(Boolean),o={};if(stats.has('count'))o.count=flat.length;if(stats.has('distinct'))o.distinct=new Set(flat).size;return o}
 const counts=new Map;for(const v of values)for(const z of(Array.isArray(v)?v:[v])){const k=String(codeOf(z)||z);if(k&&k!=="[object Object]")counts.set(k,(counts.get(k)||0)+1)}return{counts,total:values.length,totalSelections:[...counts.values()].reduce((a,b)=>a+b,0)}
}
function metricLabels(src){return src.kind==="f"?{total:"Nombre total",withAny:"Répondants avec au moins une fiche",mean:"Moyenne par répondant",min:"Minimum",max:"Maximum"}:{count:"Nombre",distinct:"Valeurs distinctes",sum:"Somme",mean:"Moyenne",median:"Médiane",min:"Minimum",max:"Maximum",totalSelections:"Total des sélections",meanSelections:"Sélections moyennes"}}
function matrixValueAt(value,rowCode,colCode){const row=value?.[rowCode];if(row==null)return undefined;if(colCode==null)return row;return row&&typeof row==="object"&&!Array.isArray(row)?row[colCode]:undefined}
function matrixGlobalHtml(src,items,stats,display,chart,sortOrder="auto"){
 const q=src.q,rows=matrixRowsForQuestion(q),unitCount=answeredUnitCount(items);
 if(!rows.length)return '<div class="help">Aucune ligne de matrice disponible.</div>';
 if(indicatorMatrixCategorical(q)){
  const labels=indicatorChoiceLabels(q),choiceCodes=[...labels.keys()];
  const data=rows.map(r=>{const rc=String(codeOf(r.Question_Code)),counts=new Map(choiceCodes.map(c=>[c,0])),answered=new Set;for(const item of items){const raw=item.value?.[rc];const vals=Array.isArray(raw)?raw:[raw];const clean=vals.map(v=>String(codeOf(v)||v||"")).filter(Boolean);if(clean.length)answered.add(dashboardItemKey(item));for(const c of clean)counts.set(c,(counts.get(c)||0)+1)}return{r,counts,answered:answered.size}});
  const head=[...labels.values()];const table=`<div class="dash-table-wrap"><table class="dash-table compact"><thead><tr><th>Ligne</th>${head.map(l=>`<th>${escapeHtml(l)}</th>`).join('')}</tr></thead><tbody>${data.map(x=>`<tr><td>${escapeHtml(matrixRowLabel(x.r))}</td>${choiceCodes.map(c=>{const n=x.counts.get(c)||0;const pct=x.answered?100*n/x.answered:0;return `<td>${stats.has('count')?n:''}${stats.has('percent')?` (${pct.toFixed(1)} %)`:''}</td>`}).join('')}</tr>`).join('')}</tbody></table></div>`;
  const totalSelections=data.reduce((a,x)=>a+[...x.counts.values()].reduce((s,n)=>s+n,0),0),summary=indicatorKpis([["Réponses/fiches",unitCount],["Sélections",totalSelections]]);return summary+(display==="chart"?"":table)
 }
 const cols=matrixColumnsForQuestion(q);if(!cols.length)return '<div class="help">Aucune colonne de matrice disponible.</div>';
 const statKeys=["count","sum","mean","median","min","max","distinct"].filter(k=>stats.has(k));if(!statKeys.length)statKeys.push("count");const short={count:"n",sum:"Σ",mean:"Moy.",median:"Méd.",min:"Min",max:"Max",distinct:"Distinctes"};
 const tableRows=rows.map(r=>{const rc=String(codeOf(r.Question_Code));return{label:matrixRowLabel(r),cells:cols.map(c=>{const cc=String(codeOf(c.ColonneMatrice_Code));const vals=items.map(i=>matrixValueAt(i.value,rc,cc)).filter(v=>v!==undefined&&v!==null&&v!=="");if(indicatorMatrixNumeric(q)){const d=statsForValues({q:{Type_question:"Nombre"}},vals,new Set(statKeys));return statKeys.map(k=>`${short[k]||k} ${fmt(d[k]??"")}`).join(" · ")}const clean=vals.map(v=>String(v).trim()).filter(Boolean);return statKeys.map(k=>`${short[k]||k} ${k==="distinct"?new Set(clean).size:clean.length}`).join(" · ")})}});
 const table=`<div class="dash-table-wrap"><table class="dash-table compact"><thead><tr><th>Ligne</th>${cols.map(c=>`<th>${escapeHtml(matrixColumnLabel(c))}</th>`).join('')}</tr></thead><tbody>${tableRows.map(r=>`<tr><td>${escapeHtml(r.label)}</td>${r.cells.map(v=>`<td>${escapeHtml(v)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;return indicatorKpis([["Réponses/fiches",unitCount]])+(display==="chart"?"":table)
}
function categoricalCrossHtml(src,items,vent,stats,display,chart,showTotalRow=false,sortOrder="auto",showUnitColumn=true,unitColumnLabel="Unités",showEmptyGroups=false){
 const pairs=ventilationItems(src,items,vent),labels=indicatorChoiceLabels(src.q),native=[...labels.values()],groups=new Map;
 if(showEmptyGroups)dashboardSeedVentilationGroups(vent,groups,()=>({units:new Set,counts:new Map,totalSelections:0}));
 for(const p of pairs){const gl=vent.kind==='grouping'?String(p.group):indicatorGroupLabel(vent.q,p.group);if(!groups.has(gl))groups.set(gl,{units:new Set,counts:new Map,totalSelections:0});const g=groups.get(gl),key=dashboardItemKey(p.item||{});if(key)g.units.add(key);const arr=Array.isArray(p.value)?p.value:[p.value],seen=new Set;for(const z of arr){const c=String(codeOf(z)||z||'');if(!c||seen.has(c))continue;seen.add(c);const pairKey=`${key}::${c}`;if(!g.seenPairs)g.seenPairs=new Set;if(key&&g.seenPairs.has(pairKey))continue;if(key)g.seenPairs.add(pairKey);g.counts.set(c,(g.counts.get(c)||0)+1);g.totalSelections++}}
 const seen=new Set(labels.keys());for(const g of groups.values())for(const c of g.counts.keys())seen.add(c);const codes=[...seen],groupRows=dashboardSortRows([...groups].filter(([,g])=>showEmptyGroups||g.totalSelections>0).map(([label,g])=>({label,g,__freq:g.units.size,__value:g.totalSelections})),sortOrder,dashboardVentNativeOrder(vent));
 const totalUnits=new Set, totalCounts=new Map, totalSelectionsByUnit=new Map,totalSeenPairs=new Set;for(const p of pairs){const key=dashboardItemKey(p.item||{});if(key)totalUnits.add(key);const seen=new Set;for(const z of(Array.isArray(p.value)?p.value:[p.value])){const c=String(codeOf(z)||z||'');if(!c||seen.has(c))continue;seen.add(c);const pairKey=`${key}::${c}`;if(key&&totalSeenPairs.has(pairKey))continue;if(key)totalSeenPairs.add(pairKey);totalCounts.set(c,(totalCounts.get(c)||0)+1);if(key){if(!totalSelectionsByUnit.has(key))totalSelectionsByUnit.set(key,new Set);totalSelectionsByUnit.get(key).add(c)}}}const totalDenom=totalUnits.size||answeredUnitCount(items);const totalRow=showTotalRow?`<tfoot><tr class="dash-total-row"><th>Total</th>${codes.map(c=>{const n=totalCounts.get(c)||0,pct=totalDenom?100*n/totalDenom:0;return `<th>${stats.has('count')?n:''}${stats.has('percent')?` (${pct.toFixed(1)} %)`:''}</th>`}).join('')}${showUnitColumn?`<th>${totalDenom}</th>`:''}</tr></tfoot>`:"";const table=display!=="chart"?`<div class="dash-table-wrap"><table class="dash-table compact"><thead><tr><th>${escapeHtml(vent.label??'Ventilation')}</th>${codes.map(c=>`<th>${escapeHtml(labels.get(c)||c)}</th>`).join('')}${showUnitColumn?`<th>${escapeHtml(unitColumnLabel||'Unités')}</th>`:''}</tr></thead><tbody>${groupRows.map(r=>`<tr><td>${escapeHtml(r.label)}</td>${codes.map(c=>{const n=r.g.counts.get(c)||0,pct=r.g.units.size?100*n/r.g.units.size:0;return `<td>${stats.has('count')?n:''}${stats.has('percent')?` (${pct.toFixed(1)} %)`:''}</td>`}).join('')}${showUnitColumn?`<td>${r.g.units.size}</td>`:''}</tr>`).join('')}</tbody>${totalRow}</table></div>`:"";
 let graph="";if(display!=="table"&&chart!=="none")graph=groupRows.map(r=>`<div class="indicator-subgroup"><strong>${escapeHtml(r.label)}</strong>${chart==="pie"?indicatorPie((showEmptyGroups?codes.map(c=>({label:labels.get(c)||c,n:r.g.counts.get(c)||0})):codes.map(c=>({label:labels.get(c)||c,n:r.g.counts.get(c)||0})).filter(x=>x.n)),r.g.totalSelections):indicatorBar((showEmptyGroups?codes.map(c=>({label:labels.get(c)||c,n:r.g.counts.get(c)||0})):codes.map(c=>({label:labels.get(c)||c,n:r.g.counts.get(c)||0})).filter(x=>x.n)),r.g.units.size,stats.has('percent'))}</div>`).join('');return graph+table
}
function textVentHtml(src,items,vent,stats,display,chart,showTotalRow=false,sortOrder="auto",showEmptyGroups=false){
 const pairs=ventilationItems(src,items,vent),groups=new Map;if(showEmptyGroups)dashboardSeedVentilationGroups(vent,groups,()=>[]);for(const p of pairs){const l=vent.kind==='grouping'?String(p.group):indicatorGroupLabel(vent.q,p.group);if(!groups.has(l))groups.set(l,[]);groups.get(l).push(p.value)}const rows=dashboardSortRows([...groups].map(([label,vals])=>{const clean=vals.flatMap(v=>Array.isArray(v)?v:[v]).map(v=>String(v??'').trim()).filter(Boolean);return{label,count:clean.length,distinct:new Set(clean).size,__freq:clean.length}}),sortOrder,dashboardVentNativeOrder(vent));const graph=display!=="table"&&chart!=="none"?indicatorBar(rows.map(r=>({label:r.label,n:r.count})),1,false):"";const totalRow=showTotalRow?`<tfoot><tr class="dash-total-row"><th>Total</th>${stats.has('count')?`<th>${rows.reduce((a,r)=>a+(r.count||0),0)}</th>`:''}${stats.has('distinct')?`<th>${new Set(pairs.flatMap(p=>(Array.isArray(p.value)?p.value:[p.value])).map(v=>String(v??'').trim()).filter(Boolean)).size}</th>`:''}</tr></tfoot>`:"";const table=display!=="chart"?`<div class="dash-table-wrap"><table class="dash-table compact"><thead><tr><th>${escapeHtml(vent.label??'Ventilation')}</th>${stats.has('count')?'<th>Réponses</th>':''}${stats.has('distinct')?'<th>Valeurs distinctes</th>':''}</tr></thead><tbody>${rows.map(r=>`<tr><td>${escapeHtml(r.label)}</td>${stats.has('count')?`<td>${r.count}</td>`:''}${stats.has('distinct')?`<td>${r.distinct}</td>`:''}</tr>`).join('')}</tbody>${totalRow}</table></div>`:"";return graph+table
}
function customGlobalHtml(src,items,stats,display,chart,sortOrder="auto"){
 if(src.q&&indicatorMatrix(src.q))return matrixGlobalHtml(src,items,stats,display,chart,sortOrder);
 const data=src.q&&indicatorHasChoices(src.q)?categoricalStatsForItems(src,items):statsForValues(src,items.map(x=>x.value),stats);
 if(data.counts){const labels=indicatorChoiceLabels(src.q),rows=dashboardSortRows([...data.counts].map(([k,n])=>({label:labels.get(k)||k,n})),sortOrder,[...labels.values()]),units=answeredUnitCount(items),denom=indicatorMulti(src.q)?units:data.total,graph=display!=="table"?(chart==="pie"?indicatorPie(rows,data.totalSelections||data.total):chart==="bar"?indicatorBar(rows,denom,stats.has('percent')):""):"",table=display!=="chart"?`<div class="metric-table">${rows.map(r=>`<div><span>${escapeHtml(r.label)}</span><strong>${stats.has('count')?r.n:''}${stats.has('percent')&&denom?` (${(100*r.n/denom).toFixed(1)} %)`:''}</strong></div>`).join('')}</div>`:"",extra=indicatorMulti(src.q)?indicatorKpis([...(stats.has('totalSelections')?[["Total des sélections",data.totalSelections]]:[]),...(stats.has('meanSelections')?[["Sélections moyennes",units?data.totalSelections/units:0]]:[]) ]):"";return extra+graph+table}
 const labels=metricLabels(src),parts=Object.entries(data).filter(([k])=>stats.has(k)||k==='total'&&stats.has('total')).map(([k,v])=>[labels[k]||k,v]);return indicatorKpis(parts)
}
function ficheRowByElementId(h,id){const wanted=String(id??"");if(!wanted)return null;for(const [typeCode,rows] of Object.entries(h.fiches||{})){const row=(rows||[]).find(x=>String(x.elementId??"")===wanted);if(row)return{row,typeCode}}return null}
function ficheBelongsTo(h,child,parent){let cur=child;const target=String(parent?.elementId??"");const seen=new Set;while(cur&&cur.parentElementId!=null){const pid=String(cur.parentElementId);if(pid===target)return true;if(seen.has(pid))break;seen.add(pid);cur=ficheRowByElementId(h,pid)?.row||null}return false}
function ficheAncestorOfType(h,row,typeCode){let cur=row,seen=new Set;while(cur?.parentElementId!=null){const pid=String(cur.parentElementId);if(seen.has(pid))break;seen.add(pid);const found=ficheRowByElementId(h,pid);if(!found)return null;if(String(found.typeCode)===String(typeCode))return found.row;cur=found.row}return null}
function nonEmptyGroups(raw){const vals=Array.isArray(raw)?raw:[raw];return vals.filter(v=>v!==undefined&&v!==null&&v!=="")}
function groupingComparableKeys(base,value){const raw=String(codeOf(value)||value||"").trim(),keys=new Set(raw?[raw]:[]);if(!raw||!base?.q)return keys;const labels=questionChoiceLabels(base.q);if(labels.has(raw))keys.add(String(labels.get(raw)));for(const [code,label] of labels){if(String(label)===raw){keys.add(String(code));keys.add(String(label))}}if(dashboardQuestionUsesStructures(base.q)){for(const row of state.definition?.structures||[]){const id=String(row?.id??"").trim(),code=String(codeOf(row?.Structure_Code)||"").trim(),label=String(first(row,["Nom","Libelle","Libellé","Structure_Code"],code)||"").trim();if([id,code,label].filter(Boolean).includes(raw)){if(id)keys.add(id);if(code)keys.add(code);if(label)keys.add(label)}}}return keys}
function groupingMatchesValue(base,value,configuredValues){const actual=groupingComparableKeys(base,value);for(const configured of configuredValues||[]){const expected=groupingComparableKeys(base,configured);for(const key of expected)if(actual.has(key))return true}return false}
function ventilationGroupsForItem(src,item,vent){if(vent.kind==="grouping"){const base=vent.base||null;if(!base)return[];let raw=ventilationGroupsForItem(src,item,base);if(!raw.length&&vent.fallback?.kind==="q")raw=nonEmptyGroups(item.h.principalAnswers?.[vent.fallback.token.slice(2)]);const out=new Set;for(const v of raw){for(const g of vent.grouping?.groups||[])if(groupingMatchesValue(base,v,g.values)&&g.label)out.add(g.label)}return [...out]}if(vent.kind==="q")return nonEmptyGroups(item.h.principalAnswers?.[vent.token.slice(2)]);if(vent.kind!=="fq")return[];const qc=vent.token.split(':').slice(2).join(':');if(src.kind==="q"){const values=new Set;for(const row of(item.h.fiches?.[vent.typeCode]||[])){const raw=row.answers?.[qc],effective=dashboardEffectiveFicheValue(vent,{h:item.h,f:row},raw);for(const v of nonEmptyGroups(effective))values.add(String(codeOf(v)||v))}return [...values]}if((src.kind==="fq"||src.kind==="f")&&item.f){if(String(vent.typeCode)===String(src.typeCode)){const raw=item.f.answers?.[qc],effective=dashboardEffectiveFicheValue(vent,item,raw);return nonEmptyGroups(effective)}if(indicatorIsDescendantFicheType(vent.typeCode,src.typeCode)){const values=new Set;for(const row of(item.h.fiches?.[vent.typeCode]||[])){if(!ficheBelongsTo(item.h,row,item.f))continue;const effective=dashboardEffectiveFicheValue(vent,{h:item.h,f:row},row.answers?.[qc]);for(const v of nonEmptyGroups(effective))values.add(String(codeOf(v)||v))}if(!values.size&&dashboardQuestionUsesStructures(vent.q)){const fallback=dashboardParticipantStructure(item.h);if(fallback)values.add(String(fallback))}return [...values]}if(indicatorIsDescendantFicheType(src.typeCode,vent.typeCode)){const ancestor=ficheAncestorOfType(item.h,item.f,vent.typeCode);if(ancestor){const effective=dashboardEffectiveFicheValue(vent,{h:item.h,f:ancestor},ancestor.answers?.[qc]);return nonEmptyGroups(effective)}return dashboardQuestionUsesStructures(vent.q)?nonEmptyGroups(dashboardParticipantStructure(item.h)):[]}}return[]}
function ventilationItems(src,items,vent){if(src.kind==="f"){const baseVent=vent.kind==="grouping"?vent.base:vent,spec=indicatorFicheGroupSpec(baseVent?.token,src.typeCode);if(!spec)return[];const pairs=state.hydrated.flatMap(h=>indicatorFicheCountGroupData(h,src.typeCode,spec));if(vent.kind!=="grouping")return pairs.map(([group,value])=>({group,value}));const out=[];for(const [raw,value] of pairs){const key=String(codeOf(raw)||raw);for(const g of vent.grouping?.groups||[])if((g.values||[]).map(String).includes(key)&&g.label)out.push({group:g.label,value})}return out}const out=[];for(const item of items)for(const group of ventilationGroupsForItem(src,item,vent))out.push({group,value:item.value,item});return out}
function customVentHtml(src,items,vent,stats,display,chart,showTotalRow=false,sortOrder="auto",showUnitColumn=true,unitColumnLabel="Unités",showEmptyGroups=false){
 if(src.q&&indicatorMatrix(src.q)){const pairs=ventilationItems(src,items,vent),groups=new Map;if(showEmptyGroups)dashboardSeedVentilationGroups(vent,groups,()=>new Map);for(const p of pairs){const l=vent.kind==='grouping'?String(p.group):indicatorGroupLabel(vent.q,p.group);if(!groups.has(l))groups.set(l,new Map);if(p.item)groups.get(l).set(dashboardItemKey(p.item),p.item)}if(!groups.size)return'<div class="help">Aucune donnée disponible pour cette ventilation.</div>';const rows=dashboardSortRows([...groups].map(([label,m])=>({label,m,__freq:m.size})),sortOrder,dashboardVentNativeOrder(vent));return rows.map(r=>`<div class="indicator-subgroup"><h5>${escapeHtml(r.label)}</h5>${matrixGlobalHtml(src,[...r.m.values()],stats,display,chart,sortOrder)}</div>`).join('')}
 if(src.q&&indicatorHasChoices(src.q))return categoricalCrossHtml(src,items,vent,stats,display,chart,showTotalRow,sortOrder,showUnitColumn,unitColumnLabel,showEmptyGroups);
 if(src.q&&indicatorTextual(src.q))return textVentHtml(src,items,vent,stats,display,chart,showTotalRow,sortOrder,showEmptyGroups);
 const pairs=ventilationItems(src,items,vent),groups=new Map;if(showEmptyGroups)dashboardSeedVentilationGroups(vent,groups,()=>[]);for(const p of pairs){const label=vent.kind==='grouping'?String(p.group):indicatorGroupLabel(vent.q,p.group);if(!groups.has(label))groups.set(label,[]);groups.get(label).push(p.value)}if(!groups.size)return'<div class="help">Aucune donnée disponible pour cette ventilation.</div>';const labels=metricLabels(src),rows=dashboardSortRows([...groups].map(([label,vals])=>({label,__freq:vals.length,...statsForValues(src,vals,stats)})),sortOrder,dashboardVentNativeOrder(vent),Object.keys(labels).filter(k=>stats.has(k)).find(k=>k!=='count')||Object.keys(labels).find(k=>stats.has(k))||"count"),keys=Object.keys(labels).filter(k=>stats.has(k)),metric=keys.find(k=>k!=='count')||keys[0],graph=display!=="table"&&chart!=="none"&&metric?indicatorBar(rows.map(r=>({label:r.label,n:Number(r[metric])||0})),1,false):"",totalRow=showTotalRow?`<tfoot><tr class="dash-total-row"><th>Total</th>${keys.map(k=>{const nums=rows.map(r=>Number(r[k])).filter(Number.isFinite);const total=nums.reduce((a,v)=>a+v,0);return `<th>${escapeHtml(fmt(total))}</th>`}).join('')}</tr></tfoot>`:"",table=display!=="chart"?`<div class="dash-table-wrap"><table class="dash-table compact"><thead><tr><th>${escapeHtml(vent.label)}</th>${keys.map(k=>`<th>${escapeHtml(labels[k])}</th>`).join('')}</tr></thead><tbody>${rows.map(r=>`<tr><td>${escapeHtml(r.label)}</td>${keys.map(k=>`<td>${escapeHtml(fmt(r[k]))}</td>`).join('')}</tr>`).join('')}</tbody>${totalRow}</table></div>`:"";return graph+table}

function runtimeVentilation(group,b,cfg){if(String(b.groupBy||"").startsWith('grp:')){const id=String(b.groupBy).slice(4),g=normalizeDashboardGroupings(cfg).find(x=>String(x.id)===id);if(g){const base=sourceByToken(group,g.source);return{token:b.groupBy,label:g.name||'Regroupement',kind:'grouping',grouping:g,q:base?.q,base,fallback:g.fallbackSource?sourceByToken(group,g.fallbackSource):null}}}return sourceByToken(group,b.groupBy)}
function trackingCampaignIdSet(){return new Set((state.campaigns||[]).flatMap(c=>[String(c.id),String(codeOf(c.Campagne_Code)||"")]).filter(Boolean))}
function trackingResponseRowsForCampaign(c){const ids=new Set([String(c?.id||""),String(codeOf(c?.Campagne_Code)||"")]);return (state.responses||[]).filter(r=>ids.has(String(codeOf(r.Campagne_Code)||"")))}
function trackingIsValidated(r){const st=String(r?.Statut||"").trim().toLowerCase();return st.includes("valid")||Boolean(r?.Date_validation)||Boolean(r?.Valide_le)}
function trackingStructureLabel(code,label=""){const key=String(codeOf(code)||code||"").trim();const structures=state.definition?.structures||[];const row=structures.find(x=>String(x.id)===key||String(codeOf(x.Structure_Code))===key);return String(first(row,["Nom","Libelle","Libellé","Structure_Code"],label||key||"Non renseigné"))}
function trackingUnits(){const ids=trackingCampaignIdSet(),dest=(state.loaded?.DESTINATAIRES_CAMPAGNE||[]).filter(d=>active(d)&&ids.has(String(codeOf(d.Campagne_Code)||""))),parts=(state.loaded?.PARTICIPATIONS||[]).filter(p=>ids.has(String(codeOf(p.Campagne_Code)||"")));if(dest.length){return dest.map(d=>{const dkey=String(d.id),dc=String(codeOf(d.Destinataire_Code)||""),pRows=parts.filter(p=>[dkey,dc].includes(String(codeOf(p.Destinataire_Code)||""))),pIds=new Set(pRows.flatMap(p=>[String(p.id),String(codeOf(p.Participation_Code)||"")]).filter(Boolean)),responses=(state.responses||[]).filter(r=>pIds.has(String(codeOf(r.Participation_Code)||""))),respondent=responses.length>0,validated=responses.some(trackingIsValidated),scode=resolveRefCode(d.Structure_Code,state.definition?.structures||[],"Structure_Code")||codeOf(d.Structure_Code);return{key:`dest:${d.id}`,label:String(first(d,["Nom","Email","Identifiant_externe","Destinataire_Code"],dc||`Destinataire ${d.id}`)),structureCode:String(scode||""),structureLabel:trackingStructureLabel(scode),respondent,validated,inprogress:respondent&&!validated}})}const campaigns=state.campaigns||[];return campaigns.map(c=>{const responses=trackingResponseRowsForCampaign(c),respondent=responses.length>0,validated=responses.some(trackingIsValidated),scode=String(c.Valeur_personnalisation||resolveRefCode(c.Structure_Code,state.definition?.structures||[],"Structure_Code")||codeOf(c.Structure_Code)||""),slabel=String(c.Valeur_personnalisation_Libelle||trackingStructureLabel(scode));return{key:`camp:${c.id}`,label:slabel||String(c.Nom||c.Campagne_Code||`Campagne ${c.id}`),structureCode:scode,structureLabel:trackingStructureLabel(scode,slabel),respondent,validated,inprogress:respondent&&!validated}})}
function trackingMetricValue(metric,units){const total=units.length,respondents=units.filter(x=>x.respondent).length,validated=units.filter(x=>x.validated).length,inprogress=units.filter(x=>x.inprogress).length;if(metric==="participants")return total;if(metric==="respondents")return respondents;if(metric==="nonrespondents")return Math.max(0,total-respondents);if(metric==="inprogress")return inprogress;if(metric==="validated")return validated;if(metric==="responseRate")return total?100*respondents/total:0;if(metric==="validationRate")return total?100*validated/total:0;return 0}
function trackingMetricLabel(metric){return({participants:"Participants ciblés",respondents:"Répondants",nonrespondents:"Non-répondants",inprogress:"En cours / Brouillon",validated:"Validés",responseRate:"Taux de réponse",validationRate:"Taux de validation"})[metric]||"Suivi de campagne"}
function trackingMetricIsRate(metric){return metric==="responseRate"||metric==="validationRate"}
function trackingGroups(showEmpty=false){const groups=new Map;if(showEmpty){for(const s of(state.definition?.structures||[]).filter(active)){const code=String(codeOf(s.Structure_Code)||"");if(code)groups.set(trackingStructureLabel(code),[])}}for(const u of trackingUnits()){const label=String(u.structureLabel||u.label||"Non renseigné");if(!groups.has(label))groups.set(label,[]);groups.get(label).push(u)}return groups}
function renderTrackingIndicatorBlock(src,b){const units=trackingUnits(),metric=src.metric||String(src.token||"").split(":")[1],label=trackingMetricLabel(metric),scope=b.scope||"global",display=b.display||"both",chart=b.chart||"bar",sortOrder=b.sortOrder||"auto",globalTitle=String(b.globalLabel||"").trim()||"Global",ventTitle=b.hideVentilationLabel===true?"":String(b.ventilationLabel||"").trim()||"Ventilation par structure",rate=trackingMetricIsRate(metric),format=v=>rate?`${Number(v).toLocaleString("fr-FR",{maximumFractionDigits:1})} %`:fmt(v);let global="";if(scope!=="ventilation"){const value=trackingMetricValue(metric,units);global=`<div class="indicator-part"><h4>${escapeHtml(globalTitle)}</h4>${indicatorKpis([[label,rate?`${Number(value).toLocaleString("fr-FR",{maximumFractionDigits:1})} %`:value]])}</div>`}let cross="";if(scope!=="global"){if(String(b.groupBy||"")!=="track:structure")cross='<div class="help">Sélectionnez « Structure / destinataire » pour la ventilation du suivi.</div>';else{const groups=trackingGroups(b.showEmptyGroups===true),rows=dashboardSortRows([...groups].map(([label,items])=>({label,n:trackingMetricValue(metric,items),__freq:items.length})),sortOrder,[...groups.keys()]);const graph=display!=="table"&&chart!=="none"?(chart==="pie"&&!rate?indicatorPie(rows,rows.reduce((a,r)=>a+(Number(r.n)||0),0)):indicatorBar(rows,rate?100:Math.max(1,...rows.map(r=>Number(r.n)||0)),false)):"",totalValue=trackingMetricValue(metric,units),totalRow=b.showTotalRow?`<tfoot><tr class="dash-total-row"><th>Total</th><th>${escapeHtml(format(totalValue))}</th></tr></tfoot>`:"",table=display!=="chart"?`<div class="dash-table-wrap"><table class="dash-table compact"><thead><tr><th>Structure / destinataire</th><th>${escapeHtml(label)}</th></tr></thead><tbody>${rows.map(r=>`<tr><td>${escapeHtml(r.label)}</td><td>${escapeHtml(format(r.n))}</td></tr>`).join("")}</tbody>${totalRow}</table></div>`:"";cross=`<div class="indicator-part">${ventTitle?`<h4>${escapeHtml(ventTitle)}</h4>`:""}${graph}${table}</div>`}}return `<div class="indicator-card">${b.title?`<h3>${escapeHtml(b.title)}</h3>`:`<h3>${escapeHtml(label)}</h3>`}${global}${cross}</div>`}
function renderCustomIndicatorBlock(b,group,cfg={}){const src=sourceByToken(group,b.source);if(!src)return'<div class="dash-card"><div class="help">Question source non configurée.</div></div>';if(src.kind==="tracking")return renderTrackingIndicatorBlock(src,b);const stats=new Set(b.stats?.length?b.stats:defaultStatsForSource(src));
 if(b.onlyNoDeclaration===true&&!individualNoDeclarationRules(cfg).length)return `<div class="dash-card"><h3>${escapeHtml(b.title||src.label)}</h3><div class="help">Filtre « Rien à déclarer » : aucune modalité n’est configurée dans le classement des réponses individuelles. Configurez une règle avant d’utiliser cet indicateur.</div></div>`;
 const filteredHydrated=b.onlyNoDeclaration===true?selectedNoDeclarationHydrated(state.hydrated,individualNoDeclarationRules(cfg),qc=>{const q=(state.definition?.questions||[]).find(x=>codeOf(x.Question_Code)===qc);return q?questionChoiceLabels(q):new Map()}):state.hydrated;
 const items=valuesForSource(src,filteredHydrated),scope=b.scope||'global',display=b.display||'both',chart=b.chart||'bar',vent=runtimeVentilation(group,b,cfg);const globalTitle=String(b.globalLabel||"").trim()||"Global",ventilationTitle=b.hideVentilationLabel===true?"":String(b.ventilationLabel||"").trim()||(vent?`Ventilation par ${vent.label}`:"Ventilation"),displayVent=vent?{...vent,label:b.hideVentilationLabel===true?"":String(b.ventilationLabel||"").trim()||vent.label}:null;const sortOrder=b.sortOrder||"auto",global=scope!=="ventilation"?`<div class="indicator-part"><h4>${escapeHtml(globalTitle)}</h4>${customGlobalHtml(src,items,stats,display,chart,sortOrder)}</div>`:"";const unitLabel=String(b.unitColumnLabel||"").trim()||defaultUnitColumnLabel(src,group),showUnitColumn=b.showUnitColumn!==false,showEmptyGroups=b.showEmptyGroups===true;const cross=scope!=="global"?(vent?`<div class="indicator-part">${ventilationTitle?`<h4>${escapeHtml(ventilationTitle)}</h4>`:""}${customVentHtml(src,items,displayVent,stats,display,chart,b.showTotalRow===true,sortOrder,showUnitColumn,unitLabel,showEmptyGroups)}</div>`:'<div class="help">Sélectionnez une question de ventilation.</div>'):"";return `<div class="indicator-card">${b.title?`<h3>${escapeHtml(b.title)}</h3>`:`<h3>${escapeHtml(src.label)}</h3>`}${global}${cross}${b.showPrecisions===true?dashboardPrecisionSources(group,src).map(precision=>`<div class="indicator-part">${renderTextResponsesBlock({source:precision.token,textMode:'list',textLimit:'10',textShowStructure:true},group)}</div>`).join(''):''}</div>`}
function applyReuseDisplay(html,display){if(display==="inherit"||display==="both")return html;if(display==="chart")return `<div class="reuse-only-chart">${html}</div>`;if(display==="table")return `<div class="reuse-only-table">${html}</div>`;return html}
function dashboardNumericGroupNumber(value){if(value===null||value===undefined||String(value).trim()==="")return null;const n=Number(String(value).replace(/[\s\u00a0\u202f]/g,"").replace(",","."));return Number.isFinite(n)?n:null}
function dashboardNumericGroupStructure(h,i){const r=h.response||{},parts=state.loaded?.PARTICIPATIONS||[],dest=state.loaded?.DESTINATAIRES_CAMPAGNE||[],pc=String(codeOf(r.Participation_Code)||"");const part=parts.find(p=>String(p.id)===pc||String(codeOf(p.Participation_Code))===pc);if(part){const dc=String(codeOf(part.Destinataire_Code)||"");const d=dest.find(x=>String(x.id)===dc||String(codeOf(x.Destinataire_Code))===dc);if(d){const sc=codeOf(d.Structure_Code)||d.Valeur_personnalisation||d.Nom||d.Libelle||"";if(sc)return trackingStructureLabel(sc,String(sc))}}const responseStructure=dashboardParticipantStructure(h);if(responseStructure)return trackingStructureLabel(responseStructure);const structureQ=(state.definition?.questions||[]).find(q=>!q.TypeFiche_Code&&/structure/i.test(String(codeOf(q.Question_Code)||"")));const raw=structureQ?h.principalAnswers?.[codeOf(structureQ.Question_Code)]:"";if(raw)return trackingStructureLabel(raw,String(raw));return String(r.Nom_repondant||r.Repondant||responseLabel(h,i)||`Réponse ${i+1}`)}
function renderNumericGroupBlock(b,group,cfg={}){
 const members=(b.numericMembers||[]).map(m=>typeof m==="string"?{token:m,label:""}:m).filter(m=>m?.token);
 const valid=members.map(m=>({m,src:sourceByToken(group,m.token)})).filter(x=>x.src&&(x.src.kind==="f"||((x.src.kind==="q"||x.src.kind==="fq")&&x.src.q&&!indicatorMatrix(x.src.q))));
 if(!valid.length)return '<div class="dash-card"><div class="help">Sélectionnez au moins un indicateur dans le constructeur.</div></div>';
 const scope=b.numericScope||"structure",detail=b.numericView!=="total",showTotal=b.numericShowTotal!==false,showGrand=b.numericShowGrandTotal!==false;
 const vent=scope==="ventilation"?runtimeVentilation(group,{groupBy:b.numericGroupBy||""},cfg):null;
 if(scope==="ventilation"&&!vent)return '<div class="dash-card"><div class="help">Sélectionnez une variable ou un regroupement de ventilation.</div></div>';
 const metrics=valid.map(({m,src})=>m.metric==="count"||src.kind==="f"||!src.q||!indicatorNumeric(src.q)?"count":"sum");
 const include=valid.map(({m},j)=>Object.hasOwn(m,"includeTotal")?m.includeTotal:metrics[j]==="sum");
 const data=new Map,all=Array(valid.length).fill(0),counts=Array(valid.length).fill(0);
 const empty=()=>({sums:Array(valid.length).fill(0),counts:Array(valid.length).fill(0)});
 let overlapping=false,withoutGroup=0;
 const add=(label,j,n)=>{if(!data.has(label))data.set(label,empty());const r=data.get(label);r.sums[j]+=n;r.counts[j]++};
 for(const [i,h] of state.hydrated.entries())valid.forEach(({src},j)=>{
  let items;
  if(src.kind==="f")items=(h.fiches?.[src.typeCode]||[]).filter(f=>!state.periodCode||!f.periodeCode||String(f.periodeCode)===String(state.periodCode)).map(f=>({h,f,value:1}));
  else if(src.kind==="fq")items=(h.fiches?.[src.typeCode]||[]).filter(f=>!state.periodCode||!f.periodeCode||String(f.periodeCode)===String(state.periodCode)).map(f=>{const item={h,f,value:f.answers?.[src.token.split(':').slice(2).join(':')]};item.value=dashboardEffectiveFicheValue(src,item,item.value);return item});
  else items=[{h,value:h.principalAnswers?.[src.token.slice(2)]}];
  for(const item of items){const raw=item.value;
   if(raw===null||raw===undefined||raw===""||(Array.isArray(raw)&&!raw.length))continue;
   const n=metrics[j]==="count"?1:dashboardNumericGroupNumber(raw);if(n===null)continue;
   all[j]+=n;counts[j]++;
   if(scope==="global"){add('__global__',j,n);continue}
   if(scope==="structure"){add(dashboardNumericGroupStructure(h,i),j,n);continue}
   const groups=ventilationGroupsForItem(src,item,vent);
   if(!groups.length){withoutGroup++;continue}
   if(groups.length>1)overlapping=true;
   for(const rawGroup of new Set(groups.map(g=>vent.kind==='grouping'?String(g):indicatorGroupLabel(vent.q,g))))add(rawGroup,j,n);
  }
 });
 const labels=valid.map(({m,src})=>String(m.label||"").trim()||(src.kind==="f"?src.label:questionLabel(src.q)));
 const fmtCell=(n,count)=>count?fmt(n):'—',sum=r=>r.sums.reduce((a,n,j)=>a+(include[j]?n:0),0),has=r=>r.counts.some((n,j)=>include[j]&&n>0);
 const showZeroRows=b.numericShowZeroRows===true;
 const numericOrder=b.numericSortOrder||'auto';
 const numericRowCompare=(a,b)=>{const labelCmp=String(a[0]).localeCompare(String(b[0]),'fr',{numeric:true});const av=sum(a[1]),bv=sum(b[1]);const af=a[1].counts.reduce((x,y)=>x+y,0),bf=b[1].counts.reduce((x,y)=>x+y,0);let diff=0;
  if(numericOrder==='reverse'||numericOrder==='alpha_desc')return -labelCmp;
  if(numericOrder==='frequency_asc')diff=af-bf;
  else if(numericOrder==='frequency_desc')diff=bf-af;
  else if(numericOrder==='value_asc')diff=av-bv;
  else if(numericOrder==='value_desc')diff=bv-av;
  return diff||labelCmp;
 };
 const rows=[...data].filter(([,r])=>showZeroRows||r.sums.some(n=>n!==0)).sort(numericRowCompare);
 const totalValue=all.reduce((a,n,j)=>a+(include[j]?n:0),0),hasTotal=counts.some((c,j)=>include[j]&&c>0);
 let head='',body='';
 if(scope!=="global"){
  const heading=scope==="structure"?'Structure':b.numericHideVentilationLabel===true?'':String(b.numericVentilationLabel||'').trim()||vent?.label||'Ventilation';
  head=detail?`<th>${escapeHtml(heading)}</th>${labels.map(l=>`<th>${escapeHtml(l)}</th>`).join('')}${showTotal?'<th>Total</th>':''}`:`<th>${escapeHtml(heading)}</th><th>Total</th>`;
  body=rows.map(([label,r])=>`<tr><td>${escapeHtml(label)}</td>${detail?r.sums.map((v,j)=>`<td>${fmtCell(v,r.counts[j])}</td>`).join(''):''}${(!detail||showTotal)?`<td>${fmtCell(sum(r),has(r)?1:0)}</td>`:''}</tr>`).join('');
  if(showGrand)body+=`<tr><th>Total général</th>${detail?all.map((v,j)=>`<th>${fmtCell(v,counts[j])}</th>`).join(''):''}${(!detail||showTotal)?`<th>${fmtCell(totalValue,hasTotal?1:0)}</th>`:''}</tr>`;
 }else{
  head=detail?'<th>Indicateur</th><th>Valeur</th>':'<th>Indicateur</th><th>Total</th>';
  body=detail?labels.map((l,j)=>`<tr><td>${escapeHtml(l)}</td><td>${fmtCell(all[j],counts[j])}</td></tr>`).join(''):'';
  if(!detail||showTotal)body+=`<tr><th>Total général</th><th>${fmtCell(totalValue,hasTotal?1:0)}</th></tr>`;
 }
 const notices=scope==='ventilation'?`${overlapping?'<div class="help">Attention : une même réponse peut figurer dans plusieurs catégories de ventilation.</div>':''}${withoutGroup?`<div class="help">${withoutGroup} valeur(s) sans ventilation applicable, comptabilisées uniquement dans le total général.</div>`:''}`:'';
 return `<section class="dash-card dashboard-numeric-group">${b.title?`<h3>${escapeHtml(b.title)}</h3>`:''}${notices}<div class="dash-table-wrap"><table class="dash-table compact"><thead><tr>${head}</tr></thead><tbody>${body||'<tr><td colspan="99">Aucune valeur renseignée.</td></tr>'}</tbody></table></div></section>`;
}
// Réponses qualitatives : une question texte conditionnelle « Autre, précisez » est
// une question normale. Ne pas déduire les réponses du seul libellé « Autre ».
function dashboardTextRows(src,includeEmpty=false){
 const qc=String(codeOf(src?.q?.Question_Code)||"");
 if(!qc)return[];
 const raw=src.kind==="fq"?state.hydrated.flatMap(h=>(h.fiches?.[src.typeCode]||[]).filter(f=>!state.periodCode||!f.periodeCode||String(f.periodeCode)===String(state.periodCode)).map(f=>({h,f,value:f.answers?.[qc]}))):state.hydrated.map(h=>({h,value:h.principalAnswers?.[qc]}));
 return raw.flatMap(item=>{
  const values=Array.isArray(item.value)?item.value:[item.value];
  const texts=values.map(v=>typeof v==="string"?v.trim():typeof v==="number"?String(v):"").filter(Boolean);
  if(!texts.length)return includeEmpty?[{...item,text:"",empty:true}]:[];
  return texts.map(text=>({...item,text,empty:false}));
 });
}
function dashboardPrecisionSources(group,parent){
 if(!parent?.q)return[];
 const p=parent.q,pc=String(codeOf(p.Question_Code)||""),pid=String(p.id??"");
 return sourceOptions(group).filter(x=>x.q&&indicatorTextual(x.q)&&x.kind===parent.kind&&String(x.typeCode||"")===String(parent.typeCode||"")&&(()=>{
  const link=String(codeOf(x.q.Question_parente_Code)||"");
  return link&&(link===pid||link===pc);
 })());
}
function dashboardTextTable(rows,withStructure,showCount=false){
 return `<div class="dash-table-wrap"><table class="dash-table compact"><thead><tr><th>Réponse</th>${withStructure?'<th>Structure / répondant</th>':''}${showCount?'<th>Nombre</th>':''}</tr></thead><tbody>${rows.map(r=>`<tr><td style="white-space:pre-wrap;overflow-wrap:anywhere">${escapeHtml(r.text||'Non renseigné')}</td>${withStructure?`<td>${escapeHtml(r.structure||'')}</td>`:''}${showCount?`<td>${r.count}</td>`:''}</tr>`).join('')}</tbody></table></div>`;
}
function renderTextResponsesBlock(b,group){
 const src=sourceByToken(group,b.source);
 if(!src||!src.q||!indicatorTextual(src.q))return `<div class="dash-card"><h3>${escapeHtml(b.title||'Réponses textuelles')}</h3><div class="help">Sélectionnez une question texte dans le constructeur.</div></div>`;
 const showStructure=b.textShowStructure!==false,showEmpty=b.textShowEmpty===true;
 const rows=dashboardTextRows(src,showEmpty).map((r,i)=>({...r,structure:responseLabel(r.h,state.hydrated.indexOf(r.h))}));
 const mode=['list','frequency','table'].includes(b.textMode)?b.textMode:'list',max=b.textLimit==='all'?Infinity:([5,10,20].includes(Number(b.textLimit))?Number(b.textLimit):10);
 let entries=rows;
 if(mode==='frequency'){
  const groups=new Map();for(const r of rows){const key=r.text.trim().toLocaleLowerCase('fr-FR');if(!groups.has(key))groups.set(key,{text:r.text||'Non renseigné',count:0,structure:''});groups.get(key).count++}
  entries=[...groups.values()].sort((a,b)=>b.count-a.count||a.text.localeCompare(b.text,'fr'));
 }
 const make=part=>mode==='list'?`<ul class="dashboard-text-response-list" style="margin:6px 0;padding-left:22px">${part.map(r=>`<li style="margin:8px 0;white-space:pre-wrap;overflow-wrap:anywhere">${escapeHtml(r.text||'Non renseigné')}${showStructure?` <span class="muted">— ${escapeHtml(r.structure||'')}</span>`:''}</li>`).join('')}</ul>`:dashboardTextTable(part,mode!=='frequency'&&showStructure,mode==='frequency');
 const visible=entries.slice(0,max),rest=entries.slice(max),content=entries.length?`${make(visible)}${rest.length?`<details class="dashboard-text-more"><summary>Voir toutes les réponses (${rest.length} supplémentaires)</summary>${make(rest)}</details>`:''}`:'<div class="help">Aucune réponse textuelle disponible.</div>';
 return `<div class="dash-card dashboard-text-responses"><h3>${escapeHtml(b.title||src.label)}</h3>${content}</div>`;
}
function renderBlockList(blocks,group,cfg={}){const qByCode=new Map(builderIndicatorBlocks(group).map(q=>[String(codeOf(q.Question_Code)),q]));return (blocks||[]).slice().sort((a,b)=>(a.order||0)-(b.order||0)).map(b=>{if(b.type==='respondents')return `<div class="dash-kpi"><span>${escapeHtml(b.title||'Répondants')}</span><strong>${state.responses.length}</strong></div>`;if(b.type==='text')return `<div class="dash-card">${b.title?`<h3>${escapeHtml(b.title)}</h3>`:""}<div class="dashboard-text">${escapeHtml(b.text||"").replace(/\n/g,'<br>')}</div></div>`;if(b.type==='reuse'){const q=qByCode.get(String(b.indicatorCode||""));return q?`<div class="dashboard-configured-block">${b.title?`<h3>${escapeHtml(b.title)}</h3>`:""}${applyReuseDisplay(renderIndicators(q),b.display)}</div>`:""}if(b.type==='numeric_group')return renderNumericGroupBlock(b,group,cfg);if(b.type==='text_responses')return renderTextResponsesBlock(b,group);if(b.type==='indicator')return renderCustomIndicatorBlock(b,group,cfg);return""}).join("")}
function individualFicheCount(h){
 return Object.values(h.fiches||{}).reduce((sum,rows)=>sum+(Array.isArray(rows)?rows.filter(f=>!state.periodCode||!f.periodeCode||String(f.periodeCode)===String(state.periodCode)).length:0),0);
}
function individualDeclaredNoProjects(h,cfg){
 return matchesNoDeclaration(h?.principalAnswers,individualNoDeclarationRules(cfg),qc=>{
  const q=(state.definition?.questions||[]).find(x=>codeOf(x.Question_Code)===qc);
  return q?questionChoiceLabels(q):new Map();
 });
}
function individualResponseCategory(h,cfg){
 if(individualDeclaredNoProjects(h,cfg))return 'declared';
 return individualFicheCount(h)>0?'with':'other';
}
function renderIndividualResponsesTab(cfg={}){
 const hasRule=individualNoDeclarationRules(cfg).length>0;
 const choices=[['all','Toutes les réponses'],['with','Avec fiches'],...(hasRule?[['declared','Rien à déclarer'],['other','Autres réponses']]:[['other','Sans fiche / autres réponses']])];
 const def=choices.some(([k])=>k===cfg.individualDefaultFilter)?cfg.individualDefaultFilter:'all';
 const counts={all:state.hydrated.length,with:0,declared:0,other:0};
 const rows=state.hydrated.map((h,i)=>{const category=individualResponseCategory(h,cfg),n=individualFicheCount(h),identityMain=individualIdentityValue(h,cfg.individualIdentityMain),identityDetail=individualIdentityValue(h,cfg.individualIdentityDetail);counts[category]++;return `<tr data-individual-row data-individual-name="${escapeHtml([responseLabel(h,i),identityMain,identityDetail].join(' ').toLocaleLowerCase('fr-FR'))}" data-individual-category="${category}" ${def!=='all'&&def!==category?'hidden':''}><td><strong>${escapeHtml(responseLabel(h,i))}</strong></td>${cfg.individualIdentityMain?`<td>${escapeHtml(identityMain||'—')}</td>`:''}${cfg.individualIdentityDetail?`<td>${escapeHtml(identityDetail||'—')}</td>`:''}<td>${escapeHtml(periodActivityLabel(h))}</td><td>${n}</td><td>${category==='declared'?'Rien à déclarer':category==='with'?'Avec fiches':'Autres réponses'}</td><td><button type="button" data-individual-response="${i}">Consulter</button> <button type="button" data-print-individual="${i}" title="Imprimer les réponses et toutes les fiches de ce répondant">PDF</button></td></tr>`}).join('');
 return `<div class="dash-card"><h3>Réponses individuelles</h3>${hasRule?'':'<div class="help">Configurez une question et une modalité dans le constructeur pour distinguer les déclarations négatives.</div>'}<div style="display:flex;flex-wrap:wrap;gap:8px;margin:12px 0">${choices.map(([key,label])=>`<button type="button" data-individual-category-button="${key}" class="${def===key?'primary':''}" aria-pressed="${def===key?'true':'false'}">${escapeHtml(label)} (${counts[key]})</button>`).join('')}</div><div style="display:flex;flex-wrap:wrap;align-items:end;gap:12px;margin:12px 0"><label style="flex:1;min-width:180px">Rechercher une structure<br><input type="search" data-individual-search placeholder="Nom du répondant…" style="width:100%"></label><label style="min-width:180px">Afficher<br><select data-individual-filter style="width:100%">${choices.map(([key,label])=>`<option value="${key}" ${def===key?'selected':''}>${escapeHtml(label)}</option>`).join('')}</select></label><span class="help" data-individual-count aria-live="polite">${counts[def]} réponse(s) affichée(s)</span></div><div class="individual-export-toolbar"><strong>Exporter les réponses individuelles</strong><label>Périmètre<select data-individual-export-scope><option value="visible">Répondants filtrés / affichés</option><option value="all">Tous les répondants de la période</option></select></label><button type="button" data-individual-export-pdf>PDF unique</button><button type="button" data-individual-export-zip>ZIP · un PDF par répondant</button><span class="help" data-individual-export-status role="status" aria-live="polite"></span></div><div class="dash-table-wrap"><table class="dash-table"><thead><tr><th>Répondant / lien personnalisé</th>${cfg.individualIdentityMain?`<th>${escapeHtml(individualIdentityQuestionLabel(cfg.individualIdentityMain))}</th>`:''}${cfg.individualIdentityDetail?`<th>${escapeHtml(individualIdentityQuestionLabel(cfg.individualIdentityDetail))}</th>`:''}<th>Statut</th><th>Fiches</th><th>Catégorie</th><th>Action</th></tr></thead><tbody>${rows||'<tr><td colspan="${5+Number(Boolean(cfg.individualIdentityMain))+Number(Boolean(cfg.individualIdentityDetail))}">Aucune réponse enregistrée dans ce périmètre.</td></tr>'}</tbody></table></div></div>`;
}
function updateIndividualResponseList(host){
 if(!host)return;const search=String(host.querySelector('[data-individual-search]')?.value||'').toLocaleLowerCase('fr-FR').trim(),filter=host.querySelector('[data-individual-filter]')?.value||'all';let shown=0;
 host.querySelectorAll('[data-individual-row]').forEach(row=>{const visible=(!search||row.dataset.individualName.includes(search))&&(filter==='all'||row.dataset.individualCategory===filter);row.hidden=!visible;if(visible)shown++});
 host.querySelectorAll('[data-individual-category-button]').forEach(b=>{const selected=b.dataset.individualCategoryButton===filter;b.setAttribute('aria-pressed',selected?'true':'false');b.classList.toggle('primary',selected)});
 const label=host.querySelector('[data-individual-count]');if(label)label.textContent=`${shown} réponse(s) affichée(s)`;
}
function renderBlocksFromConfig(cfg,group){
 const tabs=normalizeDashboardTabs(cfg).map(t=>({...t,individual:false}));
 if(cfg?.showIndividualResponses===true)tabs.push({id:"individual-responses",title:"Réponses individuelles",individual:true,blocks:[]});
 const panel=t=>t.individual?renderIndividualResponsesTab(cfg):`<div class="dash-grid">${renderBlockList(t.blocks,group,cfg)||'<div class="dash-card">Aucun bloc configuré.</div>'}</div>`;
 if(tabs.length===1)return `<div class="dashboard-tabs"><div class="dashboard-tab-panel is-active" data-view-tab-panel="${escapeHtml(tabs[0].id)}">${panel(tabs[0])}</div></div>`;
 return `<div class="dashboard-tabs"><div class="dashboard-tab-nav">${tabs.map((t,i)=>`<button type="button" class="dashboard-tab-button ${i===0?'is-active':''}" data-view-tab="${escapeHtml(t.id)}">${escapeHtml(t.title||`Onglet ${i+1}`)}</button>`).join("")}</div>${tabs.map((t,i)=>`<div class="dashboard-tab-panel ${i===0?'is-active':''}" data-view-tab-panel="${escapeHtml(t.id)}" ${i===0?'':'hidden'}>${panel(t)}</div>`).join("")}</div>`;
}
// Même hiérarchie que le questionnaire répondant : pages, sections, puis Ordre des questions.
// Ne jamais se fier à l'ordre de création / d'arrivée des lignes Grist.
function orderedIndividualQuestions(questions,definition){
 const vc=codeOf(definition?.version?.Version_Code);
 const pages=sortByOrder((state.loaded?.PAGES||[]).filter(p=>
  !p.Version_Code||resolveRefCode(p.Version_Code,state.loaded?.VERSIONS_QUESTIONNAIRES||[],"Version_Code")===vc
 ));
 const sections=sortByOrder((state.loaded?.SECTIONS||[]).filter(sec=>
  pages.some(p=>sameRef(sec.Page_Code,p,"Page_Code"))
 ));
 const pageRank=new Map(pages.map((p,i)=>[codeOf(p.Page_Code),i]));
 // L'ordre de section doit être local à la page (comme dans buildViewModel).
 const sectionLocalRank=new Map();
 for(const page of pages){
  const pc=codeOf(page.Page_Code);
  sortByOrder(sections.filter(sec=>resolveRefCode(sec.Page_Code,pages,"Page_Code")===pc))
   .forEach((sec,i)=>sectionLocalRank.set(codeOf(sec.Section_Code),i));
 }
 const ranked=sortByOrder(questions).map((q,i)=>({q,i}));
 ranked.sort((a,b)=>{
  const pageCode=q=>resolveRefCode(q.Page_Code,pages,"Page_Code") ||
    resolveRefCode(sections.find(sec=>sameRef(q.Section_Code,sec,"Section_Code"))?.Page_Code,pages,"Page_Code");
  const pageIndex=q=>pageRank.get(pageCode(q))??Number.MAX_SAFE_INTEGER;
  const sectionIndex=q=>sectionLocalRank.get(resolveRefCode(q.Section_Code,sections,"Section_Code"))??Number.MAX_SAFE_INTEGER;
  return pageIndex(a.q)-pageIndex(b.q)||sectionIndex(a.q)-sectionIndex(b.q)||a.i-b.i;
 });
 return ranked.map(x=>x.q);
}
function renderIndividualDetailContent(index){
 const h=state.hydrated[index];if(!h)return '';
 const cfg=dashboardConfig(state.dashboard),noun=String(cfg.individualFicheLabel||'').trim()||'Fiche';
 const plural=n=>noun+(n>1?'s':'');
 const allQuestions=state.definition?.questions||[],ficheTypes=state.definition?.ficheTypes||[];
 const main=orderedIndividualQuestions(allQuestions.filter(q=>active(q)&&!resolveRefCode(q.TypeFiche_Code,ficheTypes,'TypeFiche_Code')&&!['description','sommaire','indicateurs','tableau_donnees'].includes(String(first(q,['Type_question','Type'],'')).toLowerCase())),state.definition);
 const answerRows=(answers,questions)=>questions.map(q=>`<div class="answer-row"><strong>${escapeHtml(questionLabel(q))}</strong>${escapeHtml(scalarDisplay(answers?.[codeOf(q.Question_Code)],q))}</div>`).join('');
 // Questionnaire classique : aucune navigation de fiches, les réponses s'affichent directement.
 // Se baser sur la définition du questionnaire, et non sur le nombre de fiches du répondant :
 // un répondant sans fiche dans une enquête à fiches doit conserver l'interface existante.
 if(!ficheTypes.length){
  return `<h2>${escapeHtml(responseLabel(h,index))}</h2><section class="dash-card"><h3>Réponses du questionnaire</h3>${main.length?answerRows(h.principalAnswers,main):'<div class="help">Aucune question à afficher.</div>'}</section>`;
 }
 const fiches=[];
 for(const ft of ficheTypes){const fc=codeOf(ft.TypeFiche_Code),rows=(h.fiches?.[fc]||[]).filter(f=>!state.periodCode||!f.periodeCode||String(f.periodeCode)===String(state.periodCode)),questions=sortByOrder(allQuestions.filter(q=>active(q)&&!isTrue(q.Est_ligne_matrice)&&resolveRefCode(q.TypeFiche_Code,ficheTypes,'TypeFiche_Code')===fc));rows.forEach((f,i)=>{const title=String(f.title||f.titre||f.Nom||f.Libelle||'').trim()||`${ficheLabel(ft)} ${i+1}`;fiches.push({title:`${ficheLabel(ft)} — ${title}`,html:answerRows(f.answers,questions)})})}
 const panels=fiches.map((f,i)=>`<section data-individual-fiche-panel="${i}" ${i===0?'':'hidden'}><h3 style="margin-top:12px">${escapeHtml(f.title)}</h3>${f.html||'<div class="help">Aucune question dans cette fiche.</div>'}</section>`).join('');
 // Des rangées séparées maintiennent les commandes parfaitement alignées, même en petite largeur.
 const summary=`<div style="display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:10px;margin:12px 0"><button type="button" data-individual-main-toggle>Afficher les réponses générales</button><span class="help" style="margin:0">${fiches.length} ${escapeHtml(plural(fiches.length).toLocaleLowerCase('fr-FR'))} au total</span></div>`;
 const navigation=fiches.length?`<div class="dash-card"><div style="display:grid;grid-template-columns:minmax(0,1fr) auto auto;align-items:end;gap:10px"><label style="display:block;min-width:0;margin:0">Choisir ${escapeHtml(noun==='Fiche'?'une fiche':'un '+noun.toLocaleLowerCase('fr-FR'))}<select data-individual-fiche-select style="display:block;width:100%;margin-top:5px">${fiches.map((f,i)=>`<option value="${i}">${escapeHtml(`${i+1}. ${f.title}`)}</option>`).join('')}</select></label><button type="button" data-individual-prev style="align-self:end;margin:0;white-space:nowrap" disabled>← Précédente</button><button type="button" data-individual-next style="align-self:end;margin:0;white-space:nowrap" ${fiches.length===1?'disabled':''}>Suivante →</button></div><div class="help" data-individual-position>${escapeHtml(noun)} 1 sur ${fiches.length}</div>${panels}</div>`:`<div class="dash-card"><p>Aucun ${escapeHtml(noun.toLocaleLowerCase('fr-FR'))} enregistré pour ce répondant.</p></div>`;
 const identification=[cfg.individualIdentityMain,cfg.individualIdentityDetail].filter(Boolean).map(code=>{const value=individualIdentityValue(h,code);return value?`${individualIdentityQuestionLabel(code)} : ${value}`:""}).filter(Boolean);return `<h2>${escapeHtml(responseLabel(h,index))}</h2>${identification.length?`<p class="help">${escapeHtml(identification.join(" · "))}</p>`:""}${summary}<section data-individual-main hidden class="dash-card"><h3>Réponses générales</h3>${answerRows(h.principalAnswers,main)}</section>${navigation}`;
}
// Impression individuelle : un répondant par document, toutes ses fiches visibles.
// On réutilise la présentation des réponses déjà affichée par la consultation,
// sans modifier les données ni générer un fichier contenant d'autres répondants.
function printIndividualResponse(index){
 if(!Number.isInteger(index)||index<0||index>=state.hydrated.length)return;
 document.querySelector('#dashboard-individual-print-sheet')?.remove();
 const sheet=document.createElement('section');
 sheet.id='dashboard-individual-print-sheet';
 sheet.setAttribute('aria-label','Export PDF des réponses individuelles');
 const period=state.periodCode?(state.periods||[]).find(p=>String(codeOf(p.Periode_Code))===String(state.periodCode)):null;
 const periodTitle=period?String(period.Libelle||period.Nom||state.periodCode):'';
 sheet.innerHTML=`<header class="individual-print-header"><h1>${escapeHtml(state.dashboard?.Nom||'Tableau de bord')}</h1><p>${escapeHtml(state.campaigns?.[0]?.Nom||'')}${periodTitle?' — '+escapeHtml(periodTitle):''}</p></header>${renderIndividualDetailContent(index)}`;
 // L'interface interactive affiche une fiche à la fois ; un PDF doit les inclure toutes.
 sheet.querySelectorAll('[data-individual-main],[data-individual-fiche-panel]').forEach(panel=>{panel.hidden=false;panel.removeAttribute('hidden')});
 sheet.querySelectorAll('button,select,[data-individual-position],[data-individual-main-toggle]').forEach(node=>node.remove());
 sheet.querySelectorAll('label').forEach(label=>{if(label.querySelector('select')||!label.textContent.trim())label.remove()});
 // Éviter le compteur d'interface et les sélecteurs vides dans l'impression.
 sheet.querySelectorAll('[data-individual-fiche-select]').forEach(node=>node.remove());
 document.body.appendChild(sheet);
 document.body.classList.remove('dashboard-print-all');
 document.body.classList.add('dashboard-print-individual');
 let cleaned=false;
 const cleanup=()=>{if(cleaned)return;cleaned=true;document.body.classList.remove('dashboard-print-individual');sheet.remove();window.removeEventListener('afterprint',cleanup)};
 window.addEventListener('afterprint',cleanup);
 try{window.print()}catch(err){cleanup();throw err}
}
// V4.3.22 — Exports groupés : aucun appel serveur, les PDF sont créés localement.
// Le périmètre « affichés » reprend exactement la recherche et la catégorie actives.
function individualExportIndices(host){
 const scope=host.querySelector('[data-individual-export-scope]')?.value||'visible';
 if(scope==='all')return state.hydrated.map((_,i)=>i);
 return [...host.querySelectorAll('[data-individual-row]')].filter(row=>!row.hidden).map(row=>Number(row.querySelector('[data-individual-response]')?.dataset.individualResponse)).filter(i=>Number.isInteger(i)&&i>=0&&i<state.hydrated.length);
}
function individualExportDocument(index){
 const el=document.createElement('div');el.innerHTML=renderIndividualDetailContent(index);
 el.querySelectorAll('[data-individual-main],[data-individual-fiche-panel]').forEach(panel=>{panel.hidden=false;panel.removeAttribute('hidden')});
 el.querySelectorAll('button,select,[data-individual-position]').forEach(n=>n.remove());
 const lines=[];
 const clean=s=>String(s||'').replace(/\s+/g,' ').trim();
 const title=clean(el.querySelector('h2')?.textContent)||responseLabel(state.hydrated[index],index);
 lines.push({text:title,kind:'respondent'});
 for(const node of el.querySelectorAll('h3,.answer-row')){
  if(node.classList.contains('answer-row')){
   const label=clean(node.querySelector('strong')?.textContent);
   const value=clean(node.textContent.slice((node.querySelector('strong')?.textContent||'').length));
   lines.push({text:label+(value?' : '+value:' : —'),kind:'answer'});
  }else lines.push({text:clean(node.textContent),kind:'heading'});
 }
 return {title,lines};
}
function individualExportHeader(){
 const period=state.periodCode?(state.periods||[]).find(p=>String(codeOf(p.Periode_Code))===String(state.periodCode)):null;
 return [String(state.dashboard?.Nom||'Tableau de bord'),String(state.campaigns?.[0]?.Nom||''),period?String(period.Libelle||period.Nom||state.periodCode):''].filter(Boolean);
}
// PDF texte paginé, autonome (A4, police PDF standard). Pas de service tiers ni de dépendance réseau.
function createIndividualPdf(documents){
 const cp1252={'€':128,'‚':130,'ƒ':131,'„':132,'…':133,'†':134,'‡':135,'ˆ':136,'‰':137,'Š':138,'‹':139,'Œ':140,'Ž':142,'‘':145,'’':146,'“':147,'”':148,'•':149,'–':150,'—':151,'˜':152,'™':153,'š':154,'›':155,'œ':156,'ž':158,'Ÿ':159};
 const latin=s=>{let out='';for(const c of String(s)){const n=c.codePointAt(0);out+=String.fromCharCode(n<=255?n:(cp1252[c]||63))}return out};
 const pdfText=s=>latin(s).replace(/\\/g,'\\\\').replace(/\(/g,'\\(').replace(/\)/g,'\\)').replace(/[\r\n]/g,' ');
 const pages=[];let ops=[],y=795;
 const start=()=>{ops=[];y=795};
 const finish=()=>{if(ops.length)pages.push(ops.join('\n'));start()};
 const line=(str,size=10,bold=false,indent=0)=>{if(y<54)finish();ops.push(`BT /${bold?'F2':'F1'} ${size} Tf 1 0 0 1 ${44+indent} ${y} Tm (${pdfText(str)}) Tj ET`);y-=size+5};
 const wrap=(txt,max)=>{const words=String(txt).split(/\s+/),result=[];let current='';for(const w of words){if(!w)continue;if(w.length>max){if(current){result.push(current);current=''}for(let j=0;j<w.length;j+=max)result.push(w.slice(j,j+max));continue}if((current+' '+w).trim().length>max){result.push(current);current=w}else current=(current+' '+w).trim()}if(current)result.push(current);return result.length?result:['']};
 start();
 for(let i=0;i<documents.length;i++){
  if(i)finish();
  individualExportHeader().forEach((s,j)=>wrap(s,j===0?65:90).forEach(w=>line(w,j===0?16:10,j===0)));
  y-=12;
  for(const item of documents[i].lines){if(item.kind==='heading'||item.kind==='respondent')y-=6;for(const w of wrap(item.text,item.kind==='answer'?100:85))line(w,item.kind==='respondent'?14:item.kind==='heading'?12:10,item.kind!=='answer',item.kind==='answer'?6:0)}
 }
 finish();
 const objects=['','<< /Type /Catalog /Pages 2 0 R >>','', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>','<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>'];
 const kids=[];
 for(const content of pages){const pageId=objects.length,streamId=pageId+1;kids.push(`${pageId} 0 R`);objects.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${streamId} 0 R >>`);objects.push(`<< /Length ${content.length} >>\nstream\n${content}\nendstream`)}
 objects[2]=`<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${kids.length} >>`;
 let output='%PDF-1.4\n%\xE2\xE3\xCF\xD3\n',offsets=[0];
 for(let i=1;i<objects.length;i++){offsets.push(output.length);output+=`${i} 0 obj\n${objects[i]}\nendobj\n`}
 const xref=output.length;output+=`xref\n0 ${objects.length}\n0000000000 65535 f \n`;
 for(let i=1;i<offsets.length;i++)output+=`${String(offsets[i]).padStart(10,'0')} 00000 n \n`;
 output+=`trailer\n<< /Size ${objects.length} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF`;
 return new Blob([Uint8Array.from(output,c=>c.charCodeAt(0))],{type:'application/pdf'});
}
function safeExportName(s){return String(s||'repondant').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^a-zA-Z0-9_-]+/g,'_').replace(/^_+|_+$/g,'').slice(0,70)||'repondant'}
function downloadIndividualBlob(blob,name){const url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000)}
async function exportIndividualResponses(button,format){
 const host=button.closest('.dash-card');if(!host)return;
 const message=host.querySelector('[data-individual-export-status]'),indices=individualExportIndices(host);
 if(!indices.length){if(message)message.textContent='Aucun répondant dans ce périmètre.';return}
 const buttons=[...host.querySelectorAll('[data-individual-export-pdf],[data-individual-export-zip]')];buttons.forEach(b=>b.disabled=true);
 if(message)message.textContent=`Préparation de ${indices.length} répondant(s)…`;
 try{
  const documents=indices.map(individualExportDocument),base=safeExportName(state.dashboard?.Nom||'Dashboard');
  if(format==='pdf')downloadIndividualBlob(createIndividualPdf(documents),`${base}_reponses.pdf`);
  else{
   if(typeof JSZip==='undefined')throw new Error('La bibliothèque ZIP locale est indisponible.');
   const zip=new JSZip(),used=new Set();
   for(let i=0;i<documents.length;i++){
    const baseName=safeExportName(documents[i].title),id=indices[i],name=`${baseName}_${id+1}.pdf`;
    if(used.has(name))throw new Error('Nom de fichier en double.');used.add(name);
    zip.file(name,await createIndividualPdf([documents[i]]).arrayBuffer());
   }
   const blob=await zip.generateAsync({type:'blob',compression:'DEFLATE'});
   downloadIndividualBlob(blob,`${base}_reponses_individuelles.zip`);
  }
  if(message)message.textContent=`Export préparé : ${indices.length} répondant(s).`;
 }catch(err){if(message)message.textContent=`Export impossible : ${err?.message||err}`;}
 finally{buttons.forEach(b=>b.disabled=false)}
}
function showIndividualResponseDetail(index){
 if(!Number.isInteger(index)||index<0||index>=state.hydrated.length)return;
 const existing=document.querySelector('#individual-response-dialog');if(existing)existing.remove();
 const cover=document.createElement('div');cover.id='individual-response-dialog';cover.setAttribute('role','dialog');cover.setAttribute('aria-modal','true');cover.setAttribute('aria-label','Détail des réponses individuelles');
 cover.style.cssText='position:fixed;inset:0;background:rgba(0,0,0,.55);z-index:9999;display:flex;justify-content:center;align-items:center;padding:18px';
 cover.innerHTML=`<div style="background:var(--background,#fff);color:var(--text-color,#222);width:min(100%,1050px);max-height:92vh;overflow:auto;border-radius:10px;padding:20px"><div style="display:flex;justify-content:flex-end;position:sticky;top:0;z-index:1;background:var(--background,#fff)"><button type="button" data-close-individual>Fermer ✕</button></div>${renderIndividualDetailContent(index)}</div>`;
 cover.querySelector('[data-close-individual]').onclick=()=>cover.remove();cover.addEventListener('click',e=>{if(e.target===cover)cover.remove()});
 cover.querySelector('[data-individual-main-toggle]')?.addEventListener('click',e=>{const panel=cover.querySelector('[data-individual-main]');panel.hidden=!panel.hidden;e.currentTarget.textContent=panel.hidden?'Afficher les réponses générales':'Masquer les réponses générales'});
 const select=cover.querySelector('[data-individual-fiche-select]'),panels=[...cover.querySelectorAll('[data-individual-fiche-panel]')];
 if(select){const change=(index)=>{const i=Math.min(Math.max(index,0),panels.length-1);select.value=String(i);panels.forEach((p,n)=>p.hidden=n!==i);cover.querySelector('[data-individual-prev]').disabled=i===0;cover.querySelector('[data-individual-next]').disabled=i===panels.length-1;cover.querySelector('[data-individual-position]').textContent=`${String(dashboardConfig(state.dashboard).individualFicheLabel||'').trim()||'Fiche'} ${i+1} sur ${panels.length}`};select.addEventListener('change',()=>change(Number(select.value)));cover.querySelector('[data-individual-prev]').onclick=()=>change(Number(select.value)-1);cover.querySelector('[data-individual-next]').onclick=()=>change(Number(select.value)+1)}
 document.body.appendChild(cover);
}

function bindDashboardViewTabs(root=document){root.querySelectorAll('[data-view-tab]').forEach(btn=>btn.onclick=()=>{const host=btn.closest('.dashboard-tabs');host.querySelectorAll('[data-view-tab]').forEach(x=>x.classList.toggle('is-active',x===btn));host.querySelectorAll('[data-view-tab-panel]').forEach(p=>{const active=p.dataset.viewTabPanel===btn.dataset.viewTab;p.hidden=!active;p.classList.toggle('is-active',active)})})}
async function previewBuilderDashboard(){const groupCode=document.querySelector('#builder-campaign')?.value||"";if(!groupCode)throw new Error('Sélectionnez une campagne.');const group=prepareCampaignData(groupCode),cfg=builderConfigFromForm(),host=document.querySelector('#builder-preview');host.hidden=false;host.innerHTML=`<div class="preview-head"><div><strong>Aperçu du tableau de bord</strong><div class="muted">${escapeHtml(responseScopeLabel())}</div>${responseScopeControl()}</div><button type="button" id="close-preview">Fermer l’aperçu</button></div>${renderBlocksFromConfig(cfg,group)}`;bindDashboardViewTabs(host);bindResponseScope();document.querySelector('#close-preview').onclick=()=>host.hidden=true;host.scrollIntoView({behavior:'smooth',block:'start'})}
async function saveBuilderDashboard(){const sel=document.querySelector('#builder-dashboard'),name=String(document.querySelector('#builder-name').value||"").trim(),group=String(document.querySelector('#builder-campaign').value||"").trim();if(!name){alert('Saisissez un nom de Dashboard.');return}if(!group){alert('Sélectionnez une campagne.');return}const cfg=builderConfigFromForm(),existing=sel.value!=="new"?builderRow(sel.value):null;let token=String(existing?.Jeton_acces||existing?.Jeton_dashboard||"").trim()||`Dashboard_${uid('ACCES').replace(/^ACCES_/,"")}`,url=shareUrlForToken(token)||String(existing?.URL_dashboard||"").trim();if(existing){const values={Nom:name,Campagne_Code:group,Jeton_acces:token,URL_dashboard:url,Configuration_JSON:JSON.stringify(cfg),Actif:true};await grist.docApi.applyUserActions([["UpdateRecord","DASHBOARDS",existing.id,values]])}else{const values={Dashboard_Code:uid('DASH'),Nom:name,Campagne_Code:group,Jeton_acces:token,URL_dashboard:url,Configuration_JSON:JSON.stringify(cfg),Actif:true,Date_creation:Date.now()/1000};await grist.docApi.applyUserActions([["AddRecord","DASHBOARDS",null,values]])}await reloadDashboardRows();renderBuilder();const match=(state.loaded.DASHBOARDS||[]).filter(r=>r.Nom===name&&String(r.Campagne_Code||"")===group).sort((a,b)=>Number(b.id)-Number(a.id))[0];if(match){rememberLastDashboard(match);document.querySelector('#builder-dashboard').value=String(match.id);document.querySelector('#builder-dashboard').dispatchEvent(new Event('change'))}document.querySelector('#status').innerHTML='<div class="status-info">Dashboard enregistré.</div>';setTimeout(()=>document.querySelector('#status').innerHTML='',1800)}
function configuredDashboardBlocks(){const cfg=dashboardConfig(state.dashboard);return normalizeDashboardTabs(cfg).flatMap(t=>t.blocks||[])}
function renderDashboardGlobal(){const cfg=dashboardConfig(state.dashboard),custom=configuredDashboardBlocks();if(!custom.length&&cfg.showIndividualResponses!==true)return originalRenderGlobal();const group=dashboardGroupRows(state.loaded?.CAMPAGNES||[]).find(g=>g.code===String(state.dashboard?.Campagne_Code||""))||{code:String(state.dashboard?.Campagne_Code||""),rows:state.campaigns,first:state.campaigns[0]};return `<div class="dash-grid" style="margin-top:14px">${renderBlocksFromConfig(cfg,group)||'<div class="dash-card">Aucun bloc configuré.</div>'}</div>`}
const originalRenderGlobal=renderGlobal;
renderGlobal=renderDashboardGlobal;
async function load(){loadAdminModuleNav();const token=param('Dashboard_'),consultation=String(param('mode')||"").toLowerCase()==="view";if(consultation||token)state.responseScope="real";document.body.classList.toggle('dashboard-view-mode',consultation);if(!consultation&&!token){state.mode='builder';const loaded={};for(const t of TABLES){if(t==='DASHBOARDS')loaded[t]=await fetchDashboardTable();else if(t==='BIBLIOTHEQUE_REGROUPEMENTS'||t==='PERIODES_QUESTIONNAIRE'||t==='QUESTIONNAIRES'||t==='PAGES'||t==='SECTIONS'){try{loaded[t]=await fetch(t)}catch{loaded[t]=[]}}else loaded[t]=await fetch(t)}state.loaded=loaded;await reloadDashboardRows();document.querySelector('#status').innerHTML='';renderBuilder();return}state.mode='view';await loadViewer("",token,false);state.loaded=state.loaded||null}

document.addEventListener('input',e=>{const host=e.target.closest?.('.dash-card');if(host&&(e.target.matches('[data-individual-search]')||e.target.matches('[data-individual-filter]')))updateIndividualResponseList(host)});
document.addEventListener('change',e=>{if(e.target.matches('[data-individual-filter]'))updateIndividualResponseList(e.target.closest('.dash-card'))});
document.addEventListener('click',e=>{const category=e.target.closest?.('[data-individual-category-button]');if(category){const host=category.closest('.dash-card'),select=host?.querySelector('[data-individual-filter]');if(select){select.value=category.dataset.individualCategoryButton;updateIndividualResponseList(host)}return}const exportButton=e.target.closest?.('[data-individual-export-pdf],[data-individual-export-zip]');if(exportButton){exportIndividualResponses(exportButton,exportButton.hasAttribute('data-individual-export-zip')?'zip':'pdf');return}const print=e.target.closest?.('[data-print-individual]');if(print){printIndividualResponse(Number(print.dataset.printIndividual));return}const detail=e.target.closest?.('[data-individual-response]');if(detail){showIndividualResponseDetail(Number(detail.dataset.individualResponse));return}const btn=e.target.closest?.('[data-view-tab]');if(!btn)return;const host=btn.closest('.dashboard-tabs');if(!host)return;host.querySelectorAll('[data-view-tab]').forEach(x=>x.classList.toggle('is-active',x===btn));host.querySelectorAll('[data-view-tab-panel]').forEach(p=>{const active=p.dataset.viewTabPanel===btn.dataset.viewTab;p.hidden=!active;p.classList.toggle('is-active',active)})});
grist.ready({requiredAccess:'full'});load().catch(e=>{document.querySelector('#status').innerHTML=`<div class="status-error">${escapeHtml(e?.message||e)}</div>`});
