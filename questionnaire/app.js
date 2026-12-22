import {safeRichUrl} from "../shared/rich-links.mjs";
import {indicatorSubficheConfig,indicatorDraftKey,indicatorAnswersForSave} from "./indicateurs-fiches.mjs";
import {subfichePlacement} from "./position-sous-fiches.mjs";
import {shouldHideEmptyReadOnlyText} from "../shared/masquer-texte-vide.mjs";
import {normalizeDisplaySort, sortFicheRows} from "./fiche-display-sort.mjs";
import {ficheIdentifier,ficheHeading} from "../shared/fiche-identifiant.js";
import {rowsFromTable, sortByOrder, codeOf, evaluateCondition, isTrue, isRequiredQuestion, validateQuestion, cleanNumber, sumNumbers} from "../shared/grist-common.js";
import {serializeAnswer, hydrateResponse, assertRevision, validateWholeResponse, generateResumeToken, findResponseByResumeToken} from "./persistence.js";
import {getIssuedResume, issueResume, claimResumeCreation, clearIssuedResume, canCreateFromUniqueLink, unavailableResumeMessage, unreadableCreationMessage} from "./reprise-guard.mjs";
import {writeWorkbook} from "./xlsx-lite.js";
import {effectiveQuestion,matrixValidationErrors,validateConfiguredQuestion,coherenceResult} from "./validation.js";
import {completionFromConfirmation,hasCompletionBadges} from "./badge-completion.mjs";
import {readPeriodConfiguration, periodSelectionHtml, periodLabel, periodForNewFiche, periodEditable, periodCanChangeStructure, periodMatches} from "./periodes.js";

export const TABLES = [
  "VERSIONS_QUESTIONNAIRES","PAGES","SECTIONS","QUESTIONS","TYPES_FICHES","FILTRES_TYPES_FICHES",
  "CHOIX_QUESTIONS","COLONNES_MATRICE","REFERENTIELS","VALEURS_REFERENTIELS","STRUCTURES","CONDITIONS","REGLES_CONDITION","FILTRES_CHOIX",
  "CAMPAGNES","REPONSES","ELEMENTS_REPONSE","VALEURS_REPONSE","SELECTIONS_REPONSE"
];

const state = { periodConfig:null, selectedPeriod:"", definition:null, answers:{}, principalReadOnlyQuestions:{}, fiches:{}, ficheEditor:null, subFicheEditor:null, indicatorDrafts:{}, pageIndex:0, pageHistory:[], diagnostics:[], selectedRecord:null, response:null, principalElement:null, principalDirty:false, saving:false, actionFeedback:"", actionFeedbackKind:"", actionFeedbackToken:0, saveError:"", statusMessage:"", validationJustCompleted:false, ficheListUi:{}, previewMode:false, debugEvents:[], openMultiSelect:"", comparison:{active:false,left:"",right:"",selected:[],reference:"",showDiff:false,showPercent:false,showTrend:false,optionsOpen:false,showChart:false,chartType:"bar",chartMetric:"",tableTotals:"auto",chartTotals:false} };


function pageHistoryKey(page){return String(codeOf(page?.Page_Code)||page?.id||"");}
function referenceOptionExclusive(question,code){try{const values=JSON.parse(String(question?.Modalites_ref_exclusives_JSON||"[]"));return Array.isArray(values)&&values.map(String).includes(String(code))}catch{return false}}
function navigateToPage(vm,targetIndex,{record=true}={}){
  if(!vm?.pages?.length||targetIndex<0||targetIndex>=vm.pages.length||targetIndex===state.pageIndex)return false;
  if(record){
    const key=pageHistoryKey(vm.pages[state.pageIndex]);
    if(key&&state.pageHistory[state.pageHistory.length-1]!==key)state.pageHistory.push(key);
  }
  state.pageIndex=targetIndex;
  return true;
}
function navigateToPreviousPage(vm){
  while(state.pageHistory.length){
    const key=state.pageHistory.pop();
    const targetIndex=vm.pages.findIndex(p=>pageHistoryKey(p)===key);
    if(targetIndex>=0&&targetIndex!==state.pageIndex){state.pageIndex=targetIndex;return true;}
  }
  if(state.pageIndex>0){state.pageIndex--;return true;}
  return false;
}
function canNavigatePrevious(vm){
  if(state.pageHistory.some(key=>vm.pages.some(p=>pageHistoryKey(p)===key)))return true;
  return state.pageIndex>0;
}
// Une consultation d'archive verrouillée n'est pas une saisie en cours.
// Les archives déverrouillées restent protégées contre l'abandon de modifications.
function closeReadonlyArchiveEditor(){
  if(!state.ficheEditor && !state.subFicheEditor)return true;
  const config=state.periodConfig;
  if(!config?.enabled)return false;
  const selected=String(state.selectedPeriod||"");
  const readonly=selected==="__historique__" || config.periods?.some(p=>
    String(p.Periode_Code)===selected &&
    String(p.Statut??"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase()==="cloturee" &&
    !periodEditable(config,selected)
  );
  if(!readonly)return false;
  state.ficheEditor=null;
  state.subFicheEditor=null;
  state.saveError="";
  return true;
}
// Quitter une archive déverrouillée doit fermer son éditeur avant de changer de page.
// Une confirmation protège les saisies non enregistrées ; refuser conserve la fiche ouverte.
function closeArchiveEditorForNavigation(){
  if(!state.ficheEditor && !state.subFicheEditor)return true;
  if(closeReadonlyArchiveEditor())return true;
  const config=state.periodConfig;
  const period=config?.periods?.find(p=>String(p.Periode_Code)===String(state.selectedPeriod));
  const closed=String(period?.Statut??"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase()==="cloturee";
  if(!config?.enabled || !closed || !periodEditable(config,state.selectedPeriod))return false;
  if(!globalThis.confirm?.("Quitter la fiche sans enregistrer les modifications ?\nLes changements non enregistrés seront perdus."))return false;
  state.ficheEditor=null;
  state.subFicheEditor=null;
  state.saveError="";
  return true;
}
function returnFromReadonlyArchiveHome(){
  if(!closeReadonlyArchiveEditor())return false;
  state.selectedPeriod=state.periodConfig?.defaultPeriod||state.periodConfig?.selectable?.[0]?.Periode_Code||"";
  loadPrincipalForSelectedPeriod();
  state.pageIndex=0;
  state.pageHistory=[];
  state.ficheListUi={};
  state.saveError="";
  render();
  return true;
}
// La saisie générale d'une période ne doit jamais écraser celle d'une autre.
// Un code nul correspond au mode classique ; "" désigne les réponses historiques.
function principalPeriodScope(){
  if(!state.periodConfig?.enabled)return null;
  const selected=String(state.selectedPeriod||"");
  if(selected==="__historique__")return "";
  if(state.periodConfig.periods?.some(p=>String(p.Periode_Code)===selected))return selected;
  return "__aucune_periode__";
}
function hydratedCurrentResponse(){
  return hydrateResponse({REPONSES:state.definition.responses,ELEMENTS_REPONSE:state.definition.responseElements,VALEURS_REPONSE:state.definition.responseValues,SELECTIONS_REPONSE:state.definition.responseSelections},state.definition,state.response.Reponse_Code,principalPeriodScope());
}
function loadPrincipalForSelectedPeriod(){
  if(!state.response||!state.definition)return;
  const h=hydratedCurrentResponse();
  state.principalElement=h.principalElement;
  state.answers=h.principalAnswers;
  state.principalReadOnlyQuestions=h.principalReadOnlyQuestions||{};
  state.principalDirty=false;
  applyCampaignPersonalization();
}
function beginActionFeedback(message){state.actionFeedback=message;state.actionFeedbackKind="busy";state.actionFeedbackToken++;}
function clearActionFeedback(){state.actionFeedback="";state.actionFeedbackKind="";state.actionFeedbackToken++;}
function showActionSuccess(message,delay=1400){
  state.actionFeedback=message;state.actionFeedbackKind="success";const token=++state.actionFeedbackToken;render();
  globalThis.setTimeout?.(()=>{if(state.actionFeedbackToken===token){state.actionFeedback="";state.actionFeedbackKind="";render();}},delay);
}

function active(row) {
  const value = Object.prototype.hasOwnProperty.call(row ?? {}, "Actif") ? row.Actif : row?.Active;
  return value === undefined || value === null || value === "" || isTrue(value);
}
function campaignStatus(c){
  const raw=String(c?.Statut??c?.Etat??"").trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");
  if(raw.includes("supprim"))return "Supprimée";
  if(raw.includes("clot"))return "Clôturée";
  if(raw.includes("brouillon"))return "Brouillon";
  if(raw.includes("ouvert")||raw.includes("active")||raw.includes("publ"))return "Ouverte";
  return active(c)?"Ouverte":"Brouillon";
}
function campaignDay(v){
  if(v==null||v==="")return null;
  if(typeof v==="number"&&Number.isFinite(v))return Math.floor(v/86400);
  const m=String(v).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if(m)return Math.floor(Date.UTC(Number(m[1]),Number(m[2])-1,Number(m[3]))/86400000);
  const d=new Date(v);return Number.isNaN(d.getTime())?null:Math.floor(Date.UTC(d.getUTCFullYear(),d.getUTCMonth(),d.getUTCDate())/86400000);
}
export function campaignAccessState(c,now=Date.now()){
  const status=campaignStatus(c),today=Math.floor(now/86400000),open=campaignDay(c?.Date_ouverture),limit=campaignDay(c?.Date_limite);
  if(status==="Supprimée")return{allowed:false,code:"deleted",message:"Ce lien n’est plus valide ou la campagne a été supprimée."};
  if(status==="Brouillon")return{allowed:false,code:"draft",message:"Cette campagne n’est pas encore ouverte."};
  if(status==="Clôturée")return{allowed:false,code:"closed",message:"Cette campagne est clôturée. Vous ne pouvez plus répondre."};
  if(open!=null&&open>today)return{allowed:false,code:"not-open-yet",message:"Cette campagne n’est pas encore ouverte."};
  if(limit!=null&&limit<today)return{allowed:false,code:"deadline",message:"Cette campagne est clôturée. La date limite de réponse est dépassée."};
  return{allowed:true,code:"open",message:""};
}
export function resolveRefCode(value, rows, codeColumn) {
  const raw=codeOf(value);
  if (!raw) return "";
  const byId=(rows ?? []).find(r=>String(r.id)===String(raw));
  if (byId) return codeOf(byId[codeColumn]);
  return raw;
}
function resolveRefCodes(value, rows, codeColumn) {
  const rawValues=Array.isArray(value) ? (value[0]==="L" ? value.slice(1) : value) : (value==null||value==="" ? [] : [value]);
  return rawValues.map(v=>resolveRefCode(v,rows,codeColumn)).filter(Boolean);
}
function first(row, names, fallback="") { for (const n of names) if (row?.[n] != null && row[n] !== "") return row[n]; return fallback; }
function cssColor(value){const v=String(value||"").trim();return /^#[0-9a-f]{3,8}$/i.test(v)||/^(rgb|hsl)a?\(/i.test(v)?v:""}
function alignCss(v){const a=String(v||"").trim().toLowerCase();return a==="gauche"||a==="left"?"left":a==="centre"||a==="center"||a==="centré"?"center":a==="droite"||a==="right"?"right":""}
function titleStyle(row,themeColor=""){const c=cssColor(row?.Couleur_titre)||cssColor(themeColor),parts=[],align=alignCss(row?.Alignement_titre);if(align)parts.push(`text-align:${align}`);if(c)parts.push(`color:${c}`);if(row?.Titre_gras)parts.push("font-weight:700");if(row?.Titre_souligne)parts.push("text-decoration:underline");const kind=String(row?.Style_titre||"").toLowerCase();if(kind==="encadre")parts.push("border:1px solid currentColor","padding:10px 14px","border-radius:8px");if(kind==="bandeau")parts.push("padding:10px 14px","border-radius:8px","background:color-mix(in srgb, currentColor 12%, transparent)");return parts.join(";")}
function labelStyle(q){const parts=[],c=cssColor(q?.Couleur_libelle),align=alignCss(q?.Alignement_libelle);if(align)parts.push(`text-align:${align}`,"display:block");if(c)parts.push(`color:${c}`);if(q?.Libelle_gras)parts.push("font-weight:700");if(q?.Libelle_italique)parts.push("font-style:italic");if(q?.Libelle_souligne)parts.push("text-decoration:underline");return parts.join(";")}

// HTML enrichi limité aux mises en forme autorisées. Les autres balises/attributs sont écartés.
// Dans le sommaire (boutons), un lien doit être affiché comme texte,
// pas comme une balise HTML ni comme un lien imbriqué dans un bouton.
function richTextPlain(value){
 const raw=String(value??"");
 if(!/<[a-z][\s\S]*?>/i.test(raw))return raw;
 const t=document.createElement("template");t.innerHTML=raw;
 return String(t.content.textContent||"").replace(/\s+/g," ").trim();
}
function richTextHtml(value, allowLinks=true){
 const raw=String(value??"");
 if(!/<[a-z][\s\S]*?>/i.test(raw))return escapeDisplayText(raw).replace(/\n/g,"<br>");
 const template=document.createElement("template");template.innerHTML=raw;
 const allowed=new Set(["B","STRONG","I","EM","U","BR","SPAN","FONT","DIV","P","A"]);
 const allowedFonts=new Set(["Arial","Georgia","Verdana","Tahoma","Times New Roman","Courier New"]);
 const render=node=>{
  if(node.nodeType===3)return escapeDisplayText(node.textContent);
  if(node.nodeType!==1)return "";
  const tag=node.tagName;if(!allowed.has(tag))return ["SCRIPT","STYLE","IFRAME","SVG","MATH","IMG","OBJECT"].includes(tag)?"":Array.from(node.childNodes).map(render).join("");
  if(tag==="BR")return "<br>";
  const content=Array.from(node.childNodes).map(render).join("");
  if(tag==="A"){
   const href=allowLinks?safeRichUrl(node.getAttribute("href")):null;
   return href?`<a href="${escapeHtml(href)}" target="_blank" rel="noopener noreferrer">${content}</a>`:content;
  }
  if(tag==="DIV"||tag==="P")return `<span>${content}</span><br>`;
  if(tag==="FONT"||tag==="SPAN"){
   const css=[];const font=(node.getAttribute("face")||node.style.fontFamily||"").replace(/["']/g,"").trim();
   if(allowedFonts.has(font))css.push(`font-family:${font}`);
   const size=Number(node.getAttribute("size"));if(size>=1&&size<=7&&Number.isInteger(size))css.push(`font-size:${[0,10,13,16,18,24,32,48][size]}px`);
   const fontSize=node.style.fontSize;if(/^(?:1[0-9]|2[0-8])px$/.test(fontSize))css.push(`font-size:${fontSize}`);
   const color=(node.getAttribute("color")||node.style.color||"").trim();
   if(/^#[0-9a-f]{3}(?:[0-9a-f]{3})?$/i.test(color))css.push(`color:${color}`);
   if(node.style.textDecorationLine==="underline")css.push("text-decoration:underline");
   return `<span${css.length?` style="${css.join(";")}"`:""}>${content}</span>`;
  }
  return `<${tag.toLowerCase()}>${content}</${tag.toLowerCase()}>`;
 };
 return Array.from(template.content.childNodes).map(render).join("");
}

function escapeHtml(v="") { return String(v).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c])); }
// Compatibilité avec les anciens libellés enregistrés sous forme d'entités HTML.
// Décoder uniquement les apostrophes pour l'affichage, puis échapper le HTML :
// aucune modification des données Grist et aucun HTML non fiable n'est interprété.
export function decodeLegacyApostrophes(value){return String(value??"").replace(/&(?:amp;)*(?:#0*39|#x0*27|apos);/gi,"'");}
export function escapeDisplayText(value){return escapeHtml(decodeLegacyApostrophes(value));}
function debugPush(type,data={}){
  state.debugEvents.push({heure:new Date().toLocaleTimeString(),type,...data});
  if(state.debugEvents.length>30)state.debugEvents=state.debugEvents.slice(-30);
  // Keep the diagnostic textarea live even when the event happens after render().
  try{
    const area=document.querySelector("[data-debug-output]");
    if(area) area.value=JSON.stringify(debugSnapshot(),null,2);
  }catch{}
}
function debugParamSource(name){
  const out={widget:"",parent:""};
  try{out.widget=String(new URL(globalThis.location?.href||"", "http://local/").searchParams.get(name)||"").trim()}catch{}
  try{out.parent=String(new URL(globalThis.document?.referrer||"", "http://local/").searchParams.get(name)||"").trim()}catch{}
  return out;
}
function debugQuestionSnapshot(editor){
  if(!editor)return null;
  const type=findRepeatableType(buildRepeatableTypes(state.definition||{}),editor.typeCode);
  const combined={...state.answers,...(state.ficheEditor?.answers??{}),...editor.answers};
  const questions=type?visibleFicheQuestions(type,state.definition,combined):[];
  return {
    typeCode:editor.typeCode||"", index:editor.index??null, parentElementId:editor.parentElementId??null,
    answers:{...(editor.answers||{})},
    questions:questions.map(q=>({
      code:codeOf(q.Question_Code), libelle:first(q,["Libelle","Libellé","Titre"],""),
      type:String(q.Type_question??q.Type??""), valeur:editor.answers?.[codeOf(q.Question_Code)]??null,
      options:(q.options||[]).map(o=>({value:String(o.value??""),label:String(o.label??"") }))
    }))
  };
}
function debugSnapshot(){
  let campaign=null, personalization=null;
  try{campaign=selectedCampaign()}catch(e){campaign={erreur:String(e?.message||e)}}
  try{personalization=campaignPersonalization()}catch(e){personalization={erreur:String(e?.message||e)}}
  const qc=personalization?.questionCode||"";
  const q=qc?(state.definition?.questions||[]).find(x=>String(codeOf(x.Question_Code))===String(qc)):null;
  const currentOptions=q?(q.options||[]).map(o=>({value:String(o.value??""),label:String(o.label??"")})):[];
  return {
    acces:debugParamSource("Acces_"),
    campagnes_visibles:(state.definition?.campaigns||[]).map(c=>({id:c.id,code:codeOf(c.Campagne_Code),jeton:String(c.Jeton_acces||""),question:codeOf(c.Question_personnalisation_Code),valeur:String(c.Valeur_personnalisation??""),libelle:String(c.Valeur_personnalisation_Libelle??"")})),
    campagne_selectionnee:campaign?{id:campaign.id,code:codeOf(campaign.Campagne_Code),jeton:String(campaign.Jeton_acces||""),question:codeOf(campaign.Question_personnalisation_Code),valeur:String(campaign.Valeur_personnalisation??""),libelle:String(campaign.Valeur_personnalisation_Libelle??"")}:null,
    personnalisation:personalization?{questionCode:qc,value:String(personalization.value??""),label:String(personalization.label??"")}:null,
    question_personnalisee:q?{code:codeOf(q.Question_Code),libelle:first(q,["Libelle","Libellé","Titre"],""),type:String(q.Type_question??q.Type??""),valeur_etat:state.answers[qc]??null,options:currentOptions}:null,
    editeur_fiche:debugQuestionSnapshot(state.ficheEditor),
    editeur_sous_fiche:debugQuestionSnapshot(state.subFicheEditor),
    derniers_evenements:state.debugEvents
  };
}
function debugPanelHtml(){
  const data=debugSnapshot();
  return `<details class="card" style="margin-top:16px;border:2px dashed #999"><summary style="cursor:pointer;font-weight:700">Diagnostic temporaire</summary><p class="help">Ouvrez ce bloc après avoir reproduit le problème, puis copiez tout son contenu.</p><textarea readonly data-debug-output style="width:100%;min-height:420px;font-family:monospace;font-size:12px">${escapeHtml(JSON.stringify(data,null,2))}</textarea></details>`;
}

export function buildResumeUrl(gristPageUrl, accessToken, resumeToken) {
  const access=String(accessToken??"").trim(), resume=String(resumeToken??"").trim();
  if(!access || !resume) throw new Error("Le lien de reprise ne peut pas être généré : jeton manquant.");
  let url;
  try { url=new URL(String(gristPageUrl??"")); } catch { throw new Error("Adresse de la page Grist indisponible pour générer le lien de reprise."); }
  if(!/^https?:$/.test(url.protocol) || !/(?:\/o\/docs\/|\/doc\/)/.test(url.pathname)) throw new Error("Adresse Grist invalide pour générer le lien de reprise.");
  url.search=""; url.hash="";
  url.searchParams.set("style","singlePage");
  url.searchParams.set("Acces_",access);
  url.searchParams.set("Reprise_",resume);
  return url.toString();
}


export function normalizeRules(loaded) {
  return (loaded.REGLES_CONDITION ?? []).map(rule=>({
    ...rule,
    Condition_Code:resolveRefCode(rule.Condition_Code,loaded.CONDITIONS ?? [],"Condition_Code"),
    Question_source_Code:resolveRefCode(rule.Question_source_Code,loaded.QUESTIONS ?? [],"Question_Code"),
    Question_comparaison_Code:resolveRefCode(rule.Question_comparaison_Code,loaded.QUESTIONS ?? [],"Question_Code")
  }));
}

function hasRealResponseContext(){return Boolean(requestedParam("Acces_")||requestedResumeToken()||requestedParam("Reponse_")||requestedParam("Campagne_"));}
function storedPreviewVersion(){
  try{return String(localStorage.getItem("gristionnaire.previewVersion")||"").trim()}catch{return ""}
}
const PREVIEW_GRANT_KEY="gristionnaire.previewGrant";
const PREVIEW_GRANT_MAX_AGE_MS=30000;
let previewGrantCache;
function consumeAdminPreviewGrant(){
  if(previewGrantCache!==undefined)return previewGrantCache;
  previewGrantCache=null;
  try{
    const raw=localStorage.getItem(PREVIEW_GRANT_KEY);
    localStorage.removeItem(PREVIEW_GRANT_KEY);
    if(!raw)return null;
    const grant=JSON.parse(raw),ts=Number(grant?.ts||0),version=String(grant?.version||"").trim();
    if(!version||!ts||Date.now()-ts<0||Date.now()-ts>PREVIEW_GRANT_MAX_AGE_MS)return null;
    previewGrantCache={version,ts,source:String(grant?.source||"admin")};
    return previewGrantCache;
  }catch{return null}
}
function hasExplicitResponseParams(){
  return Boolean(requestedParam("Acces_")||requestedParam("Reprise_")||requestedParam("Reprise")||requestedParam("Reponse_")||requestedParam("Campagne_"));
}
function hasDirectPreviewChoice(){
  return Boolean(state.directPreviewVersion)&&!hasExplicitResponseParams()&&String(requestedParam("style")||"").toLowerCase()!=="singlepage";
}
function isInternalGristPreviewContext(){
  // Les paramètres de l'URL Grist (Acces_, style...) ne sont pas transmis de
  // façon fiable à l'iframe du widget. Un aperçu admin doit donc être autorisé
  // par un ticket court et à usage unique créé juste avant l'ouverture.
  return (hasDirectPreviewChoice()||Boolean(consumeAdminPreviewGrant())) && !hasExplicitResponseParams();
}
function isAdminPreviewContext(){
  return Boolean(consumeAdminPreviewGrant());
}
function requestedPreviewVersion(){
  const explicit=requestedParam("Apercu_")||requestedParam("Preview_");
  if(explicit)return explicit;
  if(hasDirectPreviewChoice())return state.directPreviewVersion;
  return consumeAdminPreviewGrant()?.version||"";
}
function hasExplicitPreviewContext(){return Boolean(hasDirectPreviewChoice()||requestedParam("Apercu_")||requestedParam("Preview_")||consumeAdminPreviewGrant());}
function hasAclPersonalizedCampaignContext(def){
  // Acces_ is an ACL LinkKey and is not guaranteed to be exposed to the iframe.
  // A single PERSONNALISE campaign exposed by ACLs is therefore authoritative:
  // it must restore respondent mode so campaign personalization is applied/locked.
  // LIEN_UNIQUE is deliberately excluded here: its mere visibility must never
  // hijack the internal p/38 preview selected from the Concepteur.
  const campaigns=(def?.campaigns??[]).filter(active);
  if(campaigns.length!==1)return false;
  const c=campaigns[0];
  return !isUniqueLinkCampaign(c) && Boolean(codeOf(c.Question_personnalisation_Code) && String(c.Valeur_personnalisation??"").trim());
}
export async function loadDefinition(docApi, selectedRecord=null) {
  const loaded={};
  for (const name of TABLES) {
    try { loaded[name]=rowsFromTable(await docApi.fetchTable(name)); }
    catch (e) { throw new Error(`Table de configuration inaccessible : ${name}\n${e?.message ?? e}`); }
  }
  let versions=loaded.VERSIONS_QUESTIONNAIRES.filter(active);
  let version=null;
  // Opening the Grist page directly has no navigation ticket. Offer an explicit
  // read-only choice only in a multi-campaign management context, never as a
  // fallback for a singlePage/respondent link or an ACL-filtered empty campaign.
  const directEntry=!hasExplicitResponseParams()&&String(requestedParam("style")||"").toLowerCase()!=="singlepage"&&(loaded.CAMPAGNES??[]).length>1;
  if(directEntry&&!requestedPreviewVersion()&&versions.length){
    const error=new Error("Choisissez la version du questionnaire à prévisualiser.");
    error.code="preview_selection_required";
    error.versions=versions.map(v=>({id:v.id,code:codeOf(v.Version_Code),title:String(v.Titre||v.Nom||v.Version_Code||`Version ${v.id}`),number:v.Numero_version}));
    throw error;
  }
  if(directEntry&&hasDirectPreviewChoice())version=versions.find(v=>codeOf(v.Version_Code)===state.directPreviewVersion||String(v.id)===state.directPreviewVersion)??null;
  // Une reprise désigne une réponse précise : sa version est prioritaire sur tout
  // contexte de campagne, de session ou de sélection Grist.
  const resumeToken=requestedResumeToken();
  const resumeResponse=resumeToken ? findResponseByResumeToken(loaded.REPONSES,resumeToken) : null;
  if(resumeResponse?.Version_Code!=null && resumeResponse.Version_Code!==""){
    const c=resolveRefCode(resumeResponse.Version_Code,versions,"Version_Code");
    version=versions.find(v=>codeOf(v.Version_Code)===c || String(v.id)===String(codeOf(resumeResponse.Version_Code))) ?? null;
  }
  // Sans reprise, un lien personnalisé est autoritaire : résoudre sa campagne AVANT la version.
  // This avoids opening an unrelated questionnaire when an OWNER can read several campaigns/versions.
  const requestedAccess=requestedParam("Acces_");
  const accessCampaign=requestedAccess
    ? (loaded.CAMPAGNES ?? []).find(c=>String(c.Jeton_acces??"").trim()===requestedAccess)
    : null;
  // Un lien répondant portant explicitement Acces_ est autoritaire.
  // Si son jeton ne correspond plus à une campagne active (campagne supprimée,
  // désactivée ou lien révoqué), il ne faut surtout pas retomber sur une version
  // disponible / l'aperçu interne : l'ancien lien doit être définitivement invalide.
  if(requestedAccess && !accessCampaign){
    throw new Error("Ce lien n’est plus valide ou la campagne a été supprimée.");
  }
  const aclVisibleCampaign=!requestedAccess && (loaded.CAMPAGNES??[]).length===1 && !isInternalGristPreviewContext()
    ? (loaded.CAMPAGNES??[])[0]
    : null;
  const respondentCampaign=accessCampaign||aclVisibleCampaign;
  if(respondentCampaign){
    const gate=campaignAccessState(respondentCampaign);
    if(!gate.allowed)throw new Error(gate.message);
  }
  const accessVersion=respondentCampaign?.Version_Code;
  if(!version && accessVersion!=null && accessVersion!==""){
    const c=resolveRefCode(accessVersion,versions,"Version_Code");
    version=versions.find(v=>codeOf(v.Version_Code)===c || String(v.id)===String(codeOf(accessVersion))) ?? null;
  }
  // LinkKey Acces_ may be hidden from widget JS. If ACLs expose exactly one
  // active campaign, its version is authoritative over stale preview context.
  const aclCampaigns=(loaded.CAMPAGNES??[]).filter(c=>campaignAccessState(c).allowed);
  // En aperçu interne p/38, la simple visibilité ACL d'une campagne LIEN_UNIQUE
  // ne doit jamais imposer sa version : le Concepteur (previewVersion) reste prioritaire.
  // Sur un vrai lien répondant singlePage, isInternalGristPreviewContext() est faux
  // et la campagne LIEN_UNIQUE conserve donc son comportement normal.
  const aclCampaignHijacksInternalPreview = aclCampaigns.length===1
    && isInternalGristPreviewContext()
    && isUniqueLinkCampaign(aclCampaigns[0]);
  if(!version && aclCampaigns.length===1 && !aclCampaignHijacksInternalPreview){
    const av=aclCampaigns[0].Version_Code,c=resolveRefCode(av,versions,"Version_Code");
    version=versions.find(v=>codeOf(v.Version_Code)===c || String(v.id)===String(codeOf(av))) ?? null;
  }
  const previewVersion=requestedPreviewVersion();
  const singlePage=String(requestedParam("style")||"").toLowerCase()==="singlepage";
  const respondentSignal=Boolean(resumeResponse||accessCampaign||aclVisibleCampaign||requestedAccess||requestedResumeToken()||requestedParam("Reponse_")||requestedParam("Campagne_"));
  if(!version && singlePage && !previewVersion && !respondentSignal){
    throw new Error("Ce lien n’est plus valide ou la campagne n’est plus accessible.");
  }
  if(!version && previewVersion){
    version=versions.find(v=>codeOf(v.Version_Code)===previewVersion || String(v.id)===previewVersion) ?? null;
  }
  // Sécurité : ne jamais choisir une version par défaut quand aucun contexte
  // répondant ou aperçu admin n'a été résolu. Sur les pages Grist, le LinkKey
  // (Acces_) peut être invisible au widget ; un fallback vers versions[0] ferait
  // alors réapparaître un questionnaire via un ancien lien révoqué.
  // Les contextes légitimes ont déjà résolu `version` ci-dessus : reprise,
  // campagne visible par ACL ou ticket d’aperçu administrateur.
  if (!version) throw new Error("Ce lien n’est plus valide ou la campagne n’est plus accessible.");
  const vc=codeOf(version.Version_Code);
  const byVersion = rows => rows.filter(r => !("Version_Code" in r) || resolveRefCode(r.Version_Code, versions, "Version_Code")===vc);
  const versionQuestions=byVersion(loaded.QUESTIONS).filter(active);
  const dataTables={};
  for(const q of versionQuestions){const src=String(q.TD_Table_Source||"").trim();if(!src||dataTables[src])continue;try{dataTables[src]=rowsFromTable(await docApi.fetchTable(src));}catch{dataTables[src]=[]}}
  return {
    version,
    pages:byVersion(loaded.PAGES).filter(active),
    sections:byVersion(loaded.SECTIONS).filter(active),
    questions:versionQuestions,
    ficheTypes:byVersion(loaded.TYPES_FICHES).filter(active),
    ficheFilters:(loaded.FILTRES_TYPES_FICHES ?? []),
    choices:loaded.CHOIX_QUESTIONS.filter(active),
    matrixColumns:(loaded.COLONNES_MATRICE ?? []).filter(active),
    referentials:loaded.REFERENTIELS.filter(active),
    referentialValues:loaded.VALEURS_REFERENTIELS.filter(active),
    structures:loaded.STRUCTURES.filter(active),
    conditions:byVersion(loaded.CONDITIONS).filter(active),
    rules:normalizeRules(loaded),
    choiceFilters:loaded.FILTRES_CHOIX.filter(active),
    campaigns:byVersion(loaded.CAMPAGNES),
    responses:loaded.REPONSES,
    responseElements:loaded.ELEMENTS_REPONSE,
    responseValues:loaded.VALEURS_REPONSE,
    responseSelections:loaded.SELECTIONS_REPONSE,
    dataTables
  };
}

function conditionVisible(conditionCode, def, answers, diagnostics) {
  const cc=resolveRefCode(conditionCode,def.conditions,"Condition_Code");
  if (!cc) return true;
  const condition=def.conditions.find(c=>codeOf(c.Condition_Code)===cc);
  if (!condition) { diagnostics.push(`Condition introuvable : ${cc}`); return false; }
  try { return evaluateCondition(condition, def.rules, answers); }
  catch(e){ diagnostics.push(`Condition ${cc} invalide : ${e.message}`); return false; }
}

function choiceFiltersForQuestion(q,def) {
  const qc=codeOf(q.Question_Code);
  return sortByOrder((def.choiceFilters ?? []).filter(f=>{
    if (!active(f)) return false;
    // Les références Grist identifient une question précise, pas uniquement son code
    // (qui peut être réutilisé dans une autre version du questionnaire).
    const target=def.questions.find(x=>String(x.id)===String(f.Question_Code));
    if (target ? String(target.id)!==String(q.id) : resolveRefCode(f.Question_Code,def.questions,"Question_Code")!==qc) return false;
    // Un filtre pointant vers une question absente de cette version ne doit
    // jamais effacer la sélection de l'utilisateur.
    if (String(f.Source??"Question")==="Question") {
      const source=def.questions.find(x=>String(x.id)===String(f.Question_source_Code))
        ?? def.questions.find(x=>codeOf(x.Question_Code)===codeOf(f.Question_source_Code));
      if (!source) return false;
    }
    return true;
  }));
}

function hierarchyCodes(rows,codeCol,parentCol,start,mode) {
  const startCode=codeOf(start);
  if (!startCode) return new Set();
  const children=new Map();
  for (const row of rows ?? []) {
    const code=codeOf(row[codeCol]);
    if (!code) continue;
    const parent=resolveRefCode(row[parentCol],rows,codeCol);
    if (parent) {
      const list=children.get(parent) ?? [];
      list.push(code); children.set(parent,list);
    }
  }
  const direct=children.get(startCode) ?? [];
  const descendants=[];
  const seen=new Set();
  const walk=code=>{
    for (const child of children.get(code) ?? []) {
      if (seen.has(child)) continue;
      seen.add(child); descendants.push(child); walk(child);
    }
  };
  walk(startCode);
  if (mode==="Valeur") return new Set([startCode]);
  if (mode==="Enfants") return new Set(direct);
  if (mode==="Valeur_et_enfants") return new Set([startCode,...direct]);
  if (mode==="Descendants") return new Set(descendants);
  return new Set([startCode,...descendants]);
}

function applyChoiceFilters(q,def,answers,options,sourceRows,codeCol,parentCol) {
  let out=options;
  for (const filter of choiceFiltersForQuestion(q,def)) {
    // Source=Contexte sera branchée quand le contexte sécurisé sera disponible.
    if (String(filter.Source ?? "Question") !== "Question") continue;
    const sourceCode=resolveRefCode(filter.Question_source_Code,def.questions,"Question_Code");
    const selected=answers?.[sourceCode] ?? "";
    if (!selected) { out=[]; continue; }
    const allowed=hierarchyCodes(sourceRows,codeCol,parentCol,selected,String(filter.Mode_filtrage ?? "Valeur_et_descendants"));
    out=out.filter(o=>allowed.has(codeOf(o.value)));
  }
  return out;
}

export function optionsFor(q, def, answers={}) {
  const qc=codeOf(q.Question_Code);
  const local=sortByOrder(def.choices.filter(c=>resolveRefCode(c.Question_Code,def.questions,"Question_Code")===qc))
    .filter(c=>conditionVisible(c.Condition_Code,def,answers,[]))
    .map(c=>({value:codeOf(c.Choix_Code),label:first(c,["Libelle","Libellé","Valeur","Choix_Code"],codeOf(c.Choix_Code)),source:"choice",rowId:c.id,exclusive:isTrue(c.Exclusif),...columnPolicy(c)}));
  const rc=resolveRefCode(q.Referentiel_Code,def.referentials,"Referentiel_Code");
  let refs=[];
  if (rc) {
    const ref=def.referentials.find(r=>codeOf(r.Referentiel_Code)===rc);
    const source=String(ref?.Type_source ?? "VALEURS_REFERENTIELS").trim().toUpperCase();
    if (source==="STRUCTURES") {
      const rows=sortByOrder((def.structures ?? []).filter(active));
      refs=applyChoiceFilters(q,def,answers,rows.map(v=>({value:codeOf(v.Structure_Code),label:first(v,["Nom","Libelle","Libellé","Structure_Code"],codeOf(v.Structure_Code)),source:"structure",rowId:v.id,exclusive:referenceOptionExclusive(q,codeOf(v.Structure_Code))})),rows,"Structure_Code","Parent_Code");
    } else if (source==="VALEURS_REFERENTIELS") {
      const rows=sortByOrder(def.referentialValues.filter(v=>resolveRefCode(v.Referentiel_Code,def.referentials,"Referentiel_Code")===rc && active(v)));
      refs=applyChoiceFilters(q,def,answers,rows.map(v=>({value:codeOf(v.ValeurRef_Code),label:first(v,["Libelle","Libellé","Valeur","ValeurRef_Code"],codeOf(v.ValeurRef_Code)),source:"reference",rowId:v.id,exclusive:referenceOptionExclusive(q,codeOf(v.ValeurRef_Code))})),rows,"ValeurRef_Code","Parent_Code");
    }
  }
  const seen=new Set();
  return [...refs,...local].filter(o=>{const k=String(o.value);if(seen.has(k))return false;seen.add(k);return true;});
}
export function sanitizeDependentAnswers(def,answers={}) {
  let changed=true, passes=0;
  while (changed && passes++<10) {
    changed=false;
    for (const q of def.questions ?? []) {
      const qc=codeOf(q.Question_Code), current=answers[qc];
      if (current==="" || current==null || !choiceFiltersForQuestion(q,def).length) continue;
      const allowed=new Set(optionsFor(q,def,answers).map(o=>String(o.value)));
      if(Array.isArray(current)){const next=current.filter(v=>allowed.has(String(v)));if(next.length!==current.length){answers[qc]=next;changed=true;}}
      else if (!allowed.has(String(current))) { answers[qc]=""; changed=true; }
    }
  }
  return answers;
}



export function createDraftFiche(targetState, typeCode) {
  targetState.ficheEditor={typeCode,index:null,answers:{}};
  return targetState.ficheEditor;
}
export function saveDraftFiche(targetState) {
  const editor=targetState.ficheEditor;
  if (!editor) return null;
  const list=targetState.fiches[editor.typeCode] ??= [];
  const previous=editor.index===null?null:list[editor.index];
  const saved={
    answers:{...editor.answers},
    elementId:previous?.elementId ?? `preview-fiche-${Date.now()}-${Math.random().toString(36).slice(2,8)}`
  };
  if (editor.index===null) list.push(saved); else list[editor.index]=saved;
  targetState.ficheEditor=null;
  return saved;
}
export function deleteFiche(targetState,typeCode,index) {
  const list=targetState.fiches[typeCode] ?? [];
  if (index>=0 && index<list.length) list.splice(index,1);
  if (targetState.ficheEditor?.typeCode===typeCode) targetState.ficheEditor=null;
}

export function buildRepeatableTypes(def, pageCode) {
  const all=sortByOrder((def.ficheTypes ?? []).filter(active)).map(type=>{
    const code=codeOf(type.TypeFiche_Code);
    const parentCode=resolveRefCode(type.Parent_Code,def.ficheTypes,"TypeFiche_Code");
    const questions=sortByOrder((def.questions ?? []).filter(q=>
      active(q) &&
      resolveRefCode(q.TypeFiche_Code,def.ficheTypes,"TypeFiche_Code")===code &&
      resolveRefCode(q.Page_Code,def.pages,"Page_Code")===pageCode
    ));
    return {
      code,parentCode,conditionCode:resolveRefCode(type.Condition_Code,def.conditions,"Condition_Code"),
      labelSingular:first(type,["Libelle_singulier","Libellé_singulier","Libelle","Nom"],"Fiche"),
      labelPlural:first(type,["Libelle_pluriel","Libellé_pluriel"],"Fiches"),
       Masquer_identifiant:type.Masquer_identifiant,
       Prefixe_identifiant:type.Prefixe_identifiant,
      addButtonLabel:first(type,["Libelle_bouton_ajout"],""),
      counterLabel:first(type,["Libelle_compteur"],""),
      emptyMessage:first(type,["Message_aucune_fiche"],""),
      filterThreshold:(()=>{const n=Number(type.Seuil_affichage_filtres);return !Number.isFinite(n)||n<=0?5:Math.floor(n)})(),
      defaultSort:normalizeDisplaySort(type.Tri_affichage_defaut),
      showSortControl:!isTrue(type.Masquer_selecteur_tri),
      filterConfigDefined:(def.ficheFilters ?? []).some(f=>resolveRefCode(f.TypeFiche_Code,def.ficheTypes,"TypeFiche_Code")===code),
      filterRows:sortByOrder((def.ficheFilters ?? []).filter(f=>active(f)&&resolveRefCode(f.TypeFiche_Code,def.ficheTypes,"TypeFiche_Code")===code)),
      minimum:Number(type.Minimum || 0),
      maximum:type.Maximum==="" || type.Maximum==null || Number(type.Maximum)<=0 ? null : Number(type.Maximum),
      allowAdd:type.Autoriser_ajout===undefined ? true : isTrue(type.Autoriser_ajout),
      allowDelete:type.Autoriser_suppression===undefined ? true : isTrue(type.Autoriser_suppression),
      titleQuestionCode:resolveRefCode(type.Question_titre_Code,def.questions,"Question_Code"),
      summaryQuestionCodes:resolveRefCodes(type.Question_resume_Code,def.questions,"Question_Code"),
      // Ces options sont absentes des questionnaires historiques : comportement inchangé.
      indicatorCompact:type.Indicateurs_compacts,
      indicatorValueQuestion:type.Indicateur_question_valeur,
      indicatorUnitQuestion:type.Indicateur_question_unite,
      positionAfterQuestion:type.Position_apres_question,
      questions,children:[]
    };
  }).filter(type=>type.questions.length>0);
  const byCode=Object.fromEntries(all.map(t=>[t.code,t]));
  for(const t of all) if(t.parentCode && byCode[t.parentCode]) byCode[t.parentCode].children.push(t);
  return all.filter(t=>!t.parentCode);
}

// Les conditions des fiches utilisent le même moteur ET/OU que les pages.
// Un échec ou une référence inconnue masque la fiche (jamais de suppression).
export function ficheTypeVisible(type,def,context={}){
  const raw=type?.conditionCode??type?.Condition_Code;
  if(!codeOf(raw))return true;
  return conditionVisible(raw,def,context,[]);
}
function visibleChildTypes(parentType,def,context){return (parentType.children??[]).filter(t=>ficheTypeVisible(t,def,context));}
function findRepeatableType(types,code){for(const t of types??[]){if(t.code===code)return t;const c=findRepeatableType(t.children,code);if(c)return c;}return null;}
function parentElementIdFromDataset(value){const raw=String(value??"").trim();if(/^\d+$/.test(raw))return Number(raw);return raw;}
function childFiches(type,parentFiche){return (state.fiches[type.code]??[]).filter(f=>String(f.parentElementId??"")===String(parentFiche?.elementId??""));}
function subFicheOverview(parentType,parentFiche){
  const children=visibleChildTypes(parentType,state.definition,{...state.answers,...(parentFiche?.answers??{}),...(state.ficheEditor?.answers??{})});
  if(!children.length)return "";
  const rows=children.map(type=>{
    const count=parentFiche?.elementId?childFiches(type,parentFiche).length:0;
    const minimum=Number(type.minimum||0);
    const incomplete=minimum>0&&count<minimum;
    const label=count===1?type.labelSingular:type.labelPlural;
    return `<span class="subfiche-overview-item${incomplete?" is-incomplete":""}"><strong>${escapeHtml(label)} :</strong> ${count}${minimum>0?` / min. ${minimum}`:""}${incomplete?` <em>À compléter</em>`:""}</span>`;
  }).join("");
  return `<div class="subfiche-overview" aria-label="Sous-fiches de cette fiche"><span class="subfiche-overview-title">Sous-fiches</span>${rows}</div>`;
}
function pendingSubFiches(parentType,allowedCodes=null){
  const children=visibleChildTypes(parentType,state.definition,{...state.answers,...(state.ficheEditor?.answers??{})}).filter(t=>!allowedCodes||allowedCodes.includes(t.code));
  if(!children.length)return "";
  return `<div class="subfiches-pending"><div class="subfiches-pending-title">Sous-fiches</div><p>Cette fiche comporte des sous-fiches. Enregistrez d’abord la fiche pour pouvoir les renseigner.</p><div class="subfiches-pending-list">${children.map(type=>`<span>${escapeHtml(type.labelPlural)}${Number(type.minimum||0)>0?` — minimum ${Number(type.minimum||0)}`:""}</span>`).join("")}</div></div>`;
}
// Les indicateurs préremplis restent des sous-fiches Grist ordinaires, mais
// leurs valeurs se saisissent directement depuis la fiche mesure.
function renderCompactIndicators(type,parentFiche,readOnly=false){
  const config=indicatorSubficheConfig(type);
  if(!config)return null;
  const list=childFiches(type,parentFiche);
  const question=type.questions.find(q=>codeOf(q.Question_Code)===config.valueCode);
  const kind=question?controlKind(question):"text";
  // Ne pas substituer un champ texte à une question d'un autre type.
  if(!["text","textarea","number"].includes(kind))return null;
  const entries=list.map((fiche,index)=>{
    const key=indicatorDraftKey(type.code,parentFiche.elementId,fiche.elementId);
    const original=fiche.answers?.[config.valueCode]??"";
    const current=Object.prototype.hasOwnProperty.call(state.indicatorDrafts,key)?state.indicatorDrafts[key]:original;
    const title=String(fiche.answers?.[config.titleCode]??"").trim()||`Indicateur ${index+1}`;
    const unit=config.unitCode?String(fiche.answers?.[config.unitCode]??"").trim():"";
    const locked=readOnly||parentFiche.readOnlyImport||fiche.readOnlyImport||!periodEditable(state.periodConfig,fiche.periodeCode||parentFiche.periodeCode)||responseIsLocked()||isTrue(question.Lecture_seule)||isTrue(fiche.readOnlyQuestions?.[config.valueCode]);
    const fieldId=`indicator-${type.code}-${fiche.elementId}`;
    const fieldAttrs=`id="${escapeHtml(fieldId)}" data-indicator-value="${escapeHtml(key)}" data-indicator-type="${escapeHtml(type.code)}" data-indicator-parent="${escapeHtml(parentFiche.elementId)}" data-indicator-index="${index}" aria-describedby="${escapeHtml(fieldId)}-error" ${locked?"disabled":""}`;
    const lengthMax=Number(question.Longueur_max)>0?` maxlength="${Math.floor(Number(question.Longueur_max))}"`:"";
    const control=kind==="textarea"||kind==="text"
      ?`<textarea ${fieldAttrs}${lengthMax} data-answer-autogrow="${kind==="text"?"short":"long"}" rows="${kind==="text"?1:3}" placeholder="Valeur à renseigner">${escapeHtml(current)}</textarea>`
      :`<input type="number" ${fieldAttrs} value="${escapeHtml(current)}" ${question.Nb_decimales!==""&&question.Nb_decimales!=null?`step="${1/(10**Number(question.Nb_decimales))}"`:'step="any"'} ${question.Valeur_min!==""&&question.Valeur_min!=null?`min="${escapeHtml(question.Valeur_min)}"`:""} ${question.Valeur_max!==""&&question.Valeur_max!=null?`max="${escapeHtml(question.Valeur_max)}"`:""} placeholder="Valeur">`;
    return `<div class="indicator-entry${locked?" is-readonly":""}" data-indicator-entry="${escapeHtml(key)}"><div class="indicator-entry-label"><label for="${escapeHtml(fieldId)}">${escapeDisplayText(title)}${isRequiredQuestion(question)?' <span class="required" aria-label="obligatoire">*</span>':""}</label>${unit?`<span class="indicator-entry-unit">${escapeDisplayText(unit)}</span>`:""}</div><div class="indicator-entry-input">${control}${locked?'':`<button type="button" class="btn btn-small" data-save-indicator="${escapeHtml(key)}">Enregistrer</button>`}</div><div id="${escapeHtml(fieldId)}-error" class="error" data-indicator-error="${escapeHtml(key)}" role="alert"></div></div>`;
  }).join("");
  return `<section class="compact-indicators" data-indicator-group="${escapeHtml(type.code)}"><div class="repeatable-heading"><h4>${escapeDisplayText(type.labelPlural)}</h4><span>${list.length} indicateur${list.length>1?"s":""}</span></div>${entries||'<p class="empty-fiches">Aucun indicateur prérempli pour cette mesure.</p>'}<p class="help">Les valeurs sont enregistrées individuellement avec le bouton « Enregistrer ». Les libellés et les unités proviennent du préremplissage.</p></section>`;
}

function renderSubFiches(parentType,parentFiche,readOnly=false,allowedCodes=null){
  if(!parentFiche?.elementId || !(parentType.children??[]).length) return "";
  const context={...state.answers,...(parentFiche.answers??{}),...(state.ficheEditor?.answers??{})};
  const childTypes=visibleChildTypes(parentType,state.definition,context).filter(t=>!allowedCodes||allowedCodes.includes(t.code));
  if(!childTypes.length)return "";
  return `<div class="subfiches subfiches-inline">${childTypes.map(type=>{
    const compact=renderCompactIndicators(type,parentFiche,readOnly);
    if(compact!==null)return compact;
    const list=childFiches(type,parentFiche);
    // Tri visuel seulement : index désigne toujours la position d'origine pour Modifier / Supprimer.
    const displayRows=filterAndSortFiches(list, {
      ...(state.ficheListUi?.[type.code]??{}),
      defaultSort:type.defaultSort,
      titleForFiche:(fiche,index)=>ficheCardText(type,state.definition,fiche,index).title
    });
    const cards=displayRows.map(({fiche,index})=>{const card=ficheCardText(type,state.definition,fiche,index),locked=readOnly||fiche.readOnlyImport||!periodEditable(state.periodConfig,fiche.periodeCode||parentFiche.periodeCode);return `<article class="fiche-card subfiche-card${fiche.readOnlyImport?" imported-readonly-card":""}"><div class="fiche-card-main"><strong class="fiche-title">${escapeDisplayText(card.title)}</strong>${card.identifier?`<div class="fiche-identifier">${escapeHtml(card.identifier)}</div>`:""}${fiche.readOnlyImport?`<span class="import-readonly-badge">Lecture seule</span>`:""}${card.summaries.length?`<div class="fiche-summary">${card.summaries.map(i=>`<div><span class="fiche-summary-label">${escapeDisplayText(i.label)} :</span> ${escapeHtml(i.value)}</div>`).join("")}</div>`:""}</div><div class="fiche-actions"><button type="button" class="btn btn-small" data-edit-subfiche="${escapeHtml(type.code)}" data-parent-element="${parentFiche.elementId}" data-sub-index="${index}">${locked?"Consulter":"Modifier"}</button>${!locked&&periodCanChangeStructure(state.periodConfig,fiche.periodeCode||parentFiche.periodeCode)&&canAddFiche(type,list)?`<button type="button" class="btn btn-small" data-duplicate-subfiche="${escapeHtml(type.code)}" data-parent-element="${parentFiche.elementId}" data-sub-index="${index}">Dupliquer</button>`:""}${!locked&&periodCanChangeStructure(state.periodConfig,fiche.periodeCode||parentFiche.periodeCode)&&type.allowDelete?`<button type="button" class="btn btn-small" data-delete-subfiche="${escapeHtml(type.code)}" data-parent-element="${parentFiche.elementId}" data-sub-index="${index}">Supprimer</button>`:""}</div></article>`}).join("");
    const canAdd=!readOnly&&!parentFiche.readOnlyImport&&periodCanChangeStructure(state.periodConfig,parentFiche.periodeCode)&&type.allowAdd&&(type.maximum==null||list.length<type.maximum);
    const ed=state.subFicheEditor?.typeCode===type.code&&String(state.subFicheEditor.parentElementId)===String(parentFiche.elementId)?state.subFicheEditor:null;
    const editedFiche=ed&&ed.index!=null?list[ed.index]:null,editorLocked=readOnly||Boolean(editedFiche?.readOnlyImport)||(!!editedFiche&&!periodEditable(state.periodConfig,editedFiche.periodeCode||parentFiche.periodeCode));
    const editorHtml=ed?`<div class="fiche-editor subfiche-editor${editorLocked?" imported-readonly-card":""}" data-subfiche-editor="${escapeHtml(type.code)}"><h4>${editorLocked?`Consulter ${escapeHtml(type.labelSingular.toLowerCase())}`:ed.index==null?`Ajouter ${escapeHtml(type.labelSingular.toLowerCase())}`:`Modifier ${escapeHtml(type.labelSingular.toLowerCase())}`}</h4>${visibleFicheQuestions(type,state.definition,{...state.answers,...(state.ficheEditor?.answers??{}),...ed.answers}).map(q=>renderFicheField(q,ed.answers,editorLocked||isTrue(editedFiche?.readOnlyQuestions?.[codeOf(q.Question_Code)]),{...state.answers,...(state.ficheEditor?.answers??{}),...ed.answers})).join("")}${editorLocked?`<div class="import-readonly-note">Sous-fiche en lecture seule</div>`:`<div class="fiche-validation-summary" data-subfiche-validation-summary role="alert" hidden></div>`}<div class="fiche-editor-actions"><button type="button" class="btn" data-cancel-subfiche>${editorLocked?"Fermer":"Annuler"}</button>${editorLocked?"":`<button type="button" class="btn btn-primary" data-save-subfiche>Enregistrer la sous-fiche</button>`}</div></div>`:"";
    return `<section class="repeatable subfiche-group" data-subfiche-group="${escapeHtml(type.code)}"><div class="repeatable-heading"><h4>${escapeDisplayText(type.labelPlural)}</h4><span>${list.length}${type.counterLabel?` ${escapeHtml(type.counterLabel)}`:""}</span></div>${cards||`<p class="empty-fiches">${escapeHtml(type.emptyMessage||`Aucun ${type.labelSingular.toLowerCase()} saisi.`)}</p>`}${canAdd&&!ed?`<button type="button" class="btn btn-primary btn-small" data-add-subfiche="${escapeHtml(type.code)}" data-parent-element="${parentFiche.elementId}">+ ${escapeHtml(type.addButtonLabel||`Ajouter un ${type.labelSingular.toLowerCase()}`)}</button>`:""}${editorHtml}</section>`;
  }).join("")}</div>`;
}


export function visibleFicheQuestions(type, def, answers={}) {
  const diagnostics=[];
  // Re-resolve the fiche questions from the authoritative questionnaire definition.
  // A repeatable type embedded in a page can be a derived view; relying only on
  // type.questions made completeness incorrectly report "Complet" when that
  // derived list was absent/stale while the QUESTIONS table still contained the
  // required fiche questions.
  const typeCode=codeOf(type?.code ?? type?.TypeFiche_Code);
  const authoritative=sortByOrder((def.questions ?? []).filter(q=>
    active(q) && resolveRefCode(q.TypeFiche_Code,def.ficheTypes ?? [],"TypeFiche_Code")===typeCode
  ));
  const questions=authoritative.length ? authoritative : (type.questions ?? []);
  applySingleChoiceAutomation(def,answers);
  return questions
    .filter(q=>!isTrue(q.Masquee) && !isTrue(q.Est_ligne_matrice) && displayBlockKind(q)!=="toc" && displayBlockKind(q)!=="indicators" && conditionVisible(q.Condition_affichage_Code,def,answers,diagnostics) && !shouldAutoHideSingleChoice(q,def,answers) && !shouldHideEmptyReadOnlyText(q,answers))
    .map(q=>({...effectiveQuestion(q,def,answers),options:optionsFor(q,def,answers)}));
}

export function buildViewModel(def, answers={}) {
  applySingleChoiceAutomation(def,answers);
  const diagnostics=[];
  const pages=sortByOrder(def.pages).filter(p=>conditionVisible(p.Condition_Code,def,answers,diagnostics)).map(page=>{
    const pc=codeOf(page.Page_Code);
    const sections=sortByOrder(def.sections.filter(s=>resolveRefCode(s.Page_Code,def.pages,"Page_Code")===pc))
      .filter(s=>conditionVisible(s.Condition_Code,def,answers,diagnostics)).map(section=>{
        const sc=codeOf(section.Section_Code);
        const questions=sortByOrder(def.questions.filter(q=>
          resolveRefCode(q.Section_Code,def.sections,"Section_Code")===sc &&
          !resolveRefCode(q.TypeFiche_Code,def.ficheTypes,"TypeFiche_Code") &&
          !isTrue(q.Est_ligne_matrice)
        ))
          .filter(q=>!isTrue(q.Masquee) && conditionVisible(q.Condition_affichage_Code,def,answers,diagnostics) && !shouldAutoHideSingleChoice(q,def,answers) && !shouldHideEmptyReadOnlyText(q,answers))
          .map(q=>({...effectiveQuestion(q,def,answers), options:optionsFor(q,def,answers)}));
        return {...section,questions};
      });
    return {...page,sections,repeatableTypes:buildRepeatableTypes(def,pc)};
  });
  return {version:def.version,pages,diagnostics};
}

export function allowsPostValidationEdit(version={}) {
  return isTrue(first(version,["Autoriser_modification_apres_validation","Modification_apres_validation","Modifiable_apres_validation"],false));
}
function responseIsLocked(){return String(state.response?.Statut??"").toLowerCase()==="validé" && !allowsPostValidationEdit(state.definition?.version);}

function exportHasValue(value){return !(value==null||value===""||(Array.isArray(value)&&!value.length));}
function exportAnswerLabel(q,value,answers={}){
  if(!exportHasValue(value))return "";
  const labels=new Map(optionsFor(q,state.definition,answers).map(o=>[String(o.value),String(o.label)]));
  if(Array.isArray(value))return value.map(v=>labels.get(String(v))??String(v)).join(", ");
  return labels.get(String(value))??String(value);
}
function exportMatrixModel(q,answers={}){
  const qc=codeOf(q.Question_Code),kind=matrixKind(q),rows=matrixRows(q,state.definition),cols=matrixCols(q,state.definition),data=answers?.[qc]??{};
  if(kind==="radio"||kind==="checkbox"){
    const headers=["Ligne",...cols.map(c=>c.label)];
    const body=rows.map(r=>{const rc=codeOf(r.Question_Code),rv=data?.[rc],selected=kind==="checkbox"?(Array.isArray(rv)?rv.map(String):[]):[String(rv??"")];return [first(r,["Libelle","Libellé","Titre"],rc),...cols.map(c=>selected.includes(String(c.code))?"✓":"")];});
    return {headers,body};
  }
  return {headers:["Ligne",...cols.map(c=>c.label)],body:rows.map(r=>{const rc=codeOf(r.Question_Code),rv=data?.[rc]??{};return [first(r,["Libelle","Libellé","Titre"],rc),...cols.map(c=>rv?.[c.code]??"")];})};
}
function exportQuestionHtml(q,answers={}){
  if(isDisplayBlock(q)||isDataTableQuestion(q))return "";
  const qc=codeOf(q.Question_Code),label=first(q,["Libelle","Libellé","Titre"],qc);
  if(matrixKind(q)){
    const model=exportMatrixModel(q,answers),has=model.body.some(r=>r.slice(1).some(exportHasValue));if(!has)return "";
    return `<div class="q"><div class="ql">${richTextHtml(label)}</div><table><thead><tr>${model.headers.map(h=>`<th>${escapeHtml(h)}</th>`).join("")}</tr></thead><tbody>${model.body.map(r=>`<tr>${r.map((v,i)=>`<${i?"td":"th"}>${escapeHtml(v)}</${i?"td":"th"}>`).join("")}</tr>`).join("")}</tbody></table></div>`;
  }
  const value=answers?.[qc];if(!exportHasValue(value))return "";
  return `<div class="q"><div class="ql">${richTextHtml(label)}</div><div class="qa">${escapeHtml(exportAnswerLabel(q,value,answers)).replace(/\n/g,"<br>")}</div></div>`;
}
function exportFicheHtml(type,fiche,index){
  const combined={...state.answers,...(fiche.answers??{})},questions=visibleFicheQuestions(type,state.definition,combined),content=questions.map(q=>exportQuestionHtml(q,fiche.answers??{})).join("");
  const children=(type.children??[]).map(child=>{const list=childFiches(child,fiche);if(!list.length)return "";return `<div class="sub"><h5>${escapeHtml(child.labelPlural)}</h5>${list.map((f,i)=>exportFicheHtml(child,f,i)).join("")}</div>`}).join("");
  const card=ficheCardText(type,state.definition,fiche,index);return `<article class="fiche"><h4>${escapeHtml(ficheHeading(card.identifier,card.title))}</h4>${content||'<div class="empty">Aucune réponse renseignée.</div>'}${children}</article>`;
}
function individualExportModel(){
  if(!state.response)throw new Error("Aucune réponse n’est chargée.");
  const vm=buildViewModel(state.definition,state.answers),campaign=(()=>{try{return selectedCampaign()}catch{return null}})(),version=state.definition.version||{};
  return {vm,campaign,title:first(version,["Titre","Titre_affiche","Nom"],"Questionnaire"),campaignTitle:first(campaign,["Libelle","Libellé","Nom","Titre"],codeOf(campaign?.Campagne_Code)||""),responseCode:codeOf(state.response.Reponse_Code)||String(state.response.id||""),status:String(state.response.Statut||""),created:state.response.Date_creation||state.response.Cree_le||"",modified:state.response.Date_modification||state.response.Modifie_le||"",validated:state.response.Date_validation||state.response.Valide_le||""};
}
function exportDate(v){if(v==null||v==="")return "";const n=Number(v),d=Number.isFinite(n)?new Date(n<1e12?n*1000:n):new Date(v);return isNaN(d)?String(v):d.toLocaleString("fr-FR");}
function individualPrintHtml(){
  const m=individualExportModel(),pages=m.vm.pages.map(page=>{const sections=page.sections.map(sec=>{const qs=sec.questions.map(q=>exportQuestionHtml(q,state.answers)).join("");const st=first(sec,["Titre","Libelle","Libellé","Nom"],"");return (qs?`<section>${st?`<h3>${richTextHtml(st)}</h3>`:""}${qs}</section>`:"")}).join("");const fiches=(page.repeatableTypes??[]).map(type=>{const list=(state.fiches[type.code]??[]).filter(f=>!f.parentElementId);if(!list.length)return "";return `<section><h3>${escapeHtml(type.labelPlural)}</h3>${list.map((f,i)=>exportFicheHtml(type,f,i)).join("")}</section>`}).join("");if(!sections&&!fiches)return "";return `<div class="page"><h2>${richTextHtml(first(page,["Titre","Libelle","Libellé","Nom"],codeOf(page.Page_Code)))}</h2>${sections}${fiches}</div>`}).join("");
  return `<!doctype html><html lang="fr"><head><meta charset="utf-8"><title>${escapeHtml(m.title)}</title><style>@page{size:A4;margin:15mm}*{box-sizing:border-box}body{font:11pt Arial,sans-serif;color:#222;line-height:1.35}h1{font-size:22pt;margin:0 0 4mm}h2{font-size:16pt;border-bottom:2px solid #444;padding-bottom:2mm;margin-top:9mm}h3{font-size:13pt;margin:6mm 0 3mm}h4{font-size:11.5pt;margin:0 0 3mm}.meta{background:#f3f4f6;padding:4mm;border-radius:2mm;margin:0 0 7mm}.q{break-inside:avoid;page-break-inside:avoid;margin:0 0 4mm}.ql{font-weight:700;margin-bottom:1mm;break-after:avoid;page-break-after:avoid}.qa{padding:2.5mm 3mm;background:#f7f7f7;border-left:3px solid #777;white-space:normal;break-inside:avoid;page-break-inside:avoid}.fiche{break-inside:auto;page-break-inside:auto;border:1px solid #bbb;border-radius:2mm;padding:4mm;margin:0 0 5mm}.fiche h4{break-after:avoid;page-break-after:avoid}.sub{margin:4mm 0 0 5mm;border-left:2px solid #bbb;padding-left:4mm}table{width:100%;border-collapse:collapse;margin-top:2mm;font-size:9.5pt;break-inside:auto;page-break-inside:auto}thead{display:table-header-group}tr{break-inside:avoid;page-break-inside:avoid}th,td{border:1px solid #bbb;padding:2mm;text-align:left;vertical-align:top}thead th{background:#eee}.empty{font-style:italic;color:#666}@media print{button{display:none}}</style></head><body><h1>${escapeHtml(m.title)}</h1><div class="meta">${m.campaignTitle?`<div><strong>Campagne :</strong> ${escapeHtml(m.campaignTitle)}</div>`:""}<div><strong>Réponse :</strong> ${escapeHtml(m.responseCode)}</div><div><strong>Statut :</strong> ${escapeHtml(m.status)}</div>${m.validated?`<div><strong>Validation :</strong> ${escapeHtml(exportDate(m.validated))}</div>`:""}${m.modified?`<div><strong>Dernière modification :</strong> ${escapeHtml(exportDate(m.modified))}</div>`:""}</div>${pages}<script>window.addEventListener('load',()=>setTimeout(()=>window.print(),150));<\/script></body></html>`;
}
function exportMyPdf(){
  if(state.periodConfig?.enabled){
    const selected=String(state.selectedPeriod||"");
    if(!(state.periodConfig.selectable||[]).some(p=>String(p.Periode_Code)===selected)){
      alert("Sélectionnez une période ouverte pour télécharger ses réponses.");return;
    }
    exportPeriodPdf(selected);return;
  }
  try{const w=window.open("","_blank");if(!w)throw new Error("Le navigateur a bloqué l’ouverture de la vue PDF.");w.document.open();w.document.write(individualPrintHtml());w.document.close();}catch(e){alert(`Export PDF impossible : ${e?.message||e}`)}}
function individualWorkbook(){
  const m=individualExportModel(),main=[["Questionnaire",m.title],["Campagne",m.campaignTitle],["Réponse",m.responseCode],["Statut",m.status],["Création",exportDate(m.created)],["Dernière modification",exportDate(m.modified)],["Validation",exportDate(m.validated)],[],["Page","Section","Question","Réponse"]],fiches=[["Type","N°","Parent","Question","Réponse"]],matrices=[["Contexte","Matrice","Ligne","Colonne","Valeur"]];
  for(const page of m.vm.pages)for(const sec of page.sections)for(const q of sec.questions){if(isDisplayBlock(q)||isDataTableQuestion(q))continue;const qc=codeOf(q.Question_Code);if(matrixKind(q)){const mx=exportMatrixModel(q,state.answers);mx.body.forEach(r=>r.slice(1).forEach((v,i)=>{if(exportHasValue(v))matrices.push(["Principal",first(q,["Libelle","Libellé","Titre"],qc),r[0],mx.headers[i+1],v])}));}else if(exportHasValue(state.answers[qc]))main.push([first(page,["Titre","Libelle","Libellé","Nom"],""),first(sec,["Titre","Libelle","Libellé","Nom"],""),first(q,["Libelle","Libellé","Titre"],qc),exportAnswerLabel(q,state.answers[qc],state.answers)]);}
  const roots=m.vm.pages.flatMap(p=>p.repeatableTypes??[]);const walk=(type,parent="")=>{const list=(state.fiches[type.code]??[]).filter(f=>parent?String(f.parentElementId)===String(parent.elementId):!f.parentElementId);list.forEach((f,i)=>{const combined={...state.answers,...f.answers};for(const q of visibleFicheQuestions(type,state.definition,combined)){const qc=codeOf(q.Question_Code);if(matrixKind(q)){const mx=exportMatrixModel(q,f.answers);mx.body.forEach(r=>r.slice(1).forEach((v,j)=>{if(exportHasValue(v))matrices.push([`${type.labelSingular} ${i+1}`,first(q,["Libelle","Libellé","Titre"],qc),r[0],mx.headers[j+1],v])}));}else if(exportHasValue(f.answers?.[qc]))fiches.push([type.labelSingular,i+1,parent?codeOf(parent.elementId):"",first(q,["Libelle","Libellé","Titre"],qc),exportAnswerLabel(q,f.answers[qc],f.answers)]);}for(const child of type.children??[])walk(child,f);});};roots.forEach(t=>walk(t));return [{name:"REPONSE",rows:main},{name:"FICHES",rows:fiches},{name:"MATRICES",rows:matrices}];
}
function downloadExportBlob(blob,name){const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},1000);}
function exportMyExcel(){
  if(state.periodConfig?.enabled){
    const selected=String(state.selectedPeriod||"");
    if(!(state.periodConfig.selectable||[]).some(p=>String(p.Periode_Code)===selected)){
      alert("Sélectionnez une période ouverte pour télécharger ses réponses.");return;
    }
    exportPeriodExcel(selected);return;
  }
  try{const m=individualExportModel(),safe=String(m.responseCode||"reponse").replace(/[^a-z0-9_-]+/gi,"_");downloadExportBlob(writeWorkbook(individualWorkbook()),`Mes_reponses_${safe}.xlsx`);}catch(e){alert(`Export Excel impossible : ${e?.message||e}`)}}
// Exports du répondant, limités à ses propres éléments déjà chargés et regroupés par période.
// Aucun changement de la période affichée ni écriture dans Grist pendant un export.
function periodExportScopes(){
  const pc=state.periodConfig;
  const list=(pc?.periods||[]).map(p=>({code:String(p.Periode_Code),label:String(p.Libelle||p.Periode_Code)}));
  const hasHistorical=Object.values(state.fiches||{}).some(arr=>arr.some(f=>!f.periodeCode)) ||
    state.definition.responseElements.some(e=>String(e.Reponse_Code)===String(state.response?.id) && String(e.Type_element||"").toLowerCase()==="principal" && !String(e.Periode_Code||""));
  if(hasHistorical)list.push({code:"__historique__",label:"Sans période (historique)"});
  return list;
}
function withPeriodExportScope(code,build){
  const originalAnswers=state.answers, originalFiches=state.fiches;
  try{
    const rows={REPONSES:state.definition.responses,ELEMENTS_REPONSE:state.definition.responseElements,VALEURS_REPONSE:state.definition.responseValues,SELECTIONS_REPONSE:state.definition.responseSelections};
    const selected=code==="__historique__"?null:code;
    const h=hydrateResponse(rows,state.definition,state.response.Reponse_Code,selected);
    state.answers=h.principalAnswers||{};
    state.fiches=Object.fromEntries(Object.entries(h.fiches||{}).map(([type,list])=>[type,list.filter(f=>selected===null?!f.periodeCode:String(f.periodeCode||"")===String(selected))]));
    return build();
  }finally{state.answers=originalAnswers;state.fiches=originalFiches;}
}
function periodExportLabel(code){return periodExportScopes().find(p=>p.code===code)?.label||code;}
function safeExportPart(value){return String(value).normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^a-z0-9_-]+/gi,"_").slice(0,60);}
function buildPeriodExcel(scope){
  const grouped=scope.map(p=>({label:p.label,sheets:withPeriodExportScope(p.code,individualWorkbook)}));
  const output=[{name:"PERIODES",rows:[["Période","Code"],...scope.map(p=>[p.label,p.code])]}];
  for(let i=0;i<3;i++){
    const name=["REPONSES","FICHES","MATRICES"][i],rows=[["Période",...(i===0?["Page","Section","Question","Réponse"]:i===1?["Type","N°","Parent","Question","Réponse"]:["Contexte","Matrice","Ligne","Colonne","Valeur"])]];
    for(const p of grouped){const content=p.sheets[i]?.rows||[];
      // Le premier onglet comporte des métadonnées puis un tableau (Page, Section, Question, Réponse).
      const start=i===0?content.findIndex(r=>r[0]==="Page"&&r[1]==="Section")+1:1;
      for(const r of content.slice(start)){if(r.length && r.some(v=>v!==""&&v!=null))rows.push([p.label,...r]);}
    }
    output.push({name,rows});
  }
  return output;
}
function exportPeriodExcel(code=null){
  try{
    if(!state.response)throw new Error("Aucune réponse à exporter.");
    const scopes=code?periodExportScopes().filter(p=>p.code===code):periodExportScopes();
    if(!scopes.length)throw new Error("Aucune période à exporter.");
    if(code&&!scopes.length)throw new Error("Période introuvable.");
    downloadExportBlob(writeWorkbook(buildPeriodExcel(scopes)),`Mes_reponses_${safeExportPart(code?periodExportLabel(code):"toutes_periodes")}.xlsx`);
  }catch(e){alert(`Export Excel impossible : ${e?.message||e}`);}
}
function exportPeriodPdf(code=null){
  try{
    if(!state.response)throw new Error("Aucune réponse à exporter.");
    const scopes=code?periodExportScopes().filter(p=>p.code===code):periodExportScopes();
    if(!scopes.length)throw new Error("Aucune période à exporter.");
    const parts=scopes.map(p=>{
      const html=withPeriodExportScope(p.code,individualPrintHtml);
      const contents=html.match(/<body>([\s\S]*?)<script>/)?.[1];
      if(!contents)throw new Error("Impossible de générer la page PDF.");
      return `<section style="break-before:page;page-break-before:always"><h2>Période : ${escapeHtml(p.label)}</h2>${contents}</section>`;
    });
    const template=withPeriodExportScope(scopes[0].code,individualPrintHtml);
    const full=template.replace(/<body>[\s\S]*?<script>/,`<body>${parts.join("")}<script>`);
    const w=window.open("","_blank");if(!w)throw new Error("Le navigateur a bloqué l’ouverture de la vue PDF.");
    w.document.open();w.document.write(full);w.document.close();
  }catch(e){alert(`Export PDF impossible : ${e?.message||e}`);}
}
function respondentExportButtons(){
  if(state.previewMode||!state.response)return "";
  if(state.periodConfig?.enabled){
    // L'export général appartient aux questionnaires classiques. Pour un questionnaire
    // permanent, la barre supérieure concerne seulement la période ouverte choisie.
    const selected=String(state.selectedPeriod||"");
    const openPeriod=(state.periodConfig.selectable||[]).some(p=>String(p.Periode_Code)===selected);
    if(!openPeriod)return ""; // Archives et absence de période : exports dédiés uniquement.
    return `<button type="button" class="btn btn-small" data-export-my-pdf>Télécharger les réponses de la période en cours (PDF)</button><button type="button" class="btn btn-small" data-export-my-excel>Télécharger la période en cours (Excel)</button>`;
  }
  return `<button type="button" class="btn btn-small" data-export-my-pdf>Télécharger mes réponses en PDF</button><button type="button" class="btn btn-small" data-export-my-excel>Excel</button>`;
}

export function responseCompleteness(definition,viewModel,answers={},fiches={},response=null) {
  if (String(response?.Statut ?? "").toLowerCase() === "validé") return {state:"validated",label:"Validé",ready:true};
  const errors=validateWholeResponse(definition,viewModel,answers,fiches,validateQuestion,visibleFicheQuestions,ficheTypeVisible);
  const incomplete=Object.keys(errors.principal).length>0 || Object.keys(errors.fiches).length>0;
  return incomplete
    ? {state:"incomplete",label:"Brouillon · À compléter",ready:false}
    : {state:"ready",label:"Brouillon · Prêt à valider",ready:true};
}
function assertResponseEditable(){if(responseIsLocked())throw new Error("Cette réponse a été validée et n’est plus modifiable.");}

export function controlKind(question) {
  const t=String(question.Type_question ?? question.Type ?? "").trim().toLowerCase();
  if (t.includes("texte long")) return "textarea";
  if (t.includes("email")) return "email";
  if (t.includes("montant")) return "number";
  if (t.includes("nombre") || t.includes("numérique") || t.includes("numerique")) return "number";
  if (t.includes("date")) return "date";
  if (t.includes("radio")) return "radio";
  if (t.includes("case")) return "checkbox";
  if (t.includes("liste") || t.includes("déroul") || t.includes("deroul")) return "select";
  return "text";
}

function isMultiSelectList(q){const t=String(q?.Type_question??q?.Type??"").trim().toLowerCase();return (t.includes("liste")||t.includes("déroul")||t.includes("deroul"))&&isTrue(q?.Selection_multiple)}

function shouldAutoHideSingleChoice(q,def,answers={}) {
  if(!isTrue(q?.Masquer_si_choix_unique) || controlKind(q)!=="select" || !choiceFiltersForQuestion(q,def).length) return false;
  return optionsFor(q,def,answers).length===1;
}
function applySingleChoiceAutomation(def,answers={}) {
  let changed=true,passes=0;
  while(changed && passes++<10){
    changed=false;
    for(const q of def.questions??[]){
      if(!active(q)||isTrue(q.Est_ligne_matrice)||isDisplayBlock(q)||!isTrue(q.Masquer_si_choix_unique)||controlKind(q)!=="select"||!choiceFiltersForQuestion(q,def).length)continue;
      const opts=optionsFor(q,def,answers),qc=codeOf(q.Question_Code);
      if(opts.length===1 && String(answers[qc]??"")!==String(opts[0].value)){answers[qc]=opts[0].value;changed=true;}
      else if(opts.length!==1 && answers[qc]!=null && answers[qc]!==""){
        const allowed=new Set(opts.map(o=>String(o.value)));
        if(!allowed.has(String(answers[qc]))){answers[qc]="";changed=true;}
      }
    }
  }
  return answers;
}
function finalValidationLabel(version={}){return String(version.Libelle_bouton_validation||"").trim()||"Valider le questionnaire";}
function finalValidationMessage(version={}){return String(version.Message_validation||"").trim()||"Votre questionnaire a bien été validé.";}
function showValidationFeedback(){
  document.querySelector("[data-validation-toast]")?.remove();
  const el=document.createElement("div");el.dataset.validationToast="1";el.setAttribute("role","status");
  el.innerHTML=`✓ ${richTextHtml(finalValidationMessage(state.definition?.version))}`;
  Object.assign(el.style,{position:"fixed",left:"50%",bottom:"28px",transform:"translateX(-50%)",zIndex:"9999",maxWidth:"min(680px,calc(100vw - 32px))",padding:"14px 18px",borderRadius:"10px",background:"#fff",border:"1px solid #b8c5b8",boxShadow:"0 6px 24px rgba(0,0,0,.18)",fontWeight:"600",textAlign:"center"});
  document.body.appendChild(el);setTimeout(()=>el.remove(),5000);
}

function displayBlockKind(q){const t=String(q?.Type_question??q?.Type??"").trim().toLowerCase();return t==="description"?"description":t==="sommaire"?"toc":t==="indicateurs"?"indicators":"";}
function isDisplayBlock(q){return Boolean(displayBlockKind(q));}
function indicatorQuestionCodes(q){try{const x=JSON.parse(q?.Indicateurs_Questions||"[]");return Array.isArray(x)?x.map(String):[]}catch{return []}}
function indicatorConfig(q){try{const x=JSON.parse(q?.Indicateurs_Config||"{}");return x&&typeof x==="object"&&!Array.isArray(x)?x:{}}catch{return {}}}
function indicatorLegacyStats(q){return String(q?.Indicateurs_Stats||"count,percent,sum,mean,min,max").split(",").map(x=>x.trim()).filter(Boolean)}
function indicatorSourceConfig(q,token,kind){const c=indicatorConfig(q)[token];if(c&&Array.isArray(c.stats))return {stats:new Set(c.stats.map(String)),chart:String(c.chart||"none").toLowerCase(),display:String(c.display||"both").toLowerCase(),groupBy:String(c.groupBy||""),label:String(c.label||"").trim()};const legacy=new Set(indicatorLegacyStats(q));return {stats:kind==="f"?new Set(["total"]):legacy,chart:String(q?.Indicateurs_Graphique||"none").toLowerCase(),display:"both",groupBy:"",label:""}}
function indicatorResponses(){const all=(state.definition?.responses||[]).filter(r=>!isTrue(r.Supprime_logiquement));let campaign=null;try{campaign=selectedCampaign()}catch{}if(!campaign)return [];return all.filter(r=>{const raw=codeOf(r.Campagne_Code);return String(raw)===String(campaign.id)||String(raw)===String(codeOf(campaign.Campagne_Code))})}
function indicatorHasCampaign(){try{return !!selectedCampaign()}catch{return false}}
function indicatorHydratedResponses(periodOverride=null,respondentOnly=false){
  const tables={REPONSES:state.definition?.responses||[],ELEMENTS_REPONSE:state.definition?.responseElements||[],VALEURS_REPONSE:state.definition?.responseValues||[],SELECTIONS_REPONSE:state.definition?.responseSelections||[]};
  const selected=periodOverride===null?state.selectedPeriod:periodOverride;
  const scope=periodOverride===null?principalPeriodScope():selected;
  const out=[];
  const responses=respondentOnly?indicatorResponses().filter(r=>String(codeOf(r.Reponse_Code))===String(codeOf(state.response?.Reponse_Code))):indicatorResponses();
  for(const r of responses){
    try{
      const h=hydrateResponse(tables,state.definition,codeOf(r.Reponse_Code)||String(r.id),scope);
      if(state.periodConfig?.enabled){
        h.fiches=Object.fromEntries(Object.entries(h.fiches||{}).map(([key,list])=>[key,list.filter(f=>periodMatches(state.periodConfig,selected,f))]));
      }
      out.push(h);
    }catch(e){console.warn("Indicateurs : réponse ignorée",e);}
  }
  return out;
}
function questionChoiceLabels(q){
  const out=new Map(),def=state.definition||{},qc=String(codeOf(q?.Question_Code)||"");
  for(const c of def.choices||[]){
    if(String(resolveRefCode(c.Question_Code,def.questions||[],"Question_Code"))!==qc)continue;
    const k=String(codeOf(c.Choix_Code)||"");
    if(k)out.set(k,String(first(c,["Libelle","Libellé","Valeur","Choix_Code"],k)));
  }
  const rc=resolveRefCode(q?.Referentiel_Code,def.referentials||[],"Referentiel_Code");
  if(rc){
    const ref=(def.referentials||[]).find(r=>String(codeOf(r.Referentiel_Code))===String(rc));
    const source=String(ref?.Type_source||"VALEURS_REFERENTIELS").trim().toUpperCase();
    if(source==="STRUCTURES"){
      for(const r of def.structures||[]){const k=String(codeOf(r.Structure_Code)||"");if(k)out.set(k,String(first(r,["Nom","Libelle","Libellé","Structure_Code"],k)));}
    }else{
      for(const r of def.referentialValues||[]){
        if(String(resolveRefCode(r.Referentiel_Code,def.referentials||[],"Referentiel_Code"))!==String(rc))continue;
        const k=String(codeOf(r.ValeurRef_Code)||"");
        if(k)out.set(k,String(first(r,["Libelle","Libellé","Valeur","ValeurRef_Code"],k)));
      }
    }
  }
  return out;
}
function indicatorQuestionUsesStructures(q){const def=state.definition||{},rc=resolveRefCode(q?.Referentiel_Code,def.referentials||[],"Referentiel_Code");if(!rc)return false;const ref=(def.referentials||[]).find(r=>String(codeOf(r.Referentiel_Code))===String(rc));return String(ref?.Type_source||"VALEURS_REFERENTIELS").trim().toUpperCase()==="STRUCTURES"}
function indicatorParticipantStructure(h){const campaigns=state.definition?.campaigns||[],rawCamp=codeOf(h?.response?.Campagne_Code),c=campaigns.find(x=>String(x.id)===String(rawCamp)||String(codeOf(x.Campagne_Code))===String(rawCamp));const raw=String(c?.Valeur_personnalisation??"").trim();if(!raw)return"";return (state.definition?.structures||[]).some(x=>String(codeOf(x.Structure_Code))===raw)?raw:""}
function indicatorEffectiveFicheAnswer(h,f,q,qc){const raw=f?.answers?.[qc];if(raw!==undefined&&raw!==null&&raw!==""&&!(Array.isArray(raw)&&!raw.length))return raw;return indicatorQuestionUsesStructures(q)?indicatorParticipantStructure(h):raw}
function indicatorQuestionType(q){return String(first(q,["Type_question","Type_reponse","Type","Format"],"")).toLowerCase()}
function indicatorNumeric(q){return /nombre|montant|num|decimal|décimal|entier|float|currency/.test(indicatorQuestionType(q))}
function indicatorBar(items,total,showPercent){const max=Math.max(1,...items.map(x=>x.n));return `<div class="indicator-chart indicator-bars">${items.map(x=>`<div style="display:grid;grid-template-columns:minmax(100px,1fr) 3fr auto;gap:8px;align-items:center;margin:7px 0"><span>${escapeHtml(x.label)}</span><span style="height:12px;background:#eef1f4;border-radius:999px;overflow:hidden"><span style="display:block;height:100%;width:${Math.max(2,100*x.n/max)}%;background:currentColor;opacity:.55"></span></span><strong>${x.n}${showPercent&&total?` (${(100*x.n/total).toFixed(1)} %)` : ""}</strong></div>`).join("")}</div>`}
function indicatorPie(items,total){if(!total)return "";let acc=0;const stops=items.map((x,i)=>{const a=acc,b=acc+100*x.n/total;acc=b;return `hsl(${(i*67)%360} 55% 62%) ${a}% ${b}%`}).join(",");return `<div style="display:flex;gap:18px;align-items:center;flex-wrap:wrap"><div style="width:130px;height:130px;border-radius:50%;background:conic-gradient(${stops})"></div><div>${items.map(x=>`<div>${escapeHtml(x.label)} — <strong>${x.n}</strong> (${(100*x.n/total).toFixed(1)} %)</div>`).join("")}</div></div>`}
function indicatorKpis(parts){return `<div style="display:flex;gap:10px;flex-wrap:wrap">${parts.map(([l,v])=>`<div style="padding:10px 14px;border:1px solid #d9dee5;border-radius:8px"><small>${escapeHtml(l)}</small><div style="font-size:1.25rem;font-weight:700">${typeof v==="number"&&!Number.isInteger(v)?v.toLocaleString(undefined,{maximumFractionDigits:2}):escapeHtml(String(v))}</div></div>`).join("")}</div>`}
function indicatorNumericBlock(vals,stats,title,chart="none",display="both"){const nums=vals.map(Number).filter(Number.isFinite).sort((a,b)=>a-b),parts=[];if(stats.has("count"))parts.push(["Valeurs renseignées",nums.length]);if(nums.length){if(stats.has("sum"))parts.push(["Somme",sumNumbers(nums)]);if(stats.has("mean"))parts.push(["Moyenne",sumNumbers(nums)/nums.length]);if(stats.has("median")){const m=Math.floor(nums.length/2);parts.push(["Médiane",nums.length%2?nums[m]:(nums[m-1]+nums[m])/2])}if(stats.has("min"))parts.push(["Minimum",nums[0]]);if(stats.has("max"))parts.push(["Maximum",nums[nums.length-1]])}const graph=display!=="table"&&chart==="bar"?indicatorBar(parts.map(([label,value])=>({label,n:Number(value)||0})),1,false):"",table=display!=="chart"?indicatorKpis(parts):"";return `<div class="indicator-card"><h4>${escapeHtml(title)}</h4>${graph}${table}</div>`}
function indicatorCategoricalBlock(src,vals,stats,chart,title,display="both"){const labels=questionChoiceLabels(src),counts=new Map();for(const v of vals){const arr=Array.isArray(v)?v:[v];for(const z of arr){const k=String(codeOf(z)||z);counts.set(k,(counts.get(k)||0)+1)}}const items=[...counts].map(([k,n])=>({label:labels.get(k)||k,n})).sort((a,b)=>b.n-a.n),total=vals.length,showPercent=stats.has("percent"),showChart=display!=="table",showTable=display!=="chart";let graph="";if(showChart&&chart==="pie")graph=indicatorPie(items,total);else if(showChart&&chart==="bar")graph=indicatorBar(items,total,showPercent);const table=showTable&&(stats.has("count")||showPercent)?`<div>${items.map(x=>`<div class="comparison-modality-row" data-comparison-modality="${escapeHtml(x.label)}">${escapeHtml(x.label)}${stats.has("count")?` : <strong>${x.n}</strong>`:""}${showPercent&&total?` (${(100*x.n/total).toFixed(1)} %)` : ""}</div>`).join("")}</div>`:"";return `<div class="indicator-card"><h4>${escapeHtml(title)}</h4>${graph}${table}</div>`}
function indicatorFicheType(code){return (state.definition?.ficheTypes||[]).find(ft=>String(codeOf(ft.TypeFiche_Code))===String(code))}
function indicatorFicheQuestion(code,typeCode){return (state.definition?.questions||[]).find(x=>String(codeOf(x.Question_Code))===String(code)&&String(resolveRefCode(x.TypeFiche_Code,state.definition?.ficheTypes||[],"TypeFiche_Code"))===String(typeCode))}
function indicatorFicheParentTypeCode(typeCode){const ft=indicatorFicheType(typeCode);return ft?String(resolveRefCode(ft.Parent_Code,state.definition?.ficheTypes||[],"TypeFiche_Code")||""):""}
function indicatorIsDescendantFicheType(childCode,parentCode){let cur=String(childCode||"");const target=String(parentCode||"");const seen=new Set;while(cur&&!seen.has(cur)){if(cur===target)return true;seen.add(cur);cur=indicatorFicheParentTypeCode(cur)}return false}
function indicatorFicheGroupSpec(raw,targetTypeCode){const v=String(raw||"");if(!v)return null;if(v.startsWith("q:"))return{kind:"main",questionCode:v.slice(2)};if(v.startsWith("fq:")){const rest=v.slice(3),i=rest.indexOf(":");if(i<0)return null;const typeCode=rest.slice(0,i),questionCode=rest.slice(i+1);if(typeCode!==String(targetTypeCode)&&!indicatorIsDescendantFicheType(typeCode,targetTypeCode))return null;return{kind:typeCode===String(targetTypeCode)?"same":"desc",typeCode,questionCode}}return{kind:"main",questionCode:v}}
function indicatorFicheCountGroupData(h,targetTypeCode,spec){const targetRows=h.fiches?.[targetTypeCode]||[];if(!spec)return[];if(spec.kind==="main")return [[h.principalAnswers?.[spec.questionCode],targetRows.length]];if(spec.kind==="same"){const counts=new Map,groupQ=indicatorFicheQuestion(spec.questionCode,targetTypeCode);for(const f of targetRows){const raw=groupQ?indicatorEffectiveFicheAnswer(h,f,groupQ,spec.questionCode):f.answers?.[spec.questionCode];for(const g of (Array.isArray(raw)?raw:[raw]))if(g!==undefined&&g!==null&&g!=="")counts.set(String(g),(counts.get(String(g))||0)+1)}return [...counts].map(([g,n])=>[g,n])}const counts=new Map;for(const parent of targetRows){const values=new Set;for(const child of (h.fiches?.[spec.typeCode]||[])){let pid=String(child.parentElementId??""),belongs=false;while(pid){if(pid===String(parent.elementId??"")){belongs=true;break}let owner=null;for(const rows of Object.values(h.fiches||{})){owner=(rows||[]).find(x=>String(x.elementId??"")===pid);if(owner)break}pid=String(owner?.parentElementId??"")}if(!belongs)continue;const groupQ=indicatorFicheQuestion(spec.questionCode,spec.typeCode),raw=groupQ?indicatorEffectiveFicheAnswer(h,child,groupQ,spec.questionCode):child.answers?.[spec.questionCode];for(const g of (Array.isArray(raw)?raw:[raw]))if(g!==undefined&&g!==null&&g!=="")values.add(String(g))}if(!values.size){const groupQ=indicatorFicheQuestion(spec.questionCode,spec.typeCode),fallback=groupQ&&indicatorQuestionUsesStructures(groupQ)?indicatorParticipantStructure(h):"";if(fallback)values.add(String(fallback))}for(const g of values)counts.set(g,(counts.get(g)||0)+1)}return [...counts].map(([g,n])=>[g,n])}
function indicatorGroupLabel(q,value){const labels=questionChoiceLabels(q);const k=String(codeOf(value)||value||"");return labels.get(k)||k||"(Non renseigné)"}
function indicatorCrossRows(src,groupSrc,pairs,stats){const groups=new Map();for(const [g,v] of pairs){if(g===undefined||g===null||g===""||v===undefined||v===null||v==="")continue;const values=Array.isArray(g)?g:[g];for(const gv of values){const key=indicatorGroupLabel(groupSrc,gv);if(!groups.has(key))groups.set(key,[]);groups.get(key).push(v)}}const rows=[];for(const [label,vals] of groups){if(indicatorNumeric(src)){const nums=vals.map(Number).filter(Number.isFinite).sort((a,b)=>a-b),r={label};if(stats.has("count"))r.count=nums.length;if(nums.length){if(stats.has("sum"))r.sum=sumNumbers(nums);if(stats.has("mean"))r.mean=sumNumbers(nums)/nums.length;if(stats.has("median")){const m=Math.floor(nums.length/2);r.median=nums.length%2?nums[m]:(nums[m-1]+nums[m])/2}if(stats.has("min"))r.min=nums[0];if(stats.has("max"))r.max=nums[nums.length-1]}rows.push(r)}else{const flat=vals.flatMap(v=>Array.isArray(v)?v:[v]);rows.push({label,count:flat.length})}}return rows.sort((a,b)=>String(a.label).localeCompare(String(b.label),"fr"))}
function indicatorFicheCountCrossBlock(ft,groupSrc,pairs,stats,title,columnLabel=""){const groups=new Map();for(const [g,n] of pairs){if(g===undefined||g===null||g==="")continue;for(const gv of (Array.isArray(g)?g:[g])){const label=indicatorGroupLabel(groupSrc,gv);if(!groups.has(label))groups.set(label,[]);groups.get(label).push(Number(n)||0)}}const rows=[...groups].map(([label,counts])=>{const total=sumNumbers(counts),r={label,total};if(stats.has("withAny"))r.withAny=counts.filter(n=>n>0).length;if(stats.has("mean"))r.mean=counts.length?total/counts.length:0;if(stats.has("min"))r.min=counts.length?Math.min(...counts):0;if(stats.has("max"))r.max=counts.length?Math.max(...counts):0;return r}).sort((a,b)=>String(a.label).localeCompare(String(b.label),"fr"));if(!rows.length)return `<div class="indicator-card"><h4>${escapeHtml(title)}</h4><div class="help">Aucune donnée ventilée disponible.</div></div>`;const cols=[["total",columnLabel||(resolveRefCode(ft.Parent_Code,state.definition?.ficheTypes||[],"TypeFiche_Code")?"Nombre de sous-fiches":"Nombre de fiches")],["withAny","Répondants avec au moins une fiche"],["mean","Moyenne par répondant"],["min","Minimum par répondant"],["max","Maximum par répondant"]].filter(([k])=>k==="total"?stats.has("total"):stats.has(k));const totals={total:sumNumbers(rows.map(r=>r.total||0)),withAny:sumNumbers(rows.map(r=>r.withAny||0))};const allCounts=pairs.map(([,n])=>Number(n)||0);totals.mean=allCounts.length?sumNumbers(allCounts)/allCounts.length:0;totals.min=allCounts.length?Math.min(...allCounts):0;totals.max=allCounts.length?Math.max(...allCounts):0;const fmt=v=>typeof v==="number"&&!Number.isInteger(v)?v.toLocaleString(undefined,{maximumFractionDigits:2}):escapeHtml(String(v??""));return `<div class="indicator-card"><h4>${escapeHtml(title)} — par ${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],codeOf(groupSrc.Question_Code)))}</h4><div style="overflow:auto"><table style="width:100%;border-collapse:collapse"><thead><tr><th style="text-align:left;padding:6px">${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],"Groupe"))}</th>${cols.map(([,l])=>`<th style="text-align:right;padding:6px">${escapeHtml(l)}</th>`).join("")}</tr></thead><tbody>${rows.map(r=>`<tr><td style="padding:6px;border-top:1px solid #e5e7eb">${escapeHtml(r.label)}</td>${cols.map(([k])=>`<td style="text-align:right;padding:6px;border-top:1px solid #e5e7eb">${fmt(r[k])}</td>`).join("")}</tr>`).join("")}<tr style="font-weight:700"><td style="padding:6px;border-top:2px solid #cbd5e1">Total</td>${cols.map(([k])=>`<td style="text-align:right;padding:6px;border-top:2px solid #cbd5e1">${fmt(totals[k])}</td>`).join("")}</tr></tbody></table></div></div>`}
function indicatorCrossBlock(src,groupSrc,pairs,stats,chart,title,display="both"){const rows=indicatorCrossRows(src,groupSrc,pairs,stats);if(!rows.length)return `<div class="indicator-card"><h4>${escapeHtml(title)}</h4><div class="help">Aucune donnée croisée disponible.</div></div>`;if(!indicatorNumeric(src)){const total=rows.reduce((a,r)=>a+(r.count||0),0),items=rows.map(r=>({label:r.label,n:r.count||0}));const graph=display!=="table"?(chart==="pie"?indicatorPie(items,total):chart==="bar"?indicatorBar(items,total,stats.has("percent")):""):"",table=display!=="chart"?`<div>${items.map(x=>`<div class="comparison-modality-row" data-comparison-modality="${escapeHtml(x.label)}">${escapeHtml(x.label)}${stats.has("count")?` : <strong>${x.n}</strong>`:""}${stats.has("percent")&&total?` (${(100*x.n/total).toFixed(1)} %)` : ""}</div>`).join("")}<div class="comparison-total-row" data-comparison-total="Effectif" style="font-weight:700;border-top:2px solid #cbd5e1;margin-top:6px;padding-top:6px">Total${stats.has("count")?` : <strong>${total}</strong>`:""}${stats.has("percent")&&total?` (100.0 %)` : ""}</div></div>`:"";return `<div class="indicator-card"><h4>${escapeHtml(title)} — par ${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],codeOf(groupSrc.Question_Code)))}</h4>${graph}${table}</div>`}const cols=[["count","Valeurs renseignées"],["sum","Somme"],["mean","Moyenne"],["median","Médiane"],["min","Minimum"],["max","Maximum"]].filter(([k])=>stats.has(k));const metric=cols.find(([k])=>k!=="count")?.[0]||cols[0]?.[0];const graph=display!=="table"&&chart==="bar"&&metric?indicatorBar(rows.filter(r=>Number.isFinite(r[metric])).map(r=>({label:r.label,n:r[metric]})),1,false):"";if(display==="chart")return `<div class="indicator-card"><h4>${escapeHtml(title)} — par ${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],codeOf(groupSrc.Question_Code)))}</h4>${graph}</div>`;return `<div class="indicator-card"><h4>${escapeHtml(title)} — par ${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],codeOf(groupSrc.Question_Code)))}</h4>${graph}<div style="overflow:auto"><table style="width:100%;border-collapse:collapse"><thead><tr><th style="text-align:left;padding:6px">${escapeHtml(first(groupSrc,["Libelle","Libellé","Titre"],"Groupe"))}</th>${cols.map(([,l])=>`<th style="text-align:right;padding:6px">${escapeHtml(l)}</th>`).join("")}</tr></thead><tbody>${rows.map(r=>`<tr><td style="padding:6px;border-top:1px solid #e5e7eb">${escapeHtml(r.label)}</td>${cols.map(([k])=>`<td style="text-align:right;padding:6px;border-top:1px solid #e5e7eb">${r[k]===undefined?"":(typeof r[k]==="number"&&!Number.isInteger(r[k])?r[k].toLocaleString(undefined,{maximumFractionDigits:2}):escapeHtml(String(r[k])))}</td>`).join("")}</tr>`).join("")}<tr style="font-weight:700"><td style="padding:6px;border-top:2px solid #cbd5e1">Total</td>${cols.map(([k])=>{const all=pairs.map(([,v])=>v),nums=all.map(Number).filter(Number.isFinite).sort((a,b)=>a-b);let v="";if(k==="count")v=nums.length;else if(k==="sum")v=sumNumbers(nums);else if(k==="mean")v=nums.length?sumNumbers(nums)/nums.length:"";else if(k==="median"&&nums.length){const m=Math.floor(nums.length/2);v=nums.length%2?nums[m]:(nums[m-1]+nums[m])/2}else if(k==="min"&&nums.length)v=nums[0];else if(k==="max"&&nums.length)v=nums[nums.length-1];return `<td style="text-align:right;padding:6px;border-top:2px solid #cbd5e1">${typeof v==="number"&&!Number.isInteger(v)?v.toLocaleString(undefined,{maximumFractionDigits:2}):escapeHtml(String(v))}</td>`}).join("")}</tr></tbody></table></div></div>`}

function indicatorCompositeBlock(q,id,hydrated){const group=indicatorConfig(q).__composites?.[id];if(!group||!Array.isArray(group.members))return "";const rows=[];let grand=0,any=false;for(const token of group.members){const isFiche=token.startsWith("fq:"),parts=token.split(":"),fc=isFiche?parts[1]:"",qc=isFiche?parts[2]:parts[1],questions=state.definition?.questions||[],src=questions.find(x=>String(codeOf(x.Question_Code))===String(qc));if(!src)continue;const ft=isFiche?indicatorFicheType(fc):null;let total=0,count=0;for(const h of hydrated){const values=isFiche?(h.fiches?.[fc]||[]).map(f=>indicatorEffectiveFicheAnswer(h,f,src,qc)):[h.principalAnswers?.[qc]];for(const value of values){if(value===null||value===undefined||String(value).trim()==="")continue;const n=Number(String(value).replace(/\s/g,"").replace(",","."));if(Number.isFinite(n)){total+=n;count++}}}if(count){grand+=total;any=true}const labelText=String(group.labels?.[token]||"").trim()||(ft?`${first(ft,["Libelle_singulier","Libellé_singulier","Libelle","Nom"],fc)} — `:"")+first(src,["Libelle","Libellé","Titre"],qc);rows.push(`<tr><td style="padding:7px;border-bottom:1px solid #e5e7eb">${escapeHtml(labelText)}</td><td style="padding:7px;text-align:right;border-bottom:1px solid #e5e7eb">${count?escapeHtml(total.toLocaleString("fr-FR",{maximumFractionDigits:2})):"—"}</td></tr>`)}const sum=group.sum?`<tr><th style="padding:9px;text-align:left">Total</th><th style="padding:9px;text-align:right">${any?escapeHtml(grand.toLocaleString("fr-FR",{maximumFractionDigits:2})):"—"}</th></tr>`:"";return `<div class="indicator-card"><h4>${escapeHtml(group.title||"Indicateur regroupé")}</h4><table style="width:100%;border-collapse:collapse"><thead><tr><th style="text-align:left">Montant / variable</th><th style="text-align:right">Somme</th></tr></thead><tbody>${rows.join("")}${sum}</tbody></table></div>`}
function renderIndicators(q,periodOverride=null,respondentOnly=false){const tokens=indicatorQuestionCodes(q),hydrated=indicatorHydratedResponses(periodOverride,respondentOnly),title=first(q,["Libelle","Libellé","Titre"],"Indicateurs"),blocks=[];if(!indicatorHasCampaign())return `<section class="content-indicators" id="indicator-${escapeHtml(codeOf(q.Question_Code))}" data-display-block="${escapeHtml(codeOf(q.Question_Code))}"><h3 style="${escapeHtml(labelStyle(q))}">📊 ${escapeHtml(title)}</h3><div class="help">Aucune campagne n’est identifiable dans cet aperçu. Les indicateurs ne mélangent pas automatiquement les données de plusieurs campagnes. Ouvrez un lien de campagne pour afficher ses résultats.</div></section>`;for(const raw of tokens){if(raw.startsWith("g:")){const html=indicatorCompositeBlock(q,raw.slice(2),hydrated);if(html)blocks.push(html);continue}let kind="q",typeCode="",qc=raw;if(raw.startsWith("f:")){kind="f";typeCode=raw.slice(2)}else if(raw.startsWith("fq:")){kind="fq";const rest=raw.slice(3),i=rest.indexOf(":");if(i<0)continue;typeCode=rest.slice(0,i);qc=rest.slice(i+1)}else if(raw.startsWith("q:"))qc=raw.slice(2);const cfg=indicatorSourceConfig(q,raw,kind);if(kind==="f"){const ft=indicatorFicheType(typeCode);if(!ft)continue;const counts=hydrated.map(h=>(h.fiches?.[typeCode]||[]).length),total=sumNumbers(counts),withAny=counts.filter(n=>n>0).length,parts=[];if(cfg.stats.has("total"))parts.push([cfg.label||(resolveRefCode(ft.Parent_Code,state.definition?.ficheTypes||[],"TypeFiche_Code")?"Nombre total de sous-fiches":"Nombre total de fiches"),total]);if(cfg.stats.has("withAny"))parts.push(["Répondants avec au moins une fiche",withAny]);if(counts.length&&cfg.stats.has("mean"))parts.push(["Nombre moyen de fiches par répondant",total/counts.length]);if(counts.length&&cfg.stats.has("min"))parts.push(["Nombre minimum de fiches par répondant",Math.min(...counts)]);if(counts.length&&cfg.stats.has("max"))parts.push(["Nombre maximum de fiches par répondant",Math.max(...counts)]);const ficheTitle=cfg.label||first(ft,["Libelle_pluriel","Libellé_pluriel","Libelle_singulier","Libellé_singulier","Libelle","Nom"],typeCode);if(cfg.groupBy){const spec=indicatorFicheGroupSpec(cfg.groupBy,typeCode),groupSrc=spec?.kind==="main"?(state.definition?.questions||[]).find(x=>String(codeOf(x.Question_Code))===String(spec.questionCode)&&!resolveRefCode(x.TypeFiche_Code,state.definition?.ficheTypes||[],"TypeFiche_Code")):spec?indicatorFicheQuestion(spec.questionCode,spec.typeCode):null;if(groupSrc){const pairs=hydrated.flatMap(h=>indicatorFicheCountGroupData(h,typeCode,spec));blocks.push(indicatorFicheCountCrossBlock(ft,groupSrc,pairs,cfg.stats,ficheTitle,cfg.label));continue}}blocks.push(`<div class="indicator-card"><h4>${escapeHtml(ficheTitle)}</h4>${indicatorKpis(parts)}</div>`);continue}let src,vals,pairs=[];if(kind==="fq"){src=indicatorFicheQuestion(qc,typeCode);if(!src)continue;const rows=hydrated.flatMap(h=>(h.fiches?.[typeCode]||[]).map(f=>({h,f})));vals=rows.map(({h,f})=>indicatorEffectiveFicheAnswer(h,f,src,qc)).filter(v=>v!==undefined&&v!==null&&v!==""&&!(Array.isArray(v)&&!v.length));if(cfg.groupBy){const groupSrc=indicatorFicheQuestion(cfg.groupBy,typeCode);pairs=rows.map(({h,f})=>[groupSrc?indicatorEffectiveFicheAnswer(h,f,groupSrc,cfg.groupBy):f.answers?.[cfg.groupBy],indicatorEffectiveFicheAnswer(h,f,src,qc)])}}else{src=(state.definition?.questions||[]).find(x=>String(codeOf(x.Question_Code))===String(qc)&&!resolveRefCode(x.TypeFiche_Code,state.definition?.ficheTypes||[],"TypeFiche_Code"));if(!src)continue;vals=hydrated.map(h=>h.principalAnswers?.[qc]).filter(v=>v!==undefined&&v!==null&&v!==""&&!(Array.isArray(v)&&!v.length));if(cfg.groupBy)pairs=hydrated.map(h=>[h.principalAnswers?.[cfg.groupBy],h.principalAnswers?.[qc]])}const ft=kind==="fq"?indicatorFicheType(typeCode):null,labelText=cfg.label||`${kind==="fq"&&ft?`${first(ft,["Libelle_singulier","Libellé_singulier","Libelle","Nom"],typeCode)} — `:""}${first(src,["Libelle","Libellé","Titre"],qc)}`;if(cfg.groupBy){const groupSrc=kind==="fq"?indicatorFicheQuestion(cfg.groupBy,typeCode):(state.definition?.questions||[]).find(x=>String(codeOf(x.Question_Code))===String(cfg.groupBy)&&!resolveRefCode(x.TypeFiche_Code,state.definition?.ficheTypes||[],"TypeFiche_Code"));if(groupSrc){blocks.push(indicatorCrossBlock(src,groupSrc,pairs,cfg.stats,cfg.chart,labelText,cfg.display));continue}}blocks.push(indicatorNumeric(src)?indicatorNumericBlock(vals,cfg.stats,labelText,cfg.chart,cfg.display):indicatorCategoricalBlock(src,vals,cfg.stats,cfg.chart,labelText,cfg.display))}return `<section class="content-indicators" id="indicator-${escapeHtml(codeOf(q.Question_Code))}" data-display-block="${escapeHtml(codeOf(q.Question_Code))}"><h3 style="${escapeHtml(labelStyle(q))}">📊 ${escapeHtml(title)}</h3><div style="display:grid;gap:14px">${blocks.join("")||'<div class="help">Aucune donnée disponible pour les indicateurs sélectionnés dans cette campagne.</div>'}</div></section>`}
function renderIndicatorsSafe(q){try{return renderIndicators(q)}catch(e){console.error("[Gristionnaire] Erreur bloc Indicateurs",codeOf(q?.Question_Code),e);const qc=escapeHtml(codeOf(q?.Question_Code));const title=escapeHtml(first(q,["Libelle","Libellé","Titre"],"Indicateurs"));return `<section class="content-indicators" id="indicator-${qc}" data-display-block="${qc}"><h3 style="${escapeHtml(labelStyle(q))}">📊 ${title}</h3><div class="help"><strong>Impossible de calculer ce bloc Indicateurs.</strong><br><small>Les autres éléments de la section restent accessibles.</small></div></section>`}}
// V3.8 TEST : les comparaisons sont strictement limitées à la réponse courante.
function comparisonPeriods(){return state.periodConfig?.enabled?(state.periodConfig.periods||[]).filter(p=>["ouverte","cloturee","clôturée"].includes(String(p.Statut||"").trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,""))):[];}
// Les calculs complémentaires sont facultatifs : seuls les KPI numériques ayant
// le même intitulé et la même unité dans les deux périodes sont comparés.
function comparisonParseNumber(text){
  const value=String(text||"").trim().replace(/[\u00a0\u202f\s]/g,"");
  // Pas de conversion silencieuse d'une chaîne qualitative en nombre.
  if(!/^[+\-]?(?:\d[\d.,]*|[.,]\d+)(?:%|€)?$/.test(value))return null;
  const unit=value.endsWith("%")?"%":value.endsWith("€")?"€":"";
  const raw=unit?value.slice(0,-1):value;
  const comma=raw.lastIndexOf(","),dot=raw.lastIndexOf(".");
  const decimal=comma>dot?",":dot>comma?".":"";
  let normal=raw;
  if(comma>=0&&dot>=0)normal=raw.replace(decimal===","?/\./g:/,/g,"").replace(decimal, ".");
  else if(decimal===",")normal=raw.replace(",",".");
  else if(decimal==="."&&/\.\d{3}$/.test(raw)&&!raw.includes(","))normal=raw.replace(".","");
  const number=Number(normal);
  return Number.isFinite(number)?{number,unit}:null;
}
function comparisonKpis(html){
  const tmp=document.createElement("div");tmp.innerHTML=html;
  const found=new Map();
  const add=(title,name,text,isTotal=false)=>{
    const metric=comparisonParseNumber(text);
    if(!title||!name||!metric)return;
    found.set(`${title} ${name}`,{title,name,isTotal,...metric});
  };
  tmp.querySelectorAll(".indicator-card").forEach(card=>{
    const title=card.querySelector("h4")?.textContent?.trim()||"";
    // Les KPI simples conservent leur fonctionnement historique.
    card.querySelectorAll("small").forEach(label=>{
      const valueEl=label.nextElementSibling;
      if(valueEl?.tagName==="DIV")add(title,label.textContent.trim(),valueEl.textContent);
    });
    // Un regroupement produit un tableau : les colonnes peuvent être des
    // effectifs, sommes, moyennes... Les clés incluent la modalité ET la mesure.
    // Une catégorie absente n'est pas convertie artificiellement en zéro.
    card.querySelectorAll("table").forEach(table=>{
      const heads=[...table.querySelectorAll("thead tr:last-child th,thead tr:last-child td")]
        .map(cell=>cell.textContent.trim());
      if(heads.length<2)return;
      table.querySelectorAll("tbody tr").forEach(tr=>{
        const cells=[...tr.children].filter(el=>/^(TH|TD)$/.test(el.tagName));
        if(cells.length!==heads.length)return;
        const group=cells[0].textContent.trim();
        if(!group)return;
        const isTotal=group.toLocaleLowerCase("fr-FR")==="total"||Boolean(tr.closest("tfoot"));
        for(let i=1;i<cells.length;i++){
          const measure=heads[i]||`Mesure ${i}`;
          add(title,`${group} — ${measure}`,cells[i].textContent,isTotal);
        }
      });
    });
    // Ne lire que les lignes de données marquées par les rendus catégoriels.
    // Les graphiques (dont les secteurs) peuvent afficher les mêmes valeurs :
    // les parcourir produirait des doublons et des libellés incorrects.
    card.querySelectorAll('.comparison-modality-row[data-comparison-modality]').forEach(row=>{
      const modality=String(row.getAttribute('data-comparison-modality')||'').trim();
      const count=row.querySelector(':scope > strong');
      if(modality&&modality.toLowerCase()!=="total"&&count){
        add(title,`${modality} — Effectif`,count.textContent);
      }
    });
    card.querySelectorAll('.comparison-total-row[data-comparison-total]').forEach(row=>{
      const measure=row.getAttribute('data-comparison-total')||'Effectif';
      const count=row.querySelector(':scope > strong');
      if(count)add(title,`Total — ${measure}`,count.textContent,true);
    });
  });
  return found;
}
function comparisonFormatNumber(value,unit=""){
  const n=new Intl.NumberFormat("fr-FR",{maximumFractionDigits:2}).format(value);
  return `${value>0?"+":""}${n}${unit==="%"?" points":unit?` ${unit}`:""}`;
}
// V3.9 — Une seule extraction par période, sans lecture de réponses d'autres participants.
function comparisonSeries(q,periods){
  return periods.map(p=>{
    const html=renderIndicators(q,String(p.Periode_Code),true);
    return {code:String(p.Periode_Code),label:String(p.Libelle||p.Periode_Code),html,kpis:comparisonKpis(html)};
  });
}
function comparisonFormatValue(metric){
  if(!metric)return '—';
  const formatted=new Intl.NumberFormat('fr-FR',{maximumFractionDigits:2}).format(metric.number);
  return `${formatted}${metric.unit==='%'?' %':metric.unit?` ${metric.unit}`:''}`;
}
function comparisonNumericRows(series){
  if(series.length<2)return [];
  // L'union des indicateurs préserve les cas où une période n'a pas de valeur.
  const keys=[...new Set(series.flatMap(p=>[...p.kpis.keys()]))];
  return keys.map(key=>{
    const values=series.map(p=>p.kpis.get(key)||null);
    const metrics=values.filter(Boolean);
    if(!metrics.length||new Set(metrics.map(x=>x.unit)).size!==1)return null;
    return {key,unit:metrics[0].unit,title:metrics[0].title,name:metrics[0].name,isTotal:metrics[0].isTotal===true,values};
  }).filter(Boolean);
}
function comparisonVisibleRows(series,mode='auto'){
  const rows=comparisonNumericRows(series);
  if(mode==='always')return rows;
  if(mode==='never')return rows.filter(r=>!r.isTotal);
  const groups=new Map();
  for(const row of rows){
    if(row.isTotal)continue;
    const base=String(row.name||'').split(' — ').slice(0,-1).join(' — ')||String(row.name||'');
    const set=groups.get(row.title)||new Set();set.add(base);groups.set(row.title,set);
  }
  return rows.filter(r=>!r.isTotal||(groups.get(r.title)?.size||0)>1);
}
function renderComparisonTable(series,options,reference){
  const rows=comparisonVisibleRows(series,options.tableTotals||"auto");
  if(!rows.length)return '<div class="help" role="status">Aucun indicateur numérique comparable. Consultez les détails des périodes ci-dessous.</div>';
  const referenceIndex=Math.max(0,series.findIndex(p=>p.code===reference));
  const others=series.map((p,index)=>({p,index})).filter(x=>x.index!==referenceIndex);
  const extraHead=others.map(({p})=>`${options.showDiff?`<th scope="col">Écart vs ${escapeHtml(series[referenceIndex].label)}<br><small>${escapeHtml(p.label)}</small></th>`:''}${options.showPercent?`<th scope="col">Évolution vs ${escapeHtml(series[referenceIndex].label)}<br><small>${escapeHtml(p.label)}</small></th>`:''}`).join('');
  const header=`<thead><tr><th scope="col">Indicateur</th>${series.map(p=>`<th scope="col">${escapeHtml(p.label)}</th>`).join('')}${extraHead}</tr></thead>`;
  // La clé métier complète reste inchangée, mais l'affichage ne répète pas
  // « Événements — par Structure détaillée » sur chaque modalité.
  const displayInfo=row=>{
    const title=String(row.title||'');
    const name=String(row.name||'');
    const cut=name.lastIndexOf(' — ');
    if(cut>=0&&title.includes(' — par '))return {
      group:name.slice(cut+3).trim(),
      modality:name.slice(0,cut).trim(),
      ventilated:true
    };
    return {group:title,modality:name,ventilated:false};
  };
  const groupLabels=new Map();
  for(const row of rows){
    const d=displayInfo(row);
    if(!groupLabels.has(d.group))groupLabels.set(d.group,new Set());
    groupLabels.get(d.group).add(row.title);
  }
  const body=rows.map((row,rowIndex)=>{
    const d=displayInfo(row);
    const previous=rowIndex?displayInfo(rows[rowIndex-1]):null;
    // Si deux indicateurs distincts portent le même nom de mesure,
    // on précise leur origine pour éviter toute ambiguïté.
    const sectionLabel=groupLabels.get(d.group).size>1
      ?`${d.group} (${row.title})`:d.group;
    const previousLabel=previous&&(groupLabels.get(previous.group).size>1
      ?`${previous.group} (${rows[rowIndex-1].title})`:previous.group);
    const section=sectionLabel!==previousLabel
      ?`<tr class="comparison-measure-heading"><th colspan="${1+series.length+others.length*(Number(Boolean(options.showDiff))+Number(Boolean(options.showPercent)))}" scope="colgroup" style="text-align:left;background:#eef3fa;padding:9px 12px;font-weight:700">${escapeHtml(sectionLabel)}</th></tr>`:'';
    const base=row.values[referenceIndex];
    const cell=row.values.map(v=>`<td>${escapeHtml(comparisonFormatValue(v))}</td>`).join('');
    const extras=others.map(({index})=>{
      const current=row.values[index];
      if(!base||!current)return `${options.showDiff?'<td>—</td>':''}${options.showPercent?'<td>—</td>':''}`;
      const delta=current.number-base.number,ratio=base.number===0?null:100*delta/Math.abs(base.number);
      const trend=delta>0?'↗':delta<0?'↘':'→';
      const trendClass=delta>0?'comparison-up':delta<0?'comparison-down':'comparison-flat';
      const icon=options.showTrend?`<span class="comparison-trend ${trendClass}" aria-label="${delta>0?'Hausse':delta<0?'Baisse':'Stable'}">${trend}</span> `:'';
      const diff=options.showDiff?`<td>${icon}${escapeHtml(comparisonFormatNumber(delta,row.unit))}</td>`:'';
      const percent=options.showPercent?`<td>${ratio===null?'Non calculable':`${!options.showDiff?icon:''}${escapeHtml(comparisonFormatNumber(ratio,''))} %`}</td>`:'';
      return diff+percent;
    }).join('');
    return `${section}<tr${row.isTotal?' class="comparison-total-highlight"':''}><th scope="row">${escapeHtml(d.modality)}</th>${cell}${extras}</tr>`;
  }).join('');
  const note=options.showDiff||options.showPercent?'<p class="help">Chaque écart compare la période indiquée à la référence choisie. Pour les indicateurs en %, les écarts sont en points ; une valeur de référence nulle rend l’évolution relative non calculable.</p>':'';
  return `<section class="comparison-changes"><div class="comparison-table-scroll"><table>${header}<tbody>${body}</tbody></table></div>${note}</section>`;
}
function comparisonChartData(series){
  const rows=comparisonNumericRows(series).filter(r=>!r.isTotal||state.comparison.chartTotals);
  const metrics=rows.filter(row=>row.values.every(Boolean)).map(row=>({...row,numbers:row.values.map(v=>v.number)}));
  const groups=new Map();
  for(const m of metrics.filter(x=>!x.isTotal)){const key=`${m.title}\u0000${m.unit}`;if(!groups.has(key))groups.set(key,[]);groups.get(key).push(m);}
  return {metrics,groups:[...groups.entries()].filter(([,items])=>items.length>=2&&items.every(x=>x.numbers.every(v=>v>=0)))};
}
function comparisonSvgChart(items,labels,type){
  if(!items.length||!labels.length)return '';
  const n=labels.length,width=Math.max(760,n*105+150),height=310,left=75,right=35,top=25,bottom=96;
  const plotW=width-left-right,plotH=height-top-bottom;
  const fmt=x=>new Intl.NumberFormat('fr-FR',{maximumFractionDigits:2}).format(x);
  const svgText=(x,y,value,attrs='')=>`<text x="${x}" y="${y}" ${attrs}>${escapeHtml(String(value))}</text>`;
  const values=labels.map((_,i)=>type==='stacked'?items.reduce((sum,row)=>sum+row.numbers[i],0):items[0].numbers[i]);
  const scaleValues=type==='stacked'?values:items.flatMap(item=>item.numbers);
  // Graduations lisibles : pas arrondis (1, 2, 2,5, 5 × 10^n),
  // et pas entier dès que toutes les données sont des comptages entiers.
  const allInteger=items.every(row=>row.numbers.every(Number.isInteger));
  const lo=Math.min(0,...scaleValues),hi=Math.max(0,...scaleValues);
  const span=Math.max(hi-lo,allInteger?1:Math.abs(hi)*0.1,0.001);
  const rough=span/4;
  const magnitude=10**Math.floor(Math.log10(rough));
  const niceStep=[1,2,2.5,5,10].map(x=>x*magnitude).find(x=>x>=rough)||10*magnitude;
  const step=allInteger?Math.max(1,Math.ceil(niceStep)):niceStep;
  let min=Math.floor(lo/step)*step,max=Math.ceil(hi/step)*step;
  if(min===max)max=min+step;
  const y=v=>top+(max-v)/(max-min)*plotH,base=y(0);
  const tickValues=Array.from({length:Math.min(12,Math.round((max-min)/step)+1)},(_,i)=>min+i*step);
  const ticks=tickValues.map(value=>{const yy=y(value);return `<line x1="${left}" y1="${yy}" x2="${width-right}" y2="${yy}" stroke="#e0e8f1"/>${svgText(left-9,yy+5,fmt(allInteger?Math.round(value):Number(value.toPrecision(10))),'text-anchor="end" font-size="12" fill="#50647b"')}`;}).join('');
  const xs=labels.map((_,i)=>left+plotW*(i+.5)/n);
  const barWidth=Math.min(95,plotW/n*.65);
  let content='';
  if(type==='line'){
    const colors=['#2763a0','#c16e31'];
    content=items.map((item,j)=>{
      const color=colors[j%colors.length];
      return `<polyline points="${xs.map((x,i)=>`${x},${y(item.numbers[i])}`).join(' ')}" fill="none" stroke="${color}" stroke-width="3"/>`+
        xs.map((x,i)=>`<circle cx="${x}" cy="${y(item.numbers[i])}" r="5" fill="${color}"/>${svgText(x,y(item.numbers[i])-11-16*j,fmt(item.numbers[i]),'text-anchor="middle" font-size="12" font-weight="600" fill="'+color+'"')}`).join('');
    }).join('');
  }else if(type==='stacked'){
    const colors=['#346fba','#e29a45','#45a48d','#9b80cf','#d16d77','#7d95ae'];
    content=xs.map((x,i)=>{let accumulated=0;const segments=items.map((row,j)=>{const v=row.numbers[i],topY=y(accumulated+v),bottomY=y(accumulated);accumulated+=v;return `<rect x="${x-barWidth/2}" y="${topY}" width="${barWidth}" height="${Math.max(0,bottomY-topY)}" fill="${colors[j%colors.length]}"><title>${escapeHtml(row.name)} : ${escapeHtml(fmt(v))}</title></rect>`;}).join('');return segments+svgText(x,y(accumulated)-9,fmt(accumulated),'text-anchor="middle" font-size="12" font-weight="600" fill="#1d3552"');}).join('');
    content+=`<g transform="translate(${left},${height-25})">${items.map((m,i)=>`<rect x="${(i%3)*200}" y="${Math.floor(i/3)*18}" width="9" height="9" fill="${colors[i%colors.length]}"/>${svgText((i%3)*200+15,9+Math.floor(i/3)*18,m.name.slice(0,22),'font-size="11" fill="#394b61"')}`).join('')}</g>`;
  }else{
    const colors=['#346fba','#c16e31'];
    content=xs.map((x,i)=>items.map((item,j)=>{
      const v=item.numbers[i],yy=y(v),bar=barWidth/items.length;
      const offset=x-barWidth/2+j*bar;
      const rectY=Math.min(yy,base),h=Math.max(1,Math.abs(base-yy));
      return `<rect x="${offset}" y="${rectY}" width="${Math.max(1,bar-3)}" height="${h}" rx="3" fill="${colors[j%colors.length]}"><title>${escapeHtml(item.name)} : ${escapeHtml(fmt(v))}</title></rect>`;
    }).join('')).join('');
  }
  if(type!=='stacked'&&items.length>1){
    const colors=['#346fba','#c16e31'];
    content+=items.map((item,j)=>`${svgText(left+j*225,height-30,`● ${item.name}`,'font-size="11" fill="'+colors[j%colors.length]+'"')}`).join('');
  }
  return `<div class="comparison-chart-scroll"><svg class="comparison-chart-svg" viewBox="0 0 ${width} ${height}" role="img" aria-label="Graphique comparatif des périodes">${ticks}<line x1="${left}" y1="${base}" x2="${width-right}" y2="${base}" stroke="#71839b"/>${content}${xs.map((x,i)=>svgText(x,height-69,labels[i],'text-anchor="middle" font-size="12" fill="#263e59"')).join('')}</svg></div>`;
}
function renderComparisonChart(series){
  if(!state.comparison.showChart)return '';
  const {metrics,groups}=comparisonChartData(series);
  if(!metrics.length)return '<div class="help">Aucun indicateur numérique commun à toutes les périodes sélectionnées pour construire un graphique.</div>';
  const type=state.comparison.chartType||'bar';
  const opts=type==='stacked'?groups.map(([key,items])=>({key,label:`${items[0].title} (${items.length} composantes)`})):metrics.map(m=>({key:m.key,label:`${m.title} — ${m.name}`}));
  // Toujours afficher le sélecteur de type : une ventilation empilée impossible
  // ne doit jamais enfermer le répondant dans un écran sans moyen de revenir.
  if(!opts.length)return `<section class="comparison-chart-box"><div class="comparison-chart-fields"><label>Type de graphique<select data-comparison-chart-type><option value="bar">Barres</option><option value="line">Courbe</option><option value="stacked" selected>Barres empilées</option></select></label></div><p class="help" role="status">Aucune ventilation compatible avec un graphique empilé pour ces indicateurs. Sélectionnez « Barres » ou « Courbe » pour afficher un autre graphique.</p></section>`;
  if(!opts.some(x=>x.key===state.comparison.chartMetric))state.comparison.chartMetric=opts[0].key;
  const selected=state.comparison.chartMetric;
  let items=type==='stacked'?(groups.find(([k])=>k===selected)?.[1]||[]):metrics.filter(x=>x.key===selected);
  // Afficher le total comme deuxième série, uniquement lorsqu'il est de même
  // titre, de même mesure et de même unité. Jamais dans un empilement.
  if(type!=='stacked'&&state.comparison.chartTotals&&items.length===1&&!items[0].isTotal){
    const metric=items[0];
    const measure=String(metric.name).split(' — ').slice(-1)[0];
    const total=metrics.find(m=>m.isTotal&&m.title===metric.title&&m.unit===metric.unit&&m.name===`Total — ${measure}`);
    if(total)items=[metric,total];
  }
  const title=type==='stacked'?items[0]?.title:`${items[0]?.title} — ${items[0]?.name}`;
  const select=opts.map(o=>`<option value="${escapeHtml(o.key)}" ${o.key===selected?'selected':''}>${escapeHtml(o.label)}</option>`).join('');
  const note=type==='stacked'?'Vérifiez que les composantes positives et de même unité peuvent être additionnées.':'';
  return `<section class="comparison-chart-box"><div class="comparison-chart-fields"><label>Type de graphique<select data-comparison-chart-type><option value="bar" ${type==='bar'?'selected':''}>Barres</option><option value="line" ${type==='line'?'selected':''}>Courbe</option><option value="stacked" ${type==='stacked'?'selected':''}>Barres empilées</option></select></label><label>Indicateur<select data-comparison-chart-metric>${select}</select></label></div><h4>${escapeHtml(title)}</h4>${comparisonSvgChart(items,series.map(p=>p.label),type)}<p class="help">${escapeHtml(note)}</p></section>`;
}
function renderIndicatorComparison(q){
  const periods=comparisonPeriods();
  if(periods.length<2||!state.response)return renderIndicatorsSafe(q);
  const valid=new Set(periods.map(p=>String(p.Periode_Code)));
  if(!Array.isArray(state.comparison.selected))state.comparison.selected=[];
  state.comparison.selected=state.comparison.selected.filter(c=>valid.has(c));
  if(!state.comparison.selected.length)state.comparison.selected=periods.slice(0,2).map(p=>String(p.Periode_Code));
  if(!state.comparison.selected.includes(state.comparison.reference))state.comparison.reference=state.comparison.selected[0];
  const header=`<div class="period-comparison-header"><button type="button" class="btn btn-small" data-comparison-toggle aria-expanded="${state.comparison.active}">${state.comparison.active?'Fermer la comparaison':'Comparer les périodes'}</button></div>`;
  if(!state.comparison.active)return header+renderIndicatorsSafe(q);
  const selectedPeriods=periods.filter(p=>state.comparison.selected.includes(String(p.Periode_Code)));
  const selectors=periods.map(p=>`<label class="comparison-period-choice"><input type="checkbox" data-comparison-select="${escapeHtml(p.Periode_Code)}" ${state.comparison.selected.includes(String(p.Periode_Code))?'checked':''}><span>${escapeHtml(p.Libelle||p.Periode_Code)}</span></label>`).join('');
  const referenceSelect=selectedPeriods.map(p=>`<option value="${escapeHtml(p.Periode_Code)}" ${String(p.Periode_Code)===state.comparison.reference?'selected':''}>${escapeHtml(p.Libelle||p.Periode_Code)}</option>`).join('');
  const referenceControl=state.comparison.showDiff||state.comparison.showPercent?`<label class="comparison-reference-field">Période de référence<select data-comparison-reference>${referenceSelect}</select></label>`:'';
  const toggle=(name,label,checked)=>`<label class="comparison-option"><input type="checkbox" data-comparison-option="${name}" ${checked?'checked':''}><span>${label}</span></label>`;
  // Les trois panneaux conservent les attributs data-comparison-* utilisés par les événements existants.
  const options=`<details class="comparison-options" ${state.comparison.optionsOpen?'open':''}><summary>Options d’affichage</summary><div class="comparison-settings-grid">
    <section class="comparison-settings-group" aria-label="Comparaison"><h4>Comparaison</h4><p class="comparison-settings-hint">Colonnes facultatives du tableau</p>
      ${toggle('showDiff','Écarts absolus',state.comparison.showDiff)}
      ${toggle('showPercent','Évolutions en %',state.comparison.showPercent)}
      ${toggle('showTrend','Flèches de variation',state.comparison.showTrend)}
      ${referenceControl}
    </section>
    <section class="comparison-settings-group" aria-label="Totaux"><h4>Totaux</h4><p class="comparison-settings-hint">Présentation des lignes de total</p>
      <label class="comparison-reference-field">Dans le tableau<select data-comparison-table-totals><option value="auto" ${state.comparison.tableTotals==='auto'?'selected':''}>Automatique (plusieurs modalités)</option><option value="always" ${state.comparison.tableTotals==='always'?'selected':''}>Toujours afficher</option><option value="never" ${state.comparison.tableTotals==='never'?'selected':''}>Ne pas afficher</option></select></label>
      ${toggle('chartTotals','Dans le graphique (hors empilé)',state.comparison.chartTotals)}
    </section>
    <section class="comparison-settings-group" aria-label="Graphique"><h4>Graphique</h4><p class="comparison-settings-hint">Visualisation complémentaire</p>
      ${toggle('showChart','Afficher un graphique',state.comparison.showChart)}
      <p class="comparison-settings-hint">Le type de graphique et l’indicateur se choisissent sous le tableau.</p>
    </section>
  </div></details>`;
  let table='',chart='',details='';
  if(selectedPeriods.length>=2){
    const series=comparisonSeries(q,selectedPeriods);
    table=renderComparisonTable(series,state.comparison,state.comparison.reference);
    chart=renderComparisonChart(series);
    details=`<details class="comparison-details"><summary>Voir les graphiques et indicateurs détaillés</summary><div class="period-comparison-columns">${series.map(p=>`<div class="period-comparison-column"><h4>${escapeHtml(p.label)}</h4>${p.html}</div>`).join('')}</div></details>`;
  }
  const warn=selectedPeriods.length<2?'<p class="help" role="alert">Sélectionnez au moins deux périodes pour afficher la comparaison.</p>':'';
  return `<section class="period-comparison-panel"><div class="period-comparison-header"><h3>Comparaison de mes indicateurs</h3>${header}</div><p class="help">Choisissez au moins deux périodes. Les calculs concernent uniquement votre propre réponse.</p><div class="comparison-period-choices">${selectors}</div>${options}${warn}${table}${chart}${selectedPeriods.length>=2?`<div class="comparison-export-actions"><span class="comparison-export-label">Télécharger la comparaison</span><button type="button" class="btn btn-small" data-comparison-export="excel">Tableau Excel</button><button type="button" class="btn btn-small" data-comparison-export="pdf">Tableau et graphique (PDF)</button>${state.comparison.showChart?'<button type="button" class="btn btn-small" data-comparison-export="png">Graphique PNG</button>':''}</div>`:''}${details}</section>`;
}
// V3.9.1 — Les exports portent uniquement sur le tableau déjà affiché pour la
// réponse courante. Ils n'interrogent ni les autres répondants ni les tables Grist.
function comparisonExportContext(){
  const panel=document.querySelector('.period-comparison-panel');
  const table=panel?.querySelector('.comparison-changes table');
  if(!state.comparison.active||!table)throw new Error('Sélectionnez au moins deux périodes avec des indicateurs numériques.');
  const periods=comparisonPeriods().filter(p=>(state.comparison.selected||[]).includes(String(p.Periode_Code)));
  if(periods.length<2)throw new Error('Sélectionnez au moins deux périodes.');
  const rows=[...table.querySelectorAll('tr')].map(tr=>[...tr.querySelectorAll('th,td')].map(td=>td.innerText?.trim()||td.textContent?.trim()||''));
  const chart=state.comparison.showChart?panel.querySelector('.comparison-chart-svg'):null;
  return {panel,table,rows,chart,periods,reference:periods.find(p=>String(p.Periode_Code)===state.comparison.reference)};
}
function comparisonExportFilename(suffix,extension){
  const name=String(state.definition?.version?.Titre||state.definition?.version?.Libelle||'indicateurs');
  const slug=safeExportPart(name)||'indicateurs';
  return `Comparaison_${slug}_${suffix}.${extension}`;
}
function exportComparisonExcel(){
  try{
    const c=comparisonExportContext();
    const meta=[['Comparaison des indicateurs'],['Périodes sélectionnées',c.periods.map(p=>p.Libelle||p.Periode_Code).join(' ; ')],['Période de référence',c.reference?.Libelle||''],['Écarts',state.comparison.showDiff?'Oui':'Non'],['Évolutions en %',state.comparison.showPercent?'Oui':'Non'],['Flèches',state.comparison.showTrend?'Oui':'Non'],[],...c.rows];
    const sheets=[{name:'COMPARAISON',rows:meta}];
    if(c.chart){
      // L'export du graphique utilise les valeurs visibles et non des données d'autres participants.
      const chartTitle=c.panel.querySelector('.comparison-chart-box h4')?.textContent||'Graphique';
      sheets.push({name:'GRAPHIQUE',rows:[['Indicateur affiché',chartTitle],['Type de graphique',state.comparison.chartType],[],...c.rows]});
    }
    downloadExportBlob(writeWorkbook(sheets),comparisonExportFilename('tableau','xlsx'));
  }catch(error){alert(`Export Excel impossible : ${error.message||error}`);}
}
async function exportComparisonPng(){
  try{
    const c=comparisonExportContext();
    if(!c.chart)throw new Error('Activez « Afficher un graphique comparatif » pour télécharger une image.');
    const svg=c.chart.cloneNode(true);
    svg.setAttribute('xmlns','http://www.w3.org/2000/svg');
    const vb=c.chart.viewBox.baseVal;
    const w=vb?.width||800,h=vb?.height||350;
    svg.setAttribute('width',w);svg.setAttribute('height',h);
    const src=new Blob([new XMLSerializer().serializeToString(svg)],{type:'image/svg+xml;charset=utf-8'});
    const uri=URL.createObjectURL(src);
    try{
      const img=new Image();
      await new Promise((resolve,reject)=>{img.onload=resolve;img.onerror=()=>reject(new Error('Impossible de convertir le graphique en image.'));img.src=uri;});
      const canvas=document.createElement('canvas');canvas.width=Math.ceil(w*2);canvas.height=Math.ceil(h*2);
      const ctx=canvas.getContext('2d');if(!ctx)throw new Error('Canvas indisponible.');
      ctx.scale(2,2);ctx.fillStyle='#ffffff';ctx.fillRect(0,0,w,h);ctx.drawImage(img,0,0,w,h);
      const png=await new Promise((resolve,reject)=>canvas.toBlob(b=>b?resolve(b):reject(new Error('Conversion PNG impossible.')),'image/png'));
      downloadExportBlob(png,comparisonExportFilename('graphique','png'));
    }finally{URL.revokeObjectURL(uri);}
  }catch(error){alert(`Export PNG impossible : ${error.message||error}`);}
}
function exportComparisonPdf(){
  try{
    const c=comparisonExportContext();
    const title='Comparaison des indicateurs';
    const labels=c.periods.map(p=>p.Libelle||p.Periode_Code).join(' · ');
    const table=c.table.outerHTML;
    const chart=c.chart?`<h2>${escapeHtml(c.panel.querySelector('.comparison-chart-box h4')?.textContent||'Graphique')}</h2>${c.chart.outerHTML}`:'';
    const html=`<!doctype html><html lang="fr"><head><meta charset="utf-8"><title>${title}</title><style>@page{size:A4 landscape;margin:12mm}body{font-family:Arial,sans-serif;color:#24344a}h1{font-size:21px}h2{font-size:15px;margin-top:22px}.meta{color:#53657e;margin-bottom:15px}table{border-collapse:collapse;width:100%;font-size:10px}th,td{border:1px solid #cbd5e1;padding:7px;text-align:left}thead th{background:#e9eff8}tr{break-inside:avoid}svg{width:100%;height:auto;max-height:380px}small{font-size:9px}</style></head><body><h1>${title}</h1><p class="meta">Périodes : ${escapeHtml(labels)}${c.reference?`<br>Période de référence : ${escapeHtml(c.reference.Libelle||c.reference.Periode_Code)}`:''}</p>${table}${chart}<script>window.addEventListener('load',()=>setTimeout(()=>window.print(),250));<\/script></body></html>`;
    const w=window.open('','_blank');if(!w)throw new Error('Autorisez les fenêtres pop-up pour ouvrir le PDF.');
    w.document.open();w.document.write(html);w.document.close();
  }catch(error){alert(`Export PDF impossible : ${error.message||error}`);}
}
function personalizedDescriptionText(q,answers){const fallback=first(q,["Aide","Description","Texte_aide"],"");if(!isTrue(q.MP_Actif))return fallback;const rules=(()=>{try{const x=JSON.parse(q.MP_Regles||"[]");return Array.isArray(x)?x:[]}catch{return []}})(),source=String(q.MP_Question_Source||""),srcQ=(state.definition?.questions||[]).find(x=>codeOf(x.Question_Code)===source);let value=source?answers?.[source]:"";if((value===""||value==null)&&srcQ&&campaignLocksQuestion(srcQ)){const p=campaignPersonalization();if(p&&String(p.questionCode)===source)value=p.value}value=String(codeOf(value)||value||"");let hit=rules.find(r=>String(r.value)===value);if(!hit&&isTrue(q.MP_Heritage_Descendants)&&value&&srcQ){hit=rules.find(r=>hierarchyMatchSet(String(r.value),"value_descendants",srcQ).has(value))}return String(hit?.text??q.MP_Texte_Defaut??fallback??"")}


function campaignMode(c){return String(c?.Mode_diffusion||"PERSONNALISE").trim().toUpperCase()||"PERSONNALISE";}
function isUniqueLinkCampaign(c){return campaignMode(c)==="LIEN_UNIQUE";}
function campaignPersonalization(){
  if(!state.definition)return null;
  let campaign=null;
  try{campaign=selectedCampaign()}catch{return null}
  const questionCode=resolveRefCode(campaign?.Question_personnalisation_Code,state.definition.questions,"Question_Code");
  const raw=String(campaign?.Valeur_personnalisation??"").trim();
  if(!questionCode||raw==="")return null;
  const q=(state.definition.questions??[]).find(x=>String(codeOf(x.Question_Code))===String(questionCode));
  const storedLabel=String(campaign?.Valeur_personnalisation_Libelle??"").trim();
  let value=raw, label=storedLabel||raw;
  if(q){
    // A question backed by a referential must resolve campaign personalization
    // against the CURRENT referential first. Old CHOIX_QUESTIONS rows may still
    // exist after a question is migrated to a referential; letting those win
    // would inject a Choix_Code (e.g. an old A1 choice id) instead of the
    // Structure_Code/ValueRef_Code expected by hierarchical descendant filters.
    const rc=resolveRefCode(q.Referentiel_Code,state.definition.referentials,"Referentiel_Code");
    let resolved=false;
    if(rc){
      const ref=(state.definition.referentials??[]).find(r=>codeOf(r.Referentiel_Code)===rc);
      const source=String(ref?.Type_source??"VALEURS_REFERENTIELS").trim().toUpperCase();
      const rows=source==="STRUCTURES" ? (state.definition.structures??[]) : (state.definition.referentialValues??[]).filter(v=>resolveRefCode(v.Referentiel_Code,state.definition.referentials,"Referentiel_Code")===rc);
      const codeCol=source==="STRUCTURES"?"Structure_Code":"ValeurRef_Code";
      const row=rows.find(r=>[codeOf(r[codeCol]),String(r.Valeur??""),String(r.Nom??""),String(r.Libelle??r["Libellé"]??"")].some(v=>String(v)===raw || (storedLabel&&String(v)===storedLabel)));
      if(row){
        value=String(codeOf(row[codeCol]));
        label=String(first(row,["Nom","Libelle","Libellé","Valeur",codeCol],storedLabel||raw));
        resolved=true;
      }
    }
    if(!resolved){
      const choice=(state.definition.choices??[]).find(c=>
        resolveRefCode(c.Question_Code,state.definition.questions,"Question_Code")===questionCode &&
        [codeOf(c.Choix_Code),String(c.Valeur??""),String(c.Libelle??c["Libellé"]??"")].some(v=>String(v)===raw || (storedLabel&&String(v)===storedLabel))
      );
      if(choice){
        value=String(codeOf(choice.Choix_Code));
        label=String(choice.Libelle??choice["Libellé"]??choice.Valeur??storedLabel??raw);
      } else {
        const options=optionsFor(q,state.definition,state.answers);
        const match=options.find(o=>[raw,storedLabel].filter(Boolean).some(v=>String(o.value)===String(v)||String(o.label)===String(v)));
        if(match){value=String(match.value);label=String(match.label??storedLabel??raw);}
      }
    }
  }
  return {campaign,questionCode,value,label};
}
function applyCampaignPersonalization(){const p=campaignPersonalization();if(p)state.answers[p.questionCode]=p.value;return p}
function campaignLocksQuestion(q){const p=campaignPersonalization();return Boolean(p&&p.questionCode===codeOf(q.Question_Code))}

// Ajuster uniquement les champs réponse (hors matrices, recherche et diagnostic).
// Ce branchement s'applique aussi aux fiches et sous-fiches après chaque rendu.
function resizeAnswerTextarea(el){
  if(!el || el.tagName!=="TEXTAREA") return;
  const minHeight=el.dataset.answerAutogrow==="short"?42:110;
  el.style.height="auto";
  el.style.height=`${Math.max(minHeight,el.scrollHeight+(el.offsetHeight-el.clientHeight))}px`;
}
let answerTextareaResizeBound=false;
function bindAnswerTextareas(root){
  root.querySelectorAll('textarea[data-answer-autogrow]').forEach(el=>{
    resizeAnswerTextarea(el);
    if(el.dataset.answerAutogrow==="short"){
      el.addEventListener("keydown",event=>{
        if(event.key==="Enter" && !event.isComposing) event.preventDefault();
      });
    }
    el.addEventListener("input",()=>{
      if(el.dataset.answerAutogrow==="short" && /[\r\n]/.test(el.value)){
        const original=el.value,pos=el.selectionStart;
        el.value=original.replace(/[\r\n]+/g," ");
        if(typeof pos==="number"){
          const cursor=original.slice(0,pos).replace(/[\r\n]+/g," ").length;
          el.setSelectionRange(cursor,cursor);
        }
      }
      resizeAnswerTextarea(el);
    });
  });
  if(!answerTextareaResizeBound && typeof window!=="undefined"){
    window.addEventListener("resize",()=>{
      document.querySelectorAll('#form-root textarea[data-answer-autogrow]').forEach(resizeAnswerTextarea);
    });
    answerTextareaResizeBound=true;
  }
}

function renderControl(q, answers=state.answers, ficheMode=false, forcedReadOnly=false) {
  const code=codeOf(q.Question_Code), kind=controlKind(q), value=answers[code] ?? "", locked=!ficheMode&&campaignLocksQuestion(q), importedLocked=!ficheMode&&isTrue(state.principalReadOnlyQuestions?.[code]), readOnly=isTrue(q.Lecture_seule)||locked||importedLocked||forcedReadOnly;
  const attrs=[
    `data-${ficheMode?"fiche-":""}question="${escapeHtml(code)}"`,
    q.Valeur_min!==""&&q.Valeur_min!=null?`min="${escapeHtml(q.Valeur_min)}"`:"",
    q.Valeur_max!==""&&q.Valeur_max!=null?`max="${escapeHtml(q.Valeur_max)}"`:"",
    q.Longueur_min!==""&&q.Longueur_min!=null?`minlength="${escapeHtml(q.Longueur_min)}"`:"",
    q.Longueur_max!==""&&q.Longueur_max!=null&&Number(q.Longueur_max)>0?`maxlength="${escapeHtml(q.Longueur_max)}"`:"",
    readOnly?"disabled":""
  ].filter(Boolean).join(" ");
  // Texte court : conserver une saisie sur une ligne logique, mais laisser
  // le texte s'afficher sur plusieurs lignes visuelles quand il est long.
  const questionType=String(q.Type_question??q.Type??"").trim().toLowerCase();
  const shortText=kind==="text" && (questionType==="texte court" || questionType==="texte");
  if(kind==="textarea" || shortText){
    const size=shortText?"short":"long",minHeight=shortText?42:110;
    return `<textarea ${attrs} rows="${shortText?1:3}" data-answer-autogrow="${size}" style="min-height:${minHeight}px;box-sizing:border-box;overflow-y:hidden;resize:vertical">${escapeHtml(value)}</textarea>`;
  }
  if (kind==="select") {const forced=locked?campaignPersonalization():null;const opts=[...(q.options??[])];if(locked&&forced&&String(forced.value)!==""&&!opts.some(o=>String(o.value)===String(forced.value)))opts.unshift({value:forced.value,label:forced.label||forced.value});if(isMultiSelectList(q)){const selected=new Set(Array.isArray(value)?value.map(String):value?[String(value)]:[]),labels=opts.filter(o=>selected.has(String(o.value))).map(o=>o.label),open=state.openMultiSelect===`${ficheMode?"f":"p"}:${code}`,summary=open?"Sélectionner des modalités":(labels.length?labels.join(", "):"— Sélectionner —");return `<div class="select-group multi-select-group"><details class="multi-select-dropdown" data-multiselect-details="${escapeHtml(code)}" data-multiselect-scope="${ficheMode?"f":"p"}"${open?" open":""}><summary><span>${escapeHtml(summary)}</span><small>${selected.size?`${selected.size} sélection${selected.size>1?"s":""}`:""}</small></summary><div class="multi-select-panel">${opts.map(o=>`<label class="multi-select-option"><input type="checkbox" data-multiselect="1" data-${ficheMode?"fiche-":""}question="${escapeHtml(code)}" value="${escapeHtml(o.value)}" data-exclusive="${o.exclusive?"1":"0"}"${selected.has(String(o.value))?" checked":""}${readOnly?" disabled":""}><span>${escapeHtml(o.label)}</span></label>`).join("")}</div></details>${!readOnly?`<button type="button" class="clear-answer" data-${ficheMode?"clear-fiche-question":"clear-question"}="${escapeHtml(code)}">Effacer la réponse</button>`:""}</div>`;}return `<div class="select-group"><select ${attrs}><option value="">— Sélectionner —</option>${opts.map(o=>`<option value="${escapeHtml(o.value)}"${String(value)===String(o.value)?" selected":""}>${escapeHtml(o.label)}</option>`).join("")}</select>${!readOnly?`<button type="button" class="clear-answer" data-${ficheMode?"clear-fiche-question":"clear-question"}="${escapeHtml(code)}">Effacer la réponse</button>`:""}</div>`;}
  if (kind==="radio") return `<div class="radio-group">${q.options.map(o=>`<label class="radio-option"><input type="radio" name="${escapeHtml(code)}" data-${ficheMode?"fiche-":""}question="${escapeHtml(code)}" value="${escapeHtml(o.value)}"${String(value)===String(o.value)?" checked":""}${readOnly?" disabled":""}><span>${escapeHtml(o.label)}</span></label>`).join("")}${!readOnly?`<button type="button" class="clear-answer" data-${ficheMode?"clear-fiche-question":"clear-question"}="${escapeHtml(code)}">Effacer la réponse</button>`:""}</div>`;
  if (kind==="checkbox") {const selected=new Set(Array.isArray(value)?value.map(String):value?[String(value)]:[]);return `<div class="checkbox-group">${q.options.map(o=>`<label class="radio-option"><input type="checkbox" data-${ficheMode?"fiche-":""}question="${escapeHtml(code)}" value="${escapeHtml(o.value)}" data-exclusive="${o.exclusive?"1":"0"}"${selected.has(String(o.value))?" checked":""}${readOnly?" disabled":""}><span>${escapeHtml(o.label)}</span></label>`).join("")}${!readOnly?`<button type="button" class="clear-answer" data-${ficheMode?"clear-fiche-question":"clear-question"}="${escapeHtml(code)}">Effacer la réponse</button>`:""}</div>`;}
  return `<input type="${kind}" ${attrs} value="${escapeHtml(value)}"${kind==="number" && q.Nb_decimales!=null && q.Nb_decimales!=="" ? ` step="${1/(10**Number(q.Nb_decimales))}"` : ""}>`;
}


export function buildMatrixHeaderLevels(labels,separator="-"){
  const sep=String(separator??"");
  const source=(labels??[]).map(x=>String(x??"").trim());
  if(!sep||!source.length||!source.some(x=>x.includes(sep)))return null;
  const columns=source.map(label=>label.split(sep).map(part=>part.trim()));
  const levelCount=Math.max(1,...columns.map(parts=>parts.length));
  if(levelCount<2)return null;
  columns.forEach(parts=>{while(parts.length<levelCount)parts.push("")});
  const levels=[];
  for(let level=0;level<levelCount;level++){
    const cells=[];let index=0;
    while(index<columns.length){
      const value=columns[index][level];let span=1;
      while(index+span<columns.length){
        let same=true;
        for(let parent=0;parent<=level;parent++){if(columns[index+span][parent]!==columns[index][parent]){same=false;break}}
        if(!same)break;span++;
      }
      cells.push({label:value,colSpan:span});index+=span;
    }
    levels.push(cells);
  }
  return levels;
}
function matrixKind(q){
  const t=String(q?.Type_question ?? q?.Type ?? "").trim().toLowerCase();
  if(!t.includes("matrice")) return "";
  if(t.includes("checkbox")) return "checkbox";
  if(t.includes("radio")) return "radio";
  if(t.includes("nombre")||t.includes("numérique")||t.includes("numerique")) return "number";
  if(t.includes("texte")) return "text";
  return "";
}
function matrixRows(q,def){
  const qc=codeOf(q.Question_Code);
  return sortByOrder((def.questions??[]).filter(r=>active(r)&&isTrue(r.Est_ligne_matrice)&&resolveRefCode(r.Question_parente_Code,def.questions,"Question_Code")===qc));
}
// Configuration commune à la campagne ; l'absence de paramètres conserve le comportement historique.
function columnPolicy(c){
 const visibility=String(c.Visibilite_colonne||"Visible").trim().toLowerCase();
 const today=new Date(), day=Date.UTC(today.getFullYear(),today.getMonth(),today.getDate())/1000;
 const epoch=v=>{if(!v)return null;if(typeof v==="number")return v>1e12?v/1000:v;const ms=Date.parse(String(v));return Number.isFinite(ms)?ms/1000:null};
 const opening=epoch(c.Date_ouverture_colonne), locking=epoch(c.Date_verrouillage_colonne);
 const hidden=visibility.startsWith("masqu")||(opening!==null&&day<opening);
 return {hidden,readOnly:isTrue(c.Lecture_seule_colonne)||(locking!==null&&day>=locking)};
}
function matrixConfiguredColumns(q,def){const qc=codeOf(q.Question_Code);const src=["radio","checkbox"].includes(matrixKind(q))?def.choices:def.matrixColumns;return sortByOrder((src??[]).filter(c=>active(c)&&resolveRefCode(c.Question_Code,def.questions,"Question_Code")===qc));}
function columnCode(c,q){return ["radio","checkbox"].includes(matrixKind(q))?codeOf(c.Choix_Code):codeOf(c.ColonneMatrice_Code)}
function columnIsProtected(q,code,def=state.definition){const c=matrixConfiguredColumns(q,def).find(x=>String(columnCode(x,q))===String(code));if(!c)return false;const p=columnPolicy(c);return p.hidden||p.readOnly;}
function matrixCols(q,def){
  const qc=codeOf(q.Question_Code);
  if(["radio","checkbox"].includes(matrixKind(q))) return sortByOrder((def.choices??[]).filter(c=>active(c)&&resolveRefCode(c.Question_Code,def.questions,"Question_Code")===qc)).map(c=>({id:c.id,code:codeOf(c.Choix_Code),label:first(c,["Libelle","Libellé","Valeur","Choix_Code"],codeOf(c.Choix_Code)),exclusive:isTrue(c.Exclusif)}));
  return sortByOrder((def.matrixColumns??[]).filter(c=>active(c)&&resolveRefCode(c.Question_Code,def.questions,"Question_Code")===qc)).map(c=>({id:c.id,code:codeOf(c.ColonneMatrice_Code),label:first(c,["Libelle","Libellé","ColonneMatrice_Code"],codeOf(c.ColonneMatrice_Code)),required:isTrue(c.Obligatoire),min:c.Minimum,max:c.Maximum,decimals:c.Decimales,maxLength:c.Longueur_max,...columnPolicy(c)}));
}
function matrixValue(answers,qc,rc,cc){return answers?.[qc]?.[rc]?.[cc] ?? "";}
function renderMatrix(q,answers=state.answers,ficheMode=false,forcedReadOnly=false,conditionAnswers=answers){
  const kind=matrixKind(q), qc=codeOf(q.Question_Code), rows=matrixRows(q,state.definition).map(row=>effectiveQuestion(row,state.definition,conditionAnswers)), cols=matrixCols(q,state.definition).filter(c=>!c.hidden);
  const ro=isTrue(q.Lecture_seule)||responseIsLocked()||forcedReadOnly||(!ficheMode&&isTrue(state.principalReadOnlyQuestions?.[qc]));
  if(!rows.length||!cols.length) return `<div class="matrix-empty">${!rows.length?"Matrice à configurer : aucune ligne.":"Aucune colonne actuellement visible pour cette matrice."}</div>`;
  const multiHeader=["number","text"].includes(kind)&&isTrue(q.Matrice_entetes_multiniveaux);
  const separator=String(q.Matrice_separateur_niveaux||"-");
  const headerLevels=multiHeader?buildMatrixHeaderLevels(cols.map(c=>c.label),separator):null;
  const body=rows.map(r=>{const rc=codeOf(r.Question_Code); const cells=cols.map(c=>{const v=kind==="radio"?(answers?.[qc]?.[rc] ?? ""):matrixValue(answers,qc,rc,c.code); const base=`data-matrix-question="${escapeHtml(qc)}" data-matrix-row="${escapeHtml(rc)}" data-matrix-col="${escapeHtml(c.code)}"${ficheMode?' data-matrix-fiche="1"':''}`;
    if(kind==="radio") return `<td><input type="radio" name="mx_${escapeHtml(qc)}_${escapeHtml(rc)}" ${base} value="${escapeHtml(c.code)}"${String(v)===String(c.code)?" checked":""}${ro||c.readOnly?" disabled":""}><span class="matrix-mobile-label">${escapeHtml(c.label)}</span></td>`;
    if(kind==="checkbox"){const arr=Array.isArray(answers?.[qc]?.[rc])?answers[qc][rc]:[];return `<td><input type="checkbox" ${base} value="${escapeHtml(c.code)}" data-exclusive="${c.exclusive?"1":"0"}"${arr.map(String).includes(String(c.code))?" checked":""}${ro||c.readOnly?" disabled":""}><span class="matrix-mobile-label">${escapeHtml(c.label)}</span></td>`;}
    const attrs=[c.min!==""&&c.min!=null?`min="${escapeHtml(c.min)}"`:"",c.max!==""&&c.max!=null?`max="${escapeHtml(c.max)}"`:"",kind==="number"&&c.decimals!==""&&c.decimals!=null?`step="${1/(10**Number(c.decimals))}"`:"",kind==="text"&&Number(c.maxLength)>0?`maxlength="${escapeHtml(c.maxLength)}"`:"",ro||c.readOnly?"disabled":""].filter(Boolean).join(" ");
    return `<td><span class="matrix-mobile-label">${escapeHtml(c.label)}</span><input class="matrix-input" type="${kind}" ${base} ${attrs} value="${escapeHtml(v)}"></td>`;
  }).join("");
  const total=kind==="number"&&isTrue(q.Afficher_total_ligne)?`<td class="matrix-total" data-matrix-row-total="${escapeHtml(qc)}:${escapeHtml(rc)}">0</td>`:"";
  return `<tr><th scope="row">${escapeHtml(first(r,["Libelle","Libellé","Titre"],rc))}${isRequiredQuestion(r)?' <span class="required">*</span>':""}${kind==="radio"&&!ro?`<button type="button" class="matrix-clear-row" data-clear-matrix-question="${escapeHtml(qc)}" data-clear-matrix-row="${escapeHtml(rc)}"${ficheMode?' data-clear-matrix-fiche="1"':""} aria-label="Effacer la réponse de cette ligne" title="Effacer la réponse">×</button>`:""}</th>${cells}${total}</tr>`;}).join("");
  const hasRowTotal=kind==="number"&&isTrue(q.Afficher_total_ligne);
  const header=headerLevels?headerLevels.map((cells,level)=>`<tr class="matrix-header-level matrix-header-level-${Math.min(level+1,4)}">${level===0?`<th class="matrix-corner" rowspan="${headerLevels.length}"></th>`:""}${cells.map(c=>`<th scope="${c.colSpan>1?"colgroup":"col"}" colspan="${c.colSpan}">${escapeHtml(c.label)}</th>`).join("")}${level===0&&hasRowTotal?`<th scope="col" class="matrix-total-header" rowspan="${headerLevels.length}">Total</th>`:""}</tr>`).join(""):`<tr><th class="matrix-corner"></th>${cols.map(c=>`<th scope="col">${escapeHtml(c.label)}</th>`).join("")}${hasRowTotal?'<th scope="col">Total</th>':""}</tr>`;
  const foot=kind==="number"&&isTrue(q.Afficher_total_colonne)?`<tfoot><tr><th scope="row">Total</th>${cols.map(c=>`<td class="matrix-total" data-matrix-col-total="${escapeHtml(qc)}:${escapeHtml(c.code)}">0</td>`).join("")}${hasRowTotal?`<td class="matrix-total" data-matrix-grand-total="${escapeHtml(qc)}">0</td>`:""}</tr></tfoot>`:"";
  return `<div class="matrix-wrap" data-matrix="${escapeHtml(qc)}"><table class="matrix-table"><thead>${header}</thead><tbody>${body}</tbody>${foot}</table></div>`;
}

function isDataTableQuestion(q){return String(q?.Type_question??q?.Type??"").toLowerCase()==="tableau_donnees"}
function dataTableColumns(q){try{return JSON.parse(q?.TD_Columns_Config||"[]").filter(c=>c.show!==false).sort((a,b)=>(Number(a.order)||0)-(Number(b.order)||0))}catch{return []}}
function dataContextValue(q,answers){if(String(q.TD_Mode||"all")!=="personalized")return "";if(String(q.TD_Context_Source||"campaign")==="question"){const questionCode=String(q.TD_Context_Question||""),raw=answers?.[questionCode]??"";if(raw===""||raw==null)return "";const choice=(state.definition?.choices||[]).find(c=>resolveRefCode(c.Question_Code,state.definition?.questions||[],"Question_Code")===questionCode&&String(codeOf(c.Choix_Code))===String(codeOf(raw)));if(choice){const business=first(choice,["Valeur"],"");if(String(business??"").trim())return String(business).trim()}return codeOf(raw)||String(raw)}const rec=state.selectedRecord||{},campaign=(state.definition?.campaigns||[]).length===1?(state.definition.campaigns||[])[0]:null;return codeOf(rec.Valeur_personnalisation??campaign?.Valeur_personnalisation??rec.Structure_Code??rec.Structure??rec.Contexte_Code??rec.Unite_Code??campaign?.Structure_Code??"")}
function hierarchySourceForQuestion(q){
  const rc=resolveRefCode(q?.Referentiel_Code,state.definition?.referentials||[],"Referentiel_Code");
  if(!rc)return null;
  const rr=(state.definition?.referentials||[]).find(r=>codeOf(r.Referentiel_Code)===rc);
  const source=String(rr?.Type_source??"VALEURS_REFERENTIELS").trim().toUpperCase();
  if(source==="STRUCTURES")return{rows:state.definition?.structures||[],codeCol:"Structure_Code",parentCol:"Parent_Code",businessCol:"Structure_Code"};
  const rows=(state.definition?.referentialValues||[]).filter(v=>resolveRefCode(v.Referentiel_Code,state.definition?.referentials||[],"Referentiel_Code")===rc&&active(v));
  return{rows,codeCol:"ValeurRef_Code",parentCol:"Parent_Code",businessCol:"Code"};
}
function hierarchyMatchSet(value,mode,q){
  const start=String(codeOf(value)||"");if(!start)return new Set();if(mode==="exact")return new Set([start]);
  const src=hierarchySourceForQuestion(q);if(!src?.rows?.length)return new Set([start]);
  const {rows,codeCol,parentCol,businessCol}=src,byAny=new Map();
  for(const r of rows){const id=String(codeOf(r[codeCol])||"");if(!id)continue;byAny.set(id,id);const business=String(r[businessCol]??"").trim();if(business)byAny.set(business,id)}
  const startId=byAny.get(start)||start,children=new Map();
  for(const r of rows){const c=String(codeOf(r[codeCol])||"");const p=String(resolveRefCode(r[parentCol],rows,codeCol)||"");if(p&&c){const a=children.get(p)||[];a.push(c);children.set(p,a)}}
  const ids=new Set([startId]),direct=children.get(startId)||[];direct.forEach(x=>ids.add(x));
  if(mode==="value_descendants"){const stack=[...direct];while(stack.length){const x=stack.pop();for(const c of children.get(x)||[])if(!ids.has(c)){ids.add(c);stack.push(c)}}}
  const out=new Set();for(const r of rows){const id=String(codeOf(r[codeCol])||"");if(!ids.has(id))continue;out.add(id);const business=String(r[businessCol]??"").trim();if(business)out.add(business)}return out;
}
function dataTotalColumns(q){try{const v=JSON.parse(q?.TD_Total_Columns||"[]");return Array.isArray(v)?v:[]}catch{return []}}
function parseDataNumber(v){if(typeof v==="number")return Number.isFinite(v)?v:null;let x=String(v??"").trim().replace(/\s/g,"").replace(/€/g,"");if(!x)return null;if(x.includes(",")&&x.includes(".")){if(x.lastIndexOf(",")>x.lastIndexOf("."))x=x.replace(/\./g,"").replace(",",".");else x=x.replace(/,/g,"")}else x=x.replace(",",".");const n=Number(x);return Number.isFinite(n)?n:null}
function renderDataTable(q,answers){const src=String(q.TD_Table_Source||""),all=state.definition?.dataTables?.[src]||[],cols=dataTableColumns(q);if(!src||!cols.length)return `<div class="data-table-empty">Tableau de données non configuré.</div>`;let rows=all;if(String(q.TD_Mode||"all")==="personalized"){const value=dataContextValue(q,answers),sourceQuestion=String(q.TD_Context_Source||"campaign")==="question"?(state.definition?.questions||[]).find(x=>codeOf(x.Question_Code)===String(q.TD_Context_Question||"")):(()=>{const rec=state.selectedRecord||{},campaign=(state.definition?.campaigns||[]).length===1?(state.definition.campaigns||[])[0]:null,raw=rec.Question_personnalisation_Code??campaign?.Question_personnalisation_Code;return(state.definition?.questions||[]).find(x=>String(x.id)===String(codeOf(raw))||codeOf(x.Question_Code)===String(codeOf(raw)))})();const allowed=hierarchyMatchSet(value,String(q.TD_Hierarchy_Mode||"exact"),sourceQuestion),key=String(q.TD_Key_Column||"");rows=value&&key?all.filter(r=>allowed.has(String(codeOf(r[key])??r[key]??""))):[]}if(!rows.length)return `<div class="data-table-empty">${escapeHtml(q.TD_NoData_Message||"Aucune donnée à afficher.")}</div>`;const totalCols=dataTotalColumns(q),showTotal=Boolean(q.TD_Show_Total);const totalRow=showTotal?`<tr class="data-total-row">${cols.map((c,i)=>{if(totalCols.includes(c.id)){const nums=rows.map(r=>parseDataNumber(r[c.id])).filter(n=>n!==null);return `<td><strong>${escapeHtml(sumNumbers(nums))}</strong></td>`}return `<td>${i===0?`<strong>${escapeHtml(q.TD_Total_Label||"Total")}</strong>`:""}</td>`}).join("")}</tr>`:"";return `<div class="readonly-data-table"><table><thead><tr>${cols.map(c=>`<th>${escapeHtml(c.label||c.id)}</th>`).join("")}</tr></thead><tbody>${rows.map(r=>`<tr>${cols.map(c=>`<td>${escapeHtml(r[c.id]??"")}</td>`).join("")}</tr>`).join("")}${totalRow}</tbody></table></div>`}

function renderQuestionControl(q,answers=state.answers,ficheMode=false,forcedReadOnly=false,conditionAnswers=answers){return isDataTableQuestion(q)?renderDataTable(q,answers):matrixKind(q)?renderMatrix(q,answers,ficheMode,forcedReadOnly,conditionAnswers):renderControl(q,answers,ficheMode,forcedReadOnly);}
function matrixErrors(q,answers={}){
  return matrixValidationErrors(q,answers?.[codeOf(q.Question_Code)],state.definition??{},answers);
}

function updateMatrixTotals(root=document){
  root.querySelectorAll('[data-matrix]').forEach(w=>{const qc=w.dataset.matrix;const vals=[...w.querySelectorAll('input[data-matrix-question]')].filter(i=>i.type==='number');const n=i=>{const x=Number(i.value);return Number.isFinite(x)?x:0};
    w.querySelectorAll('[data-matrix-row-total]').forEach(el=>{const rc=el.dataset.matrixRowTotal.split(':').slice(1).join(':');el.textContent=String(cleanNumber(vals.filter(i=>i.dataset.matrixRow===rc).reduce((a,i)=>a+n(i),0)));});
    w.querySelectorAll('[data-matrix-col-total]').forEach(el=>{const cc=el.dataset.matrixColTotal.split(':').slice(1).join(':');el.textContent=String(cleanNumber(vals.filter(i=>i.dataset.matrixCol===cc).reduce((a,i)=>a+n(i),0)));});
    const g=w.querySelector('[data-matrix-grand-total]');if(g)g.textContent=String(cleanNumber(vals.reduce((a,i)=>a+n(i),0)));
  });
}


function renderFicheField(q, answers, forcedReadOnly=false,conditionAnswers=answers) {
  const qc=codeOf(q.Question_Code);
  if(displayBlockKind(q)==="description"){
    const title=first(q,["Libelle","Libellé","Titre"],""),text=personalizedDescriptionText(q,{...state.answers,...answers});
    return `<div class="content-description fiche-description" data-display-block="${escapeHtml(qc)}">${title?`<div class="content-description-title" style="${escapeHtml(labelStyle(q))}">${richTextHtml(title)}</div>`:""}${text?`<div class="content-description-text">${richTextHtml(text)}</div>`:""}</div>`;
  }
  return `<div class="field${forcedReadOnly?" imported-readonly":""}" data-fiche-field="${escapeHtml(qc)}"><label style="${escapeHtml(labelStyle(q))}">${richTextHtml(first(q,["Libelle","Libellé","Titre"],qc))}${isRequiredQuestion(q)?' <span class="required" aria-label="obligatoire">*</span>':""}</label>${q.Aide?`<div class="help">${richTextHtml(q.Aide)}</div>`:""}${renderQuestionControl(q,answers,true,forcedReadOnly,conditionAnswers)}${forcedReadOnly?`<div class="import-readonly-note">Donnée préremplie en lecture seule</div>`:""}<div class="error" data-fiche-error="${escapeHtml(qc)}"></div>${(()=>{const issue=coherenceResult(q,answers[qc],{...state.answers,...conditionAnswers});return issue?.level==="warning"?`<div class="help" role="status">⚠ ${escapeHtml(issue.message)}</div>`:""})()}</div>`;
}
function displayFicheAnswer(type,def,fiche,questionCode) {
  if(!questionCode)return "";
  const q=(type.questions??[]).find(x=>codeOf(x.Question_Code)===codeOf(questionCode));
  if(!q)return "";
  const value=fiche.answers?.[codeOf(q.Question_Code)];
  if(value==null||value===""||(Array.isArray(value)&&!value.length))return "";
  const labels=new Map(optionsFor(q,def,{...(fiche.answers??{})}).map(o=>[String(o.value),String(o.label)]));
  if(Array.isArray(value))return value.map(v=>labels.get(String(v))??String(v)).join(", ");
  return labels.get(String(value))??String(value);
}
function ficheCardText(type,def,fiche,index) {
  const fallback=`${type.labelSingular} ${index+1}`;
  const titleFromVariable=displayFicheAnswer(type,def,fiche,type.titleQuestionCode);
  const summaries=(type.summaryQuestionCodes??[]).filter(questionCode=>!(titleFromVariable&&String(questionCode)===String(type.titleQuestionCode))).map(questionCode=>{
    const q=(type.questions??[]).find(x=>codeOf(x.Question_Code)===codeOf(questionCode));
    if(!q)return null;
    const value=displayFicheAnswer(type,def,fiche,questionCode);
    if(!value)return null;
    return {label:first(q,["Libelle","Libellé","Titre"],codeOf(q.Question_Code)),value};
  }).filter(Boolean);
  return {identifier:ficheIdentifier(type,index,{subfiche:Boolean(type.parentCode)}),title:titleFromVariable||fallback,summaries};
}

export function filterAndSortFiches(list=[], ui={}) {
  const query=String(ui.query ?? "").trim().toLocaleLowerCase("fr");
  const filters=ui.filters ?? {};
  let rows=list.map((fiche,index)=>({fiche,index}));
  if(query) rows=rows.filter(({fiche})=>Object.values(fiche.answers ?? {}).some(v=>(Array.isArray(v)?v.join(" "):String(v ?? "")).toLocaleLowerCase("fr").includes(query)));
  for (const [questionCode,wanted] of Object.entries(filters)) {
    if (wanted!=="" && wanted!=null) rows=rows.filter(({fiche})=>(Array.isArray(fiche.answers?.[questionCode])?fiche.answers[questionCode].map(String).includes(String(wanted)):String(fiche.answers?.[questionCode] ?? "")===String(wanted)));
  }
  return sortFicheRows(rows,ui.sort??ui.defaultSort??"recent",ui.titleForFiche);
}

function ficheFilterQuestions(type,def) {
  const configured=sortByOrder(type.filterRows ?? []);
  if(type.filterConfigDefined){
    const wanted=configured.map(f=>resolveRefCode(f.Question_Code,def.questions,"Question_Code"));
    return wanted.map(qc=>(type.questions ?? []).find(q=>codeOf(q.Question_Code)===qc)).filter(Boolean);
  }
  // Backward compatibility: questionnaires created before FILTRES_TYPES_FICHES
  // keep the former automatic categorical filters until an explicit selection exists.
  const explicit=(type.questions ?? []).filter(q=>isTrue(first(q,["Filtre_fiche","Utiliser_filtre_fiche","Afficher_filtre_fiche"],false)));
  if (explicit.length) return explicit;
  return (type.questions ?? []).filter(q=>["select","radio"].includes(controlKind(q)));
}
function ficheFilterTools(type,ui,def,list=[]) {
  return ficheFilterQuestions(type,def).map(q=>{
    const qc=codeOf(q.Question_Code), current=ui.filters?.[qc] ?? "";
    const label=first(q,["Libelle","Libellé","Titre"],qc);
    // A list filter must reflect values that actually exist in saved fiches.
    // Using optionsFor(q,def) without fiche answers can yield no options for
    // dynamically-filtered questions (e.g. a child referential).
    const values=new Map();
    for(const fiche of list){
      const raw=fiche.answers?.[qc];
      const raws=Array.isArray(raw)?raw:[raw];
      for(const value of raws){
        if(value==null||value==="")continue;
        const key=String(value);
        if(values.has(key))continue;
        const readable=displayFicheAnswer(type,def,{answers:{...(fiche.answers??{}),[qc]:value}},qc);
        values.set(key,readable||key);
      }
    }
    const opts=[...values.entries()].map(([value,label])=>({value,label})).sort((a,b)=>String(a.label).localeCompare(String(b.label),"fr",{sensitivity:"base"}));
    if(!opts.length) return "";
    return `<label class="fiche-filter"><span>${escapeHtml(label)}</span><select data-fiche-filter="${escapeHtml(type.code)}" data-question-code="${escapeHtml(qc)}"><option value="">Tous</option>${opts.map(o=>`<option value="${escapeHtml(o.value)}"${String(current)===String(o.value)?" selected":""}>${escapeHtml(o.label)}</option>`).join("")}</select></label>`;
  }).join("");
}


export function validateFiche(type,def,answers={},principalAnswers={}) {
  const errors={};
  const conditionAnswers={...principalAnswers,...answers};
  for (const q of visibleFicheQuestions(type,def,conditionAnswers)) {
    const code=codeOf(q.Question_Code);
    const error=validateConfiguredQuestion(q,answers[code],def,conditionAnswers); if (error) errors[code]=error;
  }
  return errors;
}

export function ficheCompleteness(type,def,fiche={},principalAnswers={},allFiches={}) {
  const errors=validateFiche(type,def,fiche.answers ?? {},principalAnswers);
  const treeErrors=validateWholeResponse(def,{pages:[{sections:[],repeatableTypes:[{...type,minimum:0,maximum:null}]}]},principalAnswers,{...allFiches,[type.code]:[fiche]},validateQuestion,visibleFicheQuestions,ficheTypeVisible);
  const complete=Object.keys(errors).length===0&&Object.keys(treeErrors.fiches).length===0;
  return complete ? {state:"complete",label:"Complet",complete:true} : {state:"incomplete",label:"À compléter",complete:false};
}

export function canAddFiche(type,list=[]) {
  if (!type.allowAdd) return false;
  return type.maximum==null || list.length<type.maximum;
}
function fichesForCurrentPeriod(fiches=state.fiches){
  if(!state.periodConfig?.enabled)return fiches;
  return Object.fromEntries(Object.entries(fiches).map(([code,list])=>[code,(list??[]).filter(f=>periodMatches(state.periodConfig,state.selectedPeriod,f))]));
}

export function validateFicheCounts(types=[],fiches={},def=state.definition,answers=state.answers) {
  const errors={};
  fiches=fichesForCurrentPeriod(fiches);
  for (const type of types) {
    if(!ficheTypeVisible(type,def,answers))continue;
    const count=(fiches[type.code] ?? []).length;
    const singular=String(type.labelSingular || "fiche").toLowerCase();
    const plural=String(type.labelPlural || `${singular}s`).toLowerCase();
    if (count<type.minimum) errors[type.code]=`Vous devez saisir au moins ${type.minimum} ${type.minimum>1?plural:singular}.`;
    else if (type.maximum!=null && count>type.maximum) errors[type.code]=`Vous ne pouvez pas saisir plus de ${type.maximum} ${type.maximum>1?plural:singular}.`;
  }
  return errors;
}

export function renderRepeatableType(type,targetState,def,readOnly=false) {
  const list=targetState.fiches[type.code] ?? [];
  const periods=targetState.periodConfig; // Affichage par période ; les indices restent ceux des listes complètes.

  const editor=targetState.ficheEditor?.typeCode===type.code ? targetState.ficheEditor : null;
  const atMax=false; // Le maximum est calculé ci-dessous pour la période sélectionnée.
  const ui=targetState.ficheListUi?.[type.code] ?? {};
  const showSortControl=type.showSortControl!==false;
  // Un tri personnalisé conservé en mémoire ne doit pas supplanter le tri par défaut si le sélecteur est masqué.
  const selectedSort=normalizeDisplaySort(showSortControl?ui.sort??type.defaultSort:type.defaultSort);
  const visibleRows=filterAndSortFiches(list,{
    ...ui,
    sort:selectedSort,
    defaultSort:type.defaultSort,
    titleForFiche:(fiche,index)=>ficheCardText(type,def,fiche,index).title
  }).filter(({fiche})=>periodMatches(periods,targetState.selectedPeriod,fiche));
  const shownList=list.filter(f=>periodMatches(periods,targetState.selectedPeriod,f));
  // Le maximum est compté sur la période affichée, pas sur les archives.
  const periodAtMax=type.maximum!=null && shownList.length>=type.maximum;
  const hasActiveFilters=Object.values(ui.filters ?? {}).some(v=>v!=="" && v!=null);
  const showSearchTools=list.length>=type.filterThreshold || Boolean(ui.query) || hasActiveFilters;
  const showTools=showSearchTools || (list.length>=2 && showSortControl);
  const filters=showSearchTools?ficheFilterTools(type,ui,def,list):"";
  const sortControl=showSortControl ? `<label class="fiche-sort"><span>Trier</span><select data-fiche-sort="${escapeHtml(type.code)}"><option value="recent"${selectedSort==="recent"?" selected":""}>Plus récentes</option><option value="oldest"${selectedSort==="oldest"?" selected":""}>Plus anciennes</option><option value="title_asc"${selectedSort==="title_asc"?" selected":""}>Titre A → Z</option><option value="title_desc"${selectedSort==="title_desc"?" selected":""}>Titre Z → A</option></select></label>` : "";
  const tools=showTools ? `<div class="fiche-list-tools">${showSearchTools?`<label class="fiche-search"><span class="sr-only">Rechercher dans les ${escapeHtml(type.labelPlural.toLowerCase())}</span><input type="search" placeholder="Rechercher…" value="${escapeHtml(ui.query ?? "")}" data-fiche-search="${escapeHtml(type.code)}"></label>${filters}`:""}${sortControl}${(ui.query||hasActiveFilters)?`<button type="button" class="btn btn-small fiche-reset" data-fiche-reset="${escapeHtml(type.code)}">Réinitialiser</button>`:""}</div>` : "";
  const cards=visibleRows.map(({fiche,index})=>{const completeness=ficheCompleteness(type,def,fiche,targetState.answers??{},targetState.fiches),card=ficheCardText(type,def,fiche,index),locked=readOnly||fiche.readOnlyImport||!periodEditable(periods,fiche.periodeCode);const periodBadge=periods?.enabled?`<span class="fiche-period-badge">${escapeHtml(periodLabel(periods,fiche.periodeCode))}</span>`:"";return `<article class="fiche-card${fiche.readOnlyImport?" imported-readonly-card":""}"><div class="fiche-card-main"><div class="fiche-title-row"><strong class="fiche-title">${escapeDisplayText(card.title)}</strong> ${periodBadge}<span class="fiche-status fiche-status-${escapeHtml(completeness.state)}">${escapeHtml(completeness.label)}</span>${locked?` <span class="import-readonly-badge">Lecture seule</span>`:""}</div>${card.identifier?`<div class="fiche-identifier">${escapeHtml(card.identifier)}</div>`:""}${card.summaries.length?`<div class="fiche-summary">${card.summaries.map(item=>`<div class="fiche-summary-item"><span class="fiche-summary-label">${escapeHtml(item.label)} :</span> ${escapeHtml(item.value)}</div>`).join("")}</div>`:""}${subFicheOverview(type,fiche)}</div><div class="fiche-actions"><button type="button" class="btn btn-small" data-edit-fiche="${escapeHtml(type.code)}" data-index="${index}">${locked?"Consulter":"Modifier"}</button>${!locked && periodCanChangeStructure(periods,fiche.periodeCode) && canAddFiche(type,shownList)?`<button type="button" class="btn btn-small" data-duplicate-fiche="${escapeHtml(type.code)}" data-index="${index}">Dupliquer</button>`:""}${periods?.enabled && !fiche.readOnlyImport && !!fiche.periodeCode && (periods.selectable||[]).length && !periodCanChangeStructure(periods,fiche.periodeCode) && type.allowAdd ? `<button type="button" class="btn btn-small" data-copy-archive-fiche="${escapeHtml(type.code)}" data-index="${index}">Reprendre cette fiche</button>` : ""}${!locked && periodCanChangeStructure(periods,fiche.periodeCode) && type.allowDelete?`<button type="button" class="btn btn-small" data-delete-fiche="${escapeHtml(type.code)}" data-index="${index}">Supprimer</button>`:""}</div></article>`;}).join("");
  const empty=shownList.length===0 ? `<p class="empty-fiches">${escapeHtml(type.emptyMessage||`Aucun ${type.labelSingular.toLowerCase()} saisi.`)}</p>` : visibleRows.length===0 ? `<p class="empty-fiches">Aucune fiche ne correspond aux critères.</p>` : "";
  const editedFiche=editor&&editor.index!==null?list[editor.index]:null,editorReadOnly=readOnly||Boolean(editedFiche?.readOnlyImport)||(!!editedFiche&&!periodEditable(periods,editedFiche.periodeCode));
  // Insérer les sous-fiches à l'emplacement choisi dans le Concepteur.
  // Le stockage reste inchangé et une ancre absente retombe sur la fin.
  let editorFields="";
  if(editor){
    const context={...(targetState.answers??{}),...editor.answers};
    const visibleQuestions=visibleFicheQuestions(type,def,context);
    const childTypes=visibleChildTypes(type,def,context);
    const placement=subfichePlacement(childTypes,visibleQuestions);
    const childMarkup=children=>{
      if(!children.length)return "";
      const codes=children.map(child=>child.code);
      return editor.index!==null && list[editor.index]?.elementId
        ?renderSubFiches(type,list[editor.index],editorReadOnly,codes)
        :pendingSubFiches(type,codes);
    };
    editorFields+=childMarkup(placement.start);
    for(const q of visibleQuestions){
      editorFields+=renderFicheField(q,editor.answers,editorReadOnly||isTrue(editedFiche?.readOnlyQuestions?.[codeOf(q.Question_Code)]),context);
      editorFields+=childMarkup(placement.after.get(codeOf(q.Question_Code))||[]);
    }
    editorFields+=childMarkup(placement.end);
  }
  const editorHtml=editor ? `<div class="fiche-editor${editorReadOnly?" imported-readonly-card":""}" data-fiche-editor="${escapeHtml(type.code)}"><h3>${editorReadOnly?`Consulter ${escapeHtml(type.labelSingular.toLowerCase())}`:editor.index===null?`Ajouter ${escapeHtml(type.labelSingular.toLowerCase())}`:`Modifier ${escapeHtml(type.labelSingular.toLowerCase())}`}</h3>${editorFields}${editorReadOnly?`<div class="import-readonly-note">Fiche en lecture seule</div>`:`<div class="fiche-validation-summary" data-fiche-validation-summary role="alert" hidden></div>`}<div class="fiche-editor-actions"><button type="button" class="btn" data-cancel-fiche>${editorReadOnly?"Fermer":"Annuler"}</button>${editorReadOnly?"":`<button type="button" class="btn btn-primary" data-save-fiche>Enregistrer la fiche</button>`}</div></div>`:"";
  const addLabel=`+ ${escapeHtml(type.addButtonLabel||`Ajouter un ${type.labelSingular.toLowerCase()}`)}`;
  const canShowAdd=!readOnly && !editor && type.allowAdd && !periodAtMax && periodCanChangeStructure(periods,targetState.selectedPeriod);
  const addButton=canShowAdd?`<button type="button" class="btn btn-primary add-fiche" data-add-fiche="${escapeHtml(type.code)}" data-add-fiche-normal="${escapeHtml(type.code)}"${atMax?" disabled":""}>${addLabel}</button>`:"";
  const floatingAdd=canShowAdd && shownList.length>=5 && !atMax ? `<button type="button" class="btn btn-primary add-fiche-floating" data-add-fiche="${escapeHtml(type.code)}" data-add-fiche-floating="${escapeHtml(type.code)}" aria-label="${addLabel}">+ Ajouter</button>` : "";
  return `<section class="repeatable" data-fiche-type="${escapeHtml(type.code)}"><div class="repeatable-heading"><h3>${escapeHtml(type.labelPlural)}</h3><span>${shownList.length}${type.counterLabel?` ${escapeHtml(type.counterLabel)}`:` ${shownList.length>1?"fiches":"fiche"}`}</span></div>${tools}${cards}${empty}<div class="fiche-count-error" data-fiche-count-error="${escapeHtml(type.code)}"></div>${canShowAdd?`<div class="fiche-add-bottom">${addButton}</div>`:""}${editorHtml}${floatingAdd}</section>`;
}

function scrollToEditor(selector){
  requestAnimationFrame(()=>document.querySelector(selector)?.scrollIntoView({behavior:"smooth",block:"start"}));
}

function render() {
  if(!state.previewMode)applyCampaignPersonalization();
  const root=document.querySelector("#form-root"), nav=document.querySelector("#navigation"), status=document.querySelector("#status");
  const vm=buildViewModel(state.definition,state.answers); state.diagnostics=vm.diagnostics;
  if (!vm.pages.length) {
    const d=state.definition;
    const pageSample=(d.pages ?? []).slice(0,3).map(p=>({
      id:p.id, Page_Code:p.Page_Code, Version_Code:p.Version_Code,
      Condition_Code:p.Condition_Code, Active:p.Active, Ordre:p.Ordre
    }));
    const versionSample={
      id:d.version?.id, Version_Code:d.version?.Version_Code,
      Questionnaire_Code:d.version?.Questionnaire_Code, Statut:d.version?.Statut
    };
    const locked=responseIsLocked();
  root.innerHTML=`<div class="card">
      <h2>Diagnostic du widget</h2>
      <p><strong>Aucune page visible.</strong></p>
      <p>Le widget communique bien avec Grist. Voici ce qu'il a réellement chargé :</p>
      <pre style="white-space:pre-wrap;overflow:auto;background:#f5f5f7;padding:12px;border-radius:8px">${escapeHtml(JSON.stringify({
        version:versionSample,
        nombres:{
          pages:d.pages?.length ?? 0,
          sections:d.sections?.length ?? 0,
          questions:d.questions?.length ?? 0,
          conditions:d.conditions?.length ?? 0,
          regles:d.rules?.length ?? 0
        },
        pages_exemple:pageSample,
        diagnostics:vm.diagnostics
      },null,2))}</pre>
      <p>Copiez ce bloc ou envoyez-en une capture d'écran.</p>
    </div>`;
    nav.innerHTML=""; return;
  }
  if (state.pageIndex>=vm.pages.length) state.pageIndex=vm.pages.length-1;
  const page=vm.pages[state.pageIndex];
  const archiveOverview=Boolean(state.periodConfig?.enabled && state.selectedPeriod==="__archives__");
  const archiveSpace=Boolean(state.periodConfig?.enabled && (archiveOverview || state.selectedPeriod==="__historique__" || state.periodConfig?.periods?.some(p=>String(p.Periode_Code)===String(state.selectedPeriod) && String(p.Statut||"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase()==="cloturee")));
  const title=first(vm.version,["Titre","Titre_affiche","Nom"],"Questionnaire");
  const intro=first(vm.version,["Introduction","Texte_introduction"],"");
  const logo=first(vm.version,["Logo_Data","Logo_URL","Logo","Url_logo"],"");
  const logoSize=first(vm.version,["Logo_Taille"],"moyen");
  const logoAlign=first(vm.version,["Logo_Alignement"],"gauche");
  const footer=first(vm.version,["Pied_de_page","Pied_page","Footer"],"");
  status.innerHTML=(state.previewMode?`<div class="status-info">Mode aperçu — aucune réponse ne sera enregistrée.</div>`:"")+(state.saving?`<div class="status-info">Enregistrement…</div>`:"")+(state.statusMessage?`<div class="status-info">${state.validationJustCompleted?richTextHtml(state.statusMessage):escapeHtml(state.statusMessage)}</div>`:"")+(state.saveError?`<div class="status-error">${escapeHtml(state.saveError)}${resumeRecoveryActionHtml()}</div>`:"")+(state.previewMode?"":resumeNotice());
  bindResumeRecoveryAction();
  const showProgress=isTrue(first(vm.version,["Afficher_progression","Afficher_barre_progression","Barre_progression"],true));
  const legacyShowToc=isTrue(first(vm.version,["Afficher_sommaire","Sommaire"],false));
  const tocMode=String(first(vm.version,["Mode_sommaire"],legacyShowToc?"toujours":"desactive"));
  const positionedTocPages=vm.pages.map((p,pi)=>({pi,has:(p.sections??[]).some(s=>(s.questions??[]).some(q=>displayBlockKind(q)==="toc"))})).filter(x=>x.has);
  const hasPositionedToc=positionedTocPages.length>0;
  const positionedTocPage=positionedTocPages[0]?.pi??0;
  const showToc=!hasPositionedToc&&(tocMode==="toujours"||(tocMode==="accueil"&&state.pageIndex===0));
  const showReturnToc=tocMode==="accueil"&&state.pageIndex!==positionedTocPage&&isTrue(page.Afficher_retour_sommaire);
  const showValidationToc=(showToc||hasPositionedToc)&&isTrue(vm.version.Afficher_validation_sommaire);
  const locked=responseIsLocked();
  const uniqueLinkMode=!state.previewMode&&isUniqueLinkCampaign(selectedCampaign());
  const showResumeCopy=uniqueLinkMode&&Boolean(state.response?.Jeton_reprise);
  const showManualSave=!state.previewMode&&!locked&&(uniqueLinkMode||state.pageIndex!==0);
  const completionBadge=status=>status?`<span class="toc-completion toc-completion-${status.state}">${escapeHtml(status.label)}</span>`:"";
  const questionHasRequiredPart=q=>{
    if(isDisplayBlock(q)||isDataTableQuestion(q))return false;
    if(isRequiredQuestion(q))return true;
    if(matrixKind(q))return matrixRows(q,state.definition).some(r=>isRequiredQuestion(effectiveQuestion(r,state.definition,state.answers)))||matrixCols(q,state.definition).some(c=>c.required);
    return false;
  };
  const sectionCompletionCore=section=>{
    const answerable=(section.questions??[]).filter(q=>!isDisplayBlock(q)&&!isDataTableQuestion(q));
    if(!answerable.length)return null;
    const required=answerable.filter(questionHasRequiredPart);
    if(!required.length)return {state:"pending",label:"En attente",hasRequired:false};
    const errors=required.some(q=>Boolean(validateConfiguredQuestion(q,state.answers[codeOf(q.Question_Code)],state.definition,state.answers)));
    return errors?{state:"pending",label:"En attente",hasRequired:true}:{state:"complete",label:"Complété",hasRequired:true};
  };
  const confirmationCompletion=(holder,base,questions=[])=>completionFromConfirmation(holder,base,questions,state.answers);
  const sectionCompletion=section=>isTrue(section?.Afficher_badge_completion)?confirmationCompletion(section,sectionCompletionCore(section),section.questions??[]):null;
  const repeatableCompletion=type=>{
    const list=(fichesForCurrentPeriod()[type.code]??[]);
    const errors=validateWholeResponse(state.definition,{pages:[{sections:[],repeatableTypes:[type]}]},state.answers,fichesForCurrentPeriod(),validateQuestion,visibleFicheQuestions,ficheTypeVisible);
    if(Object.keys(errors.fiches).length)return {state:"pending",label:"En attente",hasRequired:true};
    const hasRequired=ficheTypeVisible(type,state.definition,state.answers)&&(type.minimum>0||list.some(f=>(type.children??[]).some(child=>child.minimum>0&&ficheTypeVisible(child,state.definition,{...state.answers,...(f.answers??{})}))));
    return list.length||hasRequired?{state:"complete",label:"Complété",hasRequired}:{state:"pending",label:"En attente",hasRequired:false};
  };
  const pageCompletion=page=>{
    if(!isTrue(page?.Afficher_badge_completion))return null;
    const statuses=[...(page.sections??[]).map(sectionCompletionCore),...(page.repeatableTypes??[]).filter(type=>ficheTypeVisible(type,state.definition,state.answers)).map(repeatableCompletion)].filter(Boolean);
    if(!statuses.length)return null;
    const requiredStatuses=statuses.filter(x=>x.hasRequired);
    const automatic=requiredStatuses.length?(requiredStatuses.some(x=>x.state==="pending")?{state:"pending",label:"En attente",hasRequired:true}:{state:"complete",label:"Complété",hasRequired:true}):{state:"pending",label:"En attente",hasRequired:false};
    const pageQuestions=(page.sections??[]).flatMap(s=>s.questions??[]);
    return confirmationCompletion(page,automatic,pageQuestions);
  };
  const renderTocHtml=(title="Sommaire",tocQuestion=null)=>{let ordered=vm.pages.map((p,pi)=>({p,pi})).filter(({p})=>!(p.Afficher_dans_sommaire===false||p.Afficher_dans_sommaire===0||String(p.Afficher_dans_sommaire).toLowerCase()==="false"));if(tocQuestion){let saved=[];try{const x=JSON.parse(tocQuestion.Sommaire_Ordre||"[]");if(Array.isArray(x))saved=x.map(String)}catch{}const rank=new Map(saved.map((c,i)=>[c,i]));ordered.sort((a,b)=>{const ac=String(codeOf(a.p.Page_Code)),bc=String(codeOf(b.p.Page_Code)),ai=rank.has(ac)?rank.get(ac):9999,bi=rank.has(bc)?rank.get(bc):9999;return ai-bi||a.pi-b.pi})}const cols=tocQuestion?Math.max(1,Math.min(3,Number(tocQuestion.Sommaire_Colonnes||1))):1,intro=tocQuestion?first(tocQuestion,["Aide","Description","Texte_aide"],""):"";return `<nav class="questionnaire-toc toc-cols-${cols}" aria-label="Sommaire du questionnaire">${title?`<div class="questionnaire-toc-title">${escapeHtml(title)}</div>`:""}${intro?`<div class="questionnaire-toc-intro">${richTextHtml(intro)}</div>`:""}<div class="toc-grid">${ordered.map(({p,pi})=>{const pc=codeOf(p.Page_Code);const pt=first(p,["Titre","Libelle","Libellé","Nom"],pc);const pageStatus=pageCompletion(p);const visibleSections=(p.sections??[]).filter(s=>{const st=first(s,["Titre","Libelle","Libellé","Nom"],"");const sd=first(s,["Description","Texte","Introduction","Texte_introduction"],"");const showInToc=!(s.Afficher_dans_sommaire===false||s.Afficher_dans_sommaire===0||String(s.Afficher_dans_sommaire).toLowerCase()==="false");return showInToc&&Boolean(st&&(s.questions?.length||sd));});const indicators=(p.sections??[]).flatMap(sec=>(sec.questions??[]).filter(q=>displayBlockKind(q)==="indicators"&&!(q.Indicateurs_Dans_Sommaire===false||q.Indicateurs_Dans_Sommaire===0||String(q.Indicateurs_Dans_Sommaire).toLowerCase()==="false")));return `<div class="toc-page${pi===state.pageIndex?" is-current":""}"><button type="button" class="toc-page-link" data-toc-page="${pi}"${pi===state.pageIndex?' aria-current="page"':''}><span class="toc-link-label">${escapeHtml(richTextPlain(pt))}</span>${completionBadge(pageStatus)}</button>${visibleSections.length||indicators.length?`<div class="toc-sections">${visibleSections.map(sec=>{const sc=codeOf(sec.Section_Code);const st=first(sec,["Titre","Libelle","Libellé","Nom"],sc);return `<button type="button" class="toc-section-link" data-toc-page="${pi}" data-toc-section="${escapeHtml(sc)}"><span class="toc-link-label">${escapeHtml(richTextPlain(st))}</span>${completionBadge(sectionCompletion(sec))}</button>`}).join("")}${indicators.map(iq=>`<button type="button" class="toc-section-link" data-toc-page="${pi}" data-toc-indicator="${escapeHtml(codeOf(iq.Question_Code))}"><span class="toc-link-label">📊 ${escapeHtml(richTextPlain(first(iq,["Libelle","Libellé","Titre"],"Indicateurs")))}</span></button>`).join("")}</div>`:""}</div>`}).join("")}</div>${showValidationToc?`<div class="toc-validation"><button type="button" class="btn btn-primary" data-validate-toc>${escapeHtml(finalValidationLabel(vm.version))}</button></div>`:""}</nav>`};
  const tocHtml=showToc?renderTocHtml("Sommaire"):"";
  const completeness=responseCompleteness(state.definition,vm,state.answers,state.fiches,state.response);
  // Le statut global de REPONSES ne décrit pas l'avancement d'une période.
  // Ne pas afficher « Prêt à valider » quand cette validation est volontairement absente.
  if(globalValidationForbidden() && !state.previewMode && completeness.state!=="validated"){
    const savedElements=(state.definition?.responseElements||[]).filter(e=>
      state.response && (String(codeOf(e.Reponse_Code))===String(state.response.id)||String(codeOf(e.Reponse_Code))===String(codeOf(state.response.Reponse_Code))) &&
      String(e.Periode_Code||"")===String(state.selectedPeriod||"") && !isTrue(e.Supprime_logiquement));
    completeness.label=savedElements.length?"Saisie enregistrée · Modifiable":"Saisie en cours";
    completeness.state="ready";
  }
  const themeBg=cssColor(state.definition.version?.Couleur_arriere_plan),themeBlocks=cssColor(state.definition.version?.Couleur_blocs),themePrimary=cssColor(state.definition.version?.Couleur_principale),themeTitles=cssColor(state.definition.version?.Couleur_titres);
  root.style.background=themeBg||"";root.style.minHeight=themeBg?"100vh":"";root.style.padding=themeBg?"16px":"";
  const mainTitleStyle=titleStyle({...state.definition.version,Couleur_titre:state.definition.version?.Couleur_titres},themeTitles);
  const themeCss=`<style data-questionnaire-theme>${themeBlocks?`.card,.section,.repeatable{background:${themeBlocks}!important}`:""}${themePrimary?`.btn-primary{background:${themePrimary}!important;border-color:${themePrimary}!important}.progress>div{background:${themePrimary}!important}`:""}${mainTitleStyle?`.questionnaire-title-row h1{${mainTitleStyle}}`:""}</style>`;
  const actionFeedbackHtml=state.actionFeedback?`<div class="questionnaire-action-feedback ${state.actionFeedbackKind==="success"?"is-success":"is-busy"}" role="status" aria-live="polite">${state.actionFeedbackKind==="success"?'<span class="action-feedback-check" aria-hidden="true">✓</span>':'<span class="action-feedback-spinner" aria-hidden="true"></span>'}<span>${escapeHtml(state.actionFeedback)}</span></div>`:"";
  root.innerHTML=themeCss+actionFeedbackHtml+`<div class="card">
    <div class="respondent-toolbar"><div class="respondent-toolbar-status">${state.previewMode?'<span class="response-status">Aperçu</span>':`<span class="response-status response-status-${escapeHtml(completeness.state)}">${escapeHtml(completeness.label)}</span>`}</div><div class="respondent-toolbar-actions">${respondentExportButtons()}${showResumeCopy?`<button type="button" class="btn btn-small" data-copy-resume>Copier mon lien de reprise</button>`:""}${showManualSave?`<button type="button" class="btn btn-primary btn-small" data-save-quit${(state.ficheEditor||state.subFicheEditor)?' disabled title="Enregistrez d’abord la fiche en cours"':''}>Enregistrer</button>${(state.ficheEditor||state.subFicheEditor)?`<span class="help">Enregistrez d’abord la fiche en cours.</span>`:""}`:""}</div></div>
    <header class="header">${logo?`<div class="questionnaire-logo logo-${escapeHtml(logoSize)} align-${escapeHtml(logoAlign)}"><img src="${escapeHtml(logo)}" alt=""></div>`:""}<div class="questionnaire-title-row"><h1>${richTextHtml(title)}</h1></div>${intro?`<div class="intro">${richTextHtml(intro)}</div>`:""}
    ${showProgress?`<div class="progress"><div style="width:${((state.pageIndex+1)/vm.pages.length)*100}%"></div></div><div class="progress-label">Page ${state.pageIndex+1} sur ${vm.pages.length}</div>`:""}</header>
    ${periodSelectionHtml(state.periodConfig,state.selectedPeriod,state.fiches,vm.pages)}
    ${!state.previewMode&&state.periodConfig?.enabled&&!archiveSpace?'<div class="status-info" role="status">Les informations sont conservées au fur et à mesure des enregistrements. Il n’est pas nécessaire de valider le questionnaire : vous pourrez revenir compléter ou corriger la période tant qu’elle est ouverte.</div>':""}
    ${archiveSpace?"":tocHtml}
    ${!archiveSpace&&showReturnToc?`<div class="return-toc-wrap"><button type="button" class="btn return-toc" data-return-toc>← Retour au sommaire</button></div>`:""}
    ${archiveOverview?"":`<h2 style="${escapeHtml(titleStyle(page,themeTitles))}">${richTextHtml(first(page,["Titre","Libelle","Libellé","Nom"],codeOf(page.Page_Code)))}</h2>`}
    ${(archiveOverview?[]:page.sections).map(s=>{
      const sectionTitle=first(s,["Titre","Libelle","Libellé","Nom"],"");
      const sectionDescription=first(s,["Description","Texte","Introduction","Texte_introduction"],"");
      if(!s.questions.length && !sectionDescription) return "";
      return `<section class="section" id="section-${escapeHtml(codeOf(s.Section_Code))}">${sectionTitle?`<h2 style="${escapeHtml(titleStyle(s,themeTitles))}">${richTextHtml(sectionTitle)}</h2>`:""}${sectionDescription?`<div class="section-description">${richTextHtml(sectionDescription)}</div>`:""}
      ${s.questions.map(q=>{const qc=codeOf(q.Question_Code),displayKind=displayBlockKind(q);if(displayKind==="toc")return archiveSpace?"":`<div class="content-toc" data-display-block="${escapeHtml(qc)}">${renderTocHtml(first(q,["Libelle","Libellé","Titre"],""),q)}</div>`;if(displayKind==="description"){const title=first(q,["Libelle","Libellé","Titre"],""),text=personalizedDescriptionText(q,state.answers);return `<div class="content-description" data-display-block="${escapeHtml(qc)}">${title?`<div class="content-description-title" style="${escapeHtml(labelStyle(q))}">${richTextHtml(title)}</div>`:""}${text?`<div class="content-description-text">${richTextHtml(text)}</div>`:""}</div>`;}if(displayKind==="indicators")return renderIndicatorComparison(q);return `<div class="field" data-field="${escapeHtml(qc)}"><label style="${escapeHtml(labelStyle(q))}">${richTextHtml(first(q,["Libelle","Libellé","Titre"],qc))}${isRequiredQuestion(q)?' <span class="required" aria-label="obligatoire">*</span>':""}</label>${q.Aide?`<div class="help">${richTextHtml(q.Aide)}</div>`:""}${renderQuestionControl(q)}${isTrue(state.principalReadOnlyQuestions?.[qc])?`<div class="import-readonly-note">Donnée préremplie en lecture seule</div>`:""}<div class="error" data-error="${escapeHtml(qc)}"></div>${(()=>{const issue=coherenceResult(q,state.answers[qc],state.answers);return issue?.level==="warning"?`<div class="help" role="status">⚠ ${escapeHtml(issue.message)}</div>`:""})()}</div>`}).join("")}
    </section>`;
    }).join("")}
    ${archiveOverview?`<div class="period-archive-placeholder">Sélectionnez une période dans la liste des archives ci-dessus pour afficher ses fiches.</div>`:(page.repeatableTypes ?? []).filter(type=>ficheTypeVisible(type,state.definition,state.answers)).map(type=>renderRepeatableType(type,state,state.definition,locked)).join("")}
    ${footer?`<footer class="questionnaire-footer">${richTextHtml(footer)}</footer>`:""}
    ${!locked?`<div class="fiche-validation-summary" data-page-validation-summary role="alert" hidden></div>`:""}
    ${vm.diagnostics.length?`<div class="diagnostic">Diagnostic : ${vm.diagnostics.map(escapeHtml).join(" · ")}</div>`:""}
  </div>`;
  const customNextLabel=String(page.Libelle_bouton_suivant||"").trim();
  const navModeForLabel=String(page.Navigation_apres||"").trim();
  let automaticNextLabel="Suivant";
  if(navModeForLabel==="validation_finale" || state.pageIndex===vm.pages.length-1) automaticNextLabel=finalValidationLabel(vm.version);
  else if(navModeForLabel==="retour_page"){
    const targetRaw=codeOf(page.Page_cible_Code);
    const targetPage=vm.pages.find(p=>String(p.id)===String(targetRaw)||String(codeOf(p.Page_Code))===String(targetRaw));
    const targetLabel=targetPage?first(targetPage,["Titre","Libelle","Libellé","Nom"],codeOf(targetPage.Page_Code)):"";
    automaticNextLabel=targetLabel?`Retour à ${targetLabel}`:"Retour";
  }
  const nextButtonLabel=customNextLabel||automaticNextLabel;
  const buttonMode=String(page.Navigation_boutons??"both").trim().toLowerCase();
  const showPrevButton=!(["next","none"].includes(buttonMode));
  const showNextButton=!(["previous","none"].includes(buttonMode));
  const prevDisabled=!canNavigatePrevious(vm)||state.actionFeedbackKind==="busy";
  const nextDisabled=state.actionFeedbackKind==="busy"||(locked&&state.pageIndex===vm.pages.length-1);
  nav.innerHTML=locked
    ? `<div class="readonly-nav">${state.validationJustCompleted?`<div class="status-info" role="status">✓ ${richTextHtml(finalValidationMessage(vm.version))}</div>`:""}<div class="status-info">Cette réponse est validée et n’est plus modifiable.</div><div class="respondent-export-actions">${respondentExportButtons()}</div><div>${showPrevButton?`<button class="btn" id="prev"${prevDisabled?" disabled":""}>Précédent</button>`:""}${showNextButton?`<button class="btn btn-primary" id="next"${nextDisabled?" disabled":""}>Suivant</button>`:""}</div></div>`
    : `${showPrevButton?`<button class="btn" id="prev"${prevDisabled?" disabled":""}>Précédent</button>`:""}${showNextButton?`<button class="btn btn-primary" id="next"${nextDisabled?" disabled":""}>${escapeHtml(nextButtonLabel)}</button>`:""}`;
  if(locked || (archiveSpace && !archiveOverview && !periodEditable(state.periodConfig,state.selectedPeriod))){
    // Verrouiller la saisie, pas les boutons de consultation/navigation.
    root.querySelectorAll("[data-question],[data-matrix-question],[data-clear-question]").forEach(el=>{el.disabled=true;});
  }
  if(locked) root.querySelectorAll("input,select,textarea").forEach(el=>{el.disabled=true;});
  root.querySelectorAll("[data-comparison-toggle]").forEach(el=>el.addEventListener("click",()=>{
    state.comparison.active=!state.comparison.active;render();
  }));
  root.querySelectorAll("[data-comparison-select]").forEach(el=>el.addEventListener("change",e=>{
    const code=e.currentTarget.dataset.comparisonSelect;
    const selected=new Set(state.comparison.selected||[]);
    if(e.currentTarget.checked)selected.add(code);else selected.delete(code);
    state.comparison.selected=[...selected];
    if(!selected.has(state.comparison.reference))state.comparison.reference=state.comparison.selected[0]||"";
    render();
  }));
  root.querySelector("[data-comparison-table-totals]")?.addEventListener("change",e=>{
    if(["auto","always","never"].includes(e.currentTarget.value))state.comparison.tableTotals=e.currentTarget.value;
    state.comparison.optionsOpen=true;render();
  });
  root.querySelector("[data-comparison-reference]")?.addEventListener("change",e=>{
    state.comparison.reference=e.currentTarget.value;state.comparison.optionsOpen=true;render();
  });
  root.querySelectorAll(".comparison-options").forEach(el=>el.addEventListener("toggle",()=>{
    state.comparison.optionsOpen=el.open;
  }));
  root.querySelectorAll("[data-comparison-option]").forEach(el=>el.addEventListener("change",e=>{
    state.comparison.optionsOpen=true;
    const option=e.currentTarget.dataset.comparisonOption;
    if(["showDiff","showPercent","showTrend","showChart","chartTotals"].includes(option))state.comparison[option]=e.currentTarget.checked;
    if(option==="showTrend"&&state.comparison.showTrend&&!state.comparison.showDiff&&!state.comparison.showPercent)state.comparison.showDiff=true;
    render();
  }));
  root.querySelectorAll('[data-comparison-export]').forEach(button=>button.addEventListener('click',()=>{
    const kind=button.dataset.comparisonExport;
    if(kind==='excel')exportComparisonExcel();
    else if(kind==='pdf')exportComparisonPdf();
    else if(kind==='png')void exportComparisonPng();
  }));
  root.querySelector("[data-comparison-chart-type]")?.addEventListener("change",e=>{state.comparison.chartType=e.currentTarget.value;state.comparison.chartMetric="";render();});
  root.querySelector("[data-comparison-chart-metric]")?.addEventListener("change",e=>{state.comparison.chartMetric=e.currentTarget.value;render();});
  root.querySelector("[data-period-select]")?.addEventListener("change",e=>{
    if(state.ficheEditor||state.subFicheEditor||state.principalDirty){e.target.value=state.selectedPeriod;if(state.principalDirty)showSaveError(new Error("Enregistrez les questions générales avant de changer de période."));return;}
    state.selectedPeriod=e.target.value;loadPrincipalForSelectedPeriod();render();
  });
  // Une fiche archivée consultée en lecture seule ne doit pas bloquer la navigation.
  // Une fiche réellement modifiable conserve la protection contre l'abandon de saisie.
  const canLeavePeriodView=()=>closeArchiveEditorForNavigation();
  const changePeriodView=(next,{home=false}={})=>{
    if(!canLeavePeriodView())return;
    if(state.principalDirty){showSaveError(new Error("Enregistrez les questions générales avant de quitter cette période."));render();return;}
    state.saveError="";
    state.selectedPeriod=next;
    loadPrincipalForSelectedPeriod();
    state.ficheListUi={};
    // Les cartes d'archives sont sur l'accueil ; les fiches peuvent être sur une autre page.
    if(next==="__archives__" || home){state.pageIndex=0;state.pageHistory=[];}
    else if(next==="__historique__" || state.periodConfig?.periods?.some(p=>String(p.Periode_Code)===String(next))){
      const firstFichePage=vm.pages.findIndex(p=>(p.repeatableTypes??[]).some(type=>(state.fiches[type.code]||[]).some(f=>!f.parentElementId&&periodMatches(state.periodConfig,next,f))));
      if(firstFichePage>=0){
        state.pageIndex=firstFichePage;
        state.pageHistory=[];
      }
    }
    render();
  };
  root.querySelectorAll("[data-period-space]").forEach(el=>el.addEventListener("click",()=>{
    const isArchive=el.dataset.periodSpace==="archives";
    changePeriodView(isArchive?"__archives__":(state.periodConfig?.defaultPeriod||state.periodConfig?.selectable?.[0]?.Periode_Code||""),{home:!isArchive});
  }));
  root.querySelectorAll("[data-period-export]").forEach(el=>el.addEventListener("click",()=>{
    if(state.ficheEditor||state.subFicheEditor||state.principalDirty){showSaveError(new Error("Enregistrez ou annulez les modifications avant de télécharger les réponses."));return;}
    const kind=el.dataset.periodExport,scope=el.dataset.exportPeriod||null;
    if(kind==="excel"||kind==="all-excel")exportPeriodExcel(scope);
    else exportPeriodPdf(scope);
  }));
  root.querySelectorAll("[data-archive-open]").forEach(el=>el.addEventListener("click",()=>changePeriodView(el.dataset.archiveOpen)));
  root.querySelectorAll("[data-archive-page]").forEach(el=>el.addEventListener("click",()=>{
    if(!closeArchiveEditorForNavigation())return;
    const target=Number(el.dataset.archivePage);
    if(!Number.isInteger(target)||target<0||target>=vm.pages.length)return;
    state.pageIndex=target;state.pageHistory=[];state.ficheListUi={};render();
  }));
  root.querySelector("[data-archive-back]")?.addEventListener("click",()=>changePeriodView("__archives__"));
  root.querySelector("[data-archive-home]")?.addEventListener("click",()=>{
    if(!closeArchiveEditorForNavigation())return;
    changePeriodView(state.periodConfig?.defaultPeriod||state.periodConfig?.selectable?.[0]?.Periode_Code||"",{home:true});
  });
  bindAnswerTextareas(root);
  root.querySelectorAll("[data-question]").forEach(el=>el.addEventListener("change", onAnswer));
  root.querySelectorAll("[data-multiselect-details]").forEach(el=>{const key=`${el.dataset.multiselectScope||"p"}:${el.dataset.multiselectDetails}`,panel=el.querySelector(".multi-select-panel");if(el.open&&panel){const y=Number(state.multiSelectScroll?.[key]||0);requestAnimationFrame(()=>requestAnimationFrame(()=>{panel.scrollTop=y}))}el.addEventListener("toggle",()=>{if(el.open){state.openMultiSelect=key;const title=el.querySelector("summary span");if(title)title.textContent="Sélectionner des modalités";return;}if(state.openMultiSelect===key)state.openMultiSelect="";const code=el.dataset.multiselectDetails,scope=el.dataset.multiselectScope||"p";if(scope==="p"){const target=el.querySelector(`[data-question="${CSS.escape(code)}"]`);if(target)renderPreservingInputFocus(target);else render();}else{const target=el.querySelector(`[data-fiche-question="${CSS.escape(code)}"]`);if(target)renderPreservingInputFocus(target);else render();}})});
  root.querySelectorAll("input[data-question]:not([type=checkbox]):not([type=radio]),textarea[data-question]").forEach(el=>el.addEventListener("input", onAnswer));
  root.querySelectorAll("[data-matrix-question]").forEach(el=>{el.addEventListener("change",onMatrixAnswer);if(el.type==="text"||el.type==="number")el.addEventListener("input",onMatrixAnswer);});
  root.querySelectorAll("[data-clear-matrix-row]").forEach(el=>el.addEventListener("click",clearMatrixRowAnswer));
  updateMatrixTotals(root);
  root.querySelectorAll("[data-clear-question]").forEach(el=>el.addEventListener("click", e=>{
    e.preventDefault();
    e.stopPropagation();
    clearPrincipalAnswer(e.currentTarget.dataset.clearQuestion);
  }));
  root.querySelectorAll("[data-fiche-search]").forEach(el=>el.addEventListener("input",e=>{const code=e.currentTarget.dataset.ficheSearch; state.ficheListUi[code]={...(state.ficheListUi[code]??{}),query:e.currentTarget.value}; render(); const next=root.querySelector(`[data-fiche-search="${CSS.escape(code)}"]`); next?.focus(); if(next) next.setSelectionRange(next.value.length,next.value.length);}));
  root.querySelectorAll("[data-fiche-sort]").forEach(el=>el.addEventListener("change",e=>{const code=e.currentTarget.dataset.ficheSort; state.ficheListUi[code]={...(state.ficheListUi[code]??{}),sort:e.currentTarget.value}; render();}));
  root.querySelectorAll("[data-fiche-filter]").forEach(el=>el.addEventListener("change",e=>{const code=e.currentTarget.dataset.ficheFilter,qc=e.currentTarget.dataset.questionCode; const current=state.ficheListUi[code]??{}; state.ficheListUi[code]={...current,filters:{...(current.filters??{}),[qc]:e.currentTarget.value}}; render();}));
  root.querySelectorAll("[data-fiche-reset]").forEach(el=>el.addEventListener("click",e=>{const code=e.currentTarget.dataset.ficheReset; state.ficheListUi[code]={query:"",sort:state.ficheListUi[code]?.sort??"recent",filters:{}}; render();}));
  root.querySelectorAll("[data-toc-page]").forEach(el=>el.addEventListener("click",async e=>{
    const targetPage=Number(e.currentTarget.dataset.tocPage);
    const targetSection=e.currentTarget.dataset.tocSection||"";const targetIndicator=e.currentTarget.dataset.tocIndicator||"";
    if(!Number.isInteger(targetPage)||targetPage<0||targetPage>=vm.pages.length)return;
    if(targetPage!==state.pageIndex){
      if(state.ficheEditor||state.subFicheEditor){
        if(!closeArchiveEditorForNavigation()){
          if(state.periodConfig?.enabled && state.selectedPeriod && state.periodConfig.periods?.some(p=>String(p.Periode_Code)===String(state.selectedPeriod)))return;
        }
      }
      if(state.periodConfig?.enabled && state.selectedPeriod && closeArchiveEditorForNavigation() &&
        (state.selectedPeriod==="__historique__" || state.periodConfig.periods?.some(p=>String(p.Periode_Code)===String(state.selectedPeriod) &&
          String(p.Statut??"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase()==="cloturee" && !periodEditable(state.periodConfig,state.selectedPeriod)))){
        if(targetPage===0){returnFromReadonlyArchiveHome();return;}
        navigateToPage(vm,targetPage);render();return;
      }
      if(!locked && !state.previewMode){beginActionFeedback(state.principalDirty?"Enregistrement et chargement de la page…":"Chargement de la page…");render();if(!(await savePrincipal())){clearActionFeedback();render();return;}}
      navigateToPage(vm,targetPage);clearActionFeedback();render();
    }
    if(targetIndicator)requestAnimationFrame(()=>document.getElementById(`indicator-${CSS.escape(targetIndicator)}`)?.scrollIntoView({behavior:"smooth",block:"start"}));
    else if(targetSection)requestAnimationFrame(()=>document.getElementById(`section-${CSS.escape(targetSection)}`)?.scrollIntoView({behavior:"smooth",block:"start"}));
    else requestAnimationFrame(()=>root.scrollIntoView({behavior:"smooth",block:"start"}));
  }));
  root.querySelector("[data-validate-toc]")?.addEventListener("click",()=>{if(!locked)finalizeFromToc(vm);});
  root.querySelector("[data-return-toc]")?.addEventListener("click",async()=>{
    if((state.ficheEditor||state.subFicheEditor) && !closeArchiveEditorForNavigation())return;
    if(!locked && !state.previewMode){beginActionFeedback(state.principalDirty?"Enregistrement et retour au sommaire…":"Retour au sommaire…");render();if(!(await savePrincipal())){clearActionFeedback();render();return;}}
    navigateToPage(vm,positionedTocPage);clearActionFeedback();render();
    requestAnimationFrame(()=>root.querySelector(".questionnaire-toc")?.scrollIntoView({behavior:"smooth",block:"start"}));
  });
  root.querySelectorAll("[data-copy-resume]").forEach(el=>el.addEventListener("click",()=>copyResumeLink(false)));
  root.querySelectorAll("[data-export-my-pdf]").forEach(el=>el.addEventListener("click",exportMyPdf));
  root.querySelectorAll("[data-export-my-excel]").forEach(el=>el.addEventListener("click",exportMyExcel));
  root.querySelectorAll("[data-save-quit]").forEach(el=>el.addEventListener("click",()=>saveAndQuit()));
  root.querySelectorAll("[data-add-fiche]").forEach(el=>el.addEventListener("click",e=>{const typeCode=e.currentTarget.dataset.addFiche;if(!periodCanChangeStructure(state.periodConfig,state.selectedPeriod))return;createDraftFiche(state,typeCode);render();scrollToEditor(`[data-fiche-editor="${CSS.escape(typeCode)}"]`)}));
  root.querySelectorAll("[data-indicator-value]").forEach(el=>el.addEventListener("input",e=>{
    const key=e.currentTarget.dataset.indicatorValue;
    const input=e.currentTarget;
    const typeCode=input.dataset.indicatorType,parentId=parentElementIdFromDataset(input.dataset.indicatorParent),index=Number(input.dataset.indicatorIndex);
    const fiche=(state.fiches[typeCode]??[]).filter(f=>String(f.parentElementId)===String(parentId))[index];
    if(!fiche||!key)return;
    const type=findRepeatableType(vm.pages[state.pageIndex]?.repeatableTypes??[],typeCode);
    const cfg=indicatorSubficheConfig(type);
    if(!cfg)return;
    if(String(input.value)===String(fiche.answers?.[cfg.valueCode]??""))delete state.indicatorDrafts[key];
    else state.indicatorDrafts[key]=input.value;
  }));
  root.querySelectorAll("[data-save-indicator]").forEach(el=>el.addEventListener("click",()=>saveCompactIndicator(el.dataset.saveIndicator)));
  root.querySelectorAll("[data-add-subfiche]").forEach(el=>el.addEventListener("click",e=>{const typeCode=e.currentTarget.dataset.addSubfiche,parentId=parentElementIdFromDataset(e.currentTarget.dataset.parentElement);if(!periodCanChangeStructure(state.periodConfig,state.definition.responseElements.find(x=>String(x.id)===String(parentId))?.Periode_Code))return;state.subFicheEditor={typeCode,index:null,parentElementId:parentElementIdFromDataset(e.currentTarget.dataset.parentElement),answers:{}};render();scrollToEditor(`[data-subfiche-editor="${CSS.escape(typeCode)}"]`)}));
  root.querySelectorAll("[data-edit-subfiche]").forEach(el=>el.addEventListener("click",e=>{const typeCode=e.currentTarget.dataset.editSubfiche,parentElementId=parentElementIdFromDataset(e.currentTarget.dataset.parentElement),index=Number(e.currentTarget.dataset.subIndex),list=(state.fiches[typeCode]??[]).filter(f=>String(f.parentElementId)===String(parentElementId));state.subFicheEditor={typeCode,index,parentElementId,answers:{...(list[index]?.answers??{})}};render();scrollToEditor("[data-subfiche-editor]")}));
  root.querySelectorAll("[data-duplicate-subfiche]").forEach(el=>el.addEventListener("click",e=>duplicateRespondentFiche(e.currentTarget.dataset.duplicateSubfiche,Number(e.currentTarget.dataset.subIndex),parentElementIdFromDataset(e.currentTarget.dataset.parentElement))));
  root.querySelectorAll("[data-delete-subfiche]").forEach(el=>el.addEventListener("click",e=>cancelCurrentSubFiche(e.currentTarget.dataset.deleteSubfiche,parentElementIdFromDataset(e.currentTarget.dataset.parentElement),Number(e.currentTarget.dataset.subIndex))));
  root.querySelectorAll("[data-add-fiche-floating]").forEach(floating=>{
    const code=floating.dataset.addFicheFloating;
    const normal=root.querySelector(`[data-add-fiche-normal="${CSS.escape(code)}"]`);
    if(!normal || typeof IntersectionObserver==="undefined") return;
    const observer=new IntersectionObserver(entries=>{floating.classList.toggle("is-visible",!entries[0].isIntersecting);},{threshold:.05});
    observer.observe(normal);
  });
  root.querySelectorAll("[data-edit-fiche]").forEach(el=>el.addEventListener("click",e=>{
    if(Object.keys(state.indicatorDrafts).length){
      if(!globalThis.confirm?.("Des valeurs d’indicateurs ne sont pas enregistrées. Quitter sans les enregistrer ?"))return;
      state.indicatorDrafts={};
    }
    const typeCode=e.currentTarget.dataset.editFiche, index=Number(e.currentTarget.dataset.index);
    state.ficheEditor={typeCode,index,answers:{...(state.fiches[typeCode]?.[index]?.answers ?? {})}}; state.subFicheEditor=null; render(); scrollToEditor(`[data-fiche-editor="${CSS.escape(typeCode)}"]`);
  }));
  root.querySelectorAll("[data-duplicate-fiche]").forEach(el=>el.addEventListener("click",e=>duplicateRespondentFiche(e.currentTarget.dataset.duplicateFiche,Number(e.currentTarget.dataset.index))));
  root.querySelectorAll("[data-copy-archive-fiche]").forEach(el=>el.addEventListener("click",e=>copyArchivedFicheToPeriod(e.currentTarget.dataset.copyArchiveFiche,Number(e.currentTarget.dataset.index))));
  root.querySelectorAll("[data-delete-fiche]").forEach(el=>el.addEventListener("click",e=>cancelCurrentFiche(e.currentTarget.dataset.deleteFiche,Number(e.currentTarget.dataset.index))));
  root.querySelectorAll("[data-fiche-question]").forEach(el=>el.addEventListener("change",onFicheAnswer));
  root.querySelectorAll("input[data-fiche-question]:not([type=checkbox]):not([type=radio]),textarea[data-fiche-question]").forEach(el=>el.addEventListener("input",onFicheAnswer));
  root.querySelectorAll("[data-clear-fiche-question]").forEach(el=>el.addEventListener("pointerdown",e=>{
    const btn=e.currentTarget, isSub=!!btn.closest("[data-subfiche-editor]");
    const ed=isSub?state.subFicheEditor:state.ficheEditor, code=btn.dataset.clearFicheQuestion||"";
    const scope=btn.closest(isSub?"[data-subfiche-editor]":"[data-fiche-editor]");
    const control=scope?.querySelector(`[data-fiche-question="${CSS.escape(code)}"]`);
    debugPush(isSub?"clic_effacer_sous_fiche":"clic_effacer_fiche",{
      question:code,typeEditeur:ed?.typeCode||"",valeurEtatAvant:ed?.answers?.[code]??null,
      valeurDOMAvant:control?.value??null,typeDOM:control?.type??control?.tagName??null,
      optionsDOM:control?.tagName==="SELECT"?[...control.options].map(o=>({value:o.value,label:o.text,selected:o.selected})):[]
    });
  },true));
  root.querySelectorAll("[data-clear-fiche-question]").forEach(el=>el.addEventListener("click",e=>{
    e.preventDefault();
    e.stopPropagation();
    const ed=e.currentTarget.closest("[data-subfiche-editor]")?state.subFicheEditor:state.ficheEditor;
    if(ed) clearFicheAnswer(ed,e.currentTarget.dataset.clearFicheQuestion);
  }));
  root.querySelector("[data-cancel-fiche]")?.addEventListener("click",()=>{
    if(Object.keys(state.indicatorDrafts).length&&!globalThis.confirm?.("Des valeurs d’indicateurs ne sont pas enregistrées. Quitter sans les enregistrer ?"))return;
    state.indicatorDrafts={};state.ficheEditor=null;state.subFicheEditor=null;render();
  });
  root.querySelector("[data-save-fiche]")?.addEventListener("click",()=>saveCurrentFiche());
  root.querySelector("[data-cancel-subfiche]")?.addEventListener("click",()=>{state.subFicheEditor=null;render();scrollToEditor("[data-fiche-editor]")});
  root.querySelector("[data-save-subfiche]")?.addEventListener("click",()=>saveCurrentSubFiche());
  status.querySelector("[data-copy-resume]")?.addEventListener("click",()=>copyResumeLink(false));
  status.querySelector("[data-save-quit]")?.addEventListener("click",()=>saveAndQuit());
  nav.querySelectorAll("[data-export-my-pdf]").forEach(el=>el.addEventListener("click",exportMyPdf));
  nav.querySelectorAll("[data-export-my-excel]").forEach(el=>el.addEventListener("click",exportMyExcel));
  document.querySelector("#prev")?.addEventListener("click",async()=>{
    if(state.periodConfig?.enabled && (state.selectedPeriod==="__historique__" || state.periodConfig.periods?.some(p=>String(p.Periode_Code)===String(state.selectedPeriod) && String(p.Statut??"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase()==="cloturee"))){
      if(!closeArchiveEditorForNavigation())return;
      navigateToPreviousPage(vm);
      if(state.pageIndex===0){returnFromReadonlyArchiveHome();return;}
      render();return;
    }
    if(locked||state.previewMode){navigateToPreviousPage(vm);render();return;}
    beginActionFeedback(state.principalDirty?"Enregistrement et retour à la page précédente…":"Retour à la page précédente…");render();
    if(await savePrincipal()){navigateToPreviousPage(vm);clearActionFeedback();render();}
    else{clearActionFeedback();render();}
  });
  document.querySelector("#next")?.addEventListener("click",()=>{if(locked){if(state.pageIndex<vm.pages.length-1){navigateToPage(vm,state.pageIndex+1);render();}return;}nextPage(vm,page)});

}


// Updating a manually created multi-choice list must not recreate its open panel.
// Rebuilding it resets the panel's position (especially with long lists).
function refreshMultiSelectSummary(target, values) {
  const details=target?.closest?.('[data-multiselect-details]');
  if(!details)return;
  const chosen=new Set((Array.isArray(values)?values:[]).map(String));
  details.querySelectorAll('input[data-multiselect="1"]').forEach(el=>{el.checked=chosen.has(String(el.value));});
  const selected=[...details.querySelectorAll('input[data-multiselect="1"]:checked')];
  const labels=selected.map(el=>el.closest('label')?.querySelector('span')?.textContent?.trim()||el.value);
  const summary=details.querySelector('summary');
  const title=summary?.querySelector('span');
  const count=summary?.querySelector('small');
  if(title)title.textContent=details.open?"Sélectionner des modalités":(labels.length?labels.join(', '):'— Sélectionner —');
  if(count)count.textContent=labels.length?`${labels.length} sélection${labels.length>1?'s':''}`:'';
}

// Keep the selected item visible when a multi-select rerenders because it drives visibility rules.
function renderPreservingMultiSelectPosition(target) {
  const details=target?.closest?.("[data-multiselect-details]");
  const panel=target?.closest?.(".multi-select-panel");
  if (!details || !panel) { renderPreservingInputFocus(target); return; }
  const scope=details.dataset.multiselectScope||"p";
  const code=details.dataset.multiselectDetails;
  const value=target.value;
  const before=details.getBoundingClientRect().top;
  const scroll=panel.scrollTop;
  const selectedOffset=target.getBoundingClientRect().top-panel.getBoundingClientRect().top;
  const isSub=Boolean(target.closest("[data-subfiche-editor]"));
  const key=`${scope}:${code}`;
  state.multiSelectScroll={...(state.multiSelectScroll||{}),[key]:scroll};
  state.openMultiSelect=key;
  render();
  const container=scope==="f"?(document.querySelector(isSub?"[data-subfiche-editor]":"[data-fiche-editor]")||document):document;
  const fresh=[...container.querySelectorAll("[data-multiselect-details]")].find(el=>el.dataset.multiselectDetails===code && (el.dataset.multiselectScope||"p")===scope);
  if(!fresh)return;
  const freshPanel=fresh.querySelector(".multi-select-panel");
  if(freshPanel){freshPanel.scrollTop=scroll; freshPanel.style.overflowAnchor="none";}
  const delta=fresh.getBoundingClientRect().top-before;
  if(Math.abs(delta)>1)window.scrollBy(0,delta);
  const checkbox=[...(freshPanel?.querySelectorAll('input[data-multiselect="1"]')||[])].find(el=>el.value===value);
  checkbox?.focus({preventScroll:true});
  requestAnimationFrame(()=>{
    if(freshPanel){freshPanel.scrollTop=scroll;const drift=checkbox?checkbox.getBoundingClientRect().top-freshPanel.getBoundingClientRect().top-selectedOffset:0;if(Math.abs(drift)>1)freshPanel.scrollTop+=drift;}
    const adjustment=fresh.getBoundingClientRect().top-before;
    if(Math.abs(adjustment)>1)window.scrollBy(0,adjustment);
  });
}

function renderPreservingInputFocus(target) {
  const questionCode=target?.dataset?.ficheQuestion ?? target?.dataset?.question;
  if (!questionCode) { render(); return; }
  const isFiche=Boolean(target?.dataset?.ficheQuestion);
  const inSubFiche=Boolean(target?.closest?.("[data-subfiche-editor]"));
  const start=typeof target.selectionStart==="number" ? target.selectionStart : null;
  const end=typeof target.selectionEnd==="number" ? target.selectionEnd : null;
  render();
  let scope=document;
  if (isFiche) scope=document.querySelector(inSubFiche ? "[data-subfiche-editor]" : "[data-fiche-editor]") ?? document;
  const attr=isFiche ? "data-fiche-question" : "data-question";
  const next=scope.querySelector(`[${attr}="${CSS.escape(questionCode)}"]`);
  if (!next) return;
  next.focus({preventScroll:true});
  if (start!==null && typeof next.setSelectionRange==="function") {
    try { next.setSelectionRange(start,end ?? start); } catch (_) {}
  }
}

function emptyAnswerForQuestion(code){
  const q=(state.definition?.questions??[]).find(x=>String(codeOf(x.Question_Code))===String(code));
  return (controlKind(q)==="checkbox"||isMultiSelectList(q)) ? [] : "";
}

function clearRenderedAnswer(scope,attr,code){
  const controls=[...(scope??document).querySelectorAll(`[${attr}="${CSS.escape(code)}"]`)];
  for(const el of controls){
    if(el.type==="checkbox"||el.type==="radio")el.checked=false;
    else el.value="";
  }
}
function clearPrincipalAnswer(code){
  if(!code)return;
  state.principalDirty=true;
  const before=state.answers[code];
  clearRenderedAnswer(document,"data-question",code);
  state.answers[code]=emptyAnswerForQuestion(code);
  sanitizeDependentAnswers(state.definition,state.answers);
  debugPush("effacement_question_normale",{question:code,avant:before,apres:state.answers[code]});
  render();
}

function clearFicheAnswer(editor,code){
  if(!editor||!code)return;
  const isSub=editor===state.subFicheEditor;
  const scopeSelector=isSub?"[data-subfiche-editor]":"[data-fiche-editor]";
  const scope=document.querySelector(scopeSelector)??document;

  // Fiches and sub-fiches keep their answers in a draft editor, separate from
  // state.answers. Clear both the rendered control and that draft before the
  // dependency pass so a full render cannot restore the previous selection.
  const before=editor.answers[code];
  clearRenderedAnswer(scope,"data-fiche-question",code);
  editor.answers[code]=emptyAnswerForQuestion(code);

  const combined={...state.answers,...(state.ficheEditor?.answers??{}),...editor.answers};
  sanitizeDependentAnswers(state.definition,combined);
  for(const key of Object.keys(editor.answers)){
    editor.answers[key]=combined[key] ?? emptyAnswerForQuestion(key);
  }
  // The cleared question is authoritative even when the same Question_Code is
  // present in another draft context.
  editor.answers[code]=emptyAnswerForQuestion(code);
  debugPush(isSub?"effacement_sous_fiche":"effacement_fiche",{question:code,avant:before,apres:editor.answers[code],typeEditeur:editor.typeCode||""});

  render();
  // Re-apply the empty value to the newly rendered editor. This is harmless
  // for radio/checkbox and makes select clearing deterministic after rerender.
  requestAnimationFrame(()=>{
    const freshScope=document.querySelector(scopeSelector);
    if(freshScope){
      clearRenderedAnswer(freshScope,"data-fiche-question",code);
      const control=freshScope.querySelector(`[data-fiche-question="${CSS.escape(code)}"]`);
      debugPush(isSub?"apres_rendu_sous_fiche":"apres_rendu_fiche",{question:code,valeurEtat:editor.answers[code],valeurDOM:control?.value??null,typeDOM:control?.type??control?.tagName??null});
    }
  });
}

function onFicheAnswer(e) {
  const editor=e.target.closest("[data-subfiche-editor]") ? state.subFicheEditor : state.ficheEditor;
  if (!editor) return;
  const code=e.target.dataset.ficheQuestion;
  if (!code) return;
  if(e.target.type==="checkbox"){
    if(e.target.dataset.multiselect==="1"){const key=`f:${code}`,panel=e.target.closest(".multi-select-panel");state.openMultiSelect=key;state.multiSelectScroll={...(state.multiSelectScroll||{}),[key]:panel?.scrollTop||0};}
    let selected=[...(Array.isArray(editor.answers[code])?editor.answers[code]:[])].map(String);
    if(e.target.checked){if(e.target.dataset.exclusive==="1")selected=[String(e.target.value)];else{selected=selected.filter(v=>document.querySelector(`[data-fiche-question="${CSS.escape(code)}"][value="${CSS.escape(v)}"]`)?.dataset.exclusive!=="1");if(!selected.includes(String(e.target.value)))selected.push(String(e.target.value));}}
    else selected=selected.filter(v=>v!==String(e.target.value));
    editor.answers[code]=selected;
  } else editor.answers[code]=e.target.value;
  const combined={...state.answers,...(state.ficheEditor?.answers??{}),...editor.answers};
  sanitizeDependentAnswers(state.definition,combined);
  for (const key of Object.keys(editor.answers)) editor.answers[key]=combined[key] ?? "";
  for(const target of state.definition.questions||[]){let cfg;try{cfg=JSON.parse(String(target.Controle_coherence_JSON||"{}"))}catch{continue}if(!cfg?.enabled||cfg.source!==code||cfg.level!=="warning")continue;const targetCode=codeOf(target.Question_Code),node=document.querySelector(`[data-error="${CSS.escape(targetCode)}"]`);if(node){const currentIssue=coherenceResult(target,state.answers[targetCode],state.answers);node.textContent=currentIssue?.message||"";node.dataset.coherenceLevel=currentIssue?.level||"";}}
  const drivesFilter=(state.definition.choiceFilters ?? []).some(f=>String(f.Source ?? "Question")==="Question" && resolveRefCode(f.Question_source_Code,state.definition.questions,"Question_Code")===code);
  const isMultiSelect=e.target.dataset.multiselect==="1";
  const needsRender=e.target.type==="radio" || (e.target.type==="checkbox"&&!isMultiSelect) || state.definition.rules.some(r=>codeOf(r.Question_source_Code)===code) || drivesFilter;
  if(isMultiSelect){if(needsRender)renderPreservingMultiSelectPosition(e.target);else refreshMultiSelectSummary(e.target,editor.answers[code]);}
  else if(needsRender)renderPreservingInputFocus(e.target);
}
export function collectFicheAnswers(root, currentAnswers={}) {
  const answers={...currentAnswers};
  if (!root?.querySelectorAll) return answers;
  const controls=[...root.querySelectorAll("[data-fiche-question]")];
  const codes=new Set(controls.map(el=>el.dataset?.ficheQuestion).filter(Boolean));
  for (const code of codes) {
    const group=controls.filter(el=>el.dataset?.ficheQuestion===code);
    const checkboxes=group.filter(el=>el.type==="checkbox");
    const radio=group.find(el=>el.type==="radio" && el.checked);
    const nonChoice=group.find(el=>el.type!=="radio" && el.type!=="checkbox");
    if(checkboxes.length) answers[code]=checkboxes.filter(el=>el.checked).map(el=>el.value);
    else if (radio) answers[code]=radio.value;
    else if (nonChoice) answers[code]=nonChoice.value;
    else if (group.some(el=>el.type==="radio")) answers[code]="";
  }
  return answers;
}

async function saveCurrentFiche() {
  if (!state.ficheEditor) return;
  if(Object.keys(state.indicatorDrafts).length){showSaveError(new Error("Enregistrez les valeurs d’indicateurs modifiées avant d’enregistrer la fiche."));return;}
  if (state.subFicheEditor) { showSaveError(new Error("Enregistrez ou annulez la sous-fiche en cours avant d’enregistrer la fiche.")); return; }
  // Read the rendered controls once more at save time. This makes radio/select
  // persistence independent from change/input event timing and re-renders.
  state.ficheEditor.answers=collectFicheAnswers(document.querySelector("[data-fiche-editor]"),state.ficheEditor.answers);
  state.saveError="";
  const vm=buildViewModel(state.definition,state.answers);
  const page=vm.pages[state.pageIndex];
  const type=findRepeatableType(page?.repeatableTypes ?? [],state.ficheEditor.typeCode);
  if (!type) return;
  const errors=validateFiche(type,state.definition,state.ficheEditor.answers,state.answers);
  document.querySelectorAll("[data-fiche-field]").forEach(x=>x.classList.remove("invalid"));
  document.querySelectorAll("[data-fiche-error]").forEach(x=>x.textContent="");
  for (const [code,msg] of Object.entries(errors)) {
    document.querySelector(`[data-fiche-field="${CSS.escape(code)}"]`)?.classList.add("invalid");
    const node=document.querySelector(`[data-fiche-error="${CSS.escape(code)}"]`);
    if(node) node.textContent=msg;
  }
  if (Object.keys(errors).length) {
    const summary=document.querySelector("[data-fiche-validation-summary]");
    if(summary){const count=Object.keys(errors).length;summary.textContent=count===1?"1 réponse obligatoire ou invalide est à corriger dans cette fiche.":`${count} réponses obligatoires ou invalides sont à corriger dans cette fiche.`;summary.hidden=false;}
    const firstInvalid=document.querySelector("[data-fiche-editor] .field.invalid, [data-fiche-editor] [data-fiche-field].invalid");
    firstInvalid?.scrollIntoView?.({behavior:"smooth",block:"center"});
    firstInvalid?.querySelector?.("input,select,textarea")?.focus?.({preventScroll:true});
    return;
  }
  const keepOpenForSubFiches=(type.children??[]).length>0;
  const savedIndex=state.ficheEditor.index;
  const savedAnswers={...state.ficheEditor.answers};
  if(state.previewMode){
    const saved=saveDraftFiche(state);
    if(keepOpenForSubFiches && saved){
      const list=state.fiches[type.code]??[];
      const index=savedIndex==null?list.indexOf(saved):savedIndex;
      state.ficheEditor={typeCode:type.code,index,answers:{...(list[index]?.answers??savedAnswers)}};
    }
    render();
    if(keepOpenForSubFiches) scrollToEditor(`[data-fiche-editor="${CSS.escape(type.code)}"] .subfiches`);
    return;
  }
  try {
    beginActionFeedback("Enregistrement de la fiche…");state.saving=true; render();
    const beforeCount=(state.fiches[type.code]??[]).length;
    await persistFiche(type,state.ficheEditor);
    if(keepOpenForSubFiches){
      const list=state.fiches[type.code]??[];
      const index=savedIndex==null?Math.min(beforeCount,list.length-1):savedIndex;
      state.ficheEditor={typeCode:type.code,index,answers:{...(list[index]?.answers??savedAnswers)}};
    }else{
      state.ficheEditor=null;
    }
    state.saving=false; showActionSuccess("Fiche enregistrée");
    if(keepOpenForSubFiches) scrollToEditor(`[data-fiche-editor="${CSS.escape(type.code)}"] .subfiches`);
  } catch(e) { state.saving=false; clearActionFeedback();showSaveError(e); render(); }
}

async function saveCompactIndicator(key){
  if(state.saving||!key)return;
  const input=[...document.querySelectorAll("[data-indicator-value]")].find(el=>el.dataset.indicatorValue===key);
  if(!input||input.disabled)return;
  const typeCode=input.dataset.indicatorType,parentId=parentElementIdFromDataset(input.dataset.indicatorParent),index=Number(input.dataset.indicatorIndex);
  const vm=buildViewModel(state.definition,state.answers),page=vm.pages[state.pageIndex];
  const type=findRepeatableType(page?.repeatableTypes??[],typeCode);
  const cfg=indicatorSubficheConfig(type);
  const list=(state.fiches[typeCode]??[]).filter(f=>String(f.parentElementId)===String(parentId));
  const fiche=list[index],parent=Object.values(state.fiches).flat().find(f=>String(f.elementId)===String(parentId));
  const q=type?.questions.find(x=>codeOf(x.Question_Code)===cfg?.valueCode);
  const row=document.querySelectorAll("[data-indicator-entry]");
  const entry=[...row].find(el=>el.dataset.indicatorEntry===key);
  const errorNode=entry?.querySelector("[data-indicator-error]");
  if(errorNode)errorNode.textContent="";
  if(!type||!cfg||!fiche||!parent||!q)return;
  if(responseIsLocked()||parent.readOnlyImport||fiche.readOnlyImport||isTrue(q.Lecture_seule)||isTrue(fiche.readOnlyQuestions?.[cfg.valueCode])||!periodEditable(state.periodConfig,fiche.periodeCode||parent.periodeCode))return;
  // Préserver le libellé et l'unité d'origine : seule la valeur est remplacée.
  const answers=indicatorAnswersForSave(fiche,cfg.valueCode,input.value);
  const errors=validateFiche(type,state.definition,answers,{...state.answers,...(state.ficheEditor?.answers??{})});
  if(Object.keys(errors).length){
    if(errorNode)errorNode.textContent=errors[cfg.valueCode]||"Veuillez compléter les informations obligatoires de cet indicateur.";
    input.focus();return;
  }
  if(state.previewMode){
    fiche.answers=answers;delete state.indicatorDrafts[key];showActionSuccess("Valeur de l’indicateur enregistrée (aperçu)");return;
  }
  try{
    state.saving=true;beginActionFeedback("Enregistrement de l’indicateur…");
    await persistFiche(type,{typeCode,index,parentElementId:parentId,answers},null,{questionCodes:[cfg.valueCode]});
    delete state.indicatorDrafts[key];state.saving=false;
    showActionSuccess("Indicateur enregistré");
  }catch(error){
    state.saving=false;clearActionFeedback();showSaveError(error);render();
  }
}

async function saveCurrentSubFiche() {
  if (!state.subFicheEditor) return;
  const editor=state.subFicheEditor;
  const root=document.querySelector("[data-subfiche-editor]");
  editor.answers=collectFicheAnswers(root,editor.answers);
  const vm=buildViewModel(state.definition,state.answers);
  const page=vm.pages[state.pageIndex];
  const type=findRepeatableType(page?.repeatableTypes ?? [],editor.typeCode);
  if (!type) return;
  const parentAnswers=state.ficheEditor?.answers ?? {};
  if(!ficheTypeVisible(type,state.definition,{...state.answers,...parentAnswers})) {showSaveError(new Error("Cette sous-fiche est actuellement masquée par sa condition d’affichage."));return;}
  const errors=validateFiche(type,state.definition,editor.answers,{...state.answers,...parentAnswers});
  root?.querySelectorAll("[data-fiche-field]").forEach(x=>x.classList.remove("invalid"));
  root?.querySelectorAll("[data-fiche-error]").forEach(x=>x.textContent="");
  for (const [code,msg] of Object.entries(errors)) {
    root?.querySelector(`[data-fiche-field="${CSS.escape(code)}"]`)?.classList.add("invalid");
    const node=root?.querySelector(`[data-fiche-error="${CSS.escape(code)}"]`); if(node) node.textContent=msg;
  }
  if (Object.keys(errors).length) {
    const summary=root?.querySelector("[data-subfiche-validation-summary]");
    if(summary){const count=Object.keys(errors).length;summary.textContent=count===1?"1 réponse obligatoire ou invalide est à corriger dans cette sous-fiche.":`${count} réponses obligatoires ou invalides sont à corriger dans cette sous-fiche.`;summary.hidden=false;}
    const firstInvalid=root?.querySelector(".field.invalid, [data-fiche-field].invalid");
    firstInvalid?.scrollIntoView?.({behavior:"smooth",block:"center"});
    firstInvalid?.querySelector?.("input,select,textarea")?.focus?.({preventScroll:true});
    return;
  }
  if(state.previewMode){
    const list=state.fiches[editor.typeCode]??=[];
    const scoped=list.filter(f=>String(f.parentElementId??"")===String(editor.parentElementId??""));
    const saved={answers:{...editor.answers},parentElementId:editor.parentElementId,elementId:`preview-sub-${Date.now()}`};
    if(editor.index==null)list.push(saved);else{const old=scoped[editor.index],idx=list.indexOf(old);if(idx>=0)list[idx]=saved;}
    state.subFicheEditor=null;render();return;
  }
  try {
    beginActionFeedback("Enregistrement de la sous-fiche…");state.saving=true; render();
    await persistFiche(type,editor);
    state.subFicheEditor=null; state.saving=false; showActionSuccess("Sous-fiche enregistrée"); scrollToEditor(`[data-subfiche-group="${CSS.escape(editor.typeCode)}"]`);
  } catch(e) { state.saving=false; clearActionFeedback();showSaveError(e); render(); }
}

function clearMatrixRowAnswer(e){
  e.preventDefault();
  const btn=e.currentTarget, qc=btn.dataset.clearMatrixQuestion, rc=btn.dataset.clearMatrixRow;
  if(!qc||!rc)return;
  const q=(state.definition?.questions??[]).find(x=>codeOf(x.Question_Code)===qc);
  if(matrixKind(q)!=="radio"||isTrue(q.Lecture_seule)||responseIsLocked())return;
  const isFiche=btn.dataset.clearMatrixFiche==="1";
  const editor=isFiche?(btn.closest("[data-subfiche-editor]")?state.subFicheEditor:state.ficheEditor):null;
  if(isFiche&&!editor)return;
  if(!isFiche&&isTrue(state.principalReadOnlyQuestions?.[qc]))return;
  const row=btn.closest("tr");
  const radios=[...(row?.querySelectorAll('input[type="radio"][data-matrix-question]')??[])];
  if(!radios.length||radios.every(r=>r.disabled))return;
  const answers=isFiche?editor.answers:state.answers;
  answers[qc]??={};
  answers[qc][rc]="";
  radios.filter(r=>!r.disabled).forEach(r=>{r.checked=false;});
  if(!isFiche)state.principalDirty=true;
  // L'effacement d'une ligne utilisée dans une condition doit aussi masquer
  // immédiatement les questions dépendantes.
  const usedInCondition=(state.definition?.rules??[]).some(r=>codeOf(r.Question_source_Code)===rc);
  if(usedInCondition)render();
}

function onMatrixAnswer(e){
  const el=e.target,qc=el.dataset.matrixQuestion,rc=el.dataset.matrixRow,cc=el.dataset.matrixCol;if(!qc||!rc||!cc)return;
  const configured=(state.definition.questions??[]).find(q=>codeOf(q.Question_Code)===qc);if(configured&&columnIsProtected(configured,cc))return;
  if(!el.dataset.matrixFiche)state.principalDirty=true;
  const target=el.dataset.matrixFiche?(el.closest("[data-subfiche-editor]")?state.subFicheEditor:state.ficheEditor):null;
  const answers=target?target.answers:state.answers; answers[qc]??={};
  const kind=matrixKind((state.definition.questions??[]).find(q=>codeOf(q.Question_Code)===qc));
  if(kind==="radio")answers[qc][rc]=el.checked?cc:"";
  else if(kind==="checkbox"){let arr=Array.isArray(answers[qc][rc])?[...answers[qc][rc]].map(String):[];if(el.checked){if(el.dataset.exclusive==="1")arr=[cc];else{arr=arr.filter(v=>{const x=el.closest('[data-matrix]')?.querySelector(`[data-matrix-row="${CSS.escape(rc)}"][data-matrix-col="${CSS.escape(v)}"]`);return x?.dataset.exclusive!=="1"});if(!arr.includes(cc))arr.push(cc);}}else arr=arr.filter(v=>v!==cc);answers[qc][rc]=arr; if(el.checked&&el.dataset.exclusive==="1"){el.closest('tr')?.querySelectorAll('input[type="checkbox"]').forEach(x=>{if(x!==el)x.checked=false;});}else if(el.checked){el.closest('tr')?.querySelectorAll('input[type="checkbox"][data-exclusive="1"]').forEach(x=>x.checked=false);}}
  else {answers[qc][rc]??={};answers[qc][rc][cc]=el.value;updateMatrixTotals(el.closest('[data-matrix]')??document);}
  // Une ligne de matrice peut être utilisée comme source de condition.
  // Sans nouveau rendu, une question masquée ne devient jamais visible.
  // Pour les saisies texte/nombre, on attend l'événement change afin de ne pas
  // détruire le champ actif à chaque frappe.
  const drivesCondition=(state.definition?.rules??[]).some(r=>codeOf(r.Question_source_Code)===rc);
  if(drivesCondition && (e.type==='change' || ['radio','checkbox'].includes(kind))) render();
}

function collectPrincipalMatrixAnswers(root=document, answers=state.answers){
  root.querySelectorAll('[data-matrix-question]:not([data-matrix-fiche="1"])').forEach(el=>{
    const qc=el.dataset.matrixQuestion, rc=el.dataset.matrixRow, cc=el.dataset.matrixCol;
    if(!qc||!rc||!cc) return;
    const currentQuestion=(state.definition.questions??[]).find(q=>codeOf(q.Question_Code)===qc);
    if(currentQuestion&&columnIsProtected(currentQuestion,cc))return;
    answers[qc]??={};
    const q=(state.definition.questions??[]).find(x=>codeOf(x.Question_Code)===qc);
    const kind=matrixKind(q);
    if(kind==="radio"){
      if(el.checked) answers[qc][rc]=cc;
      else if(answers[qc][rc]===undefined) answers[qc][rc]="";
    } else if(kind==="checkbox"){
      const checked=[...root.querySelectorAll(`[data-matrix-question="${CSS.escape(qc)}"][data-matrix-row="${CSS.escape(rc)}"][type="checkbox"]:checked`)].map(x=>x.dataset.matrixCol);
      answers[qc][rc]=checked;
    } else {
      answers[qc][rc]??={};
      answers[qc][rc][cc]=el.value;
    }
  });
  return answers;
}

function onAnswer(e) {
  const code=e.target.dataset.question;
  if (!code) return;
  state.principalDirty=true;
  if(e.target.type==="checkbox"){
    if(e.target.dataset.multiselect==="1"){const key=`p:${code}`,panel=e.target.closest(".multi-select-panel");state.openMultiSelect=key;state.multiSelectScroll={...(state.multiSelectScroll||{}),[key]:panel?.scrollTop||0};}
    let selected=[...(Array.isArray(state.answers[code])?state.answers[code]:[])].map(String);
    if(e.target.checked){if(e.target.dataset.exclusive==="1")selected=[String(e.target.value)];else{selected=selected.filter(v=>document.querySelector(`[data-question="${CSS.escape(code)}"][value="${CSS.escape(v)}"]`)?.dataset.exclusive!=="1");if(!selected.includes(String(e.target.value)))selected.push(String(e.target.value));}}
    else selected=selected.filter(v=>v!==String(e.target.value));
    state.answers[code]=selected;
  } else state.answers[code]=e.target.value;
  sanitizeDependentAnswers(state.definition,state.answers);
  const current=(state.definition.questions||[]).find(q=>String(codeOf(q.Question_Code))===String(code));
  const issue=current?coherenceResult(current,state.answers[code],state.answers):null;
  const msgNode=document.querySelector(`[data-error="${CSS.escape(code)}"]`);
  if(msgNode){msgNode.textContent=issue?.message||"";msgNode.dataset.coherenceLevel=issue?.level||"";}
  const drivesFilter=(state.definition.choiceFilters ?? []).some(f=>String(f.Source ?? "Question")==="Question" && resolveRefCode(f.Question_source_Code,state.definition.questions,"Question_Code")===code);
  const drivesDataTable=(state.definition.questions ?? []).some(q=>isDataTableQuestion(q)&&String(q.TD_Mode||"all")==="personalized"&&String(q.TD_Context_Source||"campaign")==="question"&&String(q.TD_Context_Question||"")===String(code));
  const isMultiSelect=e.target.dataset.multiselect==="1";
  // Actualiser les badges du sommaire dès qu'une réponse est validée par le contrôle.
  // Sur un champ texte, éviter le rerender à chaque frappe (événement « input »).
  const drivesCompletionBadge=e.type==="change"&&hasCompletionBadges(state.definition);
  const needsRender=e.target.type==="radio" || (e.target.type==="checkbox"&&!isMultiSelect) || state.definition.rules.some(r=>codeOf(r.Question_source_Code)===code) || drivesFilter || drivesDataTable || drivesCompletionBadge;
  if(isMultiSelect){if(needsRender)renderPreservingMultiSelectPosition(e.target);else refreshMultiSelectSummary(e.target,state.answers[code]);}
  else if(needsRender)renderPreservingInputFocus(e.target);
}

export function validateVisiblePage(page, answers={},definition=state.definition??{}) {
  const errors={};
  for (const section of page.sections) for (const q of section.questions) {
    if(isDisplayBlock(q)) continue;
    const code=codeOf(q.Question_Code);
    const error=validateConfiguredQuestion(q,answers[code],definition,answers); if(error)errors[code]=error;
  }
  return errors;
}

// À la validation finale, retrouver le premier champ visible en erreur,
// y compris lorsqu'il est sur une autre page ou dans une famille de fiches.
export function firstWholeResponseError(vm, allErrors={}) {
  const principal=allErrors.principal??{}, fiches=allErrors.fiches??{};
  const ficheEntries=Object.entries(fiches);
  const visitType=(type,pageIndex)=>{
    const code=String(type?.code??"");
    const entry=code?ficheEntries.find(([key])=>key===code||key.startsWith(`${code}:`)||key.startsWith(`${code}@`)):null;
    if(entry){
      const issue=entry[1], message=typeof issue==="string"?issue:Object.values(issue??{}).find(Boolean);
      const indexMatch=entry[0].match(/:(\d+)$/),ficheIndex=indexMatch?Number(indexMatch[1]):null;
      const questionCode=typeof issue==="object"?Object.keys(issue??{})[0]:null;
      const question=(type.questions??[]).find(q=>codeOf(q.Question_Code)===questionCode);
      const questionLabel=question?richTextPlain(first(question,["Libelle","Libellé","Titre"],questionCode)):"";
      const label=ficheIndex===null?String(type.labelPlural||type.labelSingular||"Fiches"):`${type.labelSingular||"Fiche"} n° ${ficheIndex+1}`;
      return {pageIndex,kind:"fiche",typeCode:code,ficheIndex,label,message:`${questionLabel?`« ${questionLabel} » : `:""}${message||"Cette fiche contient des réponses à compléter."}`};
    }
    for(const child of type.children??[]){const result=visitType(child,pageIndex);if(result)return result;}
    return null;
  };
  for(let pageIndex=0;pageIndex<(vm?.pages?.length??0);pageIndex++){
    const page=vm.pages[pageIndex];
    for(const section of page.sections??[])for(const q of section.questions??[]){
      const code=codeOf(q.Question_Code);
      if(Object.hasOwn(principal,code))return {pageIndex,kind:"question",code,label:richTextPlain(first(q,["Libelle","Libellé","Titre"],code)),message:String(principal[code])};
    }
    for(const type of page.repeatableTypes??[]){const result=visitType(type,pageIndex);if(result)return result;}
  }
  return null;
}

// Remplacer le message hors écran par un guidage vers le premier problème.
// Le render est indispensable : sinon le spinner reste visible indéfiniment.
function showWholeResponseValidationErrors(vm,allErrors){
  clearActionFeedback();
  state.saveError="";
  const issue=firstWholeResponseError(vm,allErrors);
  if(issue&&issue.pageIndex!==state.pageIndex)navigateToPage(vm,issue.pageIndex);
  render();
  // Le résumé reste volontairement générique : le numéro automatique
  // d'une fiche peut ne pas correspondre au libellé métier saisi.
  const summary=document.querySelector("[data-page-validation-summary]");
  if(summary){
    summary.textContent="Validation impossible : des données obligatoires restent à renseigner avant de valider le questionnaire.";
    summary.hidden=false;
  }
  let target=null;
  if(issue?.kind==="question"){
    const selector=CSS.escape(issue.code);
    target=document.querySelector(`[data-field="${selector}"]`);
    target?.classList.add("invalid");
    const node=document.querySelector(`[data-error="${selector}"]`);
    if(node)node.textContent=issue.message;
  }else if(issue?.kind==="fiche"){
    const selector=CSS.escape(issue.typeCode);
    // Ne pas afficher issue.message dans le résumé des fiches : il contient
    // parfois le titre d'une question (ex. « ... » : Ce champ est obligatoire).
    // Le message générique placé au niveau de la page suffit.
    const node=document.querySelector(`[data-fiche-count-error="${selector}"]`);
    if(issue.ficheIndex!==null){
      const edit=document.querySelector(`[data-edit-fiche="${selector}"][data-index="${issue.ficheIndex}"]`);
      target=edit?.closest(".fiche-card")||edit||null;
    }
    target=target||node||document.querySelector(`[data-fiche-type="${selector}"]`);
  }
  // Le message générique doit rester visible, même lorsque la première
  // erreur appartient à une fiche repliée ou se trouve plus bas dans la page.
  (summary||target)?.scrollIntoView?.({behavior:"smooth",block:"center"});
}

async function finalizeFromToc(vm) {
  state.statusMessage="";
  if(state.ficheEditor||state.subFicheEditor){showSaveError(new Error("Enregistrez ou annulez la fiche en cours avant de valider le questionnaire."));return;}
  if(!state.previewMode){beginActionFeedback(state.principalDirty?"Enregistrement avant validation…":"Préparation de la validation…");render();if(!await savePrincipal()){clearActionFeedback();render();return;}}
  if(globalValidationForbidden()){
    clearActionFeedback();state.statusMessage="✓ Vos réponses enregistrées sont conservées pour cette période. Aucune validation supplémentaire n’est nécessaire. Vous pourrez revenir les modifier tant que la période reste ouverte.";render();return;
  }
  const allErrors=validateWholeResponse(state.definition,vm,state.answers,fichesForCurrentPeriod(),validateQuestion,visibleFicheQuestions,ficheTypeVisible);
  if(Object.keys(allErrors.principal).length || Object.keys(allErrors.fiches).length){showWholeResponseValidationErrors(vm,allErrors);return;}
  if(state.previewMode){state.saveError="";state.statusMessage="Aperçu : le questionnaire peut être validé — aucune réponse n’a été enregistrée.";render();return;}
  try { beginActionFeedback("Validation du questionnaire…");state.saving=true; render(); await finalizeResponse(); state.saving=false; clearActionFeedback();state.saveError=""; state.validationJustCompleted=true; state.statusMessage=finalValidationMessage(state.definition?.version); render(); showValidationFeedback(); }
  catch(e){state.saving=false;clearActionFeedback();showSaveError(e);render();}
}

async function nextPage(vm,page) {
  state.statusMessage="";
  // En lecture seule, « Accueil » doit fonctionner même si la fiche est affichée.
  // Les archives ouvertes à la modification conservent le contrôle habituel.
  if(state.periodConfig?.enabled && state.selectedPeriod &&
    (state.selectedPeriod==="__historique__" || state.periodConfig.periods?.some(p=>
      String(p.Periode_Code)===String(state.selectedPeriod) &&
      String(p.Statut??"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase()==="cloturee"))){
    if(!closeArchiveEditorForNavigation())return;
    const navMode=String(page.Navigation_apres||"").trim();
    const targetRaw=codeOf(page.Page_cible_Code);
    const targetIndex=navMode==="retour_page"?vm.pages.findIndex(p=>String(p.id)===String(targetRaw)||String(codeOf(p.Page_Code))===String(targetRaw)):-1;
    if(targetIndex===0 || (navMode!=="retour_page" && state.pageIndex===vm.pages.length-1)){
      returnFromReadonlyArchiveHome();return;
    }
    if(targetIndex>0){navigateToPage(vm,targetIndex);render();return;}
    if(state.pageIndex<vm.pages.length-1){navigateToPage(vm,state.pageIndex+1);render();return;}
    returnFromReadonlyArchiveHome();return;
  }
  if(state.ficheEditor||state.subFicheEditor){showSaveError(new Error("Enregistrez ou annulez la fiche en cours avant de continuer."));return;}
  const errors=validateVisiblePage(page,state.answers);
  const ficheErrors=validateFicheCounts(page.repeatableTypes ?? [],state.fiches,state.definition,state.answers);
  document.querySelectorAll(".field").forEach(x=>x.classList.remove("invalid"));
  document.querySelectorAll("[data-error]").forEach(x=>x.textContent="");
  for (const [code,msg] of Object.entries(errors)) {
    document.querySelector(`[data-field="${CSS.escape(code)}"]`)?.classList.add("invalid");
    const node=document.querySelector(`[data-error="${CSS.escape(code)}"]`); if(node) node.textContent=msg;
  }
  for (const [typeCode,msg] of Object.entries(ficheErrors)) {
    const node=document.querySelector(`[data-fiche-count-error="${CSS.escape(typeCode)}"]`);
    if(node) node.textContent=msg;
  }
  if (Object.keys(errors).length || Object.keys(ficheErrors).length) {
    const summary=document.querySelector("[data-page-validation-summary]");
    if(summary){
      const count=Object.keys(errors).length+Object.keys(ficheErrors).length;
      summary.textContent=count===1 ? "1 réponse obligatoire ou invalide est à corriger avant de continuer." : `${count} réponses obligatoires ou invalides sont à corriger avant de continuer.`;
      summary.hidden=false;
    }
    const firstInvalid=document.querySelector(".field.invalid, [data-fiche-count-error]:not(:empty)");
    firstInvalid?.scrollIntoView?.({behavior:"smooth",block:"center"});
    return;
  }
  if(!state.previewMode){
    beginActionFeedback(state.principalDirty?"Enregistrement et chargement de la page…":"Chargement de la page…");render();
    if(!await savePrincipal()){clearActionFeedback();render();return;}
  }
  const navMode=String(page.Navigation_apres||"").trim();
  if(navMode==="retour_page"){
    const targetRaw=codeOf(page.Page_cible_Code);
    const targetIndex=vm.pages.findIndex(p=>String(p.id)===String(targetRaw)||String(codeOf(p.Page_Code))===String(targetRaw));
    if(targetIndex<0){clearActionFeedback();showSaveError(new Error("La page cible configurée n’est pas visible actuellement."));render();return;}
    navigateToPage(vm,targetIndex);state.saveError="";clearActionFeedback();render();return;
  }
  const mustFinalize=navMode==="validation_finale" || state.pageIndex>=vm.pages.length-1;
  if(!mustFinalize){navigateToPage(vm,state.pageIndex+1);clearActionFeedback();render();return;}
  if(globalValidationForbidden()){
    clearActionFeedback();state.statusMessage="✓ Vos réponses enregistrées sont conservées pour cette période. Vous pouvez revenir les compléter tant que la période reste ouverte.";render();return;
  }
  const allErrors=validateWholeResponse(state.definition,vm,state.answers,fichesForCurrentPeriod(),validateQuestion,visibleFicheQuestions,ficheTypeVisible);
  if(Object.keys(allErrors.principal).length || Object.keys(allErrors.fiches).length){showWholeResponseValidationErrors(vm,allErrors);return;}
  if(state.previewMode){clearActionFeedback();state.saveError="";state.statusMessage="Fin de l’aperçu — aucune réponse n’a été enregistrée.";render();return;}
  try { beginActionFeedback("Validation du questionnaire…");state.saving=true; render(); await finalizeResponse(); state.saving=false; clearActionFeedback();state.saveError=""; state.validationJustCompleted=true; state.statusMessage=finalValidationMessage(state.definition?.version); render(); showValidationFeedback(); }
  catch(e){state.saving=false;clearActionFeedback();showSaveError(e);render();}
}


function requestedParam(name){
  // Dans un widget Grist, les paramètres du lien répondant peuvent être portés
  // soit par l’URL du widget, soit par l’URL Grist parente (document.referrer).
  // Lire les deux évite de dépendre des droits de l’utilisateur connecté.
  for(const raw of [globalThis.location?.href, globalThis.document?.referrer]){
    if(!raw)continue;
    try{const value=String(new URL(raw, "http://local/").searchParams.get(name)||"").trim();if(value)return value}catch{}
  }
  return "";
}
function resumeStorage(){try{return globalThis.sessionStorage}catch{return null}}
function pendingUniqueResumeToken(){
  const issued=getIssuedResume(resumeStorage());
  const access=requestedParam("Acces_");
  // Un jeton préparé pour une autre campagne ne doit pas servir de reprise.
  return issued && (!access || issued.access===access) ? issued.token : "";
}
function setPendingUniqueResumeToken(token,access=""){
  const storage=resumeStorage();
  if(!token){clearIssuedResume(storage);return true;}
  return issueResume(storage,String(token),String(access));
}
function requestedResumeToken(){return requestedParam("Reprise_")||requestedParam("Reprise")||pendingUniqueResumeToken()}
function accessibleResponse(def){
  const rows=(def.responses??[]).filter(r=>!isTrue(r.Supprime_logiquement));
  const resume=requestedResumeToken();
  // Une reprise explicite est une identité : ne jamais se rabattre sur une autre
  // réponse visible à cause d'un compte Grist connecté ou de sa session.
  if(resume)return findResponseByResumeToken(rows,resume);
  const requested=requestedParam("Reponse_");
  if(requested){const match=rows.find(r=>String(r.id)===requested||String(codeOf(r.Reponse_Code))===requested);if(match)return match;}
  // Acces_ n’est pas toujours exposé à l’iframe du widget Grist (notamment
  // lorsqu’un OWNER est connecté). Les ACL de CAMPAGNES filtrent alors déjà
  // la définition à la campagne autorisée : son Jeton_acces devient la clé
  // collective de reprise.
  let access=requestedParam("Acces_");
  let campaign=null;
  if(access) campaign=(def.campaigns??[]).find(c=>String(c.Jeton_acces??"").trim()===access)??null;
  if(!campaign && (def.campaigns??[]).length===1) campaign=def.campaigns[0];
  if(!access && campaign) access=String(campaign.Jeton_acces??"").trim();
  if(access && !isUniqueLinkCampaign(campaign)){
    const matches=rows.filter(r=>{
      if(String(r.Jeton_acces_ACL||"").trim()!==access)return false;
      if(!campaign)return true;
      const raw=codeOf(r.Campagne_Code);
      return String(raw)===String(campaign.id)||String(raw)===String(codeOf(campaign.Campagne_Code));
    }).sort((a,b)=>{
      const date=r=>Number(r.Date_modification??r.Modifie_le??r.Date_creation??r.Cree_le??0)||0;
      return date(b)-date(a)||Number(b.Revision||0)-Number(a.Revision||0)||Number(b.id||0)-Number(a.id||0);
    });
    if(matches.length)return matches[0];
  }
  // A public LIEN_UNIQUE must never adopt another response merely because it is
  // the only row visible to an OWNER. Only Reprise_/Reponse_ may resume it.
  if(isUniqueLinkCampaign(campaign))return null;
  return rows.length===1 ? rows[0] : null;
}
function resumeNotice(){
  if(!state.response?.Jeton_reprise)return "";
  // Le lien personnalisé permet de retrouver directement la réponse : aucune action de reprise nécessaire.
  let campaign;try{campaign=selectedCampaign()}catch{return ""}
  if(!isUniqueLinkCampaign(campaign))return "";
  // Le bouton de copie est déjà affiché une seule fois dans la barre d'outils.
  if(responseIsLocked())return `<div class="resume-notice"><strong>Votre réponse est validée et enregistrée.</strong></div>`;
  return `<div class="resume-notice"><strong>Votre réponse est enregistrée.</strong><p>Conservez votre lien de reprise personnel pour revenir sur vos réponses. Utilisez le bouton « Copier mon lien de reprise » en haut du questionnaire.</p></div>`;
}
export function campaignResumeBaseUrl(campaign, referrer="") {
  const configured=String(campaign?.URL_reprise ?? campaign?.Url_reprise ?? campaign?.URL_page_Grist ?? "").trim();
  if(configured) return configured;
  const fallback=String(referrer??"").trim();
  if(fallback && /(?:\/o\/docs\/|\/doc\/)/.test((()=>{try{return new URL(fallback).pathname}catch{return ""}})())) return fallback;
  throw new Error("Adresse Grist de reprise non configurée pour cette campagne.");
}
function currentResumeUrl(){const campaign=selectedCampaign();return buildResumeUrl(campaignResumeBaseUrl(campaign,document.referrer),campaign.Jeton_acces,state.response?.Jeton_reprise);}
async function copyText(text){
  if(globalThis.navigator?.clipboard?.writeText){await navigator.clipboard.writeText(text);return;}
  const area=document.createElement("textarea");area.value=text;area.setAttribute("readonly","");area.style.position="fixed";area.style.opacity="0";document.body.appendChild(area);area.select();const ok=document.execCommand?.("copy");area.remove();if(!ok)throw new Error("La copie automatique du lien a échoué.");
}
function temporaryButtonFeedback(selector,label,delay=2200){
  document.querySelectorAll(selector).forEach(button=>{
    const original=button.textContent;
    button.textContent=label;
    button.disabled=true;
    globalThis.setTimeout?.(()=>{if(button.isConnected){button.textContent=original;button.disabled=false;}},delay);
  });
}
async function copyResumeLink(afterSave=false){
  try{
    const url=currentResumeUrl();
    await copyText(url);
    state.saveError="";
    temporaryButtonFeedback("[data-copy-resume]","✓ Lien copié");
    if(afterSave) temporaryButtonFeedback("[data-save-quit]","✓ Réponse enregistrée");
  }catch(e){showSaveError(e);}
}
async function saveAndQuit(){
  if(state.ficheEditor||state.subFicheEditor){showSaveError(new Error("Enregistrez ou annulez la fiche en cours avant d’enregistrer."));return;}
  beginActionFeedback("Enregistrement du questionnaire…");render();
  if(await savePrincipal()){showActionSuccess("Questionnaire enregistré");temporaryButtonFeedback("[data-save-quit]","✓ Réponse enregistrée");}
  else{clearActionFeedback();render();}
}
function uniqueCode(prefix){return `${prefix}_${globalThis.crypto?.randomUUID?.() ?? `${Date.now()}_${Math.random().toString(36).slice(2)}`}`;}
function rowIdByCode(rows,col,code){return (rows??[]).find(r=>codeOf(r[col])===codeOf(code))?.id ?? null;}
async function refreshPersistenceRows(){for(const [key,table] of [["responses","REPONSES"],["responseElements","ELEMENTS_REPONSE"],["responseValues","VALEURS_REPONSE"],["responseSelections","SELECTIONS_REPONSE"]]) state.definition[key]=rowsFromTable(await grist.docApi.fetchTable(table));}
function creationAclKey(){return selectedCampaign().Jeton_acces ?? "";}
function selectedCampaign(){const cs=state.definition.campaigns??[]; /* The URL access token is authoritative for personalized links; ACL still controls which rows are readable. */ const access=requestedParam("Acces_");let c=null;if(access)c=cs.find(x=>String(x.Jeton_acces??"").trim()===access)||null;const requested=requestedParam("Campagne_");if(!c&&requested)c=cs.find(x=>String(x.id)===requested||String(codeOf(x.Campagne_Code))===requested)||null;const candidate=state.selectedRecord?.Campagne_Code;if(!c&&candidate!=null){const raw=codeOf(candidate);c=cs.find(x=>String(x.id)===raw||codeOf(x.Campagne_Code)===raw)||null;}if(!c&&cs.length===1)c=cs[0];if(!c)throw new Error("Impossible d’identifier la campagne de réponse. Sélectionnez une campagne unique pour ce questionnaire.");const gate=campaignAccessState(c);if(!gate.allowed&&!state.previewMode)throw new Error(gate.message);return c;}
async function ensureResponse(){
  if(state.response&&state.principalElement && (principalPeriodScope()===null || String(state.principalElement.Periode_Code??"")===principalPeriodScope()))return;
  const campaign=selectedCampaign(), vc=state.definition.version.id;
  /* Re-read persistence immediately before creation. With a personalized access link,
     the access token is the collective response key: reuse an existing readable
     response instead of creating another one. ACLs remain authoritative. */
  if(!state.response){
    await refreshPersistenceRows();
    const existing=accessibleResponse(state.definition);
    if(existing) state.response=existing;
  }
  if(!state.response){
    const unique=isUniqueLinkCampaign(campaign), resume=unique?requestedResumeToken():"";
    if(unique){
      // Une reprise inconnue n'est PAS une demande de création de réponse.
      // Seul le jeton privé émis dans cette session pour un nouveau répondant
      // permet une création unique. Le marquer AVANT l'écriture protège aussi
      // des erreurs réseau ambiguës et des doublons après actualisation.
      const issued=getIssuedResume(resumeStorage());
      if(!canCreateFromUniqueLink({issued,access:campaign.Jeton_acces,resume}))throw new Error(unavailableResumeMessage);
      if(!claimResumeCreation(resumeStorage(),campaign.Jeton_acces,resume))throw new Error(unavailableResumeMessage);
    }
    const code=uniqueCode("REP");
    const now=Date.now()/1000,fields={Reponse_Code:code,Campagne_Code:campaign.id,Version_Code:vc,Statut:"Brouillon",Revision:1,Supprime_logiquement:false,Jeton_reprise:resume||generateResumeToken(),Jeton_acces_ACL:campaign.Jeton_acces,Date_creation:now,Date_modification:now};
    await grist.docApi.applyUserActions([["AddRecord","REPONSES",null,fields]]);
    await refreshPersistenceRows();
    state.response=state.definition.responses.find(r=>codeOf(r.Reponse_Code)===codeOf(code))??null;
    if(!state.response)throw new Error(unreadableCreationMessage);
    if(unique)setPendingUniqueResumeToken("");
  }
  const scope=principalPeriodScope();
  if(scope==="__aucune_periode__"|| (scope!==null && scope!=="" && !periodEditable(state.periodConfig,scope))){
    throw new Error("Sélectionnez une période autorisée avant d'enregistrer les questions générales.");
  }
  let principal=state.definition.responseElements.find(e=>String(e.Reponse_Code)===String(state.response.id)&&String(e.Type_element??"").toLowerCase()==="principal"&&!isTrue(e.Supprime_logiquement) && (scope===null? !String(e.Periode_Code??""):String(e.Periode_Code??"")===scope));
  if(!principal){
    const ec=uniqueCode("ELT"),fields={Element_Code:ec,Reponse_Code:state.response.id,Type_element:"Principal",Statut:"Brouillon",Ordre:0,Revision:1,Supprime_logiquement:false,Cle_creation_ACL:creationAclKey()};
    if(scope)fields.Periode_Code=scope;
    await grist.docApi.applyUserActions([["AddRecord","ELEMENTS_REPONSE",null,fields]]);
    await refreshPersistenceRows();
    principal=state.definition.responseElements.find(e=>codeOf(e.Element_Code)===codeOf(ec))??null;
  }
  if(!principal)throw new Error("L’élément principal a été créé mais n’est pas relisible dans cette session Grist.");
  state.principalElement=principal;
}
function gristValueFields(question,value){const fields=serializeAnswer(question,value,state.definition);if(fields.Valeur_reference_Code)fields.Valeur_reference_Code=rowIdByCode(state.definition.referentialValues,"ValeurRef_Code",fields.Valeur_reference_Code);if(fields.Valeur_structure_Code)fields.Valeur_structure_Code=rowIdByCode(state.definition.structures,"Structure_Code",fields.Valeur_structure_Code);return fields;}
async function checkResponseRevision(){await refreshPersistenceRows();const fresh=state.definition.responses.find(r=>r.id===state.response?.id);if(state.response&&fresh)assertRevision(state.response.Revision,fresh.Revision);return fresh;}
function isMultiQuestion(q){return controlKind(q)==="checkbox"||isMultiSelectList(q);}
function selectionTarget(q,value){
  const option=optionsFor(q,state.definition,state.answers).find(o=>String(o.value)===String(value));
  if(!option)return null;
  if(option.source==="choice")return {Choix_Code:option.rowId,ValeurRef_Code:null,Structure_Code:null};
  if(option.source==="reference")return {Choix_Code:null,ValeurRef_Code:option.rowId,Structure_Code:null};
  if(option.source==="structure")return {Choix_Code:null,ValeurRef_Code:null,Structure_Code:option.rowId};
  return null;
}

async function writeMatrixAnswer(element,q,answers){
  const qc=codeOf(q.Question_Code),kind=matrixKind(q),rows=matrixRows(q,state.definition),cols=matrixCols(q,state.definition),data=answers?.[qc]??{};
  const existing=state.definition.responseValues.filter(v=>String(v.Element_Code)===String(element.id));const actions=[];
  for(const r of rows){const rc=codeOf(r.Question_Code),rv=data[rc];
    if(kind==="radio"||kind==="checkbox"){
      let valueRow=existing.find(v=>String(v.Question_Code)===String(r.id)&&!v.ColonneMatrice_Code);if(!valueRow){await grist.docApi.applyUserActions([["AddRecord","VALEURS_REPONSE",null,{Valeur_Code:uniqueCode("VAL"),Cle_creation_ACL:creationAclKey(),Element_Code:element.id,Question_Code:r.id,Valeur_texte:null}]]);await refreshPersistenceRows();valueRow=state.definition.responseValues.find(v=>String(v.Element_Code)===String(element.id)&&String(v.Question_Code)===String(r.id)&&!v.ColonneMatrice_Code);}if(!valueRow)continue;
      const previous=(state.definition.responseSelections??[]).filter(x=>String(x.Valeur_Code)===String(valueRow.id));
      const protectedCodes=new Set(cols.filter(c=>c.hidden||c.readOnly).map(c=>String(c.code)));
      const previousProtected=previous.filter(x=>{const col=cols.find(c=>String(c.id)===String(x.Choix_Code));return col&&protectedCodes.has(String(col.code))});
      for(const x of previous){if(!previousProtected.includes(x))actions.push(["RemoveRecord","SELECTIONS_REPONSE",x.id]);}
      let selected=kind==="checkbox"?(Array.isArray(rv)?rv:[]):(rv?[rv]:[]);
      selected=selected.filter(code=>!protectedCodes.has(String(code)));
      if(kind==="radio"&&previousProtected.length)selected=[];
      // Pour une matrice radio, conserver aussi le code technique dans VALEURS_REPONSE.
      // SELECTIONS_REPONSE reste la représentation relationnelle principale ; Valeur_texte
      // permet une réhydratation fiable après sauvegarde et reste vide pour les checkbox.
      actions.push(["UpdateRecord","VALEURS_REPONSE",valueRow.id,{Valeur_texte:kind==="radio"?(previousProtected.length?(cols.find(c=>String(c.id)===String(previousProtected[0].Choix_Code))?.code??null):(selected[0]??null)):null}]);
      for(const c of selected){const col=cols.find(x=>String(x.code)===String(c));if(col)actions.push(["AddRecord","SELECTIONS_REPONSE",null,{Selection_Code:uniqueCode("SEL"),Valeur_Code:valueRow.id,Choix_Code:col.id,ValeurRef_Code:null,Structure_Code:null}]);}
    }else for(const c of cols){if(c.hidden||c.readOnly)continue;const old=existing.find(v=>String(v.Question_Code)===String(r.id)&&String(v.ColonneMatrice_Code)===String(c.id));const val=rv?.[c.code]??"";const fields={Element_Code:element.id,Question_Code:r.id,ColonneMatrice_Code:c.id,Valeur_texte:kind==="text"?(val===""?null:String(val)):null,Valeur_nombre:kind==="number"&&(val!==""&&val!=null)?Number(val):null,Valeur_date:null,Valeur_booleen:null,Valeur_reference_Code:null,Valeur_structure_Code:null};if(old)actions.push(["UpdateRecord","VALEURS_REPONSE",old.id,fields]);else if(val!==""&&val!=null)actions.push(["AddRecord","VALEURS_REPONSE",null,{Valeur_Code:uniqueCode("VAL"),Cle_creation_ACL:creationAclKey(),...fields}]);}
  }
  if(actions.length)await grist.docApi.applyUserActions(actions);
}
async function writeAnswers(element,questions,answers){
  const actions=[]; const existing=state.definition.responseValues.filter(v=>String(v.Element_Code)===String(element.id));
  for(const q of questions){
    if(isDisplayBlock(q))continue;
    const qc=codeOf(q.Question_Code); if(matrixKind(q)){await writeMatrixAnswer(element,q,answers);continue;} if(isTrue(q.Est_ligne_matrice))continue;
    const old=existing.find(v=>String(v.Question_Code)===String(q.id));
    if(isTrue(old?.Lecture_seule_import))continue;
    if(isMultiQuestion(q)){
      let valueRow=old;
      if(!valueRow){
        const created=await grist.docApi.applyUserActions([["AddRecord","VALEURS_REPONSE",null,{Valeur_Code:uniqueCode("VAL"),Cle_creation_ACL:creationAclKey(),Element_Code:element.id,Question_Code:q.id,...gristValueFields(q,"")}]]); 
        await refreshPersistenceRows();
        valueRow=state.definition.responseValues.find(v=>String(v.Element_Code)===String(element.id)&&String(v.Question_Code)===String(q.id));
      }
      if(!valueRow)throw new Error(`Impossible de créer la valeur technique pour ${qc}.`);
      const oldSelections=(state.definition.responseSelections??[]).filter(s=>String(s.Valeur_Code)===String(valueRow.id));
      for(const s of oldSelections)actions.push(["RemoveRecord","SELECTIONS_REPONSE",s.id]);
      for(const selected of (Array.isArray(answers[qc])?answers[qc]:[])){
        const target=selectionTarget(q,selected); if(!target)continue;
        actions.push(["AddRecord","SELECTIONS_REPONSE",null,{Selection_Code:uniqueCode("SEL"),Valeur_Code:valueRow.id,...target}]);
      }
      continue;
    }
    const fields={...gristValueFields(q,answers[qc]),Element_Code:element.id,Question_Code:q.id};
    if(old)actions.push(["UpdateRecord","VALEURS_REPONSE",old.id,fields]);
    else if(answers[qc]!==undefined&&answers[qc]!=="")actions.push(["AddRecord","VALEURS_REPONSE",null,{Valeur_Code:uniqueCode("VAL"),Cle_creation_ACL:creationAclKey(),...fields}]);
  }
  if(actions.length)await grist.docApi.applyUserActions(actions);
}
async function bumpElementRevision(element){const er=Number(element.Revision||0)+1,now=Date.now()/1000;await grist.docApi.applyUserActions([["UpdateRecord","ELEMENTS_REPONSE",element.id,{Revision:er}],["UpdateRecord","REPONSES",state.response.id,{Date_modification:now}]]);state.response={...state.response,Date_modification:now};element.Revision=er;}
async function savePrincipal(){try{
  state.saveError="";
  assertResponseEditable();
  if(state.principalDirty && state.periodConfig?.enabled && !periodEditable(state.periodConfig,state.selectedPeriod)){
    throw new Error("Les réponses générales de cette période sont en lecture seule.");
  }
  // La navigation ne doit pas écrire le bloc principal s'il n'a pas été modifié
  // dans ce navigateur. Sur un lien collectif, une autre personne peut avoir
  // créé/enregistré une fiche entre-temps sans rendre cette session obsolète.
  if(!state.principalDirty){
    if(state.periodConfig?.enabled && !periodEditable(state.periodConfig,state.selectedPeriod))return true;
    await ensureResponse();
    await refreshPersistenceRows();
    const h=hydratedCurrentResponse();
    state.response=h.response;state.principalElement=h.principalElement;state.answers=h.principalAnswers;state.principalReadOnlyQuestions=h.principalReadOnlyQuestions||{};state.fiches=h.fiches;
    applyCampaignPersonalization();
    return true;
  }
  collectPrincipalMatrixAnswers(document,state.answers);
  const invalidCoherence=(buildViewModel(state.definition,state.answers).pages||[]).flatMap(pg=>(pg.sections||[]).flatMap(sec=>sec.questions||[])).find(q=>coherenceResult(q,state.answers[codeOf(q.Question_Code)],state.answers)?.level==="blocking");
  if(invalidCoherence){const issue=coherenceResult(invalidCoherence,state.answers[codeOf(invalidCoherence.Question_Code)],state.answers);showSaveError(new Error(`${first(invalidCoherence,["Libelle","Titre"],codeOf(invalidCoherence.Question_Code))} : ${issue.message}`));return false;}
  state.saving=true;render();
  await ensureResponse();
  // Concurrence optimiste au bon niveau : seule une modification concurrente
  // du même élément principal bloque. Une fiche indépendante ne bloque plus.
  await refreshPersistenceRows();
  const freshPrincipal=state.definition.responseElements.find(e=>e.id===state.principalElement?.id);
  if(state.principalElement&&freshPrincipal)assertRevision(state.principalElement.Revision,freshPrincipal.Revision);
  if(freshPrincipal)state.principalElement=freshPrincipal;
  const qs=state.definition.questions.filter(q=>!resolveRefCode(q.TypeFiche_Code,state.definition.ficheTypes,"TypeFiche_Code"));
  await writeAnswers(state.principalElement,qs,state.answers);
  await bumpElementRevision(state.principalElement);
  await refreshPersistenceRows();
  const h=hydratedCurrentResponse();
  state.response=h.response;state.principalElement=h.principalElement;state.answers=h.principalAnswers;state.principalReadOnlyQuestions=h.principalReadOnlyQuestions||{};state.fiches=h.fiches;state.principalDirty=false;
  applyCampaignPersonalization();
  state.saving=false;
  return true;
}catch(e){state.saving=false;clearActionFeedback();showSaveError(e);render();return false;}}
async function persistFiche(type,editor,periodOverride=null,options={}){assertResponseEditable();await ensureResponse();await refreshPersistenceRows();if(editor.parentElementId){const parent=state.definition.responseElements.find(e=>String(e.id)===String(editor.parentElementId));if(!(editor.index==null?periodCanChangeStructure:periodEditable)(state.periodConfig,parent?.Periode_Code))throw new Error("La période de la fiche parente ne permet pas cette action.");if(isTrue(parent?.Lecture_seule_import))throw new Error("La fiche parente préremplie est en lecture seule.");}const scoped=(state.fiches[type.code]??[]).filter(f=>!editor.parentElementId||String(f.parentElementId)===String(editor.parentElementId));let fiche=editor.index==null?null:scoped[editor.index];if(fiche?.readOnlyImport)throw new Error("Cette fiche préremplie est en lecture seule.");
 if(!fiche&&!editor.parentElementId&&!periodCanChangeStructure(state.periodConfig,periodOverride||state.selectedPeriod))throw new Error("Création impossible dans une période archivée."); if(fiche&&!periodEditable(state.periodConfig,fiche.periodeCode))throw new Error("Cette période est archivée ou fermée à la modification.");let el=fiche?state.definition.responseElements.find(e=>e.id===fiche.elementId||codeOf(e.Element_Code)===fiche.elementCode):null;if(el){assertRevision(fiche.revision,el.Revision);}else{const ec=uniqueCode("ELT");const typeId=rowIdByCode(state.definition.ficheTypes,"TypeFiche_Code",type.code);const fields={Element_Code:ec,Reponse_Code:state.response.id,TypeFiche_Code:typeId,Type_element:editor.parentElementId?"Sous-fiche":"Fiche",Statut:"Brouillon",Ordre:scoped.length+1,Revision:1,Supprime_logiquement:false,Cle_creation_ACL:creationAclKey()};if(editor.parentElementId)fields.Parent_Code=editor.parentElementId;const selectedPeriod=periodForNewFiche(state.periodConfig,periodOverride||state.selectedPeriod,editor.parentElementId,state.definition.responseElements);if(selectedPeriod)fields.Periode_Code=selectedPeriod;await grist.docApi.applyUserActions([["AddRecord","ELEMENTS_REPONSE",null,fields]]);await refreshPersistenceRows();el=state.definition.responseElements.find(e=>codeOf(e.Element_Code)===ec);}
  // Mode Indicateurs : écrire UNIQUEMENT la question Valeur.
  // Ni la question de titre ni celle d’unité ne sont modifiées ou même envoyées à Grist.
  const writeQuestions=Array.isArray(options.questionCodes)
    ?type.questions.filter(q=>options.questionCodes.includes(codeOf(q.Question_Code)))
    :type.questions;
  if(Array.isArray(options.questionCodes)&&writeQuestions.length!==options.questionCodes.length)throw new Error("Question indicateur introuvable.");
  await writeAnswers(el,writeQuestions,editor.answers);await bumpElementRevision(el);await refreshPersistenceRows();const h=hydratedCurrentResponse();state.fiches=h.fiches;state.response=h.response;state.principalElement=h.principalElement;
}
// Copie d'une fiche de répondant : réutilise le flux de création et ses ACL existantes.
// Chaque élément et chaque valeur reçoit un nouvel identifiant via persistFiche.
async function duplicateRespondentFiche(typeCode,index,parentElementId=null){
 if(state.saving||state.ficheEditor||state.subFicheEditor){showSaveError(new Error("Terminez l'édition en cours avant de dupliquer une fiche."));return;}
 const vm=buildViewModel(state.definition,state.answers);
 const page=vm.pages[state.pageIndex];
 const type=findRepeatableType(page?.repeatableTypes??[],typeCode);
 if(!type||!type.allowAdd)return;
 const isSub=parentElementId!=null;
 const list=isSub?(state.fiches[typeCode]??[]).filter(f=>String(f.parentElementId)===String(parentElementId)):(state.fiches[typeCode]??[]);
 const source=list[index];
 if(!source||source.readOnlyImport||!periodCanChangeStructure(state.periodConfig,source.periodeCode)||!periodCanChangeStructure(state.periodConfig,state.selectedPeriod)||!canAddFiche(type,list.filter(f=>periodMatches(state.periodConfig,state.selectedPeriod,f))))return;
 const answers=structuredClone(source.answers??{});
 // Mémoriser les sous-fiches avant de recharger les données après la création.
 const children=!isSub?(type.children??[]).flatMap(childType=>(state.fiches[childType.code]??[]).filter(f=>String(f.parentElementId)===String(source.elementId)).map(f=>({type:childType,answers:structuredClone(f.answers??{})}))):[];
 // Prévenir une copie partielle lorsque le maximum des sous-fiches serait dépassé.
 for(const child of children){if(!child.type.allowAdd){showSaveError(new Error("Une sous-fiche ne peut pas être ajoutée : duplication impossible."));return;}}
 if(state.previewMode){
  const copy={...source,elementId:`preview-copy-${Date.now()}-${Math.random().toString(36).slice(2)}`,elementCode:"",answers,parentElementId:isSub?parentElementId:undefined,readOnlyImport:false};
  (state.fiches[typeCode]??=[]).push(copy);
  for(const child of children)(state.fiches[child.type.code]??=[]).push({elementId:`preview-sub-copy-${Date.now()}-${Math.random().toString(36).slice(2)}`,parentElementId:copy.elementId,answers:child.answers});
  if(isSub)state.subFicheEditor={typeCode,index:list.length,parentElementId,answers};
  else state.ficheEditor={typeCode,index:(state.fiches[typeCode]??[]).length-1,answers};
  render();scrollToEditor(isSub?"[data-subfiche-editor]":"[data-fiche-editor]");return;
 }
 try{
  assertResponseEditable();beginActionFeedback("Duplication de la fiche…");state.saving=true;render();
  await persistFiche(type,{typeCode,index:null,parentElementId:isSub?parentElementId:undefined,answers});
  const copies=state.fiches[typeCode]??[];
  const created=isSub?copies.filter(f=>String(f.parentElementId)===String(parentElementId)).at(-1):copies.at(-1);
  if(!created?.elementId)throw new Error("Nouvelle fiche introuvable après duplication.");
  for(const child of children){
   const siblings=(state.fiches[child.type.code]??[]).filter(f=>String(f.parentElementId)===String(created.elementId));
   if(!canAddFiche(child.type,siblings))throw new Error("Nombre maximal de sous-fiches atteint.");
   await persistFiche(child.type,{typeCode:child.type.code,index:null,parentElementId:created.elementId,answers:child.answers});
  }
  // Recharger l'identifiant de la nouvelle fiche après les créations des sous-fiches.
  const updated=state.fiches[typeCode]??[];
  if(isSub){const scoped=updated.filter(f=>String(f.parentElementId)===String(parentElementId));const newIndex=scoped.findIndex(f=>String(f.elementId)===String(created.elementId));state.subFicheEditor={typeCode,index:newIndex,parentElementId,answers};}
  else {const newIndex=updated.findIndex(f=>String(f.elementId)===String(created.elementId));state.ficheEditor={typeCode,index:newIndex,answers};state.subFicheEditor=null;}
  state.saving=false;showActionSuccess("Fiche dupliquée — vérifiez et modifiez la copie");render();scrollToEditor(isSub?"[data-subfiche-editor]":"[data-fiche-editor]");
 }catch(e){state.saving=false;clearActionFeedback();showSaveError(e);render();}
}

// Fenêtres de reprise indépendantes du rendu du questionnaire : pas de destination oubliée.
function archiveCopyDialog(title,body,buttons){
 return new Promise(resolve=>{
  const overlay=document.createElement("div");
  overlay.setAttribute("role","presentation");
  overlay.style.cssText="position:fixed;inset:0;z-index:100000;background:rgba(15,23,42,.60);display:flex;justify-content:center;align-items:center;padding:16px";
  const panel=document.createElement("section");
  panel.setAttribute("role","dialog");panel.setAttribute("aria-modal","true");panel.setAttribute("aria-label",title);
  panel.style.cssText="background:#fff;color:#172033;border-radius:14px;padding:24px;width:min(100%,480px);max-height:90vh;overflow:auto;box-shadow:0 18px 55px #0005";
  const h=document.createElement("h3");h.textContent=title;h.style.cssText="margin:0 0 16px;font-size:1.2rem";panel.append(h);
  body(panel);
  const actions=document.createElement("div");actions.style.cssText="display:flex;justify-content:flex-end;flex-wrap:wrap;gap:10px;margin-top:22px";
  const previousFocus=document.activeElement;
  const finish=value=>{document.removeEventListener("keydown",keyHandler,true);overlay.remove();previousFocus?.focus?.();resolve(value);};
  const keyHandler=e=>{if(e.key==="Escape"){e.preventDefault();finish(null);}else if(e.key==="Tab"){const controls=[...panel.querySelectorAll("button,select")].filter(x=>!x.disabled);if(!controls.length)return;const first=controls[0],last=controls.at(-1);if(e.shiftKey&&document.activeElement===first){e.preventDefault();last.focus();}else if(!e.shiftKey&&document.activeElement===last){e.preventDefault();first.focus();}}};
  document.addEventListener("keydown",keyHandler,true);
  overlay.addEventListener("click",e=>{if(e.target===overlay)finish(null);});
  buttons(actions,finish);panel.append(actions);overlay.append(panel);document.body.append(overlay);
  (panel.querySelector("select")||panel.querySelector("button"))?.focus();
 });
}
function archiveCopyButton(label,primary,fn){
 const b=document.createElement("button");b.type="button";b.textContent=label;
 b.className=primary?"btn btn-primary":"btn";
 b.addEventListener("click",fn);return b;
}
function chooseArchiveCopyTarget(destinations,ficheTitle,sourcePeriod,childCount){
 return archiveCopyDialog("Reprendre une fiche",panel=>{
  const info=document.createElement("p");info.textContent=`Fiche : ${ficheTitle}`;panel.append(info);
  const source=document.createElement("p");source.textContent=`Période d'origine : ${sourcePeriod}`;panel.append(source);
  const label=document.createElement("label");label.textContent="Période de destination";label.style.cssText="display:block;font-weight:600;margin-top:18px;margin-bottom:6px";
  const select=document.createElement("select");select.dataset.archiveDestination="";select.style.cssText="display:block;width:100%;min-height:40px;padding:8px;border:1px solid #adb5bd;border-radius:6px";
  if(destinations.length!==1){const placeholder=document.createElement("option");placeholder.value="";placeholder.textContent="Choisir une période…";select.append(placeholder);}
  destinations.forEach(p=>{const opt=document.createElement("option");opt.value=p.Periode_Code;opt.textContent=p.Libelle||p.Periode_Code;select.append(opt);});
  label.append(select);panel.append(label);
  if(childCount>0){
   const subLabel=document.createElement("label");
   subLabel.style.cssText="display:inline-flex;align-items:center;justify-content:flex-start;gap:8px;margin-top:16px;cursor:pointer;width:auto;max-width:100%;font-weight:400";
   const checkbox=document.createElement("input");checkbox.type="checkbox";checkbox.checked=true;checkbox.dataset.archiveCopyChildren="";
   checkbox.style.cssText="display:inline-block;flex:0 0 16px;width:16px;min-width:16px;max-width:16px;height:16px;min-height:16px;margin:0;padding:0;vertical-align:middle";
   const text=document.createElement("span");text.textContent=`Copier aussi les sous-fiches (${childCount})`;text.style.cssText="display:inline;flex:0 1 auto;width:auto;margin:0";
   subLabel.append(checkbox,text);panel.append(subLabel);
  }
  const note=document.createElement("p");note.textContent="L'original restera dans les archives.";note.style.cssText="font-size:.9rem;color:#526070;margin-top:12px";panel.append(note);
 },(actions,finish)=>{
  actions.append(archiveCopyButton("Annuler",false,()=>finish(null)));
  const confirm=archiveCopyButton("Reprendre la fiche",true,()=>{const value=document.querySelector("[data-archive-destination]")?.value;if(value)finish({destination:value,copyChildren:document.querySelector("[data-archive-copy-children]")?.checked!==false});});
  actions.append(confirm);
  const select=document.querySelector("[data-archive-destination]");
  // Le formulaire est encore détaché du DOM ici : mise à jour après insertion.
  queueMicrotask(()=>{const input=document.querySelector("[data-archive-destination]");if(input){confirm.disabled=!input.value;input.addEventListener("change",()=>{confirm.disabled=!input.value;});}});
 });
}
function showArchiveCopySuccess(destinationLabel){
 return archiveCopyDialog("Fiche reprise avec succès",panel=>{
  const p=document.createElement("p");p.textContent=`La fiche a été copiée dans « ${destinationLabel} ». La fiche originale est conservée dans les archives.`;panel.append(p);
 },(actions,finish)=>{
  actions.append(archiveCopyButton("Continuer dans les archives",false,()=>finish(false)));
  actions.append(archiveCopyButton("Voir la fiche copiée",true,()=>finish(true)));
 });
}

// Reprise explicite d'une ancienne fiche vers une période ouverte : jamais de modification de la source.
// Copie les réponses et les sous-fiches directes, via les mêmes actions sécurisées que l'ajout ordinaire.
async function copyArchivedFicheToPeriod(typeCode,index){
 if(state.saving||state.ficheEditor||state.subFicheEditor||state.principalDirty){showSaveError(new Error("Enregistrez ou annulez les modifications en cours avant la reprise."));return;}
 const destinations=(state.periodConfig?.selectable||[]).filter(p=>periodCanChangeStructure(state.periodConfig,p.Periode_Code));
 if(!destinations.length){showSaveError(new Error("Aucune période ouverte n'est disponible pour reprendre cette fiche."));return;}
 const sourceFiche=state.fiches[typeCode]?.[index];
 const sourceType=findRepeatableType(buildViewModel(state.definition,state.answers).pages[state.pageIndex]?.repeatableTypes??[],typeCode);
 const sourceCard=sourceFiche&&sourceType?ficheCardText(sourceType,state.definition,sourceFiche,index):null;
 const collectChildren=(ownerType,ownerId)=> (ownerType.children??[]).flatMap(childType=>
   (state.fiches[childType.code]??[]).filter(f=>String(f.parentElementId)===String(ownerId)).map(f=>({type:childType,answers:structuredClone(f.answers??{}),source:f,children:collectChildren(childType,f.elementId)})));
 const children=sourceType&&sourceFiche?collectChildren(sourceType,sourceFiche.elementId):[];
 const descendants=nodes=>nodes.flatMap(n=>[n,...descendants(n.children)]);
 const allChildren=descendants(children);
 const request=await chooseArchiveCopyTarget(destinations,sourceCard?.title||"Fiche",periodLabel(state.periodConfig,sourceFiche?.periodeCode),allChildren.length);
 if(!request)return;
 const destination=request.destination;
 const target=destinations.find(p=>String(p.Periode_Code)===String(destination));
 if(!target||!periodCanChangeStructure(state.periodConfig,destination)){showSaveError(new Error("La période de destination n'est plus accessible à la saisie."));return;}
 const vm=buildViewModel(state.definition,state.answers);
 const type=findRepeatableType(vm.pages[state.pageIndex]?.repeatableTypes??[],typeCode);
 const source=state.fiches[typeCode]?.[index];
 if(!type||!type.allowAdd||!source||source.parentElementId||source.readOnlyImport||!source.periodeCode){showSaveError(new Error("Cette fiche ne peut pas être reprise."));return;}
 if(String(source.periodeCode)===String(destination)){showSaveError(new Error("Choisissez une période différente de celle de la fiche d'origine."));return;}
 const targetRows=(state.fiches[typeCode]??[]).filter(f=>String(f.periodeCode||"")===String(destination));
 if(!canAddFiche(type,targetRows)){showSaveError(new Error("Le nombre maximal de fiches est atteint pour la période de destination."));return;}
 const childrenToCopy=request.copyChildren?children:[];
 if(request.copyChildren && allChildren.some(c=>!c.type.allowAdd||c.source.readOnlyImport)){showSaveError(new Error("Certaines sous-fiches ne peuvent pas être recopiées automatiquement."));return;}
 if(state.previewMode){showSaveError(new Error("La reprise entre périodes doit être testée depuis une campagne TEST, et non depuis l'aperçu."));return;}
 try{
  assertResponseEditable();state.saving=true;beginActionFeedback("Reprise de la fiche…");render();
  await persistFiche(type,{typeCode,index:null,answers:structuredClone(source.answers??{})},destination);
  const created=(state.fiches[typeCode]??[]).filter(f=>String(f.periodeCode)===String(destination)).at(-1);
  if(!created?.elementId)throw new Error("La nouvelle fiche n'a pas été retrouvée après enregistrement.");
  const saveChildren=async(nodes,parentId)=>{
   for(const child of nodes){
    const siblings=(state.fiches[child.type.code]??[]).filter(f=>String(f.parentElementId)===String(parentId));
    if(!canAddFiche(child.type,siblings))throw new Error("Nombre maximal de sous-fiches atteint pendant la copie.");
    await persistFiche(child.type,{typeCode:child.type.code,index:null,parentElementId:parentId,answers:child.answers});
    const createdChild=(state.fiches[child.type.code]??[]).filter(f=>String(f.parentElementId)===String(parentId)).at(-1);
    if(!createdChild?.elementId)throw new Error("Une sous-fiche copiée est introuvable.");
    await saveChildren(child.children,createdChild.elementId);
   }
  };
  await saveChildren(childrenToCopy,created.elementId);
  state.saving=false;showActionSuccess(`Fiche reprise dans « ${target.Libelle||destination} » : l'originale est conservée.`,6000);render();
  const seeCopy=await showArchiveCopySuccess(target.Libelle||destination);
  if(seeCopy){
   state.selectedPeriod=destination;
   loadPrincipalForSelectedPeriod();
   state.ficheListUi={};
   state.pageHistory=[];
   state.ficheEditor=null;
   state.subFicheEditor=null;
   render();
  }
 }catch(e){state.saving=false;clearActionFeedback();showSaveError(new Error(`${e.message||e} Vérifiez les nouvelles fiches dans la période de destination avant de recommencer : une copie partielle peut avoir été créée.`));render();}
}
async function cancelCurrentFiche(typeCode,index){if(state.previewMode){deleteFiche(state,typeCode,index);render();return;}assertResponseEditable();const fiche=state.fiches[typeCode]?.[index];if(!fiche)return;if(fiche.readOnlyImport||!periodCanChangeStructure(state.periodConfig,fiche.periodeCode)){showSaveError(new Error("Cette fiche est en lecture seule et ne peut pas être supprimée."));render();return;}try{state.saving=true;render();await refreshPersistenceRows();const el=state.definition.responseElements.find(e=>e.id===fiche.elementId);assertRevision(fiche.revision,el?.Revision);await grist.docApi.applyUserActions([["UpdateRecord","ELEMENTS_REPONSE",el.id,{Statut:"Annulé",Supprime_logiquement:true,Revision:Number(el.Revision||0)+1}],["UpdateRecord","REPONSES",state.response.id,{Date_modification:Date.now()/1000}]]);await refreshPersistenceRows();deleteFiche(state,typeCode,index);state.response=state.definition.responses.find(r=>r.id===state.response.id);state.saving=false;render();}catch(e){state.saving=false;showSaveError(e);render();}}
async function cancelCurrentSubFiche(typeCode,parentElementId,index){const list=(state.fiches[typeCode]??[]).filter(f=>String(f.parentElementId)===String(parentElementId));const fiche=list[index];if(!fiche)return;if(fiche.readOnlyImport||!periodCanChangeStructure(state.periodConfig,fiche.periodeCode)){showSaveError(new Error("Cette sous-fiche est en lecture seule et ne peut pas être supprimée."));render();return;}if(state.previewMode){const all=state.fiches[typeCode]??[];const pos=all.indexOf(fiche);if(pos>=0)all.splice(pos,1);state.subFicheEditor=null;render();return;}try{state.saving=true;render();await refreshPersistenceRows();const el=state.definition.responseElements.find(e=>e.id===fiche.elementId);assertRevision(fiche.revision,el?.Revision);await grist.docApi.applyUserActions([["UpdateRecord","ELEMENTS_REPONSE",el.id,{Statut:"Annulé",Supprime_logiquement:true,Revision:Number(el.Revision||0)+1}],["UpdateRecord","REPONSES",state.response.id,{Date_modification:Date.now()/1000}]]);await refreshPersistenceRows();const h=hydrateResponse({REPONSES:state.definition.responses,ELEMENTS_REPONSE:state.definition.responseElements,VALEURS_REPONSE:state.definition.responseValues,SELECTIONS_REPONSE:state.definition.responseSelections},state.definition,state.response.Reponse_Code);state.fiches=h.fiches;state.response=h.response;state.saving=false;render();}catch(e){state.saving=false;showSaveError(e);render();}}
// Une validation globale ne doit jamais convertir les fiches de plusieurs périodes en « Validé ».
function responseHasPeriodizedFiches(){
  if(!state.periodConfig?.periods?.length)return false;
  return Object.values(state.fiches??{}).some(list=>(list??[]).some(f=>Boolean(f.periodeCode)));
}
function globalValidationForbidden(){return Boolean(state.periodConfig?.enabled || responseHasPeriodizedFiches());}
async function finalizeResponse(){if(globalValidationForbidden())throw new Error("Validation globale indisponible : des fiches sont rattachées à des périodes. Elles restent enregistrées individuellement, sans verrouillage des archives.");await ensureResponse();await checkResponseRevision();const activeElements=state.definition.responseElements.filter(e=>String(e.Reponse_Code)===String(state.response.id)&&!isTrue(e.Supprime_logiquement));const actions=activeElements.map(e=>["UpdateRecord","ELEMENTS_REPONSE",e.id,{Statut:"Validé",Revision:Number(e.Revision||0)+1}]);const now=Date.now()/1000;actions.push(["UpdateRecord","REPONSES",state.response.id,{Statut:"Validé",Revision:Number(state.response.Revision||0)+1,Date_modification:now,Date_validation:now}]);await grist.docApi.applyUserActions(actions);await refreshPersistenceRows();state.response=state.definition.responses.find(r=>r.id===state.response.id);const h=hydrateResponse({REPONSES:state.definition.responses,ELEMENTS_REPONSE:state.definition.responseElements,VALEURS_REPONSE:state.definition.responseValues,SELECTIONS_REPONSE:state.definition.responseSelections},state.definition,state.response.Reponse_Code);state.fiches=h.fiches;state.principalElement=h.principalElement;}
function resumeRecoveryActionHtml(){
  return [unavailableResumeMessage,unreadableCreationMessage].includes(state.saveError) && requestedResumeToken()
    ? '<div style="margin-top:10px"><button type="button" class="btn btn-small" data-copy-recovery>Copier mon lien personnel de reprise</button></div>'
    : "";
}
function bindResumeRecoveryAction(){
  document.querySelector("#status [data-copy-recovery]")?.addEventListener("click",async event=>{
    const button=event.currentTarget;
    try{
      const campaign=selectedCampaign(),token=requestedResumeToken();
      const link=buildResumeUrl(campaignResumeBaseUrl(campaign,document.referrer),campaign.Jeton_acces,token);
      await copyText(link);
      button.textContent="✓ Lien copié";
    }catch{button.textContent="Copie impossible : conservez le lien dans la barre d'adresse";}
  });
}
function showSaveError(e){
  state.saveError=String(e?.message??e);
  const node=document.querySelector("#status");
  if(node){node.innerHTML=`<div class="status-error">${escapeHtml(state.saveError)}${resumeRecoveryActionHtml()}</div>`;bindResumeRecoveryAction();}
}

function visibleUniqueCampaignResponses(campaign){
  return (state.definition?.responses??[]).filter(r=>{
    if(isTrue(r.Supprime_logiquement))return false;
    const raw=codeOf(r.Campagne_Code);
    return String(raw)===String(campaign.id)||String(raw)===String(codeOf(campaign.Campagne_Code));
  });
}
function uniqueLinkAclVisibleResponse(){
  let campaign;try{campaign=selectedCampaign()}catch{return null}
  if(!isUniqueLinkCampaign(campaign)||requestedResumeToken())return null;
  const rows=visibleUniqueCampaignResponses(campaign);
  // With the LIEN_UNIQUE ACLs, a Reprise_ link exposes only its own response.
  // A bare public Acces_ link must expose none (including to OWNER; see ACL rule).
  return rows.length===1?rows[0]:null;
}
function ensureUniqueLinkPrivateResume(){
  let campaign;try{campaign=selectedCampaign()}catch{return false}
  if(!isUniqueLinkCampaign(campaign)||requestedResumeToken())return false;
  // Un propriétaire connecté peut voir toutes les réponses d'une campagne. Si
  // son navigateur masque Reprise_ à l'iframe, on ne doit pas interpréter ce
  // contexte ambigu comme une demande de nouveau brouillon.
  if(visibleUniqueCampaignResponses(campaign).length>1)throw new Error("Plusieurs réponses sont visibles dans cette session Grist. Ouvrez le lien du questionnaire en navigation privée, déconnecté de Grist, afin d'éviter toute confusion entre répondants. Aucune réponse n'a été créée.");
  if(uniqueLinkAclVisibleResponse())return false;
  const token=generateResumeToken();
  const url=buildResumeUrl(campaignResumeBaseUrl(campaign,document.referrer),campaign.Jeton_acces,token);
  if(!setPendingUniqueResumeToken(token,campaign.Jeton_acces))throw new Error("Le stockage de session du navigateur est indisponible. Pour éviter une réponse non récupérable, ouvrez le questionnaire dans un navigateur autorisant le stockage de session.");
  try{const u=new URL(url);u.searchParams.set("style","singlePage");globalThis.top.location.href=u.toString();return true}catch{setPendingUniqueResumeToken("");throw new Error("Le lien privé n'a pas pu être ouvert. Aucune nouvelle réponse n'a été créée.")}
}

function renderDirectPreviewChooser(versions){
  const root=document.querySelector("#form-root"),status=document.querySelector("#status"),nav=document.querySelector("#navigation"),remembered=storedPreviewVersion();
  status.innerHTML='<div class="status-info">Ouverture directe du widget Questionnaire.</div>';
  nav.innerHTML="";
  root.innerHTML=`<section class="card"><h1>Aperçu du questionnaire</h1><p>Choisissez la version à afficher. Cet aperçu n’enregistre aucune réponse. Pour participer à une campagne, utilisez son lien de diffusion.</p><form id="direct-preview-form"><label for="direct-preview-version">Questionnaire / version</label><select id="direct-preview-version" name="version" required>${versions.map(v=>`<option value="${escapeHtml(v.code||String(v.id))}" ${(v.code===remembered||String(v.id)===remembered)?"selected":""}>${escapeHtml(v.title)}${v.number?` — version ${escapeHtml(String(v.number))}`:""}</option>`).join("")}</select><p><button type="submit" class="btn btn-primary">Ouvrir l’aperçu</button></p></form></section>`;
  document.querySelector("#direct-preview-form").onsubmit=async event=>{
    event.preventDefault();
    const version=document.querySelector("#direct-preview-version").value;
    if(!versions.some(v=>(v.code||String(v.id))===version))return;
    state.directPreviewVersion=version;state.pageIndex=0;state.pageHistory=[];
    state.answers={};state.fiches={};state.indicatorDrafts={};state.response=null;state.principalElement=null;state.selectedRecord=null;
    state.principalDirty=false;state.principalReadOnlyQuestions={};state.ficheEditor=null;state.subFicheEditor=null;
    setPendingUniqueResumeToken("");
    await boot();
  };
}

async function boot() {
  try {
    if (!window.grist) throw new Error("API Grist indisponible. Ouvrez ce widget depuis Grist.");
    grist.ready({requiredAccess:"full"});
    grist.onRecord(record=>{ state.selectedRecord=record; });
    const internalPreview=isInternalGristPreviewContext();
    // Un ancien jeton technique LIEN_UNIQUE ne doit pas transformer l'ouverture
    // normale de p/38 en reprise. Les vrais liens singlePage ne passent pas ici.
    if(internalPreview)setPendingUniqueResumeToken("");
    state.previewMode=internalPreview || (Boolean(requestedPreviewVersion()) && !hasRealResponseContext());
    state.definition=await loadDefinition(grist.docApi,state.selectedRecord);
    if(state.previewMode && !hasExplicitPreviewContext() && hasAclPersonalizedCampaignContext(state.definition)){
      state.previewMode=false;
    }
    // For a public unique link, mint the respondent-private Reprise_ before any
    // answer is entered. The reload gives ACLs an individual key from the start.
    if(!state.previewMode && ensureUniqueLinkPrivateResume())return;
    const resumed=state.previewMode?null:(accessibleResponse(state.definition)||uniqueLinkAclVisibleResponse());
    // Si la reprise ne retrouve pas sa réponse, ne pas afficher une fiche vide
    // donnant l'illusion qu'il faut recommencer et ne pas créer un doublon.
    if(!state.previewMode && requestedResumeToken() && !resumed){
      const campaign=selectedCampaign();
      const issued=getIssuedResume(resumeStorage());
      if(!isUniqueLinkCampaign(campaign)||!canCreateFromUniqueLink({issued,access:campaign.Jeton_acces,resume:requestedResumeToken()}))throw new Error(unavailableResumeMessage);
    }
    const rc=state.previewMode?null:(resumed?.Reponse_Code ?? (requestedResumeToken()?null:state.selectedRecord?.Reponse_Code));
    if(rc){const h=hydrateResponse({REPONSES:state.definition.responses,ELEMENTS_REPONSE:state.definition.responseElements,VALEURS_REPONSE:state.definition.responseValues,SELECTIONS_REPONSE:state.definition.responseSelections},state.definition,rc); state.response=h.response; state.principalElement=h.principalElement; state.answers=h.principalAnswers; state.principalReadOnlyQuestions=h.principalReadOnlyQuestions||{}; state.fiches=h.fiches;}
    if(!state.previewMode)applyCampaignPersonalization();
    // Le mode permanent/classique est celui du questionnaire de la campagne
    // ouverte, même lorsque le lien pointe vers une version plus ancienne.
    let periodCampaign=null;
    if(!state.previewMode){
      try{periodCampaign=selectedCampaign();}catch{/* Le diagnostic normal du lien reste géré ailleurs. */}
    }
    state.periodConfig=await readPeriodConfiguration(grist.docApi,state.definition,periodCampaign);
    state.selectedPeriod=state.periodConfig?.defaultPeriod||"";
    if(state.response)loadPrincipalForSelectedPeriod();
    render();
  } catch(e) {
    if(e?.code==="preview_selection_required"){renderDirectPreviewChooser(e.versions);return;}
    document.querySelector("#status").innerHTML=`<div class="status-error">${escapeHtml(e.message ?? e)}</div>`;
    document.querySelector("#form-root").innerHTML="";
  }
}

if (typeof window!=="undefined" && typeof document!=="undefined") boot();
