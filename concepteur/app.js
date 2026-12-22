import {safeRichUrl} from "../shared/rich-links.mjs";
import {decodeLegacyApostrophes,escapeDisplayText} from "./apostrophes-affichage.mjs";
import {HIDE_EMPTY_READONLY_COLUMN,isPlainTextQuestionType} from "../shared/masquer-texte-vide.mjs";
import {initDesignerUI, enhanceInspector, questionPreview, previewDraftLabels, enhanceChoiceLists} from "./ui.js";
import {initPeriodManager} from "./periodes.js";
import {verifierRattachements} from "./espaces-regles.mjs";
import {verifierDiffusion} from "./diffusion-regles.mjs";
import {construireDiffusion, texteDiffusion} from "./portail-diffusion.mjs";
import {resumeEspace} from "./portail-suivi.mjs";
import {genererJetonPortail,etatAccesPortail} from "./portail-acces.mjs";
import {creerPublicationSuivi} from "./portail-publication.mjs";
import {PORTAIL_PAGE_PROD,PORTAIL_LINK_COLUMN,PORTAIL_LINK_FORMULA,verifierLienPortailGrist} from "./portail-liens.mjs";
import {verifierPublicationCourante,doitInvaliderPublication} from "./portail-coherence.mjs";
import {rowsFromTable,sortByOrder,sortStructuresByOrder,codeOf} from "../shared/grist-common.js";
import {readWorkbook,writeWorkbook} from "./xlsx-lite.js";
import {creerIndexIdentites,creerIndexPeriodes,filtrerSuivi,pageSuivi,debounceSuivi,SUIVI_PAGE_SIZE} from "./suivi-performance.mjs";
// Fetch persisted answers again before destructive definition batches, including imports.
async function applyDesignerActions(actions){
 const removed=actions.filter(a=>a[0]==="RemoveRecord"&&["QUESTIONS","CHOIX_QUESTIONS","COLONNES_MATRICE"].includes(a[1]));
 if(removed.length){
  let values,selections;
  try{[values,selections]=await Promise.all(["VALEURS_REPONSE","SELECTIONS_REPONSE"].map(async t=>rowsFromTable(await grist.docApi.fetchTable(t))))}
  catch{throw new Error("Suppression bloquée : impossible de vérifier les réponses enregistrées. Réessayez plus tard.")}
  const match=(raw,row,key)=>String(codeOf(raw))===String(row.id)||String(codeOf(raw))===String(codeOf(row[key]));
  for(const [,table,id] of removed){
   const key=table==="QUESTIONS"?"Question_Code":table==="CHOIX_QUESTIONS"?"Choix_Code":"ColonneMatrice_Code",row=(S.data[table]||[]).find(r=>String(r.id)===String(id));
   if(!row)throw new Error("Suppression bloquée : définition introuvable, rechargez le concepteur.");
   let used=false;
   if(table==="QUESTIONS"){const qs=[row,...(S.data.QUESTIONS||[]).filter(q=>match(q.Question_parente_Code,row,key))];used=values.some(v=>qs.some(q=>match(v.Question_Code,q,key)))}
   else if(table==="COLONNES_MATRICE")used=values.some(v=>match(v.ColonneMatrice_Code,row,key));
   else{const owner=(S.data.QUESTIONS||[]).find(q=>match(row.Question_Code,q,"Question_Code")),qs=owner?[owner,...(S.data.QUESTIONS||[]).filter(q=>match(q.Question_parente_Code,owner,"Question_Code"))]:[];used=selections.some(v=>match(v.Choix_Code,row,key))||values.some(v=>qs.some(q=>match(v.Question_Code,q,"Question_Code"))&&String(v.Valeur_texte??"")===String(codeOf(row.Choix_Code)))}
   if(used)throw new Error("Suppression bloquée : cet élément est utilisé par une réponse enregistrée. Désactivez-le pour conserver l’historique.");
  }
 }
 return grist.docApi.applyUserActions(actions);
}
function confirmDraftDiscard(){const f=$("#edit-form");if(f?.dataset?.dirty!=="1")return true;if(!confirm("Des modifications ne sont pas enregistrées. Les abandonner et continuer ?"))return false;f.dataset.dirty="0";return true}
const TABLES=["QUESTIONNAIRES","VERSIONS_QUESTIONNAIRES","PAGES","SECTIONS","QUESTIONS","TYPES_FICHES","FILTRES_TYPES_FICHES","CHOIX_QUESTIONS","REFERENTIELS","VALEURS_REFERENTIELS","STRUCTURES","CONDITIONS","REGLES_CONDITION","FILTRES_CHOIX","COLONNES_MATRICE","CAMPAGNES"];
const S={data:{},questionnaire:null,version:null,selected:null,showInactive:false,resultsExportData:null};
function rememberRespondentPreview(){try{if(S.version)localStorage.setItem("gristionnaire.previewVersion",String(S.version));else localStorage.removeItem("gristionnaire.previewVersion");if(S.questionnaire)localStorage.setItem("gristionnaire.previewQuestionnaire",String(S.questionnaire));}catch{}}
const $=s=>document.querySelector(s);
const isTrue=v=>v===true||v===1||String(v??"").toLowerCase()==="true";
const esc=(v="")=>String(v).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const active=r=>{const v=Object.prototype.hasOwnProperty.call(r||{},"Actif")?r.Actif:r?.Active;return v===undefined||v===null||v===""||v===true||v===1||String(v).toLowerCase()==="true"};
const first=(r,n,f="")=>{for(const k of n)if(r?.[k]!=null&&r[k]!=="")return r[k];return f};
const field=(r,n)=>n.find(k=>Object.prototype.hasOwnProperty.call(r||{},k))||null;
function ref(v,rows,col){const x=codeOf(v);if(!x)return "";const r=(rows||[]).find(a=>String(a.id)===String(x));return r?codeOf(r[col]):x}
function label(r,t){if(t==="page")return first(r,["Titre","Nom","Libelle","Page_Code"],codeOf(r.Page_Code));if(t==="section")return first(r,["Titre","Nom","Libelle","Section_Code"],codeOf(r.Section_Code));if(t==="fiche")return first(r,["Libelle_singulier","Libelle","Nom","TypeFiche_Code"],codeOf(r.TypeFiche_Code));if(t==="question")return first(r,["Libelle","Libellé","Question","Titre","Question_Code"],codeOf(r.Question_Code));if(t==="questionnaire")return first(r,["Nom","Titre","Questionnaire_Code"],codeOf(r.Questionnaire_Code));return first(r,["Nom","Libelle","Titre","Version_Code"],codeOf(r.Version_Code))}
async function reload(){for(const t of TABLES)S.data[t]=rowsFromTable(await grist.docApi.fetchTable(t));renderSelectors()}
const qForV=v=>ref(v.Questionnaire_Code,S.data.QUESTIONNAIRES,"Questionnaire_Code");
const versions=()=>S.data.VERSIONS_QUESTIONNAIRES.filter(v=>!S.questionnaire||qForV(v)===S.questionnaire);
const questionnaireRow=()=>S.data.QUESTIONNAIRES.find(q=>codeOf(q.Questionnaire_Code)===S.questionnaire);
function writableCloneKeys(row){return new Set(Object.keys(row||{}).filter(k=>k!=="id"&&!String(k).startsWith("gristHelper_")))}
function setIfSupported(values,sample,names,value){const k=field(sample,names);if(k&&value!==undefined)values[k]=value;return k}
async function ensureQuestionnaireDisplayColumns(){const sample=S.data.VERSIONS_QUESTIONNAIRES[0]||{},actions=[];const specs=[["Titre",["Titre","Titre_affiche"],"Text"],["Introduction",["Introduction","Texte_introduction"],"Text"],["Logo_URL",["Logo_URL","Logo","Url_logo"],"Text"],["Logo_Data",["Logo_Data"],"Text"],["Logo_Taille",["Logo_Taille"],"Text"],["Logo_Alignement",["Logo_Alignement"],"Text"],["Pied_de_page",["Pied_de_page","Pied_page","Footer"],"Text"],["Afficher_sommaire",["Afficher_sommaire","Sommaire"],"Bool"],["Mode_sommaire",["Mode_sommaire"],"Text"],["Afficher_progression",["Afficher_progression","Afficher_barre_progression","Barre_progression"],"Bool"]];for(const [name,aliases,type] of specs)if(!field(sample,aliases))actions.push(["AddColumn","VERSIONS_QUESTIONNAIRES",name,{type}]);if(actions.length){await applyDesignerActions(actions);await reload()}}
async function createQuestionnaire(fd){
 const name=String(fd.get("internal-name")||"").trim();if(!name)throw new Error("Le nom interne est obligatoire.");
 const title=String(fd.get("display-title")||"").trim();const intro=String(fd.get("introduction")||"").trim();const logo="";const footer=String(fd.get("footer")||"").trim();const tocMode=String(fd.get("toc-mode")||"desactive");const toc=tocMode!=="desactive";
 await ensureQuestionnaireDisplayColumns();const qSample=S.data.QUESTIONNAIRES[0]||{},vSample=S.data.VERSIONS_QUESTIONNAIRES[0]||{};const qCode=unique("QUESTIONNAIRE"),vCode=unique("VERSION");
 const qValues={Questionnaire_Code:qCode};setIfSupported(qValues,qSample,["Nom","Titre","Libelle"],name);if(field(qSample,["Active","Actif"]))qValues[field(qSample,["Active","Actif"])]=true;
 await applyDesignerActions([["AddRecord","QUESTIONNAIRES",null,qValues]]);await reload();
 const createdQ=(S.data.QUESTIONNAIRES||[]).find(q=>codeOf(q.Questionnaire_Code)===qCode);if(!createdQ)throw new Error("Questionnaire créé mais introuvable après relecture.");
 const vValues={Version_Code:vCode,Questionnaire_Code:Number(createdQ.id)};setIfSupported(vValues,vSample,["Nom"],"Version 1");setIfSupported(vValues,vSample,["Titre","Titre_affiche"],title||name);setIfSupported(vValues,vSample,["Introduction","Texte_introduction"],intro);setIfSupported(vValues,vSample,["Logo_URL","Logo","Url_logo"],logo);setIfSupported(vValues,vSample,["Pied_de_page","Pied_page","Footer"],footer);setIfSupported(vValues,vSample,["Afficher_sommaire","Sommaire"],toc);setIfSupported(vValues,vSample,["Mode_sommaire"],tocMode);setIfSupported(vValues,vSample,["Afficher_progression","Afficher_barre_progression","Barre_progression"],true);if(field(vSample,["Active","Actif"]))vValues[field(vSample,["Active","Actif"])]=true;
 await applyDesignerActions([["AddRecord","VERSIONS_QUESTIONNAIRES",null,vValues]]);await reload();
 const createdV=(S.data.VERSIONS_QUESTIONNAIRES||[]).find(v=>codeOf(v.Version_Code)===vCode);if(!createdV)throw new Error("Première version créée mais introuvable après relecture.");
 S.questionnaire=qCode;S.version=vCode;S.selected=null;renderSelectors();status("Questionnaire créé. Vous pouvez maintenant ajouter sa première page.",false,true);
}
function openNewQuestionnaireDialog(){
 const d=$("#new-questionnaire-dialog"),form=$("#new-questionnaire-form");
 form.reset();bindRichTextEditors(form);
 for(const source of form.querySelectorAll(".rich-text-source")){
  const editor=source.nextElementSibling?.querySelector(".rich-text-editor");
  if(editor)editor.innerHTML=richTextHtml(source.value);
 }
 d.showModal();
}
function fileToDataUrl(file){return new Promise((resolve,reject)=>{const r=new FileReader();r.onload=()=>resolve(String(r.result||""));r.onerror=()=>reject(new Error("Impossible de lire le logo."));r.readAsDataURL(file)})}
function currentLogo(){const v=versionRow();return first(v,["Logo_Data","Logo_URL","Logo","Url_logo"],"")}
function refreshLogoPreview(src=currentLogo()){const img=$("#logo-preview"),empty=$("#logo-empty"),wrap=$("#logo-preview-wrap"),f=$("#general-info-form");if(wrap&&f){wrap.className=`logo-preview-wrap logo-${f.elements["logo-size"].value||"moyen"} align-${f.elements["logo-align"].value||"gauche"}`}if(src){img.src=src;img.hidden=false;empty.hidden=true}else{img.removeAttribute("src");img.hidden=true;empty.hidden=false}}
async function openGeneralInfoDialog(){try{await ensureQuestionnaireDisplayColumns();const q=questionnaireRow(),v=versionRow();if(!q||!v)throw new Error("Sélectionnez d’abord un questionnaire.");const f=$("#general-info-form");f.reset();let appearance=f.querySelector("[data-general-appearance]");if(!appearance){appearance=document.createElement("div");appearance.dataset.generalAppearance="1";appearance.className="editor-section";appearance.innerHTML=`<h3>Apparence générale</h3>${colorField("theme-background","Couleur d’arrière-plan",v.Couleur_arriere_plan||"")}${colorField("theme-blocks","Couleur des blocs",v.Couleur_blocs||"")}${colorField("theme-primary","Couleur principale (boutons)",v.Couleur_principale||"")}${colorField("theme-titles","Couleur générale des titres",v.Couleur_titres||"")}${selectHtml("theme-main-title-style","Style du titre général",String(v.Style_titre||""),[["","Standard"],["Encadre","Encadré"],["Bandeau","Bandeau"]])}<div class="two-cols"><label class="check"><input type="checkbox" name="theme-main-title-bold" ${v.Titre_gras?"checked":""}> Titre en gras</label><label class="check"><input type="checkbox" name="theme-main-title-underline" ${v.Titre_souligne?"checked":""}> Titre souligné</label></div>${selectHtml("theme-title-align","Alignement du titre général",String(v.Alignement_titre||""),[["","Par défaut"],["gauche","Gauche"],["centre","Centré"],["droite","Droite"]])}<h3>Sommaire</h3><label class="check"><input type="checkbox" name="show-validation-toc" ${isTrue(v.Afficher_validation_sommaire)?"checked":""}> Afficher le bouton « Valider le questionnaire » dans le sommaire</label><h3>Validation finale</h3>${input("final-validation-label","Libellé du bouton de validation",String(v.Libelle_bouton_validation||""))}<p class="field-help">Si vide : « Valider le questionnaire ».</p>${input("final-validation-message","Message après validation",String(v.Message_validation||""))}<p class="field-help">Si vide : « Votre questionnaire a bien été validé. »</p><p class="field-help">Laissez une couleur vide pour conserver le thème actuel.</p>`;const actions=f.querySelector(".form-actions");actions?f.insertBefore(appearance,actions):f.appendChild(appearance)}else{appearance.outerHTML=`<div class="editor-section" data-general-appearance><h3>Apparence générale</h3>${colorField("theme-background","Couleur d’arrière-plan",v.Couleur_arriere_plan||"")}${colorField("theme-blocks","Couleur des blocs",v.Couleur_blocs||"")}${colorField("theme-primary","Couleur principale (boutons)",v.Couleur_principale||"")}${colorField("theme-titles","Couleur générale des titres",v.Couleur_titres||"")}${selectHtml("theme-main-title-style","Style du titre général",String(v.Style_titre||""),[["","Standard"],["Encadre","Encadré"],["Bandeau","Bandeau"]])}<div class="two-cols"><label class="check"><input type="checkbox" name="theme-main-title-bold" ${v.Titre_gras?"checked":""}> Titre en gras</label><label class="check"><input type="checkbox" name="theme-main-title-underline" ${v.Titre_souligne?"checked":""}> Titre souligné</label></div>${selectHtml("theme-title-align","Alignement du titre général",String(v.Alignement_titre||""),[["","Par défaut"],["gauche","Gauche"],["centre","Centré"],["droite","Droite"]])}<h3>Sommaire</h3><label class="check"><input type="checkbox" name="show-validation-toc" ${isTrue(v.Afficher_validation_sommaire)?"checked":""}> Afficher le bouton « Valider le questionnaire » dans le sommaire</label><h3>Validation finale</h3>${input("final-validation-label","Libellé du bouton de validation",String(v.Libelle_bouton_validation||""))}<p class="field-help">Si vide : « Valider le questionnaire ».</p>${input("final-validation-message","Message après validation",String(v.Message_validation||""))}<p class="field-help">Si vide : « Votre questionnaire a bien été validé. »</p><p class="field-help">Laissez une couleur vide pour conserver le thème actuel.</p></div>`;appearance=f.querySelector("[data-general-appearance]")}bindColorFields(f);f.elements["internal-name"].value=label(q,"questionnaire");f.elements["display-title"].value=first(v,["Titre","Titre_affiche"],"");f.elements["introduction"].value=first(v,["Introduction","Texte_introduction"],"");f.elements["footer"].value=first(v,["Pied_de_page","Pied_page","Footer"],"");f.elements["toc-mode"].value=first(v,["Mode_sommaire"],Boolean(first(v,["Afficher_sommaire","Sommaire"],false))?"toujours":"desactive");f.elements["show-progress"].checked=Boolean(first(v,["Afficher_progression","Afficher_barre_progression","Barre_progression"],true));f.elements["logo-size"].value=first(v,["Logo_Taille"],"moyen");f.elements["logo-align"].value=first(v,["Logo_Alignement"],"gauche");f.elements["remove-logo"].checked=false;refreshLogoPreview();bindRichTextEditors(f);for(const source of f.querySelectorAll(".rich-text-source")){const editor=source.nextElementSibling?.querySelector(".rich-text-editor");if(editor)editor.innerHTML=richTextHtml(source.value)}$("#general-info-dialog").showModal()}catch(e){status(e?.message||e,true,true)}}
async function saveGeneralInfo(fd){const q=questionnaireRow(),v=versionRow();if(!q||!v)throw new Error("Questionnaire ou version introuvable.");const name=String(fd.get("internal-name")||"").trim();if(!name)throw new Error("Le nom interne est obligatoire.");const qValues={},vValues={};setIfSupported(qValues,q,["Nom","Titre","Libelle"],name);setIfSupported(vValues,v,["Titre","Titre_affiche"],String(fd.get("display-title")||"").trim()||name);setIfSupported(vValues,v,["Introduction","Texte_introduction"],String(fd.get("introduction")||"").trim());setIfSupported(vValues,v,["Pied_de_page","Pied_page","Footer"],String(fd.get("footer")||"").trim());const tocMode=String(fd.get("toc-mode")||"desactive");setIfSupported(vValues,v,["Afficher_sommaire","Sommaire"],tocMode!=="desactive");setIfSupported(vValues,v,["Mode_sommaire"],tocMode);setIfSupported(vValues,v,["Afficher_progression","Afficher_barre_progression","Barre_progression"],fd.get("show-progress")==="on");setIfSupported(vValues,v,["Logo_Taille"],String(fd.get("logo-size")||"moyen"));setIfSupported(vValues,v,["Logo_Alignement"],String(fd.get("logo-align")||"gauche"));setIfSupported(vValues,v,["Couleur_arriere_plan"],String(fd.get("theme-background")||"").trim());setIfSupported(vValues,v,["Couleur_blocs"],String(fd.get("theme-blocks")||"").trim());setIfSupported(vValues,v,["Couleur_principale"],String(fd.get("theme-primary")||"").trim());setIfSupported(vValues,v,["Couleur_titres"],String(fd.get("theme-titles")||"").trim());setIfSupported(vValues,v,["Style_titre"],String(fd.get("theme-main-title-style")||"").trim());setIfSupported(vValues,v,["Titre_gras"],fd.get("theme-main-title-bold")==="on");setIfSupported(vValues,v,["Titre_souligne"],fd.get("theme-main-title-underline")==="on");setIfSupported(vValues,v,["Alignement_titre"],String(fd.get("theme-title-align")||"").trim());setIfSupported(vValues,v,["Afficher_validation_sommaire"],fd.get("show-validation-toc")==="on");setIfSupported(vValues,v,["Libelle_bouton_validation"],String(fd.get("final-validation-label")||"").trim());setIfSupported(vValues,v,["Message_validation"],String(fd.get("final-validation-message")||"").trim());let logo=currentLogo();if(fd.get("remove-logo")==="on")logo="";const file=fd.get("logo-file");if(file&&file.size){if(!["image/png","image/jpeg","image/webp"].includes(file.type))throw new Error("Le logo doit être un fichier PNG, JPG ou WebP.");if(file.size>750*1024)throw new Error("Le logo dépasse 750 Ko. Réduisez sa taille puis réessayez.");logo=await fileToDataUrl(file)}setIfSupported(vValues,v,["Logo_Data"],logo);const legacy=field(v,["Logo_URL","Logo","Url_logo"]);if(legacy)vValues[legacy]="";const actions=[];if(Object.keys(qValues).length)actions.push(["UpdateRecord","QUESTIONNAIRES",Number(q.id),qValues]);if(Object.keys(vValues).length)actions.push(["UpdateRecord","VERSIONS_QUESTIONNAIRES",Number(v.id),vValues]);await applyDesignerActions(actions);await reload();status("Informations générales enregistrées.",false,true)}
function questionnaireIsActive(q){return active(q)}
async function ensureQuestionHelpColumn(){let raw;try{raw=await grist.docApi.fetchTable("QUESTIONS")}catch{return}const have=new Set(Object.keys(raw||{}));if(!["Aide","Description","Texte_aide"].some(n=>have.has(n))){await applyDesignerActions([["AddColumn","QUESTIONS","Aide",{type:"Text"}]]);await reload()}}
async function ensureQuestionnaireActiveColumn(){
 const questionnaires=S.data.QUESTIONNAIRES||[];
 const sample=questionnaires[0]||{};
 if(field(sample,["Active","Actif"]))return;
 // A newly added Grist Bool column defaults to false on existing rows.
 // Initialize all questionnaires as active in the same action batch to avoid
 // inadvertently archiving unrelated questionnaires on the first click.
 const actions=[["AddColumn","QUESTIONNAIRES","Active",{type:"Bool"}],
  ...questionnaires.map(q=>["UpdateRecord","QUESTIONNAIRES",Number(q.id),{Active:true}])];
 await applyDesignerActions(actions);
 await reload();
}
function versionsForQuestionnaire(q){const qc=codeOf(q.Questionnaire_Code);return S.data.VERSIONS_QUESTIONNAIRES.filter(v=>ref(v.Questionnaire_Code,S.data.QUESTIONNAIRES,"Questionnaire_Code")===qc)}
function renderQuestionnaireManager(){const host=$("#questionnaire-list");host.innerHTML=S.data.QUESTIONNAIRES.map(q=>{const isOn=questionnaireIsActive(q),vs=versionsForQuestionnaire(q);return `<div class="questionnaire-card ${isOn?"":"archived"}"><div><h3>${escapeDisplayText(label(q,"questionnaire"))}</h3><p>${vs.length} version${vs.length>1?"s":""} · ${isOn?"Actif":"Archivé"}</p></div><div class="questionnaire-card-actions"><button class="btn open-questionnaire" data-id="${q.id}">Ouvrir</button><button class="btn archive-questionnaire" data-id="${q.id}">${isOn?"Archiver":"Réactiver"}</button><button class="btn btn-danger delete-questionnaire" data-id="${q.id}">Supprimer</button></div></div>`}).join("")||'<div class="empty-state">Aucun questionnaire.</div>';host.querySelectorAll(".open-questionnaire").forEach(b=>b.onclick=()=>{const q=S.data.QUESTIONNAIRES.find(x=>String(x.id)===b.dataset.id);if(!q)return;S.questionnaire=codeOf(q.Questionnaire_Code);S.version=null;S.selected=null;renderSelectors();$("#manage-questionnaires-dialog").close()});host.querySelectorAll(".archive-questionnaire").forEach(b=>b.onclick=async()=>{const q=S.data.QUESTIONNAIRES.find(x=>String(x.id)===b.dataset.id);if(!q)return;try{await ensureQuestionnaireActiveColumn();const fresh=S.data.QUESTIONNAIRES.find(x=>String(x.id)===b.dataset.id),k=field(fresh,["Active","Actif"]);await applyDesignerActions([["UpdateRecord","QUESTIONNAIRES",Number(fresh.id),{[k]:!questionnaireIsActive(fresh)}]]);await reload();renderQuestionnaireManager();status(questionnaireIsActive(fresh)?"Questionnaire archivé.":"Questionnaire réactivé.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}});host.querySelectorAll(".delete-questionnaire").forEach(b=>b.onclick=()=>deleteQuestionnaire(b.dataset.id))}
async function fetchOptionalTable(name){try{return rowsFromTable(await grist.docApi.fetchTable(name))}catch{return []}}
// Suppression sécurisée : une campagne révoquée reste en base si elle possédait des réponses.
// Un questionnaire avec campagne encore active ne peut jamais être purgé depuis ce dialogue.
async function deleteQuestionnaire(id){
 const q=S.data.QUESTIONNAIRES.find(x=>String(x.id)===String(id));
 if(!q)return;
 try{
  const vs=versionsForQuestionnaire(q);
  const vIds=new Set(vs.map(v=>String(v.id)));
  const vCodes=new Set(vs.map(v=>String(codeOf(v.Version_Code))));
  // Un échec de lecture ne doit jamais être interprété comme une table vide.
  const load=async name=>rowsFromTable(await grist.docApi.fetchTable(name));
  const [campaigns,responses,elements,values,selections]=await Promise.all([
   load("CAMPAGNES"),load("REPONSES"),load("ELEMENTS_REPONSE"),
   load("VALEURS_REPONSE"),load("SELECTIONS_REPONSE")
  ]);
  const belongs=r=>{
   const raw=String(codeOf(r.Version_Code)||"");
   const resolved=String(ref(r.Version_Code,S.data.VERSIONS_QUESTIONNAIRES,"Version_Code")||"");
   return Boolean((raw&&vIds.has(raw))||(raw&&vCodes.has(raw))||(resolved&&vCodes.has(resolved)));
  };
  const linkedCampaigns=campaigns.filter(belongs);
  const activeCampaigns=linkedCampaigns.filter(c=>campaignStatus(c)!=="Supprimée");
  if(activeCampaigns.length){
   alert(`Suppression bloquée : ${activeCampaigns.length} campagne(s) encore présentes (ouvertes, clôturées ou en brouillon).\n\nSupprimez-les depuis « Campagnes », ou archivez ce questionnaire pour conserver les données.`);
   return;
  }
  const campaignIds=new Set(linkedCampaigns.map(c=>String(c.id)));
  const campaignCodes=new Set(linkedCampaigns.map(c=>String(codeOf(c.Campagne_Code))));
  const linkedResponses=responses.filter(r=>belongs(r)||campaignIds.has(String(codeOf(r.Campagne_Code)))||campaignCodes.has(String(codeOf(r.Campagne_Code))));
  // Les codes métier ne sont pas toujours uniques dans les anciennes copies : en cas
  // d'ambiguïté, refuser une purge plutôt que toucher une autre enquête.
  const responseCodesInScope=new Set(linkedResponses.map(r=>String(codeOf(r.Reponse_Code))).filter(Boolean));
  if(responses.some(r=>!linkedResponses.some(x=>String(x.id)===String(r.id))&&responseCodesInScope.has(String(codeOf(r.Reponse_Code))))){
   throw new Error("Codes de réponses partagés avec un autre questionnaire. Suppression automatique bloquée pour éviter toute perte croisée.");
  }
  const questionCodesInScope=new Set(S.data.QUESTIONS.filter(belongs).map(r=>String(codeOf(r.Question_Code))).filter(Boolean));
  if(S.data.QUESTIONS.some(r=>!belongs(r)&&questionCodesInScope.has(String(codeOf(r.Question_Code))))){
   throw new Error("Codes de questions partagés avec un autre questionnaire. Suppression automatique bloquée : archiver ou vérifier les doublons avant de purger.");
  }
  // Ne jamais supprimer un lien ou une réponse qui appartient à un autre questionnaire.
  if(linkedResponses.some(r=>r.Version_Code&& !belongs(r))){
   throw new Error("Une réponse utilise une campagne de cette copie mais appartient à une autre version. Suppression bloquée : vérifier les rattachements dans Grist.");
  }
  const title=String(label(q,"questionnaire")||"");
  if(linkedCampaigns.length||linkedResponses.length){
   const accepted=confirm(`« ${title} » contient encore ${linkedResponses.length} réponse(s) et ${linkedCampaigns.length} campagne(s) supprimée(s) mais conservée(s) en base.\n\nPour le supprimer, il faut effacer définitivement toutes ces réponses (y compris les fiches et valeurs associées), les campagnes révoquées et la définition du questionnaire.\n\nCette opération est irréversible. Préparez une sauvegarde du document Grist avant de poursuivre.\n\nAnnuler = conserver les données et pouvoir archiver le questionnaire.\n\nContinuer vers la confirmation finale ?`);
   if(!accepted)return;
  }else if(!confirm(`Supprimer définitivement « ${title} » et toute sa définition ? Cette action est irréversible.`))return;
  // Confirmation par saisie du nom complet afin d'éviter une purge accidentelle.
  if(prompt(`CONFIRMATION DÉFINITIVE\n\nSaisissez exactement le nom du questionnaire à supprimer :\n${title}`,"")!==title)return;
  // Construire une seule transaction : aucune suppression préalable si une dépendance échoue.
  const responseDeleteActions=[];
  const responseIds=new Set(linkedResponses.map(r=>String(r.id)));
  const responseCodes=new Set(linkedResponses.map(r=>String(codeOf(r.Reponse_Code))));
  const els=elements.filter(e=>responseIds.has(String(codeOf(e.Reponse_Code)))||responseCodes.has(String(codeOf(e.Reponse_Code))));
  const elIds=new Set(els.map(e=>String(e.id)));
  const elCodes=new Set(els.map(e=>String(codeOf(e.Element_Code))));
  const vals=values.filter(v=>elIds.has(String(codeOf(v.Element_Code)))||elCodes.has(String(codeOf(v.Element_Code))));
  const valIds=new Set(vals.map(v=>String(v.id)));
  const valCodes=new Set(vals.map(v=>String(codeOf(v.Valeur_Code))));
  const sels=selections.filter(s=>valIds.has(String(codeOf(s.Valeur_Code)))||valCodes.has(String(codeOf(s.Valeur_Code))));
  const add=(table,arr)=>arr.forEach(r=>responseDeleteActions.push(["RemoveRecord",table,Number(r.id)]));
  add("SELECTIONS_REPONSE",sels);add("VALEURS_REPONSE",vals);
  add("ELEMENTS_REPONSE",els);add("REPONSES",linkedResponses);
  const qs=S.data.QUESTIONS.filter(belongs),qIds=new Set(qs.map(x=>String(x.id))),qCodes=new Set(qs.map(x=>codeOf(x.Question_Code)));const qref=v=>qIds.has(String(codeOf(v)))||qCodes.has(ref(v,S.data.QUESTIONS,"Question_Code"));const conds=S.data.CONDITIONS.filter(belongs),condIds=new Set(conds.map(x=>String(x.id))),condCodes=new Set(conds.map(x=>codeOf(x.Condition_Code)));const cref=v=>condIds.has(String(codeOf(v)))||condCodes.has(ref(v,S.data.CONDITIONS,"Condition_Code"));const actions=[...responseDeleteActions];const rem=(table,arr)=>arr.forEach(r=>actions.push(["RemoveRecord",table,Number(r.id)]));rem("CAMPAGNES",linkedCampaigns);rem("REGLES_CONDITION",S.data.REGLES_CONDITION.filter(r=>cref(r.Condition_Code)));rem("FILTRES_CHOIX",S.data.FILTRES_CHOIX.filter(r=>qref(r.Question_Code)));rem("COLONNES_MATRICE",S.data.COLONNES_MATRICE.filter(r=>qref(r.Question_Code)));rem("CHOIX_QUESTIONS",S.data.CHOIX_QUESTIONS.filter(r=>qref(r.Question_Code)));rem("CONDITIONS",conds);rem("QUESTIONS",qs);rem("TYPES_FICHES",S.data.TYPES_FICHES.filter(belongs));rem("SECTIONS",S.data.SECTIONS.filter(belongs));rem("PAGES",S.data.PAGES.filter(belongs));rem("VERSIONS_QUESTIONNAIRES",vs);actions.push(["RemoveRecord","QUESTIONNAIRES",Number(q.id)]);try{await applyDesignerActions(actions);S.questionnaire=null;S.version=null;S.selected=null;await reload();renderQuestionnaireManager();status("Questionnaire supprimé.",false,true)}catch(e){status(`Suppression impossible : ${e?.message||e}`,true,true)}
 }catch(e){const msg=`Suppression sécurisée impossible : ${e?.message||e}`;status(msg,true,true);alert(msg)}
}
function previewDataColumns(q){try{return JSON.parse(String(q?.TD_Columns_Config||"[]")).filter(c=>c&&c.show!==false).sort((a,b)=>Number(a.order||0)-Number(b.order||0))}catch{return []}}
function previewDataTableHtml(q,dataTables){const src=String(q?.TD_Table_Source||"").trim(),cols=previewDataColumns(q),rows=dataTables?.[src]||[];if(!src||!cols.length)return `<div class="preview-data-empty">Tableau de données non configuré.</div>`;if(String(q?.TD_Mode||"all")==="personalized")return `<div class="preview-data-empty">Aperçu personnalisé : le contexte du répondant sera appliqué dans le questionnaire réel.</div>`;if(!rows.length)return `<div class="preview-data-empty">${esc(q?.TD_NoData_Message||"Aucune donnée à afficher.")}</div>`;const totalCols=dataTotalColumns(q),showTotal=Boolean(q?.[DATA_CFG.total]);const totalRow=showTotal?`<tr class="data-total-row">${cols.map((c,i)=>{if(totalCols.includes(c.id)){const nums=rows.map(r=>parseDataNumber(r[c.id])).filter(n=>n!==null);return `<td><strong>${esc(nums.reduce((a,b)=>a+b,0))}</strong></td>`}return `<td>${i===0?`<strong>${esc(q?.[DATA_CFG.totalLabel]||"Total")}</strong>`:""}</td>`}).join("")}</tr>`:"";return `<div class="preview-data-table"><table><thead><tr>${cols.map(c=>`<th>${esc(c.label||c.id)}</th>`).join("")}</tr></thead><tbody>${rows.map(r=>`<tr>${cols.map(c=>`<td>${esc(r[c.id]??"")}</td>`).join("")}</tr>`).join("")}${totalRow}</tbody></table></div>`}
function previewDisplayBlockKind(q){const t=String(first(q,["Type_question","Type_reponse","Type","Format"],"")).trim().toLowerCase();return t==="description"?"description":t==="sommaire"?"toc":t==="indicateurs"?"indicators":""}
function previewTocHtml(pages,sections,title="Sommaire",q=null){const saved=tocOrder(q),rank=new Map(saved.map((c,i)=>[String(c),i])),ordered=[...pages].sort((a,b)=>{const ai=rank.has(String(codeOf(a.Page_Code)))?rank.get(String(codeOf(a.Page_Code))):9999,bi=rank.has(String(codeOf(b.Page_Code)))?rank.get(String(codeOf(b.Page_Code))):9999;return ai-bi||Number(a.Ordre||0)-Number(b.Ordre||0)}),cols=Math.max(1,Math.min(3,Number(q?.Sommaire_Colonnes||1))),intro=first(q||{},["Aide","Description","Texte_aide"],"");return `<nav class="preview-toc toc-cols-${cols}">${title?`<div class="preview-toc-title">${escapeDisplayText(title)}</div>`:""}${intro?`<div class="preview-toc-intro">${escapeDisplayText(intro).replace(/\n/g,"<br>")}</div>`:""}<div class="preview-toc-grid">${ordered.map(p=>{const pc=codeOf(p.Page_Code),secs=sections.filter(x=>ref(x.Page_Code,S.data.PAGES,"Page_Code")===pc).filter(sec=>!(sec.Afficher_dans_sommaire===false||sec.Afficher_dans_sommaire===0||String(sec.Afficher_dans_sommaire).toLowerCase()==="false"));return `<div class="preview-toc-page"><strong>${escapeDisplayText(label(p,"page"))}</strong>${secs.length?`<div>${secs.map(sec=>`<span>${escapeDisplayText(label(sec,"section"))}</span>`).join("")}</div>`:""}</div>`}).join("")}</div></nav>`}
function previewQuestionHtml(q,dataTables={},previewToc=""){const displayKind=previewDisplayBlockKind(q);if(displayKind==="toc")return previewToc||previewTocHtml(current().pages,current().sections,label(q,"question"),q);if(displayKind==="description"){const title=first(q,["Libelle","Libellé","Question","Titre"],""),text=first(q,["Aide","Description","Texte_aide"],"");return `<div class="content-description preview-content-description">${title?`<div class="preview-question-label">${richTextHtml(title)}</div>`:""}${text?`<div class="preview-description-text">${richTextHtml(text)}</div>`:""}</div>`}if(displayKind==="indicators"){const title=first(q,["Libelle","Libellé","Question","Titre"],"Indicateurs"),n=indicatorSelectedCodes(q).length;return `<div class="preview-question"><div class="preview-question-label">📊 ${escapeDisplayText(title)}</div><div class="hint">${n} question(s) sélectionnée(s) · aperçu des statistiques disponible dans le widget Questionnaire</div></div>`}const type=String(first(q,["Type_question","Type_reponse","Type","Format"],"Texte"));if(isDataTableQuestion(q))return `<div class="preview-question"><div class="preview-question-label">${richTextHtml(label(q,"question"))}</div>${previewDataTableHtml(q,dataTables)}</div>`;return `<div class="preview-question"><div class="preview-question-label">${richTextHtml(label(q,"question"))}${String(first(q,["Mode_obligation"],"")).toLowerCase().includes("oblig")?' <span aria-hidden="true">*</span>':""}</div><div class="hint">${esc(type)}</div><div class="preview-fake-input"></div></div>`}
async function renderRespondentPreview(){const v=versionRow();if(!v)return;const {pages,sections,questions}=current(),dataTables={};for(const q of questions.filter(isDataTableQuestion)){const src=String(q.TD_Table_Source||"").trim();if(src&&!dataTables[src]){try{dataTables[src]=rowsFromTable(await grist.docApi.fetchTable(src))}catch{dataTables[src]=[]}}}const logo=first(v,["Logo_Data","Logo_URL","Logo","Url_logo"],""),size=first(v,["Logo_Taille"],"moyen"),align=first(v,["Logo_Alignement"],"gauche"),title=first(v,["Titre","Titre_affiche","Nom"],label(questionnaireRow(),"questionnaire")),intro=first(v,["Introduction","Texte_introduction"],""),footer=first(v,["Pied_de_page","Pied_page","Footer"],"");const tocMode=first(v,["Mode_sommaire"],Boolean(first(v,["Afficher_sommaire","Sommaire"],false))?"toujours":"desactive");const hasPositionedToc=questions.some(q=>!isMatrixLine(q)&&previewDisplayBlockKind(q)==="toc");const tocMarkup=previewTocHtml(pages,sections,"Sommaire");const toc=!hasPositionedToc&&tocMode!=="desactive"?tocMarkup:"";let body="";for(const [pi,p] of pages.entries()){const pc=codeOf(p.Page_Code);body+=`<div class="preview-page"><h2>${escapeDisplayText(label(p,"page"))}</h2>${!hasPositionedToc&&tocMode==="accueil"&&pi>0?'<div class="preview-return-toc">← Retour au sommaire</div>':""}`;for(const sec of sections.filter(x=>ref(x.Page_Code,S.data.PAGES,"Page_Code")===pc)){const sc=codeOf(sec.Section_Code);body+=`<div class="preview-section"><h3>${escapeDisplayText(label(sec,"section"))}</h3>${questions.filter(q=>ref(q.Section_Code,S.data.SECTIONS,"Section_Code")===sc&&!isMatrixLine(q)).map(q=>previewQuestionHtml(q,dataTables,previewDisplayBlockKind(q)==="toc"?previewTocHtml(pages,sections,label(q,"question"),q):tocMarkup)).join("")}</div>`}body+="</div>"}$("#respondent-preview-content").innerHTML=`<div class="preview-sheet">${logo?`<div class="preview-logo logo-${esc(size)} align-${esc(align)}"><img src="${esc(logo)}" alt=""></div>`:""}<h1>${escapeDisplayText(title)}</h1>${intro?`<div class="preview-intro">${escapeDisplayText(intro)}</div>`:""}${toc}${body||'<div class="empty-state">Aucune page dans cette version.</div>'}${footer?`<div class="preview-footer">${escapeDisplayText(footer)}</div>`:""}</div>`;$("#respondent-preview-dialog").showModal()}

function renderSelectors(){const qs=S.data.QUESTIONNAIRES.filter(questionnaireIsActive);if(!S.questionnaire){let remembered="";try{remembered=localStorage.getItem("gristionnaire.previewQuestionnaire")||""}catch{}S.questionnaire=qs.some(q=>codeOf(q.Questionnaire_Code)===remembered)?remembered:codeOf(qs[0]?.Questionnaire_Code)}$("#questionnaire-select").innerHTML=qs.map(q=>`<option value="${esc(codeOf(q.Questionnaire_Code))}" ${codeOf(q.Questionnaire_Code)===S.questionnaire?"selected":""}>${escapeDisplayText(label(q,"questionnaire"))}</option>`).join("");const vs=versions();if(!S.version){let rememberedVersion="";try{rememberedVersion=localStorage.getItem("gristionnaire.previewVersion")||""}catch{}if(vs.some(v=>codeOf(v.Version_Code)===rememberedVersion))S.version=rememberedVersion}if(!vs.some(v=>codeOf(v.Version_Code)===S.version))S.version=codeOf(vs[0]?.Version_Code);rememberRespondentPreview();$("#version-select").innerHTML=vs.map(v=>`<option value="${esc(codeOf(v.Version_Code))}" ${codeOf(v.Version_Code)===S.version?"selected":""}>${escapeDisplayText(label(v,"version"))}</option>`).join("");renderTree()}
const vm=r=>!("Version_Code" in r)||ref(r.Version_Code,S.data.VERSIONS_QUESTIONNAIRES,"Version_Code")===S.version;
function current(){const visible=r=>vm(r)&&(S.showInactive||active(r));return {pages:sortByOrder(S.data.PAGES.filter(visible)),sections:sortByOrder(S.data.SECTIONS.filter(visible)),questions:sortByOrder(S.data.QUESTIONS.filter(visible)),fiches:sortByOrder(S.data.TYPES_FICHES.filter(visible))}}
function ficheParentCode(f){return ref(f?.Parent_Code,S.data.TYPES_FICHES,"TypeFiche_Code")}
function isSubFiche(f){return Boolean(ficheParentCode(f))}
function item(t,r,txt,cls){const on=S.selected?.type===t&&String(S.selected.row.id)===String(r.id);let kindLabel=t==="page"?"Page":t==="section"?"Section":t==="fiche"?(isSubFiche(r)?"Sous-fiche":"Fiche"):"Question";if(t==="question"){const dk=displayBlockKind(r);if(dk==="description")kindLabel="Texte";else if(dk==="sommaire")kindLabel="Sommaire";else if(dk==="indicateurs")kindLabel="Indicateurs"}const variableBadge=t==="question"&&codeOf(r.Question_Code)?`<span class="tree-variable" title="Variable : ${esc(codeOf(r.Question_Code))}">${esc(codeOf(r.Question_Code))}</span>`:"";const kindBadge=`<span class="tree-kind tree-kind-${esc(t)}">${esc(kindLabel)}</span>`;const inactiveBadge=!active(r)?'<span class="badge badge-inactive">Inactif</span>':"";const draggable=(t==="page"||t==="section"||t==="question")&&active(r);return `<button class="tree-item ${cls} ${on?"selected":""} ${!active(r)?"tree-inactive":""}" data-type="${t}" data-id="${r.id}" ${draggable?'draggable="true" title="Glisser-déposer pour réordonner"':""}><span class="tree-item-main">${kindBadge}<span class="tree-item-label">${richTextHtml(txt,false)}</span>${variableBadge}</span>${inactiveBadge}</button>`}
// État purement visuel de l'arborescence : aucune modification des données Grist.
const collapsedTreeNodes=new Set();
function treeNodeDepth(el){
 if(el.dataset.type==="page")return 0;
 if(el.dataset.type==="section")return 1;
 if(el.dataset.type==="fiche")return el.classList.contains("subfiche")?3:2;
 if(el.classList.contains("subfiche-question"))return 4;
 if(el.classList.contains("fiche-question"))return 3;
 return 2;
}
function treeCollapseKey(el){return `${S.version||""}:${el.dataset.type}:${el.dataset.id}`}
function bindTreeCollapse(){
 const root=$("#tree"),items=[...root.querySelectorAll(":scope > .tree-item")];
 // Construire de vrais conteneurs descendants, plutôt que masquer séparément
 // chaque ligne d'une liste plate (fragile avec les styles du Concepteur).
 const fragment=document.createDocumentFragment(),stack=[];
 const heading=root.querySelector(".tree-orphans-heading");
 for(const el of items){
  const orphan=el.classList.contains("tree-orphan");
  const depth=orphan?0:treeNodeDepth(el);
  if(orphan){
   stack.length=0;
   if(heading&&heading.parentElement===root)fragment.appendChild(heading);
  }
  while(stack.length&&stack[stack.length-1].depth>=depth)stack.pop();
  const parent=stack.length?stack[stack.length-1].children:fragment;
  const node=document.createElement("div");
  node.className="tree-node";
  node.appendChild(el);
  parent.appendChild(node);
  if(!orphan&&["page","section","fiche"].includes(el.dataset.type)){
   const children=document.createElement("div");
   children.className="tree-node-children";
   node.appendChild(children);
   const key=treeCollapseKey(el);
   const toggle=document.createElement("button");
   toggle.type="button";
   toggle.className="tree-collapse-toggle";
   toggle.dataset.collapseKey=key;
   toggle.onclick=(event)=>{
    event.stopPropagation();
    if(collapsedTreeNodes.has(key))collapsedTreeNodes.delete(key);
    else collapsedTreeNodes.add(key);
    renderTree();
   };
   node.insertBefore(toggle,children);
   const collapsed=collapsedTreeNodes.has(key);
   toggle.textContent=collapsed?"▸":"▾";
   toggle.title=collapsed?"Déplier les éléments":"Replier les éléments";
   toggle.setAttribute("aria-label",toggle.title);
   toggle.setAttribute("aria-expanded",String(!collapsed));
   children.hidden=collapsed;
   children.style.display=collapsed?"none":"";
   stack.push({depth,children});
  }
 }
 root.appendChild(fragment);
 // Supprimer les chevrons inutiles sur les conteneurs sans descendants.
 root.querySelectorAll(".tree-node-children").forEach(children=>{
  if(children.childElementCount)return;
  const node=children.parentElement;
  node.querySelector(":scope > .tree-collapse-toggle")?.remove();
  children.remove();
 });
}
function renderTree(){const {pages,sections,questions,fiches}=current();let h="";for(const p of pages){const pc=codeOf(p.Page_Code);h+=item("page",p,label(p,"page"),"tree-page");for(const s of sections.filter(x=>ref(x.Page_Code,S.data.PAGES,"Page_Code")===pc)){const sc=codeOf(s.Section_Code);h+=item("section",s,label(s,"section"),"tree-section");const sq=questions.filter(q=>ref(q.Section_Code,S.data.SECTIONS,"Section_Code")===sc);for(const q of sq.filter(q=>!isMatrixLine(q)&&!ref(q.TypeFiche_Code,fiches,"TypeFiche_Code")))h+=item("question",q,label(q,"question"),"tree-question");const ft=new Set(sq.map(q=>ref(q.TypeFiche_Code,fiches,"TypeFiche_Code")).filter(Boolean));const parents=fiches.filter(f=>!isSubFiche(f)&&(ft.has(codeOf(f.TypeFiche_Code))||fiches.some(sf=>ficheParentCode(sf)===codeOf(f.TypeFiche_Code)&&ft.has(codeOf(sf.TypeFiche_Code)))));for(const f of parents){h+=item("fiche",f,label(f,"fiche"),"tree-fiche");const fc=codeOf(f.TypeFiche_Code);for(const q of sq.filter(q=>!isMatrixLine(q)&&ref(q.TypeFiche_Code,fiches,"TypeFiche_Code")===fc))h+=item("question",q,label(q,"question"),"tree-question fiche-question");for(const sf of fiches.filter(x=>ficheParentCode(x)===fc)){h+=item("fiche",sf,label(sf,"fiche"),"tree-fiche subfiche");const sfc=codeOf(sf.TypeFiche_Code);for(const q of sq.filter(q=>!isMatrixLine(q)&&ref(q.TypeFiche_Code,fiches,"TypeFiche_Code")===sfc))h+=item("question",q,label(q,"question"),"tree-question fiche-question subfiche-question")}}}}
 // Sécurité d'affichage : une question de la version courante ne doit jamais être
 // inaccessible parce que son rattachement ne correspond pas aux filtres imbriqués.
 // Les questions déjà affichées restent à leur emplacement habituel.
 const shownQuestionIds=new Set([...h.matchAll(/data-type="question" data-id="(\d+)"/g)].map(m=>m[1]));
 // Retrouver l'emplacement avec les références réelles, sans dépendre de
 // l'existence d'une autre question visible dans la même fiche.
 // Une fiche sans question initialement classée n'était jamais créée par le
 // parcours ci-dessus : on l'affiche sous la section de sa question.
 const unmatchedFicheQuestions=questions.filter(q=>!isMatrixLine(q)&&!shownQuestionIds.has(String(q.id))&&ref(q.TypeFiche_Code,fiches,"TypeFiche_Code"));
 for(const q of unmatchedFicheQuestions){
  const ficheCode=ref(q.TypeFiche_Code,fiches,"TypeFiche_Code");
  const fiche=fiches.find(f=>codeOf(f.TypeFiche_Code)===ficheCode);
  const sectionCode=ref(q.Section_Code,S.data.SECTIONS,"Section_Code");
  const section=sections.find(sec=>codeOf(sec.Section_Code)===sectionCode);
  if(!fiche||!section)continue; // Conserver l'avertissement si références invalides.
  const sectionMarker=`data-type="section" data-id="${section.id}"`;
  const sectionPos=h.indexOf(sectionMarker);
  if(sectionPos<0)continue; // La page de la section n'est pas visible.
  const ficheMarker=`data-type="fiche" data-id="${fiche.id}"`;
  let fichePos=h.indexOf(ficheMarker,sectionPos);
  // Ne pas réutiliser une fiche affichée sous une autre section.
  const nextSection=h.indexOf('data-type="section"',sectionPos+sectionMarker.length);
  if(fichePos<0||(nextSection>=0&&fichePos>nextSection)){
   const parentCode=ficheParentCode(fiche);
   const parent=fiches.find(f=>codeOf(f.TypeFiche_Code)===parentCode);
   const sectionEnd=h.indexOf('</button>',sectionPos);
   if(sectionEnd<0)continue;
   let position=sectionEnd+'</button>'.length;
   // Pour une sous-fiche, rétablir aussi sa fiche parente si nécessaire.
   if(parent){
    const parentMarker=`data-type="fiche" data-id="${parent.id}"`;
    let parentPos=h.indexOf(parentMarker,sectionPos);
    if(parentPos<0||(nextSection>=0&&parentPos>nextSection)){
     const parentHtml=item("fiche",parent,label(parent,"fiche"),"tree-fiche tree-recovered");
     h=h.slice(0,position)+parentHtml+h.slice(position);
     position+=parentHtml.length;
    }else{
     const parentEnd=h.indexOf('</button>',parentPos);
     position=parentEnd+'</button>'.length;
    }
   }
   const ficheHtml=item("fiche",fiche,label(fiche,"fiche"),`tree-fiche ${parent?"subfiche ":""}tree-recovered`);
   h=h.slice(0,position)+ficheHtml+h.slice(position);
   fichePos=position;
  }
  const ficheEnd=h.indexOf('</button>',fichePos);
  if(ficheEnd<0)continue;
  const insertion=ficheEnd+'</button>'.length;
  h=h.slice(0,insertion)+item("question",q,label(q,"question"),`tree-question fiche-question ${isSubFiche(fiche)?"subfiche-question ":""}tree-recovered`)+h.slice(insertion);
  shownQuestionIds.add(String(q.id));
 }
 const unmatched=questions.filter(q=>!isMatrixLine(q)&&!shownQuestionIds.has(String(q.id)));
 if(unmatched.length){h+=`<div class="tree-orphans-heading" role="note">Questions sans emplacement visible (${unmatched.length}) — rattachement à vérifier</div>`;for(const q of unmatched)h+=item("question",q,label(q,"question"),"tree-question tree-orphan")}
 $("#tree").innerHTML=h||'<div class="empty-state">Aucune page.</div>';document.querySelectorAll("#tree .tree-item").forEach(b=>b.onclick=()=>select(b.dataset.type,b.dataset.id));bindTreeCollapse();bindTreeDragDrop()}
const rows=t=>({page:S.data.PAGES,section:S.data.SECTIONS,question:S.data.QUESTIONS,fiche:S.data.TYPES_FICHES}[t]||[]);

let treeDrag=null;
let treeDragPointerY=null;
let treeDragScrollFrame=null;
function dragSiblings(type,row){
 const {pages,sections,questions}=current();
 if(type==="page")return pages;
 if(type==="section")return sections.filter(x=>String(x.Page_Code)===String(row.Page_Code));
 if(type==="question"){const fiche=ref(row.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")||"";return questions.filter(q=>!isMatrixLine(q)&&String(q.Section_Code)===String(row.Section_Code)&&String(ref(q.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")||"")===String(fiche))}
 return [];
}
function isMainTreeQuestion(row){return Boolean(row)&&!isMatrixLine(row)&&!ref(row.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")}
function pageForSection(section){return S.data.PAGES.find(p=>String(p.id)===String(codeOf(section?.Page_Code)||section?.Page_Code))||null}
function sectionForQuestion(question){return S.data.SECTIONS.find(s=>String(s.id)===String(codeOf(question?.Section_Code)||question?.Section_Code))||null}
function treeDropPlan(drag,targetType,target){
 const source=rows(drag.type).find(x=>String(x.id)===String(drag.id));
 if(!source||!target||String(source.id)===String(target.id)&&drag.type===targetType)return null;
 if(drag.type==="page"&&targetType==="page")return {kind:"reorder",type:"page",source,target};
 if(drag.type==="section"){
  if(targetType==="page")return {kind:"move-section",source,targetPage:target,targetSection:null};
  if(targetType==="section")return String(source.Page_Code)===String(target.Page_Code)?{kind:"reorder",type:"section",source,target}:{kind:"move-section",source,targetPage:pageForSection(target),targetSection:target};
 }
 if(drag.type==="question"){
  const sourceFiche=ref(source.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")||"";
  if(sourceFiche){
   if(targetType!=="question")return null;
   const targetFiche=ref(target.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")||"";
   return sourceFiche===targetFiche&&String(source.Section_Code)===String(target.Section_Code)?{kind:"reorder",type:"question",source,target}:null;
  }
  if(targetType==="section")return {kind:"move-question",source,targetSection:target,targetQuestion:null};
  if(targetType==="question"&&isMainTreeQuestion(target))return String(source.Section_Code)===String(target.Section_Code)?{kind:"reorder",type:"question",source,target}:{kind:"move-question",source,targetSection:sectionForQuestion(target),targetQuestion:target};
 }
 return null;
}
async function reorderTreeItem(type,sourceId,targetId){
 const source=rows(type).find(x=>String(x.id)===String(sourceId)),target=rows(type).find(x=>String(x.id)===String(targetId));
 if(!source||!target||source.id===target.id)return;
 const siblings=dragSiblings(type,source);
 if(!siblings.some(x=>String(x.id)===String(target.id)))throw new Error(type==="section"?"Déplacez la section dans sa page actuelle.":type==="question"?"Déplacez la question dans sa section actuelle.":"Déplacement impossible.");
 const ordered=[...siblings].sort((a,b)=>(Number(a.Ordre)||0)-(Number(b.Ordre)||0)||Number(a.id)-Number(b.id));
 const from=ordered.findIndex(x=>String(x.id)===String(source.id)),to=ordered.findIndex(x=>String(x.id)===String(target.id));
 if(from<0||to<0||from===to)return;
 const [moved]=ordered.splice(from,1);ordered.splice(to,0,moved);
 const table=tableFor(type),actions=[];
 ordered.forEach((r,i)=>{const order=i+1;if(Number(r.Ordre)!==order)actions.push(["UpdateRecord",table,Number(r.id),{Ordre:order}])});
 if(!actions.length)return;
 await applyDesignerActions(actions);await finishTreeMove(type,source.id,"Ordre mis à jour.");
}
function orderedMainQuestions(sectionId,excludeId=null){return current().questions.filter(q=>isMainTreeQuestion(q)&&String(q.Section_Code)===String(sectionId)&&String(q.id)!==String(excludeId)).sort((a,b)=>(Number(a.Ordre)||0)-(Number(b.Ordre)||0)||Number(a.id)-Number(b.id))}
function orderedSections(pageId,excludeId=null){return current().sections.filter(s=>String(s.Page_Code)===String(pageId)&&String(s.id)!==String(excludeId)).sort((a,b)=>(Number(a.Ordre)||0)-(Number(b.Ordre)||0)||Number(a.id)-Number(b.id))}
function normalizeOrderActions(table,list){const actions=[];list.forEach((r,i)=>{const order=i+1;if(Number(r.Ordre)!==order)actions.push(["UpdateRecord",table,Number(r.id),{Ordre:order}])});return actions}
async function finishTreeMove(type,id,message){
 await reload();const fresh=rows(type).find(x=>String(x.id)===String(id));if(fresh)S.selected={type,row:fresh};renderTree();renderEditor();
 requestAnimationFrame(()=>document.querySelector(`.tree-item[data-type="${type}"][data-id="${id}"]`)?.scrollIntoView({block:"nearest"}));status(message);
}
async function moveQuestionToSection(source,targetSection,targetQuestion=null){
 if(!source||!targetSection||!isMainTreeQuestion(source))throw new Error("Cette question ne peut pas être déplacée ici.");
 const oldSectionId=Number(codeOf(source.Section_Code)||source.Section_Code),newSectionId=Number(targetSection.id),newPage=pageForSection(targetSection),newPageId=newPage?Number(newPage.id):null;
 const dest=orderedMainQuestions(newSectionId,source.id);let insertAt=dest.length;
 if(targetQuestion){const i=dest.findIndex(q=>String(q.id)===String(targetQuestion.id));if(i>=0)insertAt=i}
 dest.splice(insertAt,0,source);
 const actions=[];
 const sourceChanges={Section_Code:newSectionId,Ordre:insertAt+1};if(newPageId&&field(source,["Page_Code"]))sourceChanges.Page_Code=newPageId;
 actions.push(["UpdateRecord","QUESTIONS",Number(source.id),sourceChanges]);
 dest.forEach((q,i)=>{if(String(q.id)===String(source.id))return;const order=i+1;if(Number(q.Ordre)!==order)actions.push(["UpdateRecord","QUESTIONS",Number(q.id),{Ordre:order}])});
 for(const child of questionChildren(source).filter(isMatrixLine)){const ch={Section_Code:newSectionId};if(newPageId&&field(child,["Page_Code"]))ch.Page_Code=newPageId;actions.push(["UpdateRecord","QUESTIONS",Number(child.id),ch])}
 if(oldSectionId!==newSectionId)actions.push(...normalizeOrderActions("QUESTIONS",orderedMainQuestions(oldSectionId,source.id)));
 await applyDesignerActions(actions);await finishTreeMove("question",source.id,"Question déplacée dans la nouvelle section.");
}
async function moveSectionToPage(source,targetPage,targetSection=null){
 if(!source||!targetPage)throw new Error("Page de destination introuvable.");
 const oldPageId=Number(codeOf(source.Page_Code)||source.Page_Code),newPageId=Number(targetPage.id),dest=orderedSections(newPageId,source.id);let insertAt=dest.length;
 if(targetSection){const i=dest.findIndex(s=>String(s.id)===String(targetSection.id));if(i>=0)insertAt=i}
 dest.splice(insertAt,0,source);
 const actions=[["UpdateRecord","SECTIONS",Number(source.id),{Page_Code:newPageId,Ordre:insertAt+1}]];
 dest.forEach((s,i)=>{if(String(s.id)===String(source.id))return;const order=i+1;if(Number(s.Ordre)!==order)actions.push(["UpdateRecord","SECTIONS",Number(s.id),{Ordre:order}])});
 const sectionCode=codeOf(source.Section_Code);for(const q of S.data.QUESTIONS.filter(q=>ref(q.Section_Code,S.data.SECTIONS,"Section_Code")===sectionCode)){if(field(q,["Page_Code"]))actions.push(["UpdateRecord","QUESTIONS",Number(q.id),{Page_Code:newPageId}])}
 if(oldPageId!==newPageId)actions.push(...normalizeOrderActions("SECTIONS",orderedSections(oldPageId,source.id)));
 await applyDesignerActions(actions);await finishTreeMove("section",source.id,"Section déplacée dans la nouvelle page.");
}
async function executeTreeDrop(plan){
 if(!plan)return;
 if(plan.kind==="reorder"){if(!plan.type||!plan.source||!plan.target)throw new Error("Déplacement incomplet : source ou destination introuvable.");return reorderTreeItem(plan.type,plan.source.id,plan.target.id)}
 if(plan.kind==="move-question")return moveQuestionToSection(plan.source,plan.targetSection,plan.targetQuestion);
 if(plan.kind==="move-section")return moveSectionToPage(plan.source,plan.targetPage,plan.targetSection);
}

function stopTreeDragAutoScroll(){
 treeDragPointerY=null;
 if(treeDragScrollFrame!==null){cancelAnimationFrame(treeDragScrollFrame);treeDragScrollFrame=null}
}
function runTreeDragAutoScroll(){
 treeDragScrollFrame=null;
 if(!treeDrag||treeDragPointerY===null)return;
 const tree=$("#tree"),panel=tree?.closest(".panel");
 if(!panel)return;
 const rect=panel.getBoundingClientRect(),edge=Math.min(110,Math.max(65,rect.height*.15));
 let delta=0;
 if(treeDragPointerY<rect.top+edge)delta=-Math.max(5,Math.round((rect.top+edge-treeDragPointerY)/edge*18));
 else if(treeDragPointerY>rect.bottom-edge)delta=Math.max(5,Math.round((treeDragPointerY-(rect.bottom-edge))/edge*18));
 if(delta)panel.scrollTop+=delta;
 treeDragScrollFrame=requestAnimationFrame(runTreeDragAutoScroll);
}
function autoScrollTreeDuringDrag(e){
 if(!treeDrag)return;
 treeDragPointerY=e.clientY;
 if(treeDragScrollFrame===null)treeDragScrollFrame=requestAnimationFrame(runTreeDragAutoScroll);
}

function bindTreeDragDrop(){
 const tree=$("#tree"),panel=tree?.closest(".panel");
 if(panel)panel.ondragover=autoScrollTreeDuringDrag;
 document.querySelectorAll('.tree-item[draggable="true"]').forEach(el=>{
  el.ondragstart=e=>{stopTreeDragAutoScroll();treeDrag={type:el.dataset.type,id:el.dataset.id};treeDragPointerY=e.clientY;el.classList.add("dragging");e.dataTransfer.effectAllowed="move";e.dataTransfer.setData("text/plain",`${treeDrag.type}:${treeDrag.id}`)};
  el.ondragend=()=>{treeDrag=null;stopTreeDragAutoScroll();document.querySelectorAll(".tree-item").forEach(x=>x.classList.remove("dragging","drag-target"))};
  el.ondragover=e=>{autoScrollTreeDuringDrag(e);if(!treeDrag)return;const target=rows(el.dataset.type).find(x=>String(x.id)===String(el.dataset.id)),plan=treeDropPlan(treeDrag,el.dataset.type,target);if(!plan)return;e.preventDefault();e.dataTransfer.dropEffect="move";document.querySelectorAll(".tree-item.drag-target").forEach(x=>x.classList.remove("drag-target"));el.classList.add("drag-target")};
  el.ondragleave=()=>el.classList.remove("drag-target");
  el.ondrop=async e=>{e.preventDefault();el.classList.remove("drag-target");if(!treeDrag)return;const d={...treeDrag},target=rows(el.dataset.type).find(x=>String(x.id)===String(el.dataset.id)),plan=treeDropPlan(d,el.dataset.type,target);try{await executeTreeDrop(plan)}catch(err){status(`Erreur : ${err?.message||err}`,true,true)}};
 });
}

function select(t,id){if(!confirmDraftDiscard())return;const r=rows(t).find(x=>String(x.id)===String(id));if(!r)return;S.selected={type:t,row:r};renderTree();renderEditor()}

// HTML enrichi limité aux mises en forme autorisées. Les autres balises/attributs sont écartés.
function richTextHtml(value, allowLinks=true){
 const raw=decodeLegacyApostrophes(value);
 if(!/<[a-z][\s\S]*?>/i.test(raw))return esc(raw).replace(/\n/g,"<br>");
 const template=document.createElement("template");template.innerHTML=raw;
 const allowed=new Set(["B","STRONG","I","EM","U","BR","SPAN","FONT","DIV","P","A"]);
 const allowedFonts=new Set(["Arial","Georgia","Verdana","Tahoma","Times New Roman","Courier New"]);
 const render=node=>{
  if(node.nodeType===3)return esc(node.textContent);
  if(node.nodeType!==1)return "";
  const tag=node.tagName;if(!allowed.has(tag))return ["SCRIPT","STYLE","IFRAME","SVG","MATH","IMG","OBJECT"].includes(tag)?"":Array.from(node.childNodes).map(render).join("");
  if(tag==="BR")return "<br>";
  const content=Array.from(node.childNodes).map(render).join("");
  if(tag==="A"){
   const href=allowLinks?safeRichUrl(node.getAttribute("href")):null;
   return href?`<a href="${esc(href)}" target="_blank" rel="noopener noreferrer">${content}</a>`:content;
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

function input(name,title,value,type="text"){if(type==="textarea")return `<div class="form-field"><label>${esc(title)}<textarea name="${name}">${escapeDisplayText(value??"")}</textarea></label></div>`;return `<div class="form-field"><label>${esc(title)}<input name="${name}" type="${type}" value="${escapeDisplayText(value??"")}"></label></div>`}
function selectHtml(name,title,value,opts){return `<div class="form-field"><label>${esc(title)}<select name="${name}">${opts.map(([v,l])=>`<option value="${esc(v)}"${String(value)===String(v)?" selected":""}>${escapeDisplayText(l)}</option>`).join("")}</select></label></div>`}
function colorField(name,title,value=""){const v=String(value||"").trim();const picker=/^#[0-9a-f]{6}$/i.test(v)?v:"#ffffff";return `<div class="form-field"><label>${esc(title)}<div style="display:flex;gap:8px;align-items:center"><input type="color" data-color-picker="${esc(name)}" value="${esc(picker)}" style="width:48px;height:36px;padding:2px"><input name="${esc(name)}" value="${esc(v)}" placeholder="Hériter du thème" style="flex:1"><button type="button" class="secondary-btn" data-clear-color="${esc(name)}">Réinitialiser</button></div></label></div>`}
function titleAppearanceFields(row){return `<div class="editor-section"><h3>Présentation du titre entier</h3><p class="field-help appearance-explain">Ces réglages s’appliquent à tout le titre de la page ou de la section. Pour mettre en forme seulement certains mots, utilisez la barre d’outils dans le champ du titre (onglet Général).</p>${selectHtml("appearance-title-style","Style du titre",String(row?.Style_titre||""),[["","Standard"],["Encadre","Encadré"],["Bandeau","Bandeau"]])}<div class="two-cols"><label class="check"><input type="checkbox" name="appearance-title-bold" ${row?.Titre_gras?"checked":""}> Gras</label><label class="check"><input type="checkbox" name="appearance-title-underline" ${row?.Titre_souligne?"checked":""}> Souligné</label></div>${colorField("appearance-title-color","Couleur du titre",row?.Couleur_titre||"")}${selectHtml("appearance-title-align","Alignement",String(row?.Alignement_titre||""),[["","Par défaut"],["gauche","Gauche"],["centre","Centré"],["droite","Droite"]])}<p class="field-help">Une couleur vide reprend la couleur générale du questionnaire.</p></div>`}
function questionAppearanceFields(row){return `<div class="editor-section"><h3>Présentation du libellé entier</h3><p class="field-help appearance-explain">Ces options s’appliquent à l’ensemble du libellé. Pour mettre en gras, souligner ou changer la police d’un mot seulement, sélectionnez-le dans l’éditeur du libellé (onglet Général).</p><div class="two-cols"><label class="check"><input type="checkbox" name="appearance-label-bold" ${row?.Libelle_gras?"checked":""}> Tout le libellé en gras</label><label class="check"><input type="checkbox" name="appearance-label-italic" ${row?.Libelle_italique?"checked":""}> Tout le libellé en italique</label><label class="check"><input type="checkbox" name="appearance-label-underline" ${row?.Libelle_souligne?"checked":""}> Tout le libellé souligné</label></div>${colorField("appearance-label-color","Couleur de tout le libellé",row?.Couleur_libelle||"")}${selectHtml("appearance-label-align","Alignement du libellé",String(row?.Alignement_libelle||""),[["","Par défaut"],["gauche","Gauche"],["centre","Centré"],["droite","Droite"]])}<p class="field-help">Une couleur vide reprend la couleur normale du questionnaire.</p></div>`}
function bindColorFields(scope=document){scope.querySelectorAll("[data-color-picker]").forEach(p=>p.oninput=()=>{const i=scope.querySelector(`[name="${p.dataset.colorPicker}"]`);if(i)i.value=p.value});scope.querySelectorAll("[data-clear-color]").forEach(b=>b.onclick=()=>{const i=scope.querySelector(`[name="${b.dataset.clearColor}"]`);if(i)i.value=""})}
const TYPES=[["Texte","Texte court"],["Texte long","Texte long"],["Description","Texte / Description (sans réponse)"],["Sommaire","Sommaire (sans réponse)"],["Indicateurs","Indicateurs / statistiques (sans réponse)"],["Nombre","Nombre"],["Montant","Montant"],["Date","Date"],["Email","Adresse e-mail"],["Téléphone","Numéro de téléphone"],["Radio","Choix unique (boutons radio)"],["Liste déroulante","Liste déroulante"],["Cases à cocher","Choix multiples (cases à cocher)"],["Matrice_radio","Matrice — choix unique"],["Matrice_checkbox","Matrice — choix multiple"],["Matrice_nombre","Matrice — nombres"],["Matrice_texte","Matrice — texte"],["Tableau_donnees","Tableau de données (lecture seule)"]];
function questionType(q){return String(first(q,["Type_question","Type_reponse","Type","Format"],""))}
function displayBlockKind(q){const t=questionType(q).trim().toLowerCase();return t==="description"?"description":t==="sommaire"?"toc":t==="indicateurs"?"indicators":""}
function isDisplayBlock(q){return Boolean(displayBlockKind(q))}
function isMatrixQuestion(q){return questionType(q).toLowerCase().startsWith("matrice_")}
function isMatrixLine(q){return Boolean(q?.Est_ligne_matrice)}
function matrixLines(q){return sortByOrder((S.data.QUESTIONS||[]).filter(x=>active(x)&&vm(x)&&isMatrixLine(x)&&String(codeOf(x.Question_parente_Code)||"")===String(q.id)))}
function isMultiChoiceType(v,q=null){const t=String(v||"").toLowerCase();return t.includes("case")||t.includes("checkbox")||t==="matrice_checkbox"||((t.includes("liste")||t.includes("déroul")||t.includes("deroul"))&&Boolean(q?.Selection_multiple))}
async function ensureListMultiColumn(){let raw;try{raw=await grist.docApi.fetchTable("QUESTIONS")}catch{throw new Error("La table QUESTIONS est introuvable.")}if(!Object.prototype.hasOwnProperty.call(raw||{},"Selection_multiple")){await applyDesignerActions([["AddColumn","QUESTIONS","Selection_multiple",{type:"Bool"}]]);await reload()}}
function choicesFor(q){const qc=codeOf(q.Question_Code);return sortByOrder(S.data.CHOIX_QUESTIONS.filter(c=>ref(c.Question_Code,S.data.QUESTIONS,"Question_Code")===qc&&active(c)))}
function matrixColumnSettings(c, prefix){
 const id=c.id, state=String(c.Visibilite_colonne||"Visible").toLowerCase();
 return `<div class="matrix-column-policy" style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:6px 0 10px;padding:7px;border-left:3px solid #c9d8eb"><label>Visibilité <select data-${prefix}-visibility="${id}"><option value="Visible" ${state!=="masquée"&&state!=="masquee"&&state!=="masqué"&&state!=="masque"?"selected":""}>Visible</option><option value="Masquée" ${state.startsWith("masqu")?"selected":""}>Masquée</option></select></label><label class="check"><input type="checkbox" data-${prefix}-readonly="${id}" ${c.Lecture_seule_colonne?"checked":""}> Lecture seule</label><label>Ouverture <input type="date" data-${prefix}-open="${id}" value="${matrixPolicyDate(c.Date_ouverture_colonne)}"></label><label>Verrouillage <input type="date" data-${prefix}-lock="${id}" value="${matrixPolicyDate(c.Date_verrouillage_colonne)}"></label></div>`;
}
function matrixPolicyDate(v){if(!v)return "";if(typeof v==="number")return new Date(v*1000).toISOString().slice(0,10);return String(v).slice(0,10)}
function collectMatrixColumnPolicy(c,prefix){
 const pick=(k)=>document.querySelector(`[data-${prefix}-${k}="${c.id}"]`),visibility=pick("visibility"),readonly=pick("readonly"),open=pick("open"),lock=pick("lock");if(!visibility)return {};
 const date=v=>v?Math.floor(new Date(`${v}T00:00:00Z`).getTime()/1000):null;
 return {Visibilite_colonne:visibility.value,Lecture_seule_colonne:!!readonly?.checked,Date_ouverture_colonne:date(open?.value),Date_verrouillage_colonne:date(lock?.value)};
}
function matrixInputType(q){const t=questionType(q).toLowerCase();return t==="matrice_nombre"?"number":t==="matrice_texte"?"text":"choice"}
function matrixColumns(q){return sortByOrder((S.data.COLONNES_MATRICE||[]).filter(c=>String(codeOf(c.Question_Code)||"")===String(q.id)&&active(c)))}
function matrixLineQuestionType(parent){const t=questionType(parent).toLowerCase();if(t==="matrice_checkbox")return "Cases à cocher";if(t==="matrice_nombre")return "Nombre";if(t==="matrice_texte")return "Texte";return "Radio"}
const MATRIX_HEADER_CFG={enabled:"Matrice_entetes_multiniveaux",separator:"Matrice_separateur_niveaux"};
async function ensureMatrixMultiHeaderColumns(){
 let raw;try{raw=await grist.docApi.fetchTable("QUESTIONS")}catch{throw new Error("La table QUESTIONS est introuvable.")}
 const have=new Set(Object.keys(raw||{})),actions=[];
 if(!have.has(MATRIX_HEADER_CFG.enabled))actions.push(["AddColumn","QUESTIONS",MATRIX_HEADER_CFG.enabled,{type:"Bool"}]);
 if(!have.has(MATRIX_HEADER_CFG.separator))actions.push(["AddColumn","QUESTIONS",MATRIX_HEADER_CFG.separator,{type:"Text"}]);
 if(actions.length){await applyDesignerActions(actions);await reload()}
}
function matrixSupportsMultiHeaders(q){const k=matrixInputType(q);return k==="number"||k==="text"}

function completionBadgeQuestions(type,row){
 const qs=(S.data.QUESTIONS||[]).filter(q=>active(q)&&vm(q)&&!isMatrixLine(q)&&!isDisplayBlock(q)&&!codeOf(q.TypeFiche_Code));
 if(type==="section"){const sc=codeOf(row.Section_Code);return qs.filter(q=>ref(q.Section_Code,S.data.SECTIONS,"Section_Code")===sc&&["radio","liste déroulante","cases à cocher"].includes(questionType(q).trim().toLowerCase()));}
 const pc=codeOf(row.Page_Code),sectionCodes=new Set((S.data.SECTIONS||[]).filter(sec=>active(sec)&&vm(sec)&&ref(sec.Page_Code,S.data.PAGES,"Page_Code")===pc).map(sec=>codeOf(sec.Section_Code)));
 return qs.filter(q=>sectionCodes.has(ref(q.Section_Code,S.data.SECTIONS,"Section_Code"))&&["radio","liste déroulante","cases à cocher"].includes(questionType(q).trim().toLowerCase()));
}
function completionBadgeFields(type,row){
 if(!field(row,["Afficher_badge_completion"]))return "";
 const show=isTrue(row?.Afficher_badge_completion),storedMode=String(row?.Mode_badge_completion||"automatique").trim().toLowerCase(),mode=["question","question_prioritaire"].includes(storedMode)?storedMode:"automatique";
 const qs=completionBadgeQuestions(type,row),selectedQ=String(row?.Question_badge_completion_Code||"");
 const q=qs.find(x=>codeOf(x.Question_Code)===selectedQ);
 const choices=q?choicesFor(q):[];
 const selectedChoice=String(row?.Choix_badge_completion_Code||"");
 return `<div class="editor-section"><h3>Suivi de complétion</h3><label class="check"><input name="show-completion-badge" type="checkbox" ${show?"checked":""}> Afficher le badge « En attente / Complété » dans le sommaire</label><div data-completion-settings style="${show?"":"display:none"}">${selectHtml("completion-badge-mode","Mode de complétion",mode,[["automatique","Automatique (questions obligatoires)"],["question","Question + champs obligatoires"],["question_prioritaire","Question de confirmation prioritaire"]])}<div data-completion-question style="${["question","question_prioritaire"].includes(mode)?"":"display:none"}">${selectHtml("completion-badge-question","Question de confirmation",selectedQ,[["","— Choisir une question —"],...qs.map(x=>[codeOf(x.Question_Code),label(x,"question")])])}${selectHtml("completion-badge-choice","Réponse signifiant « Complété »",selectedChoice,[["","— Choisir une réponse —"],...choices.map(c=>[codeOf(c.Choix_Code),first(c,["Libelle","Libellé","Valeur","Choix_Code"],codeOf(c.Choix_Code))])])}</div></div><p class="field-help">« Question + champs obligatoires » conserve le comportement actuel : une réponse obligatoire manquante maintient le badge en attente. « Question de confirmation prioritaire » affiche « Complété » dès que la réponse choisie est cochée, même si d’autres champs restent à renseigner. Le badge n’enlève pas l’obligation de répondre aux questions obligatoires lors de la validation du questionnaire.</p></div>`;
}
function bindCompletionBadgeFields(type,row,form){
 if(!(type==="page"||type==="section"))return;
 const show=form.elements["show-completion-badge"],settings=form.querySelector("[data-completion-settings]"),mode=form.elements["completion-badge-mode"],qsel=form.elements["completion-badge-question"],csel=form.elements["completion-badge-choice"],qwrap=form.querySelector("[data-completion-question]");
 const refresh=()=>{if(settings)settings.style.display=show?.checked?"block":"none";if(qwrap)qwrap.style.display=show?.checked&&["question","question_prioritaire"].includes(mode?.value)?"block":"none"};
 if(show)show.onchange=refresh;if(mode)mode.onchange=refresh;
 if(qsel&&csel)qsel.onchange=()=>{const q=completionBadgeQuestions(type,row).find(x=>codeOf(x.Question_Code)===qsel.value);const choices=q?choicesFor(q):[];csel.innerHTML='<option value="">— Choisir une réponse —</option>'+choices.map(c=>`<option value="${esc(codeOf(c.Choix_Code))}">${esc(first(c,["Libelle","Libellé","Valeur","Choix_Code"],codeOf(c.Choix_Code)))}</option>`).join("");};
 refresh();
}

// Contrôle facultatif des boutons de navigation, sans altérer les réglages existants.
function pageNavigationButtonsValue(row){const v=String(row?.Navigation_boutons??"both").trim().toLowerCase();return ["both","previous","next","none"].includes(v)?v:"both";}
async function ensurePageNavigationButtonsColumn(){
 const page=(S.data.PAGES||[])[0];
 // Dans une table vide, la colonne peut déjà exister : tenter la lecture du schéma Grist.
 let hasColumn=page&&Object.prototype.hasOwnProperty.call(page,"Navigation_boutons");
 if(!hasColumn){
  const columns=await grist.docApi.fetchTable("_grist_Tables_column").catch(()=>null);
  const tables=await grist.docApi.fetchTable("_grist_Tables").catch(()=>null);
  if(columns&&tables){const trs=rowsFromTable(tables),crs=rowsFromTable(columns),t=trs.find(x=>x.tableId==="PAGES");hasColumn=!!(t&&crs.some(c=>Number(c.parentId)===Number(t.id)&&c.colId==="Navigation_boutons"));}
 }
 if(!hasColumn){await applyDesignerActions([["AddColumn","PAGES","Navigation_boutons",{type:"Text"}]]);await reload();}
 const fresh=await grist.docApi.fetchTable("PAGES");
 if(!Object.prototype.hasOwnProperty.call(fresh,"Navigation_boutons"))throw new Error("La colonne PAGES.Navigation_boutons est absente ou inaccessible. Créez une colonne Texte nommée exactement Navigation_boutons, puis réessayez.");
}
function pageNavigationFields(row){
 const mode=String(row?.Navigation_apres||"").trim();
 const target=codeOf(row?.Page_cible_Code);
 const pages=sortByOrder((S.data.PAGES||[]).filter(p=>vm(p)&&active(p)&&String(p.id)!==String(row.id)));
 const options=pages.map(p=>[String(p.id),label(p,"page")]);
 const customLabel=String(row?.Libelle_bouton_suivant||"");const navButtons=pageNavigationButtonsValue(row);
 return `<div class="editor-section"><h3>Boutons de navigation sur cette page</h3><label class="check"><input type="checkbox" name="show-previous-button" ${navButtons==="both"||navButtons==="previous"?"checked":""}> Afficher « Précédent »</label><label class="check"><input type="checkbox" name="show-next-button" ${navButtons==="both"||navButtons==="next"?"checked":""}> Afficher « Suivant »</label><p class="field-help">Décochez les deux cases sur une page d'accueil avec sommaire. Par défaut, les boutons existants restent visibles.</p></div><div class="editor-section"><h3>Navigation après cette page</h3>${selectHtml("navigation-after","Après Continuer",mode,[["","Page suivante (par défaut)"],["retour_page","Revenir à une page"],["validation_finale","Validation finale"]])}<div data-navigation-target>${selectHtml("navigation-target","Page cible",target,[["","— Choisir une page —"],...options])}</div>${input("navigation-button-label","Libellé du bouton",customLabel)}<label class="check"><input name="show-return-toc" type="checkbox" ${row?.Afficher_retour_sommaire===true||row?.Afficher_retour_sommaire===1||String(row?.Afficher_retour_sommaire).toLowerCase()==="true"?"checked":""}> Afficher le bouton « Retour au sommaire »</label><p class="field-help">Ce bouton secondaire est indépendant du bouton principal et n’apparaît que lorsque le questionnaire utilise un sommaire d’accueil.</p><p class="field-help" data-navigation-label-help></p><p class="field-help">Optionnel. Si aucun réglage n’est choisi, le questionnaire continue vers la page suivante comme aujourd’hui.</p></div>`;
}
function renderEditorBase(){const {type,row}=S.selected;if(type==="fiche"){renderFicheEditor(row);return}$("#canvas").innerHTML=`<div class="preview-card"><span class="badge">${esc(type)}</span><h2>${escapeDisplayText(label(row,type))}</h2><p>${type==="question"?"Configurez la question et ses règles simples.":"Modifiez les propriétés puis enregistrez."}</p>${type==="section"?'<div class="form-actions"><button type="button" class="btn btn-primary" id="add-section-fiche">+ Ajouter une fiche</button></div>':""}</div>`;
 const titleKey=field(row,type==="question"?["Libelle","Libellé","Question","Titre"]:["Titre","Nom","Libelle"]),descKey=field(row,type==="question"?["Aide","Description","Texte_aide"]:["Description","Introduction","Texte"]),orderKey=field(row,["Ordre"]),activeKey=field(row,["Active"]);
 let h='<form id="edit-form" class="form-grid">';if(titleKey)h+=input("title","Libellé / titre",row[titleKey]??"");if(descKey)h+=input("description",type==="question"?(displayBlockKind(row)==="toc"?"Texte d’introduction du sommaire":"Aide / description"):"Description",row[descKey]??"","textarea");
 if(type==="question"){h+=questionFields(row);h+=coherenceFields(row);h+=indicatorFields(row);h+=personalizedMessageFields(row);h+=ficheQuestionFilterField(row)}if(type==="page")h+=pageNavigationFields(row);if(type==="page"||type==="section")h+=`<div class="editor-section"><h3>Sommaire</h3><label class="check"><input name="show-in-toc" type="checkbox" ${row?.Afficher_dans_sommaire===false||row?.Afficher_dans_sommaire===0||String(row?.Afficher_dans_sommaire).toLowerCase()==="false"?"":"checked"}> Afficher dans le sommaire</label><p class="field-help">Décochez cette option pour masquer uniquement ${type==="page"?"cette page":"cette section"} dans le sommaire. ${type==="page"?"La page":"La section"} reste présente dans le questionnaire.</p></div>`;if(type==="page"||type==="section")h+=completionBadgeFields(type,row);if(type==="page"||type==="section")h+=titleAppearanceFields(row);if(type==="question")h+=questionAppearanceFields(row);if(type==="page"||type==="section")h+=navigationConditionFields(row,type);if(orderKey)h+=input("order","Ordre",row[orderKey]??0,"number");if(activeKey)h+=`<label class="check"><input name="active" type="checkbox" ${active(row)?"checked":""}> Actif</label>`;
 h+=`<div class="form-actions"><button class="btn btn-primary" type="submit">Enregistrer</button>${type==="question"?'<button class="secondary-btn" type="button" id="duplicate-question">Dupliquer</button>':(type==="page"||type==="section")?'<button class="secondary-btn" type="button" id="duplicate-with-content">Dupliquer avec contenu</button>':""}<button class="secondary-btn" type="button" id="delete-element">Supprimer</button></div></form>`;$("#properties").innerHTML=h;if(type==="section"&&$("#add-section-fiche"))$("#add-section-fiche").onclick=()=>add("fiche");bindEditor(type,row,{titleKey,descKey,orderKey,activeKey});bindTocOrderArrows($("#edit-form"));bindColorFields($("#edit-form"))}
function ficheQuestions(f){const fc=codeOf(f.TypeFiche_Code);return sortByOrder((S.data.QUESTIONS||[]).filter(q=>active(q)&&vm(q)&&ref(q.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")===fc))}
function ficheBoolField(row,name,labelText){if(!field(row,[name]))return "";return `<label class="check"><input name="${name}" type="checkbox" ${row[name]===undefined||row[name]===null||row[name]===""||active({Actif:row[name]})?"checked":""}> ${esc(labelText)}</label>`}
function refListIds(value){if(Array.isArray(value))return value[0]==="L"?value.slice(1).map(String):value.map(String);const v=codeOf(value);return v?[String(v)]:[]}
function multiQuestionChoices(name,title,value,qs){const selected=new Set(refListIds(value));return `<fieldset class="form-field"><legend>${esc(title)}</legend><div class="choice-list">${qs.map(q=>`<label class="check"><input type="checkbox" name="${esc(name)}" value="${q.id}" ${selected.has(String(q.id))?"checked":""}> ${escapeDisplayText(label(q,"question"))}</label>`).join("")||'<span class="field-help">Aucune question disponible.</span>'}</div></fieldset>`}
function ficheFilterRows(row){const fc=codeOf(row.TypeFiche_Code);return sortByOrder((S.data.FILTRES_TYPES_FICHES||[]).filter(f=>active(f)&&ref(f.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")===fc))}
function ficheFilterForQuestion(q){
 const qid=String(q?.id??"");
 return (S.data.FILTRES_TYPES_FICHES||[]).find(f=>active(f)&&String(codeOf(f.Question_Code)||"")===qid)||null;
}
function ficheQuestionFilterField(q){
 const ficheId=codeOf(q?.TypeFiche_Code);if(!ficheId||isMatrixLine(q)||isDisplayBlock(q))return "";
 const selected=Boolean(ficheFilterForQuestion(q));
 return `<div class="editor-section"><h3>Liste des fiches</h3><label class="check"><input name="use-as-fiche-filter" type="checkbox" ${selected?"checked":""}> Utiliser comme filtre de la liste des fiches</label><p class="field-help">Lorsque le seuil d’affichage des filtres est atteint, cette question sera proposée comme filtre. L’ordre des filtres est automatique.</p></div>`;
}
function ficheQuestionFilterActions(q,checked){
 const ficheId=codeOf(q?.TypeFiche_Code);if(!ficheId||isMatrixLine(q))return [];
 const rows=(S.data.FILTRES_TYPES_FICHES||[]).filter(f=>String(codeOf(f.Question_Code)||"")===String(q.id));
 const current=rows.find(active)||rows[0]||null;
 if(checked){
  if(current)return active(current)?[]:[["UpdateRecord","FILTRES_TYPES_FICHES",Number(current.id),{Active:true}]];
  return [["AddRecord","FILTRES_TYPES_FICHES",null,{TypeFiche_Code:Number(codeOf(q.TypeFiche_Code)||q.TypeFiche_Code),Question_Code:Number(q.id),Ordre:0,Active:true}]];
 }
 return current&&active(current)?[["UpdateRecord","FILTRES_TYPES_FICHES",Number(current.id),{Active:false}]]:[];
}
// Colonne facultative : créée seulement lors du premier enregistrement d'un libellé personnalisé.
async function ensureFicheIdentifierColumns(){
  // Une seule extension facultative de TYPES_FICHES, commune aux fiches et sous-fiches.
  const raw=await grist.docApi.fetchTable("TYPES_FICHES");
  const actions=[];
  if(!Object.prototype.hasOwnProperty.call(raw||{},"Masquer_identifiant"))actions.push(["AddColumn","TYPES_FICHES","Masquer_identifiant",{type:"Bool"}]);
  if(!Object.prototype.hasOwnProperty.call(raw||{},"Prefixe_identifiant"))actions.push(["AddColumn","TYPES_FICHES","Prefixe_identifiant",{type:"Text"}]);
  if(actions.length){await applyDesignerActions(actions);await reload()}
}
// Ajout différé : la colonne n'est créée que si un créateur choisit un tri différent du mode historique.
async function ensureFicheDefaultSortColumn(){
 const raw=await grist.docApi.fetchTable("TYPES_FICHES");
 if(!Object.prototype.hasOwnProperty.call(raw||{},"Tri_affichage_defaut")){
  await applyDesignerActions([["AddColumn","TYPES_FICHES","Tri_affichage_defaut",{type:"Text"}]]);
  await reload();
 }
}
// Préserve le sélecteur pour les questionnaires existants : seules les fiches configurées le masquent.
async function ensureFicheSortControlColumn(){
 const raw=await grist.docApi.fetchTable("TYPES_FICHES");
 if(!Object.prototype.hasOwnProperty.call(raw||{},"Masquer_selecteur_tri")){
  await applyDesignerActions([["AddColumn","TYPES_FICHES","Masquer_selecteur_tri",{type:"Bool"}]]);
  await reload();
 }
}
async function ensureFicheAddButtonColumn(){
 const raw=await grist.docApi.fetchTable("TYPES_FICHES");
 if(!Object.prototype.hasOwnProperty.call(raw||{},"Libelle_bouton_ajout")){
  await applyDesignerActions([["AddColumn","TYPES_FICHES","Libelle_bouton_ajout",{type:"Text"}]]);
  await reload();
 }
}
// Colonnes créées uniquement lorsqu'un concepteur active le mode Indicateurs.
async function ensureFicheIndicatorColumns(){
 const raw=await grist.docApi.fetchTable("TYPES_FICHES"),actions=[];
 for(const [name,type] of [["Indicateurs_compacts","Bool"],["Indicateur_question_valeur","Text"],["Indicateur_question_unite","Text"]]){
  if(!Object.prototype.hasOwnProperty.call(raw||{},name))actions.push(["AddColumn","TYPES_FICHES",name,{type}]);
 }
 if(actions.length){await applyDesignerActions(actions);await reload();}
}
// La position n'est stockée que si l'utilisateur la personnalise.
async function ensureSubfichePositionColumn(){
 const table=await grist.docApi.fetchTable("TYPES_FICHES");
 if(!Object.prototype.hasOwnProperty.call(table||{},"Position_apres_question")){
  await applyDesignerActions([["AddColumn","TYPES_FICHES","Position_apres_question",{type:"Text"}]]);
  await reload();
 }
}
function indicatorValueQuestionAllowed(q){
 const t=String(q?.Type_question??"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase();
 return /^(texte|nombre|numerique|montant)/.test(t);
}
function indicatorTextQuestionAllowed(q){
 const t=String(q?.Type_question??"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase();
 return /^texte/.test(t);
}
function renderFicheEditor(row){
 const qs=ficheQuestions(row),sing=field(row,["Libelle_singulier","Libellé_singulier","Libelle","Nom"]),plur=field(row,["Libelle_pluriel","Libellé_pluriel"]),min=field(row,["Minimum"]),max=field(row,["Maximum"]),order=field(row,["Ordre"]),act=field(row,["Active"]),titleRef=field(row,["Question_titre_Code"]),summaryRef=field(row,["Question_resume_Code"]),counter=field(row,["Libelle_compteur"]),emptyMsg=field(row,["Message_aucune_fiche"]),filterThreshold=field(row,["Seuil_affichage_filtres"]);
 const questionOpts=[["","— Aucune —"],...qs.map(q=>[String(q.id),`${label(q,"question")} (${codeOf(q.Question_Code)})`])];
 const sub=isSubFiche(row),children=(S.data.TYPES_FICHES||[]).filter(f=>active(f)&&vm(f)&&ficheParentCode(f)===codeOf(row.TypeFiche_Code));
  const parent=sub?(S.data.TYPES_FICHES||[]).find(f=>codeOf(f.TypeFiche_Code)===ficheParentCode(row)):null;
  const parentQuestions=parent?ficheQuestions(parent).filter(q=>!isMatrixLine(q)):[];
  const positionOptions=[["","À la fin de la fiche (par défaut)"],["__debut__","Au début de la fiche"],...parentQuestions.map(q=>[codeOf(q.Question_Code),`Après : ${label(q,"question")} (${codeOf(q.Question_Code)})`])];

 $("#canvas").innerHTML=`<div class="preview-card"><span class="badge">${sub?"Sous-fiche":"Fiche"}</span><h2>${escapeDisplayText(label(row,"fiche"))}</h2><p>${qs.length} question${qs.length>1?"s":""} dans cette ${sub?"sous-fiche":"fiche"}.</p><div class="form-actions"><button type="button" class="btn btn-primary" id="add-fiche-question">+ Ajouter une question à la ${sub?"sous-fiche":"fiche"}</button>${!sub?'<button type="button" class="secondary-btn" id="add-subfiche">+ Ajouter une sous-fiche</button>':""}</div></div>${qs.length?`<div class="preview-card fiche-questions-overview"><details class="fiche-question-list-details" open><summary>Questions de la ${sub?"sous-fiche":"fiche"} (${qs.length})</summary><label class="fiche-question-search-label" for="fiche-question-search">Rechercher une question</label><input id="fiche-question-search" type="search" autocomplete="off" placeholder="Rechercher par libellé…" aria-label="Filtrer les questions de la fiche"><p id="fiche-question-search-empty" class="field-help" hidden>Aucune question ne correspond à la recherche.</p><div class="fiche-question-search-results">${qs.map(q=>{const choices=choicesFor(q),t=questionType(q),isChoice=/radio|case|liste|déroul|deroul|choix/i.test(t);return `<div class="fiche-question-overview"><button type="button" class="tree-item tree-question" data-open-fiche-question="${q.id}">${escapeDisplayText(label(q,"question"))} <span class="fiche-question-edit">Modifier ↗</span></button>${isChoice&&choices.length?`<details class="fiche-question-choices"><summary>${choices.length} modalité(s) — afficher la liste</summary><div class="fiche-question-options">${choices.map(c=>`<span>${escapeDisplayText(first(c,["Libelle","Libellé","Valeur"],""))}</span>`).join("")}</div><button type="button" class="secondary-btn" data-open-fiche-question="${q.id}">Modifier les modalités</button></details>`:""}</div>`}).join("")}</div></details></div>`:`<div class="empty-state">Cette ${sub?"sous-fiche":"fiche"} ne contient aucune question.</div>`}${!sub&&children.length?`<div class="preview-card"><h3>Sous-fiches</h3>${children.map(f=>`<button type="button" class="tree-item tree-fiche" data-open-subfiche="${f.id}">${escapeDisplayText(label(f,"fiche"))}</button>`).join("")}</div>`:""}`;
 const technicalTypeCode=String(codeOf(row.TypeFiche_Code)||"");
 let h=`<form id="edit-form" class="form-grid fiche-editor-form"><div class="fiche-code-reference"><div><strong>Code technique ${sub?"de la sous-fiche":"de la fiche"}</strong><div class="field-help">À renseigner dans la colonne TYPE_FICHE du modèle de préremplissage (${sub?"SOUS_FICHES":"FICHES"}).</div></div><div class="fiche-code-actions"><input id="fiche-technical-code" aria-label="Code technique du type de fiche" type="text" readonly spellcheck="false" value="${esc(technicalTypeCode)}"><button type="button" class="secondary-btn" id="copy-fiche-technical-code">Copier le code</button></div></div><div class="fiche-editor-tabs" role="tablist" aria-label="Réglages de la ${sub?"sous-fiche":"fiche"}"><button type="button" class="fiche-editor-tab is-active" data-fiche-tab="general" role="tab" aria-selected="true">Général</button><button type="button" class="fiche-editor-tab" data-fiche-tab="appearance" role="tab" aria-selected="false">Affichage</button><button type="button" class="fiche-editor-tab" data-fiche-tab="rules" role="tab" aria-selected="false">Règles</button></div><div class="fiche-editor-pane" data-fiche-pane="general" role="tabpanel"><div class="editor-section"><h3>Libellés et messages</h3>`;;if(sing)h+=input("fiche-singulier","Libellé au singulier",row[sing]??"");if(plur)h+=input("fiche-pluriel","Libellé au pluriel",row[plur]??"");if(counter)h+=input("fiche-counter","Libellé du compteur",row[counter]??"");if(emptyMsg)h+=input("fiche-empty-message","Message lorsqu’aucune fiche n’est saisie",row[emptyMsg]??"");h+=input("fiche-add-button-label","Texte du bouton d’ajout (facultatif)",row.Libelle_bouton_ajout??"");h+='<p class="field-help">Exemple : « Ajouter une autre personne ». Si vide, le libellé habituel est conservé.</p>';
 h+='</div></div><div class="fiche-editor-pane" data-fiche-pane="appearance" role="tabpanel" hidden><div class="editor-section"><h3>Présentation de la fiche</h3>';if(titleRef)h+=selectHtml("fiche-title-question","Variable utilisée comme titre",row[titleRef]??"",questionOpts);if(summaryRef)h+=multiQuestionChoices("fiche-summary-question","Variables affichées dans le résumé",row[summaryRef],qs);if(sub){
  const valueOpts=[["","— Choisir la question valeur —"],...qs.filter(indicatorValueQuestionAllowed).map(q=>[codeOf(q.Question_Code),`${label(q,"question")} (${codeOf(q.Question_Code)})`])];
  const unitOpts=[["","— Sans unité —"],...qs.filter(indicatorTextQuestionAllowed).map(q=>[codeOf(q.Question_Code),`${label(q,"question")} (${codeOf(q.Question_Code)})`])];
  h+=`<div class="editor-section"><h3>Indicateurs par mesure</h3><label class="check"><input type="checkbox" name="fiche-indicators-compact" ${isTrue(row.Indicateurs_compacts)?"checked":""}> Afficher les sous-fiches comme une liste compacte d’indicateurs</label><p class="field-help">Chaque sous-fiche correspond à un indicateur. Choisir une question de titre (ci-dessus), une question pour sa valeur et éventuellement une question d’unité. L’Excel SOUS_FICHES permet de préremplir un nombre variable de lignes par mesure ; seuls les champs de valeur seront modifiables par les répondants dans cet affichage.</p>${selectHtml("fiche-indicator-value","Question contenant la valeur",String(row.Indicateur_question_valeur||""),valueOpts)}${selectHtml("fiche-indicator-unit","Question contenant l’unité (facultatif)",String(row.Indicateur_question_unite||""),unitOpts)}<p class="field-help">Les indicateurs ne peuvent être ni ajoutés ni supprimés par le répondant depuis cette liste. Utilisez de préférence une question « Texte » pour accepter des valeurs chiffrées ou qualitatives ; « Nombre » si tous les indicateurs sont numériques.</p></div>`;
 }
  if(sub)h+=`<div class="editor-section"><h3>Emplacement dans la fiche parente</h3>${selectHtml("fiche-position-after","Afficher cette sous-fiche",String(row.Position_apres_question||""),positionOptions)}<p class="field-help">Choisissez où afficher les indicateurs parmi les questions de la fiche mesure. Si la question choisie est masquée par une condition ou supprimée, les sous-fiches seront affichées à la fin. Par défaut, le comportement actuel est conservé.</p></div>`;
 h+=selectHtml("fiche-default-sort","Tri par défaut à l’affichage",String(row.Tri_affichage_defaut||"recent"),[["recent","Plus récentes (comportement historique)"],["oldest","Plus anciennes"],["title_asc","Titre croissant (A → Z, numéros compris)"],["title_desc","Titre décroissant (Z → A, numéros compris)"]]);h+='<p class="field-help">Le tri change uniquement l’ordre visible pour le répondant : aucun élément Grist n’est déplacé, et les actions Modifier / Supprimer restent liées à la bonne fiche.</p>';h+=`<label class="check"><input type="checkbox" name="fiche-show-sort-control" ${row.Masquer_selecteur_tri===true||row.Masquer_selecteur_tri===1||String(row.Masquer_selecteur_tri).toLowerCase()==="true"?"":"checked"}> Afficher le choix du tri au répondant</label><p class="field-help">Si cette option est décochée, les fiches restent triées selon l’ordre choisi ci-dessus, sans afficher le menu « Trier ». Les filtres et la recherche restent disponibles.</p>`;h+=`<div class="fiche-identifier-settings"><label class="check"><input type="checkbox" name="fiche-show-identifier" id="fiche-show-identifier" ${row.Masquer_identifiant===true||row.Masquer_identifiant===1||row.Masquer_identifiant==="true"?"":"checked"}> Afficher l’identifiant de la ${sub?"sous-fiche":"fiche"}</label><label for="fiche-identifier-prefix" class="fiche-identifier-prefix-label">Préfixe de l’identifiant</label><input type="text" name="fiche-identifier-prefix" id="fiche-identifier-prefix" maxlength="80" value="${esc(String(row.Prefixe_identifiant??"").trim()||"Fiche")}" placeholder="Fiche"><p class="field-help">L’identifiant n’est qu’un repère visuel : les codes techniques et les données restent inchangés.</p><div class="fiche-identifier-preview" aria-live="polite"><span class="field-help">Aperçu : </span><strong id="fiche-identifier-preview-value"></strong></div></div><p class="field-help">Le titre principal vient de la variable choisie lorsqu’elle est renseignée ; les variables de résumé conservent leur libellé et leur valeur.</p></div></div>`;h+='<div class="fiche-editor-pane" data-fiche-pane="rules" role="tabpanel" hidden><div class="editor-section"><h3>Nombre de fiches</h3><div class="two-cols">';if(min)h+=input("fiche-min","Minimum",row[min]??0,"number");if(max)h+=input("fiche-max","Maximum",row[max]??"","number");h+='</div><p class="field-help">Laissez le maximum vide pour ne pas fixer de limite.</p></div><div class="editor-section"><h3>Filtres de la liste des fiches</h3>';if(filterThreshold)h+=input("fiche-filter-threshold","Afficher les filtres à partir de",row[filterThreshold]??5,"number");h+='<p class="field-help">Pour choisir les filtres, ouvrez directement les questions de cette fiche et cochez « Utiliser comme filtre de la liste des fiches ».</p></div>';
 const ficheConditionField=field(row,["Condition_Code"]);
 if(ficheConditionField){const currentFicheCondition=conditionByRef(row[ficheConditionField]);h+=`<div class="editor-section"><h3>Condition d’affichage</h3><p class="field-help">La ${sub?"sous-fiche":"fiche"} reste visible si aucune condition n’est définie. Les réponses déjà enregistrées sont conservées si elle devient masquée.</p><div class="condition-card"><strong>Afficher cette ${sub?"sous-fiche":"fiche"} si…</strong><div>${esc(conditionSummary(currentFicheCondition))}</div><button type="button" class="secondary-btn" id="edit-fiche-condition">${currentFicheCondition?"Modifier la condition":"Ajouter une condition"}</button></div></div>`}
 else h+='<div class="editor-section"><h3>Condition d’affichage</h3><p class="field-help">La colonne Condition_Code est introuvable dans TYPES_FICHES. Vérifiez la configuration de la table Grist.</p></div>';
 h+='<div class="editor-section"><h3>Comportement</h3>';h+=ficheBoolField(row,"Autoriser_ajout","Autoriser l’ajout");h+=ficheBoolField(row,"Autoriser_suppression","Autoriser la suppression");if(order)h+=input("fiche-order","Ordre",row[order]??0,"number");if(act)h+=`<label class="check"><input name="fiche-active" type="checkbox" ${active(row)?"checked":""}> Actif</label>`;h+='</div></div><div class="form-actions"><button class="btn btn-primary" type="submit">Enregistrer</button><button class="secondary-btn" type="button" id="duplicate-fiche-content">Dupliquer avec contenu</button><button class="secondary-btn" type="button" id="delete-fiche">Supprimer</button></div></form>';$("#properties").innerHTML=h;
 const ficheForm=$("#edit-form");
 const codeInput=ficheForm.querySelector("#fiche-technical-code");
 ficheForm.querySelector("#copy-fiche-technical-code")?.addEventListener("click",async()=>{
  const val=String(codeInput?.value||"");if(!val)return;
  try{await navigator.clipboard.writeText(val);status("Code technique copié.",false,true)}
  catch{codeInput?.focus();codeInput?.select();status("Copie non autorisée par le navigateur : code sélectionné, utilisez Ctrl+C.",false,true)}
 });
 // Chaque bouton pilote explicitement son panneau, même dans les inspecteurs étroits.
 const ficheTabs=[...ficheForm.querySelectorAll("[data-fiche-tab]")];
 const fichePanes=[...ficheForm.querySelectorAll("[data-fiche-pane]")];
 function activateFicheTab(selected){
  ficheTabs.forEach(button=>{const on=button.dataset.ficheTab===selected;button.classList.toggle("is-active",on);button.setAttribute("aria-selected",String(on));button.tabIndex=on?0:-1});
  fichePanes.forEach(pane=>{const on=pane.dataset.fichePane===selected;pane.hidden=!on;pane.style.display=on?"block":"none"});
 }
 ficheTabs.forEach(tab=>{tab.onclick=event=>{event.preventDefault();event.stopPropagation();activateFicheTab(tab.dataset.ficheTab)}});
 activateFicheTab("general");
  const showId=ficheForm.querySelector("#fiche-show-identifier"),prefixId=ficheForm.querySelector("#fiche-identifier-prefix"),previewId=ficheForm.querySelector("#fiche-identifier-preview-value");
  const refreshIdPreview=()=>{const enabled=Boolean(showId.checked);prefixId.disabled=!enabled;previewId.textContent=enabled?`${prefixId.value.trim()||"Fiche"} 001`:"Identifiant masqué";};
  showId.addEventListener("change",refreshIdPreview);prefixId.addEventListener("input",refreshIdPreview);refreshIdPreview();

 const ficheConditionButton=$("#edit-fiche-condition");if(ficheConditionButton)ficheConditionButton.onclick=()=>{try{$("#condition-builder")?.remove();$("#canvas").insertAdjacentHTML("beforeend",navConditionEditorHtml(row,"fiche"));bindNavConditionBuilder(row,"fiche")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};
 $("#duplicate-fiche-content").onclick=async()=>{try{await duplicateContainerWithContent("fiche",row)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};$("#delete-fiche").onclick=async()=>{try{await deleteFicheDefinition(row)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};
 const ficheQuestionSearch=$("#fiche-question-search");
  if(ficheQuestionSearch){
   const overview=$("#canvas .fiche-questions-overview");
   const questionCards=[...overview.querySelectorAll(".fiche-question-overview")];
   const emptyMessage=$("#fiche-question-search-empty");
   const normalize=text=>String(text||"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLocaleLowerCase("fr");
   ficheQuestionSearch.addEventListener("input",()=>{
    const term=normalize(ficheQuestionSearch.value.trim());let shown=0;
    questionCards.forEach(card=>{const title=card.querySelector("[data-open-fiche-question]")?.textContent||"";const visible=!term||normalize(title).includes(term);card.hidden=!visible;if(visible)shown++});
    if(emptyMessage)emptyMessage.hidden=shown!==0;
   });
  }
  $("#add-fiche-question").onclick=()=>addQuestionToFiche(row);if($("#add-subfiche"))$("#add-subfiche").onclick=()=>addSubFiche(row);document.querySelectorAll("[data-open-fiche-question]").forEach(x=>x.onclick=()=>select("question",x.dataset.openFicheQuestion));document.querySelectorAll("[data-open-subfiche]").forEach(x=>x.onclick=()=>select("fiche",x.dataset.openSubfiche));
 $("#edit-form").onsubmit=async e=>{e.preventDefault();const form=e.currentTarget,btn=form.querySelector('button[type="submit"]');btn.disabled=true;try{const fd=new FormData(form),ch={};if(sing)ch[sing]=fd.get("fiche-singulier");if(plur)ch[plur]=fd.get("fiche-pluriel");if(counter)ch[counter]=String(fd.get("fiche-counter")||"").trim();if(emptyMsg)ch[emptyMsg]=String(fd.get("fiche-empty-message")||"").trim();const customAddLabel=String(fd.get("fiche-add-button-label")||"").trim();if(customAddLabel||Object.prototype.hasOwnProperty.call(row,"Libelle_bouton_ajout")){await ensureFicheAddButtonColumn();ch.Libelle_bouton_ajout=customAddLabel;}await ensureFicheIdentifierColumns();const defaultSort=String(fd.get("fiche-default-sort")||"recent");if(!["recent","oldest","title_asc","title_desc"].includes(defaultSort))throw new Error("Tri d’affichage inconnu.");if(defaultSort!=="recent"||Object.prototype.hasOwnProperty.call(row,"Tri_affichage_defaut")){if(!Object.prototype.hasOwnProperty.call(row,"Tri_affichage_defaut"))await ensureFicheDefaultSortColumn();ch.Tri_affichage_defaut=defaultSort;}const hideSortControl=fd.get("fiche-show-sort-control")!=="on";if(hideSortControl||Object.prototype.hasOwnProperty.call(row,"Masquer_selecteur_tri")){if(!Object.prototype.hasOwnProperty.call(row,"Masquer_selecteur_tri"))await ensureFicheSortControlColumn();ch.Masquer_selecteur_tri=hideSortControl;}ch.Masquer_identifiant=fd.get("fiche-show-identifier")!=="on";ch.Prefixe_identifiant=String(prefixId.value||"Fiche").trim().slice(0,80)||"Fiche";if(filterThreshold){const raw=fd.get("fiche-filter-threshold");ch[filterThreshold]=raw===""?null:Math.max(0,Number(raw)||0)}if(titleRef){const v=fd.get("fiche-title-question");ch[titleRef]=v?Number(v):null}if(summaryRef){const ids=fd.getAll("fiche-summary-question").map(Number).filter(Number.isFinite);ch[summaryRef]=["L",...ids]}if(sub){
  const enabled=fd.get("fiche-indicators-compact")==="on";
  if(enabled){
    const titleId=Number(fd.get("fiche-title-question")),valueCode=String(fd.get("fiche-indicator-value")||""),unitCode=String(fd.get("fiche-indicator-unit")||"");
    const title=qs.find(q=>q.id===titleId),valueQ=qs.find(q=>codeOf(q.Question_Code)===valueCode),unitQ=qs.find(q=>codeOf(q.Question_Code)===unitCode);
    if(!title||!indicatorTextQuestionAllowed(title))throw new Error("Pour les indicateurs, choisissez une question de type Texte comme titre.");
    if(!valueQ||!indicatorValueQuestionAllowed(valueQ))throw new Error("Choisissez une question Valeur de type Texte ou Nombre.");
    if(unitCode&&(!unitQ||!indicatorTextQuestionAllowed(unitQ)))throw new Error("La question Unité doit être un texte.");
    if(new Set([codeOf(title.Question_Code),valueCode,...(unitCode?[unitCode]:[])]).size!==(unitCode?3:2))throw new Error("Les questions Titre, Valeur et Unité doivent être distinctes.");
    await ensureFicheIndicatorColumns();
    ch.Indicateurs_compacts=true;ch.Indicateur_question_valeur=valueCode;ch.Indicateur_question_unite=unitCode;
  }else if(Object.prototype.hasOwnProperty.call(row,"Indicateurs_compacts")){
    ch.Indicateurs_compacts=false;
    // Conserver les choix de questions si le mode est temporairement désactivé.
  }

  const position=String(fd.get("fiche-position-after")||"").trim();
  if(!positionOptions.some(([value])=>value===position))throw new Error("Emplacement de la sous-fiche inconnu.");
  if(position||Object.prototype.hasOwnProperty.call(row,"Position_apres_question")){
   if(!Object.prototype.hasOwnProperty.call(row,"Position_apres_question"))await ensureSubfichePositionColumn();
   ch.Position_apres_question=position;
  }
}if(min)ch[min]=Number(fd.get("fiche-min")||0);if(max){const raw=fd.get("fiche-max");ch[max]=raw===""?null:Number(raw)}if(field(row,["Autoriser_ajout"]))ch.Autoriser_ajout=fd.get("Autoriser_ajout")==="on";if(field(row,["Autoriser_suppression"]))ch.Autoriser_suppression=fd.get("Autoriser_suppression")==="on";if(order)ch[order]=Number(fd.get("fiche-order")||0);if(act)ch[act]=fd.get("fiche-active")==="on";if(ch.Maximum!=null&&ch.Minimum!=null&&ch.Maximum<ch.Minimum)throw new Error("Le maximum ne peut pas être inférieur au minimum.");await applyDesignerActions([["UpdateRecord","TYPES_FICHES",Number(row.id),ch]]);await reload();const fresh=S.data.TYPES_FICHES.find(x=>String(x.id)===String(row.id));if(fresh){S.selected={type:"fiche",row:fresh};renderTree();renderEditor()}status("Fiche enregistrée.")}catch(err){status(`Erreur : ${err?.message||err}`,true,true);btn.disabled=false}}
}
async function addSubFiche(parent){try{if(isSubFiche(parent))throw new Error("Une sous-fiche ne peut pas contenir une autre sous-fiche.");const sm=S.data.TYPES_FICHES[0]||{},v=versionRow(),values={TypeFiche_Code:unique("FICHE"),Version_Code:v.id,Parent_Code:Number(parent.id),Ordre:maxOrder((S.data.TYPES_FICHES||[]).filter(f=>ficheParentCode(f)===codeOf(parent.TypeFiche_Code)))};const sing=field(sm,["Libelle_singulier","Libellé_singulier","Libelle","Nom"]),plur=field(sm,["Libelle_pluriel","Libellé_pluriel"]);if(sing)values[sing]="Nouvelle sous-fiche";if(plur)values[plur]="Nouvelles sous-fiches";if(field(sm,["Minimum"]))values.Minimum=0;if(field(sm,["Autoriser_ajout"]))values.Autoriser_ajout=true;if(field(sm,["Autoriser_suppression"]))values.Autoriser_suppression=true;if(field(sm,["Active"]))values.Active=true;await applyDesignerActions([["AddRecord","TYPES_FICHES",null,values]]);await reload();const created=(S.data.TYPES_FICHES||[]).find(f=>codeOf(f.TypeFiche_Code)===values.TypeFiche_Code);if(!created)throw new Error("Sous-fiche créée mais introuvable après relecture.");S.selected={type:"fiche",row:created};renderTree();renderEditor();status("Sous-fiche ajoutée.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}}
async function addQuestionToFiche(fiche){try{const existing=ficheQuestions(fiche),parent=isSubFiche(fiche)?(S.data.TYPES_FICHES||[]).find(f=>codeOf(f.TypeFiche_Code)===ficheParentCode(fiche)):null,anchor=existing[0]||(parent?ficheQuestions(parent)[0]:null);if(!anchor)throw new Error("Impossible de déterminer la section : ajoutez d’abord une question à la fiche parente.");const v=versionRow(),sm=S.data.QUESTIONS[0]||{},sectionId=Number(codeOf(anchor.Section_Code)||anchor.Section_Code),pageId=codeOf(anchor.Page_Code)?Number(codeOf(anchor.Page_Code)):null,values={Question_Code:unique("Q"),Version_Code:v.id,Section_Code:sectionId,TypeFiche_Code:Number(fiche.id),Ordre:maxOrder(existing)};if(pageId&&field(sm,["Page_Code"]))values.Page_Code=pageId;const k=field(sm,["Libelle","Libellé","Question","Titre"]);if(k)values[k]="Nouvelle question";if(field(sm,["Active"]))values.Active=true;if(field(sm,["Mode_obligation"]))values.Mode_obligation="Facultative";const tk=field(sm,["Type_question","Type_reponse","Type","Format"]);if(tk)values[tk]="Texte";await applyDesignerActions([["AddRecord","QUESTIONS",null,values]]);await reload();const created=(S.data.QUESTIONS||[]).find(q=>codeOf(q.Question_Code)===values.Question_Code);if(!created)throw new Error("Question créée mais introuvable après relecture.");S.selected={type:"question",row:created};renderTree();renderEditor();status("Question ajoutée à la fiche.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}}
function referentialPrecisionFields(q){
 const refRow=referentialForQuestion(q);
 if(!refRow)return "";
 const mods=conditionModalities(q);
 if(!mods.length)return `<div class="editor-section" data-kind="referential-precisions"><h3>Précisions par modalité</h3><p class="field-help">Aucune valeur active trouvée dans ce référentiel.</p></div>`;
 return `<div class="editor-section" data-kind="referential-precisions"><h3>Précisions par modalité</h3><p class="field-help">Ajoutez une question de précision à une valeur de ce référentiel. Le référentiel partagé n’est pas modifié.</p><div class="choice-list">${mods.map(([value,lab])=>{const choice={Valeur:value,Libelle:lab},pq=precisionQuestionFor(q,choice);return `<div class="choice-row choice-card"><div class="choice-label"><span>${esc(lab)}</span><small>${esc(value)}</small></div><div class="choice-tools"><button type="button" class="secondary-btn" data-ref-precision="${esc(value)}" data-ref-label="${esc(lab)}" title="Créer ou ouvrir une question de précision">${pq?"Précision ✓":"+ Précision"}</button></div></div>`}).join("")}</div></div>`;
}
function matrixEditorFields(r){
 const lines=matrixLines(r),kind=matrixInputType(r),multi=questionType(r).toLowerCase()==="matrice_checkbox";
 let h=`<div class="editor-section" data-kind="matrix-lines"><h3>Lignes de la matrice</h3><p class="field-help">Chaque ligne possède sa propre obligation. L’ordre est modifiable directement.</p><div class="choice-list" id="matrix-line-list">${lines.map((q,i)=>`<div class="choice-row choice-card matrix-line-row" data-matrix-line-id="${q.id}"><div class="choice-label"><input data-matrix-line-label="${q.id}" value="${escapeDisplayText(label(q,"question"))}"></div><div class="choice-tools"><label class="check"><input type="checkbox" data-matrix-line-required="${q.id}" ${String(q.Mode_obligation||"")==="Obligatoire"?"checked":""}> Obligatoire</label><input class="order-input" type="number" min="1" data-matrix-line-order="${q.id}" value="${Number(q.Ordre)||i+1}" title="Ordre"><button type="button" class="choice-delete" data-remove-matrix-line="${q.id}" title="Supprimer cette ligne">🗑</button></div></div>`).join("")}</div><div class="choice-actions"><button type="button" class="secondary-btn" id="add-matrix-line">+ Ajouter une ligne</button><button type="button" class="secondary-btn" id="paste-matrix-lines">Remplacer par une liste</button><button type="button" class="secondary-btn" id="delete-all-matrix-lines">Tout supprimer</button></div><div id="bulk-matrix-lines" class="bulk-choices" style="display:none"><label>Une ligne de matrice par ligne<textarea id="bulk-matrix-lines-text" placeholder="Qualité de l’accueil&#10;Clarté des informations&#10;Organisation"></textarea></label><div class="choice-actions"><button type="button" class="secondary-btn" id="import-matrix-lines">Remplacer les lignes</button><button type="button" class="secondary-btn" id="cancel-bulk-matrix-lines">Annuler</button></div></div></div>`;
 if(kind==="choice"){
  const cs=choicesFor(r);h+=`<div class="editor-section" data-kind="matrix-columns"><h3>Colonnes / modalités</h3><p class="field-help">Ces modalités sont communes à toutes les lignes de la matrice.</p><div class="choice-list" id="choice-list">${cs.map((c,i)=>`<div class="choice-row choice-card"><div class="choice-label"><input data-choice-id="${c.id}" value="${esc(first(c,["Libelle","Libellé","Valeur"],""))}"></div><div class="choice-tools">${multi?`<label class="check choice-exclusive"><input type="checkbox" data-choice-exclusive="${c.id}" ${c.Exclusif?"checked":""}> Exclusif</label>`:""}<input class="order-input" type="number" min="1" data-choice-order="${c.id}" value="${Number(c.Ordre)||i+1}" title="Ordre"><button type="button" class="choice-delete" data-remove-choice="${c.id}" title="Supprimer cette colonne">🗑</button></div>${matrixColumnSettings(c,"choice")}</div>`).join("")}</div><div class="choice-actions"><button type="button" class="secondary-btn" id="add-choice">+ Ajouter une colonne</button><button type="button" class="secondary-btn" id="paste-choices">Remplacer par une liste</button><button type="button" class="secondary-btn" id="delete-all-choices">Tout supprimer</button></div><div id="bulk-choices" class="bulk-choices" style="display:none"><label>Une colonne par ligne<textarea id="bulk-choices-text" placeholder="Très satisfait&#10;Satisfait&#10;Peu satisfait"></textarea></label><div class="choice-actions"><button type="button" class="secondary-btn" id="import-choices">Remplacer les colonnes</button><button type="button" class="secondary-btn" id="cancel-bulk">Annuler</button></div></div></div>`;
 }else{
  const cols=matrixColumns(r),num=kind==="number";h+=`<div class="editor-section" data-kind="matrix-input-columns"><h3>Colonnes de saisie</h3><p class="field-help">Chaque cellule contiendra ${num?"un nombre":"un texte"}. Les réglages sont propres à chaque colonne. Pour une colonne numérique, Décimales : 0 = entier, 1 = un chiffre après la virgule. Pour une colonne texte, Caractères max. indique la limite de longueur.</p><div class="choice-list" id="matrix-input-column-list">${cols.map((c,i)=>`<div class="choice-row choice-card matrix-input-column-row" data-matrix-column-id="${c.id}"><div class="choice-label"><input data-matrix-column-label="${c.id}" value="${esc(c.Libelle||"")}"></div><div class="choice-tools"><label class="check"><input type="checkbox" data-matrix-column-required="${c.id}" ${c.Obligatoire?"checked":""}> Obligatoire</label>${num?`<label class="matrix-constraint-field">Minimum<input class="order-input" type="number" data-matrix-column-min="${c.id}" value="${esc(c.Minimum??"")}" placeholder="—" title="Valeur minimale autorisée"></label><label class="matrix-constraint-field">Maximum<input class="order-input" type="number" data-matrix-column-max="${c.id}" value="${esc(c.Maximum??"")}" placeholder="—" title="Valeur maximale autorisée"></label><label class="matrix-constraint-field">Décimales<input class="order-input" type="number" min="0" data-matrix-column-decimals="${c.id}" value="${esc(c.Decimales??0)}" title="Nombre de chiffres après la virgule : 0 = entier, 1 = dixième"></label>`:`<label class="matrix-constraint-field">Caractères max.<input class="order-input" type="number" min="0" data-matrix-column-length="${c.id}" value="${esc(c.Longueur_max??0)}" title="Longueur maximale du texte (nombre de caractères)"></label>`}<input class="order-input" type="number" min="1" data-matrix-column-order="${c.id}" value="${Number(c.Ordre)||i+1}" title="Ordre"><button type="button" class="choice-delete" data-remove-matrix-column="${c.id}" title="Supprimer cette colonne">🗑</button></div>${matrixColumnSettings(c,"matrix")}</div>`).join("")}</div><div class="choice-actions"><button type="button" class="secondary-btn" id="add-matrix-column">+ Ajouter une colonne</button><button type="button" class="secondary-btn" id="paste-matrix-columns">Remplacer par une liste</button><button type="button" class="secondary-btn" id="delete-all-matrix-columns">Tout supprimer</button></div><div id="bulk-matrix-columns" class="bulk-choices" style="display:none"><label>Une colonne par ligne<textarea id="bulk-matrix-columns-text" placeholder="T1&#10;T2&#10;T3&#10;T4"></textarea></label><div class="choice-actions"><button type="button" class="secondary-btn" id="import-matrix-columns">Remplacer les colonnes</button><button type="button" class="secondary-btn" id="cancel-bulk-matrix-columns">Annuler</button></div></div></div>`;
 }
 if(kind==="number"||kind==="text"){const enabled=isTrue(r[MATRIX_HEADER_CFG.enabled]),separator=String(r[MATRIX_HEADER_CFG.separator]||"-");h+=`<div class="editor-section" data-kind="matrix-multi-headers"><h3>En-têtes multi-niveaux</h3><label class="check"><input type="checkbox" name="matrix-multilevel" ${enabled?"checked":""}> Activer les en-têtes de colonnes multi-niveaux</label><div data-matrix-multilevel-settings style="${enabled?"":"display:none"}">${input("matrix-level-separator","Séparateur des niveaux",separator)}<p class="field-help">Exemple avec « - » : <code>Missions permanentes-CDI-F</code> devient trois niveaux : Missions permanentes → CDI → F. Les libellés complets des colonnes restent inchangés.</p></div></div>`;}
 const rowTotal=field(r,["Afficher_total_ligne"]),colTotal=field(r,["Afficher_total_colonne"]);if(kind==="number")h+=`<div class="editor-section"><h3>Totaux automatiques</h3>${rowTotal?`<label class="check"><input type="checkbox" name="matrix-total-row" ${r[rowTotal]?"checked":""}> Afficher un total pour chaque ligne</label>`:'<p class="field-help">Ajoutez la colonne booléenne <code>Afficher_total_ligne</code> dans QUESTIONS pour activer les totaux de lignes.</p>'}${colTotal?`<label class="check"><input type="checkbox" name="matrix-total-column" ${r[colTotal]?"checked":""}> Afficher un total pour chaque colonne</label>`:'<p class="field-help">Ajoutez la colonne booléenne <code>Afficher_total_colonne</code> dans QUESTIONS pour activer les totaux de colonnes.</p>'}<p class="field-help">Les totaux seront calculés automatiquement côté répondant et ne seront pas des cellules saisissables.</p></div>`;
 return h;
}
async function addMatrixLine(parent){
 const sm=S.data.QUESTIONS[0]||{},v=versionRow();if(!v)throw new Error("Version introuvable.");
 const code=unique("LIGNE"),vals={Question_Code:code,Version_Code:v.id,Section_Code:Number(codeOf(parent.Section_Code)||parent.Section_Code),Question_parente_Code:Number(parent.id),Ordre:maxOrder(matrixLines(parent)),Est_ligne_matrice:true};
 if(codeOf(parent.Page_Code)&&field(sm,["Page_Code"]))vals.Page_Code=Number(codeOf(parent.Page_Code));if(codeOf(parent.TypeFiche_Code)&&field(sm,["TypeFiche_Code"]))vals.TypeFiche_Code=Number(codeOf(parent.TypeFiche_Code));
 const lk=field(sm,["Libelle","Libellé","Question","Titre"]);if(lk)vals[lk]="Nouvelle ligne";const tk=field(sm,["Type_question","Type_reponse","Type","Format"]);if(tk)vals[tk]=matrixLineQuestionType(parent);if(field(sm,["Mode_obligation"]))vals.Mode_obligation="Facultative";if(field(sm,["Active"]))vals.Active=true;
 await applyDesignerActions([["AddRecord","QUESTIONS",null,vals]]);await reload();const fresh=S.data.QUESTIONS.find(q=>String(q.id)===String(parent.id));if(fresh){S.selected={type:"question",row:fresh};renderTree();renderEditor()}status("Ligne ajoutée.");
}
async function addMatrixLines(parent,labels){
 const clean=(labels||[]).map(x=>String(x||"").trim()).filter(Boolean);if(!clean.length)return;
 const sm=S.data.QUESTIONS[0]||{},v=versionRow();if(!v)throw new Error("Version introuvable.");
 const lk=field(sm,["Libelle","Libellé","Question","Titre"]),tk=field(sm,["Type_question","Type_reponse","Type","Format"]),base=maxOrder(matrixLines(parent)),actions=[];
 clean.forEach((lab,i)=>{const vals={Question_Code:unique("LIGNE"),Version_Code:v.id,Section_Code:Number(codeOf(parent.Section_Code)||parent.Section_Code),Question_parente_Code:Number(parent.id),Ordre:base+i,Est_ligne_matrice:true};if(codeOf(parent.Page_Code)&&field(sm,["Page_Code"]))vals.Page_Code=Number(codeOf(parent.Page_Code));if(codeOf(parent.TypeFiche_Code)&&field(sm,["TypeFiche_Code"]))vals.TypeFiche_Code=Number(codeOf(parent.TypeFiche_Code));if(lk)vals[lk]=lab;if(tk)vals[tk]=matrixLineQuestionType(parent);if(field(sm,["Mode_obligation"]))vals.Mode_obligation="Facultative";if(field(sm,["Active"]))vals.Active=true;actions.push(["AddRecord","QUESTIONS",null,vals])});
 await applyDesignerActions(actions);await reload();const fresh=S.data.QUESTIONS.find(q=>String(q.id)===String(parent.id));if(fresh){
  S.selected={type:"question",row:fresh};renderTree();renderEditor();
  // Le remplacement des lignes reconstruit le formulaire : rester dans Modalités > Lignes.
  // Les boutons sont créés par enhanceInspector/enhanceChoiceLists lors de renderEditor().
  document.querySelector('#edit-form .inspector-tabs [data-group="choices"]')?.click();
  document.querySelector('#edit-form .matrix-editor-tabs [data-view="lines"]')?.click();
 }status(`${clean.length} ligne${clean.length>1?"s":""} ajoutée${clean.length>1?"s":""}.`);
}
async function addMatrixColumns(parent,labels){
 const clean=(labels||[]).map(x=>String(x||"").trim()).filter(Boolean);if(!clean.length)return;const base=maxOrder(matrixColumns(parent)),actions=[];
 clean.forEach((lab,i)=>actions.push(["AddRecord","COLONNES_MATRICE",null,{ColonneMatrice_Code:unique("COLMAT"),Question_Code:Number(parent.id),Libelle:lab,Ordre:base+i,Obligatoire:false,Minimum:null,Maximum:null,Decimales:0,Longueur_max:0,Active:true}]));
 await applyDesignerActions(actions);await reload();const fresh=S.data.QUESTIONS.find(q=>String(q.id)===String(parent.id));if(fresh){S.selected={type:"question",row:fresh};renderTree();renderEditor()}status(`${clean.length} colonne${clean.length>1?"s":""} ajoutée${clean.length>1?"s":""}.`);
}
async function saveMatrixInputColumns(parent){
 const existing=matrixColumns(parent),actions=[];for(const c of existing){const el=document.querySelector(`[data-matrix-column-id="${c.id}"]`);if(!el)continue;if(el.dataset.deleted==="1"){actions.push(["RemoveRecord","COLONNES_MATRICE",Number(c.id)]);continue}const ch={},get=a=>document.querySelector(`[${a}="${c.id}"]`);const lab=get("data-matrix-column-label")?.value??c.Libelle,ord=Number(get("data-matrix-column-order")?.value||c.Ordre||0),req=Boolean(get("data-matrix-column-required")?.checked);if(String(c.Libelle||"")!==lab)ch.Libelle=lab;if(Number(c.Ordre||0)!==ord)ch.Ordre=ord;if(Boolean(c.Obligatoire)!==req)ch.Obligatoire=req;const min=get("data-matrix-column-min"),max=get("data-matrix-column-max"),dec=get("data-matrix-column-decimals"),len=get("data-matrix-column-length");if(min)ch.Minimum=min.value===""?null:Number(min.value);if(max)ch.Maximum=max.value===""?null:Number(max.value);if(dec)ch.Decimales=Number(dec.value||0);if(len)ch.Longueur_max=Number(len.value||0);Object.assign(ch,collectMatrixColumnPolicy(c,"matrix"));if(Object.keys(ch).length)actions.push(["UpdateRecord","COLONNES_MATRICE",Number(c.id),ch])}return actions;
}
async function saveMatrixLines(parent){
 const existing=matrixLines(parent),actions=[];
 for(const q of existing){const el=document.querySelector(`[data-matrix-line-id="${q.id}"]`);if(!el)continue;if(el.dataset.deleted==="1"){actions.push(["RemoveRecord","QUESTIONS",Number(q.id)]);continue}const ch={},lk=field(q,["Libelle","Libellé","Question","Titre"]),lab=document.querySelector(`[data-matrix-line-label="${q.id}"]`)?.value??label(q,"question"),ord=Number(document.querySelector(`[data-matrix-line-order="${q.id}"]`)?.value||q.Ordre||0),required=document.querySelector(`[data-matrix-line-required="${q.id}"]`)?.checked;if(lk&&String(q[lk]??"")!==lab)ch[lk]=lab;if(Number(q.Ordre||0)!==ord)ch.Ordre=ord;if(field(q,["Mode_obligation"])&&String(q.Mode_obligation||"")!==(required?"Obligatoire":"Facultative"))ch.Mode_obligation=required?"Obligatoire":"Facultative";if(Object.keys(ch).length)actions.push(["UpdateRecord","QUESTIONS",Number(q.id),ch])}
 return actions;
}

const DATA_CFG={source:"TD_Table_Source",mode:"TD_Mode",key:"TD_Key_Column",columns:"TD_Columns_Config",empty:"TD_NoData_Message",context:"TD_Context_Source",contextQuestion:"TD_Context_Question",hierarchy:"TD_Hierarchy_Mode",total:"TD_Show_Total",totalLabel:"TD_Total_Label",totalColumns:"TD_Total_Columns"};
function isDataTableQuestion(q){return String(questionType(q)).toLowerCase()==="tableau_donnees"}
async function ensureDataTableColumns(){const sm=S.data.QUESTIONS[0]||{},specs=[[DATA_CFG.source,"Text"],[DATA_CFG.mode,"Text"],[DATA_CFG.key,"Text"],[DATA_CFG.columns,"Text"],[DATA_CFG.empty,"Text"],[DATA_CFG.context,"Text"],[DATA_CFG.contextQuestion,"Text"],[DATA_CFG.hierarchy,"Text"],[DATA_CFG.total,"Bool"],[DATA_CFG.totalLabel,"Text"],[DATA_CFG.totalColumns,"Text"]],actions=[];for(const [id,type] of specs)if(!Object.prototype.hasOwnProperty.call(sm,id))actions.push(["AddColumn","QUESTIONS",id,{type}]);if(actions.length){await applyDesignerActions(actions);await reload()}}
function dataColumns(q){try{return JSON.parse(q?.[DATA_CFG.columns]||"[]")}catch{return []}}
const MSG_CFG={enabled:"MP_Actif",sourceQuestion:"MP_Question_Source",defaultText:"MP_Texte_Defaut",rules:"MP_Regles",hierarchy:"MP_Heritage_Descendants"};
async function ensurePersonalizedMessageColumns(){let raw;try{raw=await grist.docApi.fetchTable("QUESTIONS")}catch{throw new Error("La table QUESTIONS est introuvable.")}const have=new Set(Object.keys(raw||{})),specs=[[MSG_CFG.enabled,"Bool"],[MSG_CFG.sourceQuestion,"Text"],[MSG_CFG.defaultText,"Text"],[MSG_CFG.rules,"Text"],[MSG_CFG.hierarchy,"Bool"]],actions=specs.filter(([n])=>!have.has(n)).map(([n,t])=>["AddColumn","QUESTIONS",n,{type:t}]);if(actions.length){await applyDesignerActions(actions);await reload()}}
function personalizedMessageRules(q){try{const x=JSON.parse(q?.[MSG_CFG.rules]||"[]");return Array.isArray(x)?x:[]}catch{return []}}
function messageSourceQuestions(q){return sortByOrder((S.data.QUESTIONS||[]).filter(x=>vm(x)&&String(x.id)!==String(q.id)&&!isMatrixLine(x)&&!isDisplayBlock(x)&&conditionModalities(x).length))}
function personalizedMessageFields(q){if(displayBlockKind(q)!=="description")return "";const qs=messageSourceQuestions(q),rules=personalizedMessageRules(q),src=String(q?.[MSG_CFG.sourceQuestion]||"");return `<div class="editor-section"><h3>Message personnalisé</h3><label class="check"><input name="mp-enabled" type="checkbox" ${q?.[MSG_CFG.enabled]?"checked":""}> Personnaliser ce texte selon une réponse / variable participant</label>${selectHtml("mp-source-question","Variable utilisée",src,[["","— Sélectionner —"],...qs.map(x=>[codeOf(x.Question_Code),`${label(x,"question")} (${codeOf(x.Question_Code)})`])])}${input("mp-default-text","Message par défaut",q?.[MSG_CFG.defaultText]||"","textarea")}<label class="check"><input name="mp-descendants" type="checkbox" ${q?.[MSG_CFG.hierarchy]?"checked":""}> Appliquer aussi aux descendants lorsqu’aucun message plus précis n’existe</label><div class="form-actions"><button type="button" class="secondary-btn" id="mp-import">Importer Excel / CSV</button><input id="mp-file" type="file" accept=".xlsx,.csv" hidden></div><p class="field-help">Import attendu : colonne MODALITE puis colonne MESSAGE. Une ligne par modalité. L’import remplace les correspondances actuelles.</p><div class="hint">${rules.length} message${rules.length>1?"s":""} personnalisé${rules.length>1?"s":""} configuré${rules.length>1?"s":""}.</div><p class="field-help">Modifiez autant de messages que nécessaire, puis cliquez une seule fois sur « Enregistrer tous les messages ». Aucune modification n’est appliquée avant l’enregistrement.</p><div class="mp-rules">${rules.slice(0,100).map((r,i)=>`<div class="mp-rule-card"><label class="mp-rule-value">Modalité<input name="mp-rule-value-${i}" value="${esc(r.value||"")}" placeholder="Modalité"></label><label class="mp-rule-message">Message<textarea name="mp-rule-text-${i}" rows="5" placeholder="Message personnalisé">${esc(r.text||"")}</textarea></label></div>`).join("")}${rules.length>100?`<p class="field-help">${rules.length-100} autre(s) correspondance(s) sont conservées. Utilisez l’import pour les remplacer en masse.</p>`:""}</div><div class="form-actions"><button type="button" class="secondary-btn" id="mp-add-rule">+ Ajouter un message</button><button type="button" class="btn btn-primary" id="mp-save-all">Enregistrer tous les messages</button></div></div>`}
async function importPersonalizedMessages(q,file){await ensurePersonalizedMessageColumns();const wb=await readWorkbook(file);let sheet=wb.sheets[0];if(wb.sheets.length>1){const names=wb.sheets.map((x,i)=>`${i+1}. ${x.name}`).join("\\n"),ans=prompt(`Quelle feuille importer ?\\n${names}`,"1");sheet=wb.sheets[Math.max(0,Math.min(wb.sheets.length-1,Number(ans||1)-1))]}const rows=sheet.rows.filter(r=>r.some(v=>String(v??"").trim()!==""));if(rows.length<2)throw new Error("Le fichier ne contient aucune correspondance.");const head=rows[0].map(x=>String(x??"").trim().toUpperCase()),vi=head.findIndex(x=>["MODALITE","MODALITÉ","VALEUR","CODE","STRUCTURE"].includes(x)),ti=head.findIndex(x=>["MESSAGE","TEXTE","TEXTE_PERSONNALISE","TEXTE PERSONNALISE"].includes(x));if(vi<0||ti<0)throw new Error("Le fichier doit contenir les colonnes MODALITE et MESSAGE.");const rules=[];for(const r of rows.slice(1)){const value=String(r[vi]??"").trim(),text=String(r[ti]??"").trim();if(value&&text)rules.push({value,text})}if(!rules.length)throw new Error("Aucune ligne MODALITE / MESSAGE exploitable.");await applyDesignerActions([["UpdateRecord","QUESTIONS",Number(q.id),{[MSG_CFG.rules]:JSON.stringify(rules)}]]);await reload();const fresh=S.data.QUESTIONS.find(x=>String(x.id)===String(q.id));S.selected={type:"question",row:fresh};renderTree();renderEditor();status(`${rules.length} message(s) personnalisé(s) importé(s).`)}
function fillPersonalizedMessageChanges(r,f,ch){if(displayBlockKind(r)!=="description")return;ch[MSG_CFG.enabled]=f.get("mp-enabled")==="on";ch[MSG_CFG.sourceQuestion]=String(f.get("mp-source-question")||"");ch[MSG_CFG.defaultText]=String(f.get("mp-default-text")||"");ch[MSG_CFG.hierarchy]=f.get("mp-descendants")==="on";const old=personalizedMessageRules(r),visible=document.querySelectorAll('#edit-form [name^="mp-rule-value-"]').length,rules=[];for(let i=0;i<visible;i++){const value=String(f.get(`mp-rule-value-${i}`)||"").trim(),text=String(f.get(`mp-rule-text-${i}`)||"").trim();if(value&&text)rules.push({value,text})}if(old.length>100)rules.push(...old.slice(100));ch[MSG_CFG.rules]=JSON.stringify(rules)}

function dataTotalColumns(q){try{const v=JSON.parse(q?.[DATA_CFG.totalColumns]||"[]");return Array.isArray(v)?v:[]}catch{return []}}
function parseDataNumber(v){if(typeof v==="number")return Number.isFinite(v)?v:null;let x=String(v??"").trim().replace(/\s/g,"").replace(/€/g,"");if(!x)return null;if(x.includes(",")&&x.includes(".")){if(x.lastIndexOf(",")>x.lastIndexOf("."))x=x.replace(/\./g,"").replace(",",".");else x=x.replace(/,/g,"")}else x=x.replace(",",".");const n=Number(x);return Number.isFinite(n)?n:null}
function dataTableFields(q){const cols=dataColumns(q),mode=q?.[DATA_CFG.mode]||"all",key=q?.[DATA_CFG.key]||cols[0]?.id||"",ctx=q?.[DATA_CFG.context]||"campaign",ctxQ=q?.[DATA_CFG.contextQuestion]||"",hier=q?.[DATA_CFG.hierarchy]||"exact";const qs=(S.data.QUESTIONS||[]).filter(x=>vm(x)&&String(x.id)!==String(q.id)&&!isMatrixLine(x)&&!isDataTableQuestion(x));return `<div class="editor-section data-table-config"><h3>Tableau de données</h3><div class="td-config-tabs" role="tablist" aria-label="Paramètres du tableau de données"><button type="button" class="td-config-tab is-active" data-td-tab="data" aria-selected="true">Données</button><button type="button" class="td-config-tab" data-td-tab="columns" aria-selected="false">Colonnes</button><button type="button" class="td-config-tab" data-td-tab="display" aria-selected="false">Affichage</button></div><div class="td-config-pane" data-td-pane="data"><p class="field-help">Importez un fichier Excel ou CSV. La première ligne doit contenir les noms des colonnes.</p><div class="form-actions"><a class="secondary-btn" href="./modele-tableau-donnees.xlsx" download>Télécharger le modèle Excel</a><button type="button" class="btn btn-primary" id="import-data-table">Importer / remplacer les données</button><input id="data-table-file" type="file" accept=".xlsx,.csv" hidden></div><div id="data-import-info" class="hint">${q?.[DATA_CFG.source]?`Source actuelle : ${esc(q[DATA_CFG.source])}`:"Aucune donnée importée."}</div></div><div class="td-config-pane" data-td-pane="display" hidden>${selectHtml("td-mode","Affichage",mode,[["all","Identique pour tous les répondants"],["personalized","Personnalisé selon le répondant"]])}<div data-td-personalized>${selectHtml("td-key","Colonne clé",key,cols.length?cols.map(c=>[c.id,c.label]):[["","Importez d’abord un fichier"]])}${selectHtml("td-context","Valeur utilisée pour filtrer",ctx,[["campaign","Structure / contexte du lien ou de la campagne"],["question","Réponse à une question"]])}<div data-td-context-question>${selectHtml("td-context-question","Question source",ctxQ,[["","Sélectionner…"],...qs.map(x=>[codeOf(x.Question_Code),label(x,"question")])])}</div>${selectHtml("td-hierarchy","Correspondance",hier,[["exact","Valeur exacte"],["value_children","Valeur + enfants directs"],["value_descendants","Valeur + tous les descendants"]])}</div>${input("td-empty","Message si aucune donnée",q?.[DATA_CFG.empty]||"Aucune donnée à afficher.")}</div><div class="td-config-pane" data-td-pane="columns" hidden><div class="data-columns-config"><h4>Colonnes affichées</h4><p class="field-help">Déplacez les colonnes avec les flèches. Ouvrez « Options » pour modifier leur libellé ou visibilité.</p>${cols.length?[...cols].sort((a,b)=>Number(a.order??0)-Number(b.order??0)).map((c,i)=>`<div class="data-column-row"><span class="td-col-name">${esc(c.label||c.id)}</span><button type="button" class="secondary-btn td-col-options" aria-expanded="false">Options</button><div class="data-column-move"><button type="button" class="secondary-btn td-move-up" aria-label="Monter cette colonne" title="Monter cette colonne">↑</button><button type="button" class="secondary-btn td-move-down" aria-label="Descendre cette colonne" title="Descendre cette colonne">↓</button></div><div class="td-col-detail" hidden><label class="check"><input type="checkbox" name="td-col-show-${esc(c.id)}" ${c.show!==false?"checked":""}> Afficher cette colonne</label><label>Libellé affiché<input name="td-col-label-${esc(c.id)}" value="${esc(c.label)}"></label></div><input name="td-col-order-${esc(c.id)}" type="hidden" value="${Number(c.order??i+1)}"></div>`).join(""):'<p class="hint">Importez un fichier pour configurer les colonnes.</p>'}</div><div class="data-total-config"><label class="check"><input type="checkbox" name="td-show-total" ${q?.[DATA_CFG.total]?"checked":""}> Afficher une ligne de total</label>${input("td-total-label","Libellé de la ligne de total",q?.[DATA_CFG.totalLabel]||"Total")}<div><div class="field-help">Colonnes à additionner</div>${cols.length?cols.map(c=>`<label class="check"><input type="checkbox" name="td-total-col-${esc(c.id)}" ${dataTotalColumns(q).includes(c.id)?"checked":""}> ${esc(c.label)}</label>`).join(""):'<span class="hint">Importez d’abord des données.</span>'}</div></div></div></div>`}
function bindDataTableConfigTabs(scope){
 const root=scope?.querySelector(".data-table-config");if(!root)return;
 const tabs=[...root.querySelectorAll(".td-config-tab")],panes=[...root.querySelectorAll(".td-config-pane")];
 const activate=name=>{tabs.forEach(tab=>{const active=tab.dataset.tdTab===name;tab.classList.toggle("is-active",active);tab.setAttribute("aria-selected",String(active))});panes.forEach(pane=>{pane.hidden=pane.dataset.tdPane!==name});const preview=root.querySelector("[data-td-preview]");if(preview)preview.hidden=name!=="columns"&&name!=="display"};
 tabs.forEach(tab=>tab.addEventListener("click",()=>activate(tab.dataset.tdTab)));
 root.querySelectorAll(".td-col-options").forEach(btn=>btn.addEventListener("click",()=>{const detail=btn.closest(".data-column-row")?.querySelector(".td-col-detail");if(!detail)return;detail.hidden=!detail.hidden;btn.setAttribute("aria-expanded",String(!detail.hidden))}));
 activate("data");
}
function bindDataTableColumnArrows(scope){
 const list=scope?.querySelector(".data-columns-config");if(!list)return;
 const refresh=()=>{const rows=[...list.querySelectorAll(".data-column-row")];rows.forEach((row,i)=>{const order=row.querySelector('input[name^="td-col-order-"]');if(order)order.value=String(i+1);const up=row.querySelector(".td-move-up"),down=row.querySelector(".td-move-down");if(up)up.disabled=i===0;if(down)down.disabled=i===rows.length-1})};
 list.querySelectorAll(".data-column-row").forEach(row=>{const move=direction=>{const sibling=direction<0?row.previousElementSibling:row.nextElementSibling;if(!sibling||!sibling.classList.contains("data-column-row"))return;if(direction<0)list.insertBefore(row,sibling);else list.insertBefore(sibling,row);refresh();markEditorDirty()};row.querySelector(".td-move-up")?.addEventListener("click",()=>move(-1));row.querySelector(".td-move-down")?.addEventListener("click",()=>move(1))});
 refresh();
}
// Aperçu local : aucune action Grist et aucune mutation du questionnaire.
function bindDataTableLivePreview(form,q){
 const root=form?.querySelector(".data-table-config"),canvas=$("#canvas");
 if(!root||!canvas)return;
 let output=canvas.querySelector(".designer-live-preview");
 if(!output){output=document.createElement("div");output.className="designer-live-preview";canvas.append(output);}
 output.classList.add("td-canvas-preview");
 const drawContent=html=>{if(!root.isConnected||S.selected?.type!=="question"||String(S.selected.row?.id)!==String(q.id))return;output.innerHTML=`<div class="td-canvas-heading"><strong>Tableau de données — aperçu de construction</strong><span class="field-help">Simulation locale · non enregistrée</span></div>${html}`;};
 const source=String(q?.[DATA_CFG.source]||"").trim();let rows=[],loading=Boolean(source),failed=false;
 const draw=()=>{
  const ordered=[...root.querySelectorAll(".data-column-row")].map((node,i)=>{
   const name=node.querySelector('input[name^="td-col-order-"]')?.name||"";
   const id=name.slice("td-col-order-".length);
   return {id,order:i,label:node.querySelector('input[name^="td-col-label-"]')?.value||id,show:Boolean(node.querySelector('input[name^="td-col-show-"]')?.checked)};
  }).filter(c=>c.show);
  const personalized=form.elements["td-mode"]?.value==="personalized";
  const notice=personalized?'<p class="field-help">Aperçu non filtré : les lignes propres à chaque répondant seront filtrées dans le Questionnaire.</p>':"";
  if(!source){drawContent(notice+'<p class="field-help">Importez des données pour prévisualiser le tableau.</p>');return}
  if(loading){drawContent("Chargement des données d’aperçu…");return}
  if(failed){drawContent("Impossible de charger les lignes du tableau. Les réglages restent modifiables.");return}
  if(!ordered.length){drawContent(notice+'<p class="field-help">Toutes les colonnes sont masquées.</p>');return}
  const showTotal=Boolean(form.elements["td-show-total"]?.checked),totalLabel=String(form.elements["td-total-label"]?.value||"Total");
  const totalSet=new Set([...root.querySelectorAll('input[name^="td-total-col-"]:checked')].map(x=>x.name.slice("td-total-col-".length)));
  const body=rows.slice(0,8).map(r=>`<tr>${ordered.map(c=>`<td>${esc(r[c.id]??"")}</td>`).join("")}</tr>`).join("");
  const total=showTotal?`<tr class="data-total-row">${ordered.map((c,i)=>`<td><strong>${totalSet.has(c.id)?esc(String(rows.map(r=>parseDataNumber(r[c.id])).filter(n=>n!==null).reduce((a,b)=>a+b,0))):(i===0?esc(totalLabel):"")}</strong></td>`).join("")}</tr>`:"";
  drawContent(notice+`<div class="preview-data-table"><table><thead><tr>${ordered.map(c=>`<th>${esc(c.label)}</th>`).join("")}</tr></thead><tbody>${body||`<tr><td colspan="${ordered.length}">${esc(form.elements["td-empty"]?.value||"Aucune donnée à afficher.")}</td></tr>`}${total}</tbody></table></div>`+(rows.length>8?`<p class="field-help">8 lignes affichées sur ${rows.length} (aperçu limité).</p>`:""));
 };
 // Le déplacement des colonnes est détecté par l’événement sur les flèches,
 // sans imposer de modification à bindDataTableColumnArrows.
 root.addEventListener("click",e=>{if(e.target.closest(".td-move-up, .td-move-down"))queueMicrotask(draw)});
 root.addEventListener("input",()=>queueMicrotask(draw));root.addEventListener("change",()=>queueMicrotask(draw));
 draw();
 if(source)grist.docApi.fetchTable(source).then(raw=>{rows=rowsFromTable(raw);loading=false;draw()}).catch(()=>{loading=false;failed=true;draw()});
}
function cleanColumnId(name,i){let x=String(name||`Colonne_${i+1}`).normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^A-Za-z0-9_]+/g,"_").replace(/^_+|_+$/g,"");if(!x)x=`Colonne_${i+1}`;if(/^\d/.test(x))x=`C_${x}`;return x.slice(0,60)}
async function importDataTable(q,file){
 // Lire et contrôler la nouvelle source avant toute opération de remplacement.
 const wb=await readWorkbook(file);
 if(!wb.sheets?.length)throw new Error("Le fichier ne contient aucune feuille exploitable.");
 let sheet=wb.sheets[0];
 if(wb.sheets.length>1){
  const names=wb.sheets.map((x,i)=>`${i+1}. ${x.name}`).join("\n");
  const ans=prompt(`Quelle feuille importer ?\n${names}`,"1");
  if(ans===null)return;
  const index=Number(ans);
  if(!Number.isInteger(index)||index<1||index>wb.sheets.length)throw new Error("Numéro de feuille invalide.");
  sheet=wb.sheets[index-1];
 }
 const rows=sheet.rows.filter(r=>r.some(v=>String(v??"").trim()!==""));
 if(rows.length<1)throw new Error("La feuille est vide.");
 const headers=rows[0].map((v,i)=>String(v||`Colonne ${i+1}`).trim()||`Colonne ${i+1}`);
 const seen=new Set(),cols=headers.map((h,i)=>{let id=cleanColumnId(h,i),base=id,n=2;while(seen.has(id))id=`${base}_${n++}`;seen.add(id);return {id,label:h,order:i+1,show:true}});
 const dataRows=rows.slice(1).filter(r=>r.some(v=>String(v??"").trim()!==""));
 const table=`GD_${cleanColumnId(codeOf(q.Question_Code)||String(q.id),0)}`.slice(0,55);
 let previous=null;
 try{previous=await grist.docApi.fetchTable(table)}catch{}
 const previousCount=previous?rowsFromTable(previous).length:0;
 const originalSource=String(q?.[DATA_CFG.source]||"").trim();
 const replacing=Boolean(previous||originalSource);
 const message=`Fichier : ${file.name}\nFeuille : ${sheet.name}\nNouvelles données : ${dataRows.length} ligne(s), ${cols.length} colonne(s).`+
  (replacing?`\nDonnées déjà associées : ${previousCount} ligne(s) dans ${previous?table:originalSource}.\n\nATTENTION : l'import remplace les données de ce tableau. Cette opération est irréversible. Continuer ?`:
  "\n\nCréer ce tableau de données ?");
 if(!confirm(message)){status("Import annulé : aucune donnée remplacée.",false,true);return}
 // Ne modifier le document qu'après confirmation. Conserver le mécanisme d'écriture existant.
 await ensureDataTableColumns();
 if(previous)await applyDesignerActions([["RemoveTable",table]]);
 const colDefs=cols.map(c=>({id:c.id,type:"Text",isFormula:false,formula:""}));
 await applyDesignerActions([["AddTable",table,colDefs]]);
 const actions=[];
 for(const row of dataRows){const vals={};cols.forEach((c,i)=>vals[c.id]=row[i]==null?"":String(row[i]));actions.push(["AddRecord",table,null,vals])}
 for(let i=0;i<actions.length;i+=200)await applyDesignerActions(actions.slice(i,i+200));
 await reload();
 const fresh=S.data.QUESTIONS.find(x=>String(x.id)===String(q.id))||q;
 const ch={[DATA_CFG.source]:table,[DATA_CFG.columns]:JSON.stringify(cols),[DATA_CFG.key]:cols[0]?.id||"",[DATA_CFG.mode]:fresh[DATA_CFG.mode]||"all",[DATA_CFG.empty]:fresh[DATA_CFG.empty]||"Aucune donnée à afficher.",[DATA_CFG.context]:fresh[DATA_CFG.context]||"campaign",[DATA_CFG.hierarchy]:fresh[DATA_CFG.hierarchy]||"exact"};
 await applyDesignerActions([["UpdateRecord","QUESTIONS",Number(q.id),ch]]);
 await reload();
 const updated=S.data.QUESTIONS.find(x=>String(x.id)===String(q.id));
 S.selected={type:"question",row:updated};renderTree();renderEditor();
 status(`Import ${file.name} terminé : ${actions.length} ligne(s), ${cols.length} colonne(s) depuis « ${sheet.name} ».`,false,true);
}

function fillDataTableChanges(q,f,ch){if(!isDataTableQuestion(q))return;ch[DATA_CFG.mode]=String(f.get("td-mode")||"all");ch[DATA_CFG.key]=String(f.get("td-key")||"");ch[DATA_CFG.empty]=String(f.get("td-empty")||"Aucune donnée à afficher.");ch[DATA_CFG.context]=String(f.get("td-context")||"campaign");ch[DATA_CFG.contextQuestion]=String(f.get("td-context-question")||"");ch[DATA_CFG.hierarchy]=String(f.get("td-hierarchy")||"exact");ch[DATA_CFG.total]=f.get("td-show-total")==="on";ch[DATA_CFG.totalLabel]=String(f.get("td-total-label")||"Total");const totalCols=dataColumns(q).filter(c=>f.get(`td-total-col-${c.id}`)==="on").map(c=>c.id);ch[DATA_CFG.totalColumns]=JSON.stringify(totalCols);const cols=dataColumns(q).map((c,i)=>({...c,show:f.get(`td-col-show-${c.id}`)==="on",label:String(f.get(`td-col-label-${c.id}`)||c.label),order:Number(f.get(`td-col-order-${c.id}`)||i+1)}));ch[DATA_CFG.columns]=JSON.stringify(cols)}

const IND_CFG={questions:"Indicateurs_Questions",stats:"Indicateurs_Stats",chart:"Indicateurs_Graphique",config:"Indicateurs_Config",toc:"Indicateurs_Dans_Sommaire"};
async function ensureIndicatorColumns(){let raw;try{raw=await grist.docApi.fetchTable("QUESTIONS")}catch{return}const have=new Set(Object.keys(raw||{})),specs=[[IND_CFG.questions,"Text"],[IND_CFG.stats,"Text"],[IND_CFG.chart,"Text"],[IND_CFG.config,"Text"],[IND_CFG.toc,"Bool"]],acts=specs.filter(([n])=>!have.has(n)).map(([n,type])=>["AddColumn","QUESTIONS",n,{type}]);if(acts.length){await applyDesignerActions(acts);await reload()}}
function indicatorEligibleQuestions(q){return (S.data.QUESTIONS||[]).filter(x=>active(x)&&vm(x)&&!isMatrixLine(x)&&!isDisplayBlock(x)&&String(x.id)!==String(q.id))}
function indicatorSelectedCodes(q){try{const x=JSON.parse(q?.[IND_CFG.questions]||"[]");return Array.isArray(x)?x.map(String):[]}catch{return []}}
function indicatorConfig(q){try{const x=JSON.parse(q?.[IND_CFG.config]||"{}");return x&&typeof x==="object"&&!Array.isArray(x)?x:{}}catch{return {}}}
function indicatorTokenSelected(selected,token,legacy=""){return selected.has(token)||(legacy&&selected.has(legacy))}
function indicatorQuestionIsNumeric(x){return /nombre|montant|num|decimal|décimal|entier|float|currency/.test(questionType(x).toLowerCase())}
function indicatorQuestionIsCategorical(x){return /radio|liste|choix|case/.test(questionType(x).toLowerCase())}
function indicatorChecks(token,options,chosen){return `<div style="display:flex;gap:12px;flex-wrap:wrap;margin:6px 0 4px 24px">${options.map(([v,l])=>`<label class="check"><input type="checkbox" name="indicator-stat::${esc(token)}" value="${esc(v)}" ${chosen.includes(v)?"checked":""}> ${esc(l)}</label>`).join("")}</div>`}
function indicatorFicheDescendantCodes(ft){const start=String(codeOf(ft?.TypeFiche_Code)||"");if(!start)return [];const out=[],walk=parent=>{for(const f of (S.data.TYPES_FICHES||[]).filter(x=>active(x)&&vm(x)&&String(ficheParentCode(x)||"")===String(parent))){const c=String(codeOf(f.TypeFiche_Code)||"");if(c&&!out.includes(c)){out.push(c);walk(c)}}};walk(start);return out}
function indicatorGroupOptions(kind,src){if(kind==="f"){const target=String(codeOf(src?.TypeFiche_Code)||""),desc=new Set(indicatorFicheDescendantCodes(src)),eligible=indicatorEligibleQuestions(src),principal=eligible.filter(x=>!ref(x.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")).map(x=>[`q:${String(codeOf(x.Question_Code))}`,`Questions principales — ${label(x,"question")} (${codeOf(x.Question_Code)})`]),same=eligible.filter(x=>String(ref(x.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code"))===target).map(x=>[`fq:${target}:${String(codeOf(x.Question_Code))}`,`${isSubFiche(src)?"Sous-fiche":"Fiche"} « ${label(src,"fiche")} » — ${label(x,"question")} (${codeOf(x.Question_Code)})`]),children=eligible.filter(x=>desc.has(String(ref(x.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")))).map(x=>{const tc=String(ref(x.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")),ft=(S.data.TYPES_FICHES||[]).find(f=>String(codeOf(f.TypeFiche_Code))===tc);return [`fq:${tc}:${String(codeOf(x.Question_Code))}`,`${ft?`${isSubFiche(ft)?"Sous-fiche":"Fiche"} « ${label(ft,"fiche")} »`:tc} — ${label(x,"question")} (${codeOf(x.Question_Code)})`]});return [...principal,...same,...children]}const srcCode=String(codeOf(src.Question_Code));if(kind==="fq"){const tc=String(ref(src.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code"));return indicatorEligibleQuestions(src).filter(x=>String(codeOf(x.Question_Code))!==srcCode&&String(ref(x.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code"))===tc).map(x=>[String(codeOf(x.Question_Code)),`${label(x,"question")} (${codeOf(x.Question_Code)})`])}return indicatorEligibleQuestions(src).filter(x=>String(codeOf(x.Question_Code))!==srcCode&&!ref(x.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")).map(x=>[String(codeOf(x.Question_Code)),`${label(x,"question")} (${codeOf(x.Question_Code)})`])}
function indicatorPerSourceConfig(token,kind,src,cfg){const c=cfg[token]||{},legacyStats=String(c.stats||"").split(",").filter(Boolean);let opts=[],defaults=[],chartOptions=[["none","Aucun graphique"]];if(kind==="f"){opts=[["total","Nombre total de fiches"],["withAny","Nombre de répondants avec au moins une fiche"],["mean","Nombre moyen de fiches par répondant"],["min","Nombre minimum de fiches par répondant"],["max","Nombre maximum de fiches par répondant"]];defaults=["total"]}else if(indicatorQuestionIsNumeric(src)){opts=[["count","Nombre de valeurs renseignées"],["sum","Somme"],["mean","Moyenne"],["median","Médiane"],["min","Minimum"],["max","Maximum"]];defaults=["count","sum","mean"];chartOptions=[["none","Aucun graphique"],["bar","Barres"]]}else if(indicatorQuestionIsCategorical(src)){opts=[["count","Effectifs"],["percent","Pourcentages"]];defaults=["count","percent"];chartOptions=[["none","Aucun graphique"],["bar","Barres"],["pie","Camembert"]]}else{opts=[["count","Nombre de réponses renseignées"]];defaults=["count"]}const chosen=legacyStats.length?legacyStats:defaults,chart=String(c.chart||"none"),display=String(c.display||"both"),groups=indicatorGroupOptions(kind,src),groupBy=String(c.groupBy||"");return `<div class="indicator-item-config" style="margin-left:24px;padding:6px 0 8px"><div class="field-help">À afficher :</div>${indicatorChecks(token,opts,chosen)}<label style="display:block;margin:8px 0 8px 24px">Libellé personnalisé de l’indicateur (facultatif)<input type="text" name="indicator-label::${esc(token)}" value="${esc(c.label||"")}" placeholder="Ex. Nombre d’événements" style="display:block;width:100%;max-width:480px"></label>${groups.length?selectHtml(`indicator-group::${token}`,kind==="f"?"Ventiler le nombre de fiches par":"Ventiler / croiser par",groupBy,[["","— Aucune ventilation —"],...groups]):""}${chartOptions.length>1?selectHtml(`indicator-chart::${token}`,"Graphique pour cette variable",chart,chartOptions)+selectHtml(`indicator-display::${token}`,"Mode d’affichage",display,[["both","Tableau + graphique"],["chart","Graphique uniquement"],["table","Tableau uniquement"]]):""}</div>`}
function indicatorQuestionChoice(x,selected,cfg,kind="q",typeCode=""){const qc=String(codeOf(x.Question_Code)),token=kind==="fq"?`fq:${typeCode}:${qc}`:`q:${qc}`;return `<div style="margin-left:${kind==="fq"?"22px":"0"}"><label class="check"><input type="checkbox" name="indicator-question" value="${esc(token)}" ${indicatorTokenSelected(selected,token,kind==="q"?qc:"")?"checked":""}> ${escapeDisplayText(label(x,"question"))} <span class="field-help">(${esc(qc)})</span></label>${indicatorPerSourceConfig(token,kind,x,cfg)}</div>`}
function indicatorFicheChoice(ft,selected,cfg,compact=false){const fc=String(codeOf(ft.TypeFiche_Code)),token=`f:${fc}`,kind=isSubFiche(ft)?"Sous-fiche":"Fiche",qs=ficheQuestions(ft).filter(x=>!isMatrixLine(x)&&!isDisplayBlock(x));return `<div class="indicator-source-group" style="margin:10px 0;padding:9px;border:1px solid #dfe3e8;border-radius:8px"><label class="check"><input type="checkbox" name="indicator-question" value="${esc(token)}" ${selected.has(token)?"checked":""}> <strong>${compact?`Nombre de fiches (${esc(fc)})`:`${esc(kind)} — ${escapeDisplayText(label(ft,"fiche"))}`}</strong></label>${indicatorPerSourceConfig(token,"f",ft,cfg)}${qs.map(x=>indicatorQuestionChoice(x,selected,cfg,"fq",fc)).join("")||'<div class="field-help" style="margin-left:22px">Aucune question analysable dans cette fiche.</div>'}</div>`}
function indicatorFicheGroups(fts,selected,cfg){const groups=new Map();for(const ft of fts){const name=String(label(ft,"fiche")||"Fiche").trim(),key=name.toLocaleLowerCase("fr");if(!groups.has(key))groups.set(key,{name,rows:[]});groups.get(key).rows.push(ft)}return [...groups.values()].map(g=>`<details class="indicator-picker-fiche" data-indicator-search="${esc(g.name.toLowerCase())}" open><summary><strong>${esc(g.name)}</strong> <span class="field-help">${g.rows.length>1?`${g.rows.length} définitions techniques`:""}</span></summary>${g.rows.map(ft=>indicatorFicheChoice(ft,selected,cfg,true)).join("")}</details>`).join("")}
function indicatorCompositeMembers(q){return indicatorEligibleQuestions(q).filter(x=>indicatorQuestionIsNumeric(x)).map(x=>{const code=String(codeOf(x.Question_Code)),fc=String(ref(x.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")||""),ft=(S.data.TYPES_FICHES||[]).find(f=>String(codeOf(f.TypeFiche_Code))===fc),token=fc?`fq:${fc}:${code}`:`q:${code}`;return{token,label:`${ft?`${label(ft,"fiche")} — `:""}${label(x,"question")} (${code})`}})}
function indicatorCompositeEditor(id,config,members){const c=config||{},selected=new Set(c.members||[]),customLabels=c.labels&&typeof c.labels==="object"?c.labels:{};return `<div class="indicator-composite-row" data-composite-id="${esc(id)}" style="border:1px solid #dfe3e8;border-radius:8px;padding:12px;margin:10px 0"><div style="display:flex;justify-content:space-between;gap:12px"><strong>Indicateur regroupé</strong><button type="button" class="secondary-btn" data-remove-composite>Supprimer</button></div><label>Titre de l'indicateur<input type="text" data-composite-title value="${esc(c.title||"")}" placeholder="Ex. Total prévisionnel des dépenses"></label><div class="field-help">Sélectionnez les questions numériques à afficher ensemble. Pour chaque ligne, vous pouvez remplacer le libellé d'origine par un titre plus court :</div><div style="max-height:360px;overflow:auto;border:1px solid #e5e7eb;padding:8px">${members.map(m=>`<div class="composite-member-row" style="padding:7px 3px;border-bottom:1px solid #eef0f2"><label class="check"><input type="checkbox" data-composite-member value="${esc(m.token)}" ${selected.has(m.token)?"checked":""}> ${esc(m.label)}</label><label style="display:block;margin:4px 0 0 23px">Libellé personnalisé (facultatif)<input type="text" data-composite-member-label="${esc(m.token)}" value="${esc(customLabels[m.token]||"")}" placeholder="Libellé d'origine si vide" style="width:100%"></label></div>`).join("")}</div><label class="check"><input type="checkbox" data-composite-sum ${c.sum?"checked":""}> Afficher la somme des montants sélectionnés</label></div>`}
function indicatorLocation(q){const sc=ref(q.Section_Code,S.data.SECTIONS,"Section_Code"),section=(S.data.SECTIONS||[]).find(x=>String(codeOf(x.Section_Code))===String(sc)),pc=section?ref(section.Page_Code,S.data.PAGES,"Page_Code"):"",page=(S.data.PAGES||[]).find(x=>String(codeOf(x.Page_Code))===String(pc));return {page,section}}
function indicatorGroupHtml(title,questions,selected,cfg,open=false){const selectedCount=questions.filter(x=>{const code=String(codeOf(x.Question_Code));return indicatorTokenSelected(selected,`q:${code}`,code)}).length;return `<details class="indicator-picker-group" ${open||selectedCount?"open":""}><summary><strong>${esc(title)}</strong> <span class="field-help">${selectedCount}/${questions.length} sélectionnée(s)</span></summary><div class="indicator-picker-items">${questions.map(x=>`<div class="indicator-picker-entry" data-indicator-search="${esc(`${label(x,"question")} ${codeOf(x.Question_Code)} ${title}`.toLowerCase())}" data-indicator-selected="${indicatorTokenSelected(selected,`q:${String(codeOf(x.Question_Code))}`,String(codeOf(x.Question_Code)))?"1":"0"}">${indicatorQuestionChoice(x,selected,cfg)}</div>`).join("")}</div></details>`}
function indicatorFields(q){if(displayBlockKind(q)!=="indicators")return "";const selected=new Set(indicatorSelectedCodes(q)),cfg=indicatorConfig(q),all=indicatorEligibleQuestions(q),principal=all.filter(x=>!ref(x.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")),fts=sortByOrder((S.data.TYPES_FICHES||[]).filter(x=>active(x)&&vm(x))),pages=current().pages,sections=current().sections;const categorized=new Set(),groups=[];for(const p of pages){const pc=String(codeOf(p.Page_Code)),part=[];for(const sec of sections.filter(x=>String(ref(x.Page_Code,S.data.PAGES,"Page_Code"))===pc)){const sc=String(codeOf(sec.Section_Code)),questions=principal.filter(x=>String(ref(x.Section_Code,S.data.SECTIONS,"Section_Code"))===sc);questions.forEach(x=>categorized.add(String(x.id)));if(questions.length)part.push(indicatorGroupHtml(`Section : ${label(sec,"section")}`,questions,selected,cfg))}if(part.length)groups.push(`<details class="indicator-picker-page" open><summary><strong>Page : ${escapeDisplayText(label(p,"page"))}</strong></summary>${part.join("")}</details>`)}const other=principal.filter(x=>!categorized.has(String(x.id)));if(other.length)groups.push(indicatorGroupHtml("Questions sans page ou section identifiée",other,selected,cfg));const chosen=principal.filter(x=>indicatorTokenSelected(selected,`q:${String(codeOf(x.Question_Code))}`,String(codeOf(x.Question_Code)))).length;return `<div class="editor-section"><h3>Indicateurs</h3><p class="field-help">Choisissez les questions à analyser, classées par page et section. Les réglages statistiques restent associés à chaque variable. Les résultats sont calculés pour la campagne du lien répondant.</p><div class="indicator-picker-toolbar"><input type="search" data-indicator-search-input placeholder="Rechercher une question ou un code…" aria-label="Rechercher un indicateur"><label class="check"><input type="checkbox" data-indicator-selected-only> Afficher seulement les indicateurs sélectionnés</label><span class="field-help" data-indicator-count>${chosen} question(s) principale(s) sélectionnée(s)</span></div><div class="choice-list indicator-picker-list"><h4>Questions principales</h4>${groups.join("")||'<span class="field-help">Aucune question principale analysable.</span>'}<h4>Fiches et sous-fiches</h4>${indicatorFicheGroups(fts,selected,cfg)||'<span class="field-help">Aucune fiche définie.</span>'}</div><div class="editor-section"><h4>Indicateurs regroupés</h4><p class="field-help">Regroupez plusieurs montants dans un même bloc, et choisissez si leur somme doit être affichée. Les montants des fiches sont additionnés sur les fiches de la campagne.</p><div data-composite-list>${Object.entries(cfg.__composites||{}).map(([id,c])=>indicatorCompositeEditor(id,c,indicatorCompositeMembers(q))).join("")}</div><button type="button" class="secondary-btn" data-add-composite>+ Ajouter un indicateur regroupé</button></div><label class="check"><input type="checkbox" name="indicator-toc" ${q?.[IND_CFG.toc]===false||q?.[IND_CFG.toc]===0||String(q?.[IND_CFG.toc]).toLowerCase()==="false"?"":"checked"}> Afficher ce bloc comme accès direct dans le sommaire</label></div>`}
function bindIndicatorPicker(form){const search=form?.querySelector('[data-indicator-search-input]'),only=form?.querySelector('[data-indicator-selected-only]');if(!search||!only)return;const update=()=>{const term=search.value.trim().toLocaleLowerCase('fr'),selectedOnly=only.checked;for(const el of form.querySelectorAll('.indicator-picker-entry')){const checked=Boolean(el.querySelector('input[name="indicator-question"]:checked'));el.dataset.indicatorSelected=checked?'1':'0';el.hidden=Boolean((term&&!el.dataset.indicatorSearch.includes(term))||(selectedOnly&&!checked))}for(const el of form.querySelectorAll('.indicator-picker-fiche')){const matchesLabel=el.dataset.indicatorSearch.includes(term),boxes=[...el.querySelectorAll('input[name="indicator-question"]')],matchesQuestion=boxes.some(b=>b.closest('label')?.textContent.toLocaleLowerCase('fr').includes(term)),hasSelected=boxes.some(b=>b.checked);el.hidden=Boolean((term&&!matchesLabel&&!matchesQuestion)||(selectedOnly&&!hasSelected))}for(const g of form.querySelectorAll('.indicator-picker-group')){const visible=[...g.querySelectorAll('.indicator-picker-entry')].some(e=>!e.hidden);g.hidden=!visible;if(term&&visible)g.open=true;const count=[...g.querySelectorAll('.indicator-picker-entry input[name="indicator-question"]:checked')].length;const hint=g.querySelector('summary .field-help');if(hint)hint.textContent=`${count}/${g.querySelectorAll('.indicator-picker-entry').length} sélectionnée(s)`}for(const page of form.querySelectorAll('.indicator-picker-page')){const visible=[...page.querySelectorAll('.indicator-picker-group')].some(e=>!e.hidden);page.hidden=!visible;if(term&&visible)page.open=true}const count=form.querySelector('[data-indicator-count]');if(count)count.textContent=`${form.querySelectorAll('.indicator-picker-entry input[name="indicator-question"]:checked').length} question(s) principale(s) sélectionnée(s)`};const add=form.querySelector('[data-add-composite]'),list=form.querySelector('[data-composite-list]');if(add&&list){add.addEventListener('click',()=>{const id='GROUP_'+Date.now().toString(36)+'_'+Math.random().toString(36).slice(2,7),q=S.selected?.row;list.insertAdjacentHTML('beforeend',indicatorCompositeEditor(id,{},indicatorCompositeMembers(q)))});list.addEventListener('click',e=>{const btn=e.target.closest('[data-remove-composite]');if(btn)btn.closest('[data-composite-id]')?.remove()})}search.addEventListener('input',update);only.addEventListener('change',update);form.addEventListener('change',e=>{if(e.target.matches('input[name="indicator-question"]'))update()});update()}

function fillIndicatorChanges(q,f,ch){if(displayBlockKind(q)!=="indicators")return;const selected=f.getAll("indicator-question").map(String),cfg={};for(const token of selected){const stats=f.getAll(`indicator-stat::${token}`).map(String),chart=String(f.get(`indicator-chart::${token}`)||"none"),display=String(f.get(`indicator-display::${token}`)||"both"),groupBy=String(f.get(`indicator-group::${token}`)||"");cfg[token]={stats,chart,display,groupBy,label:String(f.get(`indicator-label::${token}`)||"").trim()}}const groups={};for(const el of document.querySelectorAll('[data-composite-list] [data-composite-id]')){const id=el.dataset.compositeId,title=el.querySelector('[data-composite-title]')?.value.trim()||'Indicateur regroupé',members=[...el.querySelectorAll('[data-composite-member]:checked')].map(x=>x.value);if(!members.length)throw new Error(`L'indicateur regroupé « ${title} » doit contenir au moins une question numérique.`);const labels={};for(const token of members){const input=[...el.querySelectorAll('[data-composite-member-label]')].find(x=>x.getAttribute('data-composite-member-label')===token);const custom=String(input?.value||'').trim();if(custom)labels[token]=custom}groups[id]={title,members,sum:Boolean(el.querySelector('[data-composite-sum]')?.checked),labels}}cfg.__composites=groups;for(const id of Object.keys(groups))selected.push('g:'+id);ch[IND_CFG.questions]=JSON.stringify(selected);ch[IND_CFG.config]=JSON.stringify(cfg);ch[IND_CFG.toc]=f.get("indicator-toc")==="on"}

const TOC_CFG={columns:"Sommaire_Colonnes",order:"Sommaire_Ordre"};
function tocOrder(q){try{const x=JSON.parse(q?.[TOC_CFG.order]||"[]");return Array.isArray(x)?x.map(String):[]}catch{return []}}
function tocConfigFields(q){const pages=sortByOrder((S.data.PAGES||[]).filter(p=>vm(p)&&active(p))),saved=tocOrder(q),rank=new Map(saved.map((c,i)=>[String(c),i]));const ordered=[...pages].sort((a,b)=>{const ac=String(codeOf(a.Page_Code)),bc=String(codeOf(b.Page_Code)),ai=rank.has(ac)?rank.get(ac):9999,bi=rank.has(bc)?rank.get(bc):9999;return ai-bi||Number(a.Ordre||0)-Number(b.Ordre||0)});const cols=Math.max(1,Math.min(3,Number(q?.[TOC_CFG.columns]||1)));return `<div class="editor-section toc-config"><h3>Présentation du sommaire</h3>${selectHtml("toc-columns","Nombre de colonnes",String(cols),[["1","1 colonne"],["2","2 colonnes"],["3","3 colonnes"]])}<p class="field-help">Le libellé / titre ci-dessus est le titre du sommaire. Laissez-le vide pour masquer le titre. Le texte d’introduction est affiché juste avant les liens du sommaire.</p><h4>Ordre des pages</h4><p class="field-help">Utilisez les flèches pour déplacer les pages dans le sommaire. Les sections restent rattachées à leur page.</p><div class="toc-order-list">${ordered.map((p,i)=>`<div class="toc-order-row" data-toc-page="${esc(codeOf(p.Page_Code))}"><input type="hidden" name="toc-order-${esc(codeOf(p.Page_Code))}" value="${i+1}"><span class="toc-order-label">${escapeDisplayText(label(p,"page"))}</span><div class="toc-order-actions"><button type="button" class="toc-move-up" aria-label="Monter ${escapeDisplayText(label(p,"page"))}" title="Monter" ${i===0?"disabled":""}>↑</button><button type="button" class="toc-move-down" aria-label="Descendre ${escapeDisplayText(label(p,"page"))}" title="Descendre" ${i===ordered.length-1?"disabled":""}>↓</button></div></div>`).join("")||'<span class="field-help">Aucune page disponible.</span>'}</div></div>`}
function bindTocOrderArrows(scope){const list=scope?.querySelector(".toc-order-list");if(!list)return;const refresh=()=>{const rows=[...list.querySelectorAll(".toc-order-row")];rows.forEach((row,i)=>{row.querySelector('input[type="hidden"]').value=String(i+1);row.querySelector(".toc-move-up").disabled=i===0;row.querySelector(".toc-move-down").disabled=i===rows.length-1})};list.querySelectorAll(".toc-order-row").forEach(row=>{for(const [klass,offset] of [["toc-move-up",-1],["toc-move-down",1]]){row.querySelector("."+klass).onclick=()=>{const siblings=[...list.querySelectorAll(".toc-order-row")],index=siblings.indexOf(row),next=siblings[index+offset];if(!next)return;if(offset<0)list.insertBefore(row,next);else list.insertBefore(next,row);refresh();const form=list.closest("form");if(form)form.dataset.dirty="1"}}})}

function fillTocChanges(q,f,ch){if(displayBlockKind(q)!=="toc")return;if(field(q,[TOC_CFG.columns]))ch[TOC_CFG.columns]=Math.max(1,Math.min(3,Number(f.get("toc-columns")||1)));if(field(q,[TOC_CFG.order])){const pages=(S.data.PAGES||[]).filter(p=>vm(p)&&active(p)).map((p,i)=>({code:String(codeOf(p.Page_Code)),n:Number(f.get(`toc-order-${codeOf(p.Page_Code)}`)||9999),i})).sort((a,b)=>a.n-b.n||a.i-b.i);ch[TOC_CFG.order]=JSON.stringify(pages.map(x=>x.code))}}
// Contrôles de cohérence numériques, indépendants des conditions de visibilité.
const COHERENCE_COLUMN="Controle_coherence_JSON";
function coherenceSources(target){return (S.data.QUESTIONS||[]).filter(q=>active(q)&&vm(q)&&!isMatrixLine(q)&&!isDisplayBlock(q)&&String(q.id)!==String(target.id)&&/nombre|montant|num|entier|décimal|decimal/i.test(questionType(q))&&String(codeOf(q.TypeFiche_Code)||"")===String(codeOf(target.TypeFiche_Code)||""));}
function coherenceSettings(q){try{const v=JSON.parse(String(q[COHERENCE_COLUMN]||"{}"));return v&&typeof v==="object"?v:{}}catch{return {}}}
function coherenceFields(q){if(!/nombre|montant|num|entier|décimal|decimal/i.test(questionType(q))||isMatrixLine(q))return "";const cfg=coherenceSettings(q),sources=coherenceSources(q);return `<div class="editor-section" data-kind="coherence"><h3>Contrôle de cohérence entre questions</h3><p class="field-help">Les valeurs min./max. et les modalités exclusives existent déjà. Ce contrôle compare deux réponses numériques du même niveau (questionnaire ou fiche). Une réponse vide n’entraîne pas de comparaison.</p><label class="check"><input type="checkbox" name="coherence-enabled" ${cfg.enabled?"checked":""}> Activer une comparaison</label>${selectHtml("coherence-source","Comparer à la question",String(cfg.source||""),[["","— Choisir une question numérique —"],...sources.map(x=>[String(codeOf(x.Question_Code)),`${label(x,"question")} (${codeOf(x.Question_Code)})`])])}${selectHtml("coherence-op","La valeur saisie doit être",String(cfg.operator||"<="),[["<=","Inférieure ou égale à"],["<","Inférieure à"],[">=","Supérieure ou égale à"],[">","Supérieure à"],["=","Égale à"],["!=","Différente de"]])}${selectHtml("coherence-level","Niveau",String(cfg.level||"blocking"),[["blocking","Erreur bloquante"],["warning","Avertissement non bloquant"]])}${input("coherence-message","Message au répondant",String(cfg.message||""))}<p class="field-help">Laissez le message vide pour utiliser un texte automatique. Une erreur bloquante empêche la validation et l'enregistrement de la fiche ; un avertissement n'empêche pas l'enregistrement.</p></div>`}
async function ensureCoherenceColumn(){const raw=await grist.docApi.fetchTable("QUESTIONS");if(Object.prototype.hasOwnProperty.call(raw,COHERENCE_COLUMN))return;await applyDesignerActions([["AddColumn","QUESTIONS",COHERENCE_COLUMN,{type:"Text"}]]);}
const REF_EXCLUSIVE_COLUMN="Modalites_ref_exclusives_JSON";
function referenceExclusiveCodes(q){try{const parsed=JSON.parse(String(q?.[REF_EXCLUSIVE_COLUMN]||"[]"));return new Set(Array.isArray(parsed)?parsed.map(String):[])}catch{return new Set()}}
function referenceChoicesForQuestion(q,referentialCode){const refRow=(S.data.REFERENTIELS||[]).find(x=>String(codeOf(x.Referentiel_Code))===String(referentialCode));if(!refRow)return[];const source=String(refRow.Type_source||"VALEURS_REFERENTIELS").toUpperCase();if(source==="STRUCTURES")return sortStructuresByOrder((S.data.STRUCTURES||[]).filter(active)).map(x=>({code:String(codeOf(x.Structure_Code)),text:String(first(x,["Nom","Libelle","Libellé","Structure_Code"],codeOf(x.Structure_Code)))}));return sortByOrder((S.data.VALEURS_REFERENTIELS||[]).filter(x=>active(x)&&String(ref(x.Referentiel_Code,S.data.REFERENTIELS,"Referentiel_Code"))===String(referentialCode))).map(x=>({code:String(codeOf(x.ValeurRef_Code)),text:String(first(x,["Libelle","Libellé","Valeur","ValeurRef_Code"],codeOf(x.ValeurRef_Code)))}))}
function referenceExclusiveEditor(q,referentialCode){const values=referenceChoicesForQuestion(q,referentialCode),selected=referenceExclusiveCodes(q);if(!referentialCode||!values.length)return '<p class="field-help">Choisissez un référentiel pour configurer les modalités exclusives.</p>';return `<p class="field-help">Exclusivité propre à cette question : une modalité cochée désélectionne les autres. Le référentiel partagé n’est pas modifié.</p><div class="reference-exclusive-list">${values.map(v=>`<label class="check"><input type="checkbox" name="ref-exclusive" value="${esc(v.code)}" ${selected.has(v.code)?"checked":""}> ${esc(v.text)} <span class="field-help">(${esc(v.code)})</span></label>`).join("")}</div>`}
async function ensureReferenceExclusiveColumn(){const raw=await grist.docApi.fetchTable("QUESTIONS");if(!Object.prototype.hasOwnProperty.call(raw,REF_EXCLUSIVE_COLUMN))await applyDesignerActions([["AddColumn","QUESTIONS",REF_EXCLUSIVE_COLUMN,{type:"Text"}]]);}
function bindReferenceExclusiveEditor(q){const form=$("#edit-form"),select=form?.elements?.referential,host=form?.querySelector("[data-ref-exclusive-settings]");if(!host||!select)return;const refresh=()=>{host.innerHTML=referenceExclusiveEditor(q,String(select.value||""));markEditorDirty(form)};select.addEventListener("change",refresh)}
function questionFields(r){const typeKey=field(r,["Type_question","Type_reponse","Type","Format"]),req=field(r,["Mode_obligation"]),ro=field(r,["Lecture_seule"]),hidden=field(r,["Masquee"]),min=field(r,["Valeur_min"]),max=field(r,["Valeur_max"]),lmin=field(r,["Longueur_min"]),lmax=field(r,["Longueur_max"]),dec=field(r,["Nb_decimales"]),def=field(r,["Valeur_par_defaut"]),refKey=field(r,["Referentiel_Code"]);let h='<div class="editor-section"><h3>Réponse</h3>';const displayKind=displayBlockKind(r);h+=input("variable",displayKind?"Code du bloc (modifiable)":"Nom de la variable",codeOf(r.Question_Code)||"");h+=`<p class="field-help">${displayKind?"Identifiant du bloc texte ou de présentation. Pour corriger une ancienne duplication, donnez-lui un code distinct du bloc original.":"Identifiant technique utilisé dans les résultats (lettres, chiffres et _). Il doit être unique dans cette version."}</p>`;
 if(typeKey){let opts=[...TYPES];const cur=String(r[typeKey]??"");if(cur&&!opts.some(x=>x[0]===cur))opts.unshift([cur,`${cur} (valeur actuelle)`]);h+=selectHtml("qtype",displayKind?"Type d’élément":"Type de question",cur,opts)}
 if(!displayKind)h+=`<div data-kind="list-multiple"><label class="check"><input name="list-multiple" type="checkbox" ${isTrue(r.Selection_multiple)?"checked":""}> Autoriser plusieurs réponses dans la liste déroulante</label><p class="field-help">Le répondant pourra cocher plusieurs modalités dans la liste puis les retirer individuellement. Les listes existantes restent en sélection unique par défaut.</p></div>`;
 if(displayKind){h+=`<p class="field-help">${displayKind==="toc"?"Ce bloc affiche automatiquement le sommaire à cet emplacement. Il ne crée aucune réponse.":"Ce bloc affiche son titre et son texte à cet emplacement. Il ne crée aucune réponse."}</p></div>`;if(displayKind==="toc")h+=tocConfigFields(r);if(displayKind==="description")h+=conditionFields(r);return h;}
 if(req)h+=selectHtml("required","Caractère obligatoire",r[req]??"Facultative",[["Facultative","Facultative"],["Obligatoire","Obligatoire"]]);
 if(refKey){const current=ref(r[refKey],S.data.REFERENTIELS,"Referentiel_Code");h+=`<div data-kind="choice-ref">${selectHtml("referential","Référentiel",current,[["","Aucun"],...S.data.REFERENTIELS.filter(active).map(x=>[codeOf(x.Referentiel_Code),first(x,["Nom","Libelle","Referentiel_Code"],codeOf(x.Referentiel_Code))])])}</div>`}
 if(refKey)h+=`<div class="editor-section" data-ref-exclusive-panel><h3>Modalités exclusives du référentiel</h3><div data-ref-exclusive-settings>${referenceExclusiveEditor(r,ref(r[refKey],S.data.REFERENTIELS,"Referentiel_Code"))}</div></div>`;
 h+='</div><div class="editor-section"><h3>Validation et comportement</h3>';
 if(min||max||dec)h+='<div class="two-cols" data-kind="numeric">'+(min?input("min","Valeur minimale",r[min]??"","number"):"")+(max?input("max","Valeur maximale",r[max]??"","number"):"")+(dec?input("decimals","Nombre de décimales",r[dec]??"","number"):"")+"</div>";
 if(min||max||dec)h+='<p class="field-help">Pour les nombres : 0 décimale = nombre entier ; 1 décimale = un chiffre après la virgule ; 2 = deux chiffres. Les valeurs minimale et maximale sont indépendantes.</p>';
 if(lmin||lmax)h+='<div class="two-cols" data-kind="text-length">'+(lmin?input("lmin","Longueur minimale",r[lmin]??"","number"):"")+(lmax?input("lmax","Longueur maximale",r[lmax]??"","number"):"")+"</div>";
 if(lmin||lmax)h+='<p class="field-help">Les longueurs minimale et maximale correspondent au nombre de caractères autorisés.</p>';
 if(def)h+=`<div data-kind="default">${input("default","Valeur par défaut",r[def]??"")}</div>`;
 if(ro)h+=`<label class="check"><input name="readonly" type="checkbox" ${r[ro]?"checked":""}> Lecture seule</label>`;if(ro)h+=`<div data-hide-empty-readonly-setting ${isPlainTextQuestionType(r)&&isTrue(r[ro])?"":"hidden"}><label class="check"><input name="hide-empty-readonly-text" type="checkbox" ${isTrue(r[HIDE_EMPTY_READONLY_COLUMN])?"checked":""}> Masquer cette question si la réponse est vide</label><p class="field-help">Pour les questions Texte / Texte long en lecture seule : masque le libellé et le champ s’ils sont vides, sans modifier la condition de visibilité définie plus bas. Les réponses déjà enregistrées sont conservées.</p></div>`;if(hidden)h+=`<label class="check"><input name="hidden" type="checkbox" ${r[hidden]?"checked":""}> Masquée</label>`;if(field(r,["Masquer_si_choix_unique"]))h+=`<label class="check" data-kind="choice-ref"><input name="hide-single-choice" type="checkbox" ${isTrue(r.Masquer_si_choix_unique)?"checked":""}> Sélectionner automatiquement le choix unique</label><p class="field-help" data-kind="choice-ref">Si la liste déroulante filtrée ne propose qu’un choix, celui-ci est sélectionné automatiquement et la question est masquée.</p>`;h+="</div>";
 if(isDataTableQuestion(r)){h+=dataTableFields(r);h+=conditionFields(r);return h}
 h+=conditionFields(r);
 if(isMatrixQuestion(r)){h+=matrixEditorFields(r);return h}
 const cs=choicesFor(r);h+='<div class="editor-section" data-kind="direct-choices"><h3>Modalités complémentaires (ou sans référentiel)</h3><p class="field-help">Ces modalités manuelles peuvent compléter celles du référentiel choisi. Si vous souhaitez utiliser seulement le référentiel, cliquez sur « Tout supprimer » puis sur « Enregistrer ». Attention : supprimer des modalités déjà utilisées dans une enquête peut affecter les réponses existantes. Faites ce changement uniquement sur une version de test ou avant diffusion.</p><p class="field-help">Vous pouvez rendre chaque modalité disponible selon une condition ou créer automatiquement une question de précision. Enregistrez d’abord une nouvelle modalité avant de lui ajouter ces réglages.</p><div class="choice-list" id="choice-list">'+cs.map((c,i)=>{const cc=conditionByRef(c.Condition_Code),pq=precisionQuestionFor(r,c),isMulti=isMultiChoiceType(first(r,["Type_question","Type_reponse","Type","Format"],""),r);return `<div class="choice-row choice-card"><div class="choice-label"><input data-choice-id="${c.id}" value="${esc(first(c,["Libelle","Libellé","Valeur"],""))}"></div><div class="choice-tools"><input type="hidden" data-choice-order="${c.id}" value="${Number(c.Ordre)||i+1}">${isMulti?`<label class="check choice-exclusive" title="Pour une question à choix multiples, cette modalité désélectionne les autres"><input type="checkbox" data-choice-exclusive="${c.id}" ${c.Exclusif?"checked":""}> Exclusif</label>`:""}<button type="button" class="secondary-btn" data-choice-condition="${c.id}" title="Condition de disponibilité">${cc?"Condition ✓":"Condition"}</button><button type="button" class="secondary-btn" data-choice-precision="${c.id}" title="Créer ou ouvrir une question de précision">${pq?"Précision ✓":"+ Précision"}</button><button type="button" class="choice-delete" data-remove-choice="${c.id}" title="Supprimer ce choix" aria-label="Supprimer ce choix">🗑</button></div></div>`}).join("")+'</div><div class="choice-actions"><button type="button" class="secondary-btn" id="add-choice">+ Ajouter un choix</button><button type="button" class="secondary-btn" id="paste-choices">Remplacer par une liste</button><button type="button" class="secondary-btn" id="delete-all-choices">Tout supprimer</button></div><div id="bulk-choices" class="bulk-choices" style="display:none"><label>Un choix par ligne<textarea id="bulk-choices-text" placeholder="Choix 1&#10;Choix 2&#10;Choix 3"></textarea></label><div class="choice-actions"><button type="button" class="secondary-btn" id="import-choices">Remplacer les choix</button><button type="button" class="secondary-btn" id="cancel-bulk">Annuler</button></div></div></div>';h+=referentialPrecisionFields(r);return h}


function choiceValue(c){return String(codeOf(c?.Choix_Code)||first(c,["Valeur","Libelle","Libellé"],""))}
function precisionQuestionFor(sourceQ,choice){const expected=choiceValue(choice),isMulti=isMultiChoiceType(first(sourceQ,["Type_question","Type_reponse","Type","Format"],""),sourceQ),expectedOp=isMulti?"contient":"=";return (S.data.QUESTIONS||[]).find(q=>{const cond=conditionByRef(q.Condition_affichage_Code);if(!cond)return false;const rules=rulesForCondition(cond);return rules.length===1&&String(codeOf(rules[0].Question_source_Code))===String(sourceQ.id)&&String(rules[0].Operateur||"=")===expectedOp&&String(rules[0].Valeur_comparaison??"")===expected})||null}
function normalizeVariableName(v){return String(v||"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toUpperCase().replace(/[^A-Z0-9_]+/g,"_").replace(/^_+|_+$/g,"").replace(/_+/g,"_")}
function variableExists(code,exceptId=null){return (S.data.QUESTIONS||[]).some(q=>String(q.id)!==String(exceptId??"")&&vm(q)&&String(codeOf(q.Question_Code)).toUpperCase()===String(code).toUpperCase())}
function suggestPrecisionCode(q){const base=normalizeVariableName(codeOf(q.Question_Code)||"QUESTION")||"QUESTION";let code=`${base}_PRECISION`,n=2;while(variableExists(code)){code=`${base}_PRECISION_${n++}`}return code}
function precisionEditorHtml(sourceQ,choice){const existing=precisionQuestionFor(sourceQ,choice),choiceLabel=first(choice,["Libelle","Libellé","Valeur"],"cette modalité"),title=existing?label(existing,"question"):`Précisez : ${choiceLabel}`,required=existing?String(existing.Mode_obligation||"")==="Obligatoire":true;return `<div class="condition-builder" id="precision-builder"><h3>Question de précision</h3><p class="field-help">Une vraie question conditionnelle sera utilisée : elle ne s’affichera que lorsque « ${esc(choiceLabel)} » est sélectionné.</p>${input("precision-title","Libellé de la question",title)}${input("precision-variable","Nom de la variable",existing?codeOf(existing.Question_Code):suggestPrecisionCode(sourceQ))}<label class="check"><input name="precision-required" type="checkbox" ${required?"checked":""}> Réponse obligatoire lorsque la question est affichée</label><div class="form-actions">${existing?'<button type="button" class="btn btn-primary" id="open-precision">Ouvrir la question</button>':'<button type="button" class="btn btn-primary" id="create-precision">Créer la question</button>'}<button type="button" class="secondary-btn" id="cancel-precision">Annuler</button></div></div>`}
function sameRef(a,b){return String(codeOf(a)||"")===String(codeOf(b)||"")}
async function createPrecisionQuestion(sourceQ,choice,title,required,variable){const v=versionRow();if(!v)throw new Error("Version introuvable.");const order=Number(sourceQ.Ordre)||0,sourceFiche=codeOf(sourceQ.TypeFiche_Code),siblings=(S.data.QUESTIONS||[]).filter(q=>String(q.id)!==String(sourceQ.id)&&sameRef(q.Section_Code,sourceQ.Section_Code)&&String(codeOf(q.TypeFiche_Code)||"")===String(sourceFiche||"")&&(Number(q.Ordre)||0)>order);if(siblings.length)await applyDesignerActions(siblings.map(q=>["UpdateRecord","QUESTIONS",Number(q.id),{Ordre:(Number(q.Ordre)||0)+1}]));const condCode=unique("COND");await applyDesignerActions([["AddRecord","CONDITIONS",null,{Condition_Code:condCode,Version_Code:v.id,Nom:`Précision — ${choiceValue(choice)}`,Operateur_global:"AND",Active:true}]]);await reload();const cond=S.data.CONDITIONS.find(c=>codeOf(c.Condition_Code)===condCode);if(!cond)throw new Error("Condition de précision créée mais introuvable.");const sm=S.data.QUESTIONS[0]||{},cleanVar=normalizeVariableName(variable);if(!cleanVar)throw new Error("Indiquez un nom de variable.");if(variableExists(cleanVar))throw new Error("Ce nom de variable est déjà utilisé dans cette version.");const vals={Question_Code:cleanVar,Version_Code:v.id,Section_Code:codeOf(sourceQ.Section_Code)?Number(codeOf(sourceQ.Section_Code)):sourceQ.Section_Code,Ordre:order+1,Condition_affichage_Code:cond.id};if(field(sm,["Question_parente_Code"]))vals.Question_parente_Code=Number(sourceQ.id);if(codeOf(sourceQ.Page_Code))vals.Page_Code=Number(codeOf(sourceQ.Page_Code));if(codeOf(sourceQ.TypeFiche_Code))vals.TypeFiche_Code=Number(codeOf(sourceQ.TypeFiche_Code));const titleKey=field(sm,["Libelle","Libellé","Question","Titre"]);if(titleKey)vals[titleKey]=title;const typeKey=field(sm,["Type_question","Type_reponse","Type","Format"]);if(typeKey)vals[typeKey]="Texte";if(field(sm,["Mode_obligation"]))vals.Mode_obligation=required?"Obligatoire":"Facultative";if(field(sm,["Active"]))vals.Active=true;await applyDesignerActions([["AddRecord","QUESTIONS",null,vals],["AddRecord","REGLES_CONDITION",null,{Regle_Code:unique("RCOND"),Condition_Code:cond.id,Ordre:1,Source:"Question",Question_source_Code:Number(sourceQ.id),Operateur:(isMultiChoiceType(first(sourceQ,["Type_question","Type_reponse","Type","Format"],""),sourceQ)?"contient":"="),Valeur_comparaison:choiceValue(choice)}]]);await reload();const created=precisionQuestionFor(S.data.QUESTIONS.find(q=>String(q.id)===String(sourceQ.id))||sourceQ,choice);if(!created)throw new Error("Question de précision créée mais introuvable après relecture.");S.selected={type:"question",row:created};renderTree();renderEditor();status("Question de précision créée.")}
function bindPrecisionBuilder(sourceQ,choice){const box=$("#precision-builder");if(!box)return;$("#cancel-precision").onclick=()=>box.remove();const existing=precisionQuestionFor(sourceQ,choice);if(existing&&$("#open-precision"))$("#open-precision").onclick=()=>{S.selected={type:"question",row:existing};renderTree();renderEditor();status("Question de précision ouverte.")};if(!existing&&$("#create-precision"))$("#create-precision").onclick=async()=>{try{const title=box.querySelector('[name="precision-title"]')?.value.trim()||"Précisez",variable=box.querySelector('[name="precision-variable"]')?.value.trim()||suggestPrecisionCode(sourceQ),required=box.querySelector('[name="precision-required"]')?.checked??true;await createPrecisionQuestion(sourceQ,choice,title,required,variable)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}}}

function conditionByRef(v){const id=codeOf(v);return S.data.CONDITIONS.find(c=>String(c.id)===String(id))||null}
function rulesForCondition(c){if(!c)return[];return sortByOrder(S.data.REGLES_CONDITION.filter(r=>String(codeOf(r.Condition_Code))===String(c.id)))}
function conditionSummary(c){if(!c)return"Aucune";const rules=rulesForCondition(c),logic=String(c.Operateur_global||"AND").toUpperCase();if(!rules.length)return first(c,["Nom","Condition_Code"],"Condition");return rules.map(r=>{const q=S.data.QUESTIONS.find(x=>String(x.id)===String(codeOf(r.Question_source_Code)));const raw=String(r.Valeur_comparaison??""),ch=(S.data.CHOIX_QUESTIONS||[]).find(c=>String(codeOf(c.Choix_Code))===raw),shown=ch?first(ch,["Libelle","Libellé","Valeur"],raw):raw;return `${label(q||{},"question")} ${r.Operateur||"="} ${shown}`}).map((v,i)=>`${i+1}. ${v}`).join(logic.startsWith("EXPR:")?" ; ":` ${logic==="OR"?"OU":"ET"} `)+(logic.startsWith("EXPR:")?` [${logic.slice(5)}]`:"")}
function conditionFields(r){const ak=field(r,["Condition_affichage_Code"]),ok=field(r,["Condition_obligation_Code"]);let h='<div class="editor-section"><h3>Conditions d’affichage et de saisie</h3><p class="field-help">Ces règles s’appliquent au répondant. Sans condition, la question suit son comportement normal.</p>';if(ak){const c=conditionByRef(r[ak]);h+=`<div class="condition-card"><strong>Visibilité de la question</strong><p class="field-help">Afficher uniquement lorsque la condition est remplie.</p><div class="condition-summary">${esc(conditionSummary(c))}</div><button type="button" class="secondary-btn" data-edit-condition="display">${c?"Modifier":"Ajouter une condition"}</button></div>`}if(ok){const c=conditionByRef(r[ok]);h+=`<div class="condition-card"><strong>Obligation conditionnelle</strong><p class="field-help">Exiger une réponse uniquement lorsque la condition est remplie.</p><div class="condition-summary">${esc(conditionSummary(c))}</div><button type="button" class="secondary-btn" data-edit-condition="required">${c?"Modifier":"Ajouter une condition"}</button></div>`}const fs=choiceFiltersFor(r);h+=`<div class="condition-card"><strong>Choix proposés au répondant</strong><p class="field-help">Limiter les modalités selon une réponse précédente ou une variable de contexte.</p><div class="condition-summary">${fs.length?esc(fs[0].Mode_filtrage||"Filtre configuré"):"Aucun filtre"}</div><button type="button" class="secondary-btn" id="edit-choice-filter">${fs.length?"Modifier":"Configurer"}</button></div>`;return h+"</div>"}
function navigationConditionFields(r,type){const ck=field(r,["Condition_Code"]);if(!ck)return "";const c=conditionByRef(r[ck]),name=type==="page"?"cette page":"cette section";return `<div class="editor-section"><h3>Conditions</h3><div class="condition-card"><strong>Afficher ${name} si…</strong><div>${esc(conditionSummary(c))}</div><button type="button" class="secondary-btn" data-edit-nav-condition>${c?"Modifier":"Ajouter une condition"}</button></div></div>`}

function choiceFiltersFor(q){return sortByOrder((S.data.FILTRES_CHOIX||[]).filter(f=>ref(f.Question_Code,S.data.QUESTIONS,"Question_Code")===codeOf(q.Question_Code)&&active(f)))}
function filterModeOptions(){return [["Valeur","Valeur sélectionnée uniquement"],["Enfants","Enfants directs"],["Valeur_et_enfants","Valeur sélectionnée + enfants directs"],["Descendants","Tous les descendants"],["Valeur_et_descendants","Valeur sélectionnée + tous les descendants"]]}
function choiceFilterEditorHtml(q){const fs=choiceFiltersFor(q),f=fs[0]||{},source=String(f.Source||"Question"),srcId=codeOf(f.Question_source_Code),mode=String(f.Mode_filtrage||"Valeur_et_descendants"),sources=eligibleSourceQuestions(q);return `<div class="condition-builder" id="choice-filter-builder"><h3>Filtrage dynamique des choix</h3><p class="field-help">À utiliser pour un référentiel hiérarchique : Structure → sous-structure, Région → département, etc.</p>${selectHtml("filter-source-type","Source",source,[["Question","Réponse à une question"],["Contexte","Variable de contexte"]])}<div data-filter-question>${selectHtml("filter-source-question","Question source",srcId,[["","Sélectionner…"],...sources.map(x=>[x.id,label(x,"question")])])}</div><div data-filter-context>${input("filter-context","Variable de contexte",f.Variable_contexte||"")}</div>${selectHtml("filter-mode","Valeurs proposées",mode,filterModeOptions())}<div class="form-actions"><button type="button" class="btn btn-primary" id="save-choice-filter">Enregistrer le filtre</button>${fs.length?'<button type="button" class="secondary-btn" id="remove-choice-filter">Retirer le filtre</button>':""}<button type="button" class="secondary-btn" id="cancel-choice-filter">Annuler</button></div></div>`}
function bindChoiceFilterBuilder(q){const box=$("#choice-filter-builder"),srcType=box.querySelector('[name="filter-source-type"]'),qWrap=box.querySelector("[data-filter-question]"),cWrap=box.querySelector("[data-filter-context]");const sync=()=>{qWrap.style.display=srcType.value==="Question"?"":"none";cWrap.style.display=srcType.value==="Contexte"?"":"none"};srcType.onchange=sync;sync();$("#cancel-choice-filter").onclick=()=>box.remove();$("#save-choice-filter").onclick=async()=>{try{const source=srcType.value,sourceQ=box.querySelector('[name="filter-source-question"]')?.value||"",ctx=box.querySelector('[name="filter-context"]')?.value.trim()||"",mode=box.querySelector('[name="filter-mode"]')?.value;if(source==="Question"&&!sourceQ)throw new Error("Sélectionnez la question source.");if(source==="Contexte"&&!ctx)throw new Error("Indiquez la variable de contexte.");const old=choiceFiltersFor(q)[0],vals={Question_Code:Number(q.id),Ordre:1,Source:source,Question_source_Code:source==="Question"?Number(sourceQ):null,Variable_contexte:source==="Contexte"?ctx:"",Mode_filtrage:mode,Actif:true};if(old)await applyDesignerActions([["UpdateRecord","FILTRES_CHOIX",Number(old.id),vals]]);else await applyDesignerActions([["AddRecord","FILTRES_CHOIX",null,{FiltreChoix_Code:unique("FCH"),...vals}]]);await reload();const fresh=S.data.QUESTIONS.find(x=>String(x.id)===String(q.id));if(fresh){S.selected={type:"question",row:fresh};renderEditor()}status("Filtre de choix enregistré.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};if($("#remove-choice-filter"))$("#remove-choice-filter").onclick=async()=>{try{const actions=choiceFiltersFor(q).map(f=>["RemoveRecord","FILTRES_CHOIX",Number(f.id)]);if(actions.length)await applyDesignerActions(actions);await reload();const fresh=S.data.QUESTIONS.find(x=>String(x.id)===String(q.id));if(fresh){S.selected={type:"question",row:fresh};renderEditor()}status("Filtre de choix retiré.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}}}
function eligibleSourceQuestions(target,excludeTarget=true){
 const all=current().questions;
 if(S.selected?.type==="fiche"){
  const parent=isSubFiche(target)?(S.data.TYPES_FICHES||[]).find(f=>codeOf(f.TypeFiche_Code)===ficheParentCode(target)):null;
  const pc=parent?codeOf(parent.TypeFiche_Code):"";
  return all.filter(q=>!isMatrixLine(q)&&(!ref(q.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")||(pc&&ref(q.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")===pc)));
 }
 return excludeTarget?all.filter(q=>String(q.id)!==String(target?.id)):all;
}
function conditionSourceById(id){return S.data.QUESTIONS.find(q=>String(q.id)===String(id))||null}
function conditionMatrixParent(q){if(!q||!isMatrixLine(q))return null;const id=codeOf(q.Question_parente_Code);return S.data.QUESTIONS.find(p=>String(p.id)===id)||null}
function conditionSourceOptions(target,excludeTarget=true){
 const ordinary=eligibleSourceQuestions(target,excludeTarget);
 const result=[];
 for(const q of ordinary){
  if(isMatrixLine(q))continue;
  if(isMatrixQuestion(q)){
   for(const line of matrixLines(q))result.push([line.id,`${label(q,"question")} (${codeOf(q.Question_Code)}) › ${label(line,"question")} (${codeOf(line.Question_Code)})`]);
  }else result.push([q.id,`${label(q,"question")} (${codeOf(q.Question_Code)})`]);
 }
 return result;
}
function conditionOperators(q){q=conditionMatrixParent(q)||q;const t=String(first(q,["Type_question","Type_reponse","Type","Format"],"")).toLowerCase();if(t.includes("nombre")||t.includes("montant")||t.includes("date"))return [["=","Est égal à"],["!=","Est différent de"],[">","Supérieur à"],[">=","Supérieur ou égal à"],["<","Inférieur à"],["<=","Inférieur ou égal à"],["vide","Est vide"],["non vide","N’est pas vide"]];if(t.includes("radio")||t.includes("liste")||t.includes("déroul"))return [["=","Est égal à"],["!=","Est différent de"],["vide","Est vide"],["non vide","N’est pas vide"]];if(t.includes("case"))return [["contient","Contient la modalité"],["ne contient pas","Ne contient pas la modalité"],["vide","Est vide"],["non vide","N’est pas vide"]];return [["=","Est égal à"],["!=","Est différent de"],["contient","Contient"],["vide","Est vide"],["non vide","N’est pas vide"]]}
function referentialForQuestion(q){const id=codeOf(q?.Referentiel_Code);return S.data.REFERENTIELS.find(r=>String(r.id)===String(id))||null}
function conditionModalities(q){q=conditionMatrixParent(q)||q;const direct=choicesFor(q).map(c=>[String(codeOf(c.Choix_Code)||""),String(c.Libelle??c.Valeur??c.Choix_Code??"")]).filter(x=>x[0]||x[1]);const refRow=referentialForQuestion(q);if(!refRow)return direct;const refCode=codeOf(refRow.Referentiel_Code),source=String(refRow.Type_source??"").toUpperCase();if(source==="STRUCTURES"){return [...sortStructuresByOrder((S.data.STRUCTURES||[]).filter(active)).map(s=>[String(s.Structure_Code??""),String(first(s,["Nom","Libelle","Structure_Code"],s.Structure_Code??""))]).filter(x=>x[0]),...direct]}return [...sortByOrder((S.data.VALEURS_REFERENTIELS||[]).filter(v=>ref(v.Referentiel_Code,S.data.REFERENTIELS,"Referentiel_Code")===refCode&&active(v))).map(v=>[String(v.ValeurRef_Code??v.Valeur_Code??v.Code??v.Valeur??v.Libelle??""),String(first(v,["Libelle","Nom","Valeur","Code","ValeurRef_Code","Valeur_Code"],""))]).filter(x=>x[0]||x[1]),...direct]}
function conditionValueControl(q,value=""){q=conditionMatrixParent(q)||q;const t=String(first(q,["Type_question","Type_reponse","Type","Format"],"")).toLowerCase(),mods=q?conditionModalities(q):[];if((t.includes("radio")||t.includes("liste")||t.includes("déroul")||t.includes("case"))&&mods.length)return selectHtml("cond-value","Modalité",value,[["","Sélectionner une modalité…"],...mods]);if(t.includes("nombre")||t.includes("montant"))return input("cond-value","Valeur attendue",value,"number");if(t.includes("date"))return input("cond-value","Valeur attendue",value,"date");return input("cond-value","Valeur attendue",value)}
function conditionRuleHtml(rule={},index=0){const sourceId=codeOf(rule.Question_source_Code),source=conditionSourceById(sourceId),ops=source?conditionOperators(source):[],op=ops.some(x=>x[0]===String(rule.Operateur||""))?String(rule.Operateur):ops[0]?.[0]||"=",val=rule.Valeur_comparaison??"",sources=conditionSourceOptions(S.selected.row,S.selected?.type==="question");return `<div class="condition-rule" data-rule-index="${index}"><div class="condition-rule-head"><strong>Règle ${index+1}</strong>${index?'<button type="button" class="secondary-btn" data-remove-rule>Retirer</button>':""}</div>${selectHtml("cond-source","Question source",sourceId,[["","Sélectionner…"],...sources])}<div data-cond-op>${source?selectHtml("cond-op","Opérateur",op,ops):""}</div><div data-cond-value>${source?conditionValueControl(source,val):""}</div></div>`}
function refreshConditionRule(rule,existingOp="",existingValue=""){const source=conditionSourceById(rule.querySelector('[name="cond-source"]')?.value),opWrap=rule.querySelector("[data-cond-op]"),valWrap=rule.querySelector("[data-cond-value]");if(!source){opWrap.innerHTML="";valWrap.innerHTML="";return}const ops=conditionOperators(source),op=ops.some(x=>x[0]===existingOp)?existingOp:ops[0][0];opWrap.innerHTML=selectHtml("cond-op","Opérateur",op,ops);valWrap.innerHTML=conditionValueControl(source,existingValue);const opEl=rule.querySelector('[name="cond-op"]');if(opEl)opEl.onchange=()=>{valWrap.style.display=["vide","non vide"].includes(opEl.value)?"none":""};if(opEl)opEl.onchange()}
function renumberConditionRules(){[...document.querySelectorAll("#condition-rules .condition-rule")].forEach((r,i)=>{r.dataset.ruleIndex=i;const strong=r.querySelector(".condition-rule-head strong");if(strong)strong.textContent=`Règle ${i+1}`})}
function bindConditionRule(rule){const src=rule.querySelector('[name="cond-source"]');if(src)src.onchange=()=>refreshConditionRule(rule,"","");const rm=rule.querySelector("[data-remove-rule]");if(rm)rm.onclick=()=>{rule.remove();renumberConditionRules()}}
function conditionLogicHtml(logic="AND") {const expr=logic.startsWith("EXPR:");return `<div class="form-field"><label>Combiner les règles<select name="cond-logic"><option value="AND"${logic==="AND"?" selected":""}>Toutes les règles (ET)</option><option value="OR"${logic==="OR"?" selected":""}>Au moins une règle (OU)</option><option value="EXPR"${expr?" selected":""}>Expression personnalisée (ET/OU et parenthèses)</option></select></label><label data-cond-expression-wrap style="display:${expr?"block":"none"}">Expression (numéros des règles)<input name="cond-expression" type="text" value="${esc(expr?logic.slice(5):"1 ET (2 OU 3)")}" placeholder="1 ET (2 OU 3 OU 4)"></label><p class="field-help">Exemple : 1 ET (2 OU 3 OU 4). ET est prioritaire sur OU ; utilisez des parenthèses pour lever toute ambiguïté.</p></div>`}
// Presse-papiers de conditions : copie locale au Concepteur (sans modifier Grist).
let copiedConditionRules=null;
function installConditionClipboard(box){
 if(!box||box.querySelector("[data-copy-conditions]"))return;
 const actions=document.createElement("div");
 actions.className="form-actions";
 actions.innerHTML='<button type="button" class="secondary-btn" data-copy-conditions>Copier les conditions</button><button type="button" class="secondary-btn" data-paste-conditions>Coller les conditions</button><span class="field-help" data-clipboard-message aria-live="polite"></span>';
 const rulesHost=box.querySelector("#condition-rules");
 if(!rulesHost)return;
 rulesHost.before(actions);
 const message=actions.querySelector("[data-clipboard-message]");
 actions.querySelector("[data-copy-conditions]").onclick=()=>{
  const rules=[...rulesHost.querySelectorAll(".condition-rule")].map(r=>{
   const question=conditionSourceById(r.querySelector('[name="cond-source"]')?.value);
   return {code:codeOf(question?.Question_Code),operator:r.querySelector('[name="cond-op"]')?.value||"=",value:r.querySelector('[name="cond-value"]')?.value??""};
  });
  if(!rules.length||rules.some(r=>!r.code)){message.textContent="Sélectionnez une question source pour chaque règle.";return}
  copiedConditionRules={rules,logic:box.querySelector('[name="cond-logic"]')?.value||"AND",expression:box.querySelector('[name="cond-expression"]')?.value||""};
  message.textContent=`${rules.length} règle(s) copiée(s).`;
 };
 actions.querySelector("[data-paste-conditions]").onclick=()=>{
  if(!copiedConditionRules){message.textContent="Aucune condition copiée dans cette session.";return}
  const mapped=copiedConditionRules.rules.map(r=>({...r,source:(S.data.QUESTIONS||[]).find(q=>codeOf(q.Question_Code)===r.code&&vm(q))}));
  if(mapped.some(r=>!r.source)){message.textContent="Collage impossible : une variable source n’existe pas dans ce questionnaire.";return}
  if(!confirm("Remplacer les règles affichées par les conditions copiées ? Les modifications ne seront enregistrées qu’après validation."))return;
  rulesHost.innerHTML=mapped.map((r,i)=>conditionRuleHtml({Question_source_Code:r.source.id,Operateur:r.operator,Valeur_comparaison:r.value},i)).join("");
  [...rulesHost.querySelectorAll(".condition-rule")].forEach(r=>{bindConditionRule(r);const op=r.querySelector('[name="cond-op"]')?.value||"=",val=r.querySelector('[name="cond-value"]')?.value??"";refreshConditionRule(r,op,val)});
  const logic=box.querySelector('[name="cond-logic"]');if(logic){logic.value=copiedConditionRules.logic;logic.dispatchEvent(new Event("change"))}
  const expr=box.querySelector('[name="cond-expression"]');if(expr)expr.value=copiedConditionRules.expression;
  message.textContent=`${mapped.length} règle(s) collée(s). Cliquez sur « Enregistrer la condition » pour confirmer.`;
 };
}
function bindConditionLogic(box){installConditionClipboard(box);const select=box.querySelector('[name="cond-logic"]'),wrap=box.querySelector('[data-cond-expression-wrap]');if(select&&wrap){select.addEventListener("change",()=>{wrap.style.display=select.value==="EXPR"?"block":"none"})}}
function readConditionLogic(box,count){const mode=box.querySelector('[name="cond-logic"]')?.value||"AND";if(mode!=="EXPR")return mode;const expr=String(box.querySelector('[name="cond-expression"]')?.value||"").trim();const normalized=expr.toUpperCase().replace(/\bAND\b/g,"ET").replace(/\bOR\b/g,"OU");const tokens=normalized.match(/\d+|ET|OU|[()]/g)||[];if(!tokens.length||tokens.join("")!==normalized.replace(/\s+/g,""))throw Error("Expression invalide. Exemple : 1 ET (2 OU 3)");let pos=0;function atom(){const t=tokens[pos++];if(t==="("){or();if(tokens[pos++]!==")")throw Error("Parenthèses incorrectes");return}if(!/^\d+$/.test(t||"")||Number(t)<1||Number(t)>count)throw Error("Numéro de règle invalide")};function and(){atom();while(tokens[pos]==="ET"){pos++;atom()}}function or(){and();while(tokens[pos]==="OU"){pos++;and()}}or();if(pos!==tokens.length)throw Error("Expression invalide");return "EXPR:"+normalized}
function conditionEditorHtml(kind,target){const refKey=kind==="display"?field(target,["Condition_affichage_Code"]):field(target,["Condition_obligation_Code"]),cond=refKey?conditionByRef(target[refKey]):null,rules=rulesForCondition(cond),initial=rules.length?rules:[{}],logic=String(cond?.Operateur_global||"AND").toUpperCase();return `<div class="condition-builder" id="condition-builder"><h3>${kind==="display"?"Afficher cette question si…":"Rendre obligatoire si…"}</h3>${conditionLogicHtml(logic)}<div id="condition-rules">${initial.map((r,i)=>conditionRuleHtml(r,i)).join("")}</div><button type="button" class="secondary-btn" id="add-condition-rule">+ Ajouter une règle</button><div class="form-actions"><button type="button" class="btn btn-primary" id="save-condition">Enregistrer la condition</button>${cond?'<button type="button" class="secondary-btn" id="remove-condition">Retirer la condition</button>':""}<button type="button" class="secondary-btn" id="cancel-condition">Annuler</button></div><p class="field-help">Utilisez ET si toutes les règles doivent être vraies ; OU si une seule règle suffit. Les modalités des questions Radio et Liste déroulante sont proposées automatiquement.</p></div>`}
function bindConditionBuilder(kind,row){const box=$("#condition-builder");if(!box)return;bindConditionLogic(box);[...box.querySelectorAll(".condition-rule")].forEach(r=>{bindConditionRule(r);const source=conditionSourceById(r.querySelector('[name="cond-source"]')?.value);if(source){const op=r.querySelector('[name="cond-op"]')?.value||"=",val=r.querySelector('[name="cond-value"]')?.value??"";refreshConditionRule(r,op,val)}});$("#add-condition-rule").onclick=()=>{const host=$("#condition-rules"),i=host.querySelectorAll(".condition-rule").length;host.insertAdjacentHTML("beforeend",conditionRuleHtml({},i));bindConditionRule(host.lastElementChild)};$("#save-condition").onclick=async()=>{try{await saveMultiCondition(kind,row)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};$("#cancel-condition").onclick=()=>$("#condition-builder")?.remove();if($("#remove-condition"))$("#remove-condition").onclick=async()=>{try{await removeSimpleCondition(kind,row)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}}}
async function saveMultiCondition(kind,target){const box=$("#condition-builder"),rows=[...box.querySelectorAll(".condition-rule")].map((r,i)=>({source:r.querySelector('[name="cond-source"]')?.value,op:r.querySelector('[name="cond-op"]')?.value||"=",val:r.querySelector('[name="cond-value"]')?.value??"",ordre:i+1}));if(!rows.length||rows.some(r=>!r.source))throw new Error("Sélectionnez une question source pour chaque règle.");const logic=readConditionLogic(box,rows.length);const refKey=kind==="display"?field(target,["Condition_affichage_Code"]):field(target,["Condition_obligation_Code"]);if(!refKey)throw new Error("Colonne de condition absente sur QUESTIONS.");let cond=conditionByRef(target[refKey]);if(!cond){const code=unique("COND");await applyDesignerActions([["AddRecord","CONDITIONS",null,{Condition_Code:code,Version_Code:versionRow().id,Nom:kind==="display"?`Affichage — ${label(target,"question")}`:`Obligation — ${label(target,"question")}`,Operateur_global:logic,Active:true}]]);await reload();cond=S.data.CONDITIONS.find(c=>codeOf(c.Condition_Code)===code);if(!cond)throw new Error("Condition créée mais introuvable après relecture.");await applyDesignerActions([["UpdateRecord","QUESTIONS",Number(target.id),{[refKey]:cond.id}]])}else await applyDesignerActions([["UpdateRecord","CONDITIONS",Number(cond.id),{Operateur_global:logic}]]);const old=rulesForCondition(cond),actions=[];rows.forEach((r,i)=>{const vals={Ordre:r.ordre,Source:"Question",Question_source_Code:Number(r.source),Operateur:r.op,Valeur_comparaison:r.val};if(old[i])actions.push(["UpdateRecord","REGLES_CONDITION",Number(old[i].id),vals]);else actions.push(["AddRecord","REGLES_CONDITION",null,{Regle_Code:unique("RCOND"),Condition_Code:cond.id,...vals}])});for(let i=rows.length;i<old.length;i++)actions.push(["RemoveRecord","REGLES_CONDITION",Number(old[i].id)]);if(actions.length)await applyDesignerActions(actions);await reload();const fresh=S.data.QUESTIONS.find(q=>String(q.id)===String(target.id));if(fresh){S.selected={type:"question",row:fresh};renderTree();renderEditor()}status("Condition enregistrée.")}
async function removeSimpleCondition(kind,target){const refKey=kind==="display"?field(target,["Condition_affichage_Code"]):field(target,["Condition_obligation_Code"]);if(!refKey)return;await applyDesignerActions([["UpdateRecord","QUESTIONS",Number(target.id),{[refKey]:null}]]);await reload();const fresh=S.data.QUESTIONS.find(q=>String(q.id)===String(target.id));if(fresh){S.selected={type:"question",row:fresh};renderTree();renderEditor()}status("Condition retirée.")}

function navConditionEditorHtml(target,type){const refKey=field(target,["Condition_Code"]),cond=refKey?conditionByRef(target[refKey]):null,rules=rulesForCondition(cond),initial=rules.length?rules:[{}],logic=String(cond?.Operateur_global||"AND").toUpperCase(),name=type==="page"?"cette page":type==="fiche"?(isSubFiche(target)?"cette sous-fiche":"cette fiche"):"cette section";return `<div class="condition-builder" id="condition-builder"><h3>Afficher ${name} si…</h3>${conditionLogicHtml(logic)}<div id="condition-rules">${initial.map((r,i)=>conditionRuleHtml(r,i)).join("")}</div><button type="button" class="secondary-btn" id="add-condition-rule">+ Ajouter une règle</button><div class="form-actions"><button type="button" class="btn btn-primary" id="save-nav-condition">Enregistrer la condition</button>${cond?'<button type="button" class="secondary-btn" id="remove-nav-condition">Retirer la condition</button>':""}<button type="button" class="secondary-btn" id="cancel-condition">Annuler</button></div></div>`}
function bindNavConditionBuilder(target,type){const box=$("#condition-builder");bindConditionLogic(box);[...box.querySelectorAll(".condition-rule")].forEach(r=>{bindConditionRule(r);const source=conditionSourceById(r.querySelector('[name="cond-source"]')?.value);if(source)refreshConditionRule(r,r.querySelector('[name="cond-op"]')?.value||"=",r.querySelector('[name="cond-value"]')?.value??"")});$("#add-condition-rule").onclick=()=>{const host=$("#condition-rules"),i=host.querySelectorAll(".condition-rule").length;host.insertAdjacentHTML("beforeend",conditionRuleHtml({},i));bindConditionRule(host.lastElementChild)};$("#save-nav-condition").onclick=async()=>{try{await saveNavCondition(target,type)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};$("#cancel-condition").onclick=()=>box.remove();if($("#remove-nav-condition"))$("#remove-nav-condition").onclick=async()=>{try{await removeNavCondition(target,type)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}}}
async function saveNavCondition(target,type){const box=$("#condition-builder"),rr=[...box.querySelectorAll(".condition-rule")].map((r,i)=>({source:r.querySelector('[name="cond-source"]')?.value,op:r.querySelector('[name="cond-op"]')?.value||"=",val:r.querySelector('[name="cond-value"]')?.value??"",ordre:i+1}));if(!rr.length||rr.some(r=>!r.source))throw new Error("Sélectionnez une question source pour chaque règle.");const logic=readConditionLogic(box,rr.length);const refKey=field(target,["Condition_Code"]);if(!refKey)throw new Error("Colonne Condition_Code absente.");let cond=conditionByRef(target[refKey]);if(!cond){const code=unique("COND");await applyDesignerActions([["AddRecord","CONDITIONS",null,{Condition_Code:code,Version_Code:versionRow().id,Nom:`Affichage ${type==="page"?"page":type==="fiche"?"fiche":"section"} — ${label(target,type)}`,Operateur_global:logic,Active:true}]]);await reload();cond=S.data.CONDITIONS.find(c=>codeOf(c.Condition_Code)===code);if(!cond)throw new Error("Condition créée mais introuvable après relecture.");await applyDesignerActions([["UpdateRecord",type==="fiche"?"TYPES_FICHES":tableFor(type),Number(target.id),{[refKey]:cond.id}]])}else await applyDesignerActions([["UpdateRecord","CONDITIONS",Number(cond.id),{Operateur_global:logic}]]);const old=rulesForCondition(cond),actions=[];rr.forEach((r,i)=>{const vals={Ordre:r.ordre,Source:"Question",Question_source_Code:Number(r.source),Operateur:r.op,Valeur_comparaison:r.val};if(old[i])actions.push(["UpdateRecord","REGLES_CONDITION",Number(old[i].id),vals]);else actions.push(["AddRecord","REGLES_CONDITION",null,{Regle_Code:unique("RCOND"),Condition_Code:cond.id,...vals}])});for(let i=rr.length;i<old.length;i++)actions.push(["RemoveRecord","REGLES_CONDITION",Number(old[i].id)]);if(actions.length)await applyDesignerActions(actions);await reload();const fresh=(type==="fiche"?S.data.TYPES_FICHES:rows(type)).find(x=>String(x.id)===String(target.id));if(fresh){S.selected={type,row:fresh};renderTree();renderEditor()}status("Condition d’affichage enregistrée.")}
async function removeNavCondition(target,type){const refKey=field(target,["Condition_Code"]);if(!refKey)return;await applyDesignerActions([["UpdateRecord",type==="fiche"?"TYPES_FICHES":tableFor(type),Number(target.id),{[refKey]:null}]]);await reload();const fresh=(type==="fiche"?S.data.TYPES_FICHES:rows(type)).find(x=>String(x.id)===String(target.id));if(fresh){S.selected={type,row:fresh};renderTree();renderEditor()}status("Condition d’affichage retirée.")}

function choiceConditionEditorHtml(choice){const cond=conditionByRef(choice.Condition_Code),rules=rulesForCondition(cond),initial=rules.length?rules:[{}],logic=String(cond?.Operateur_global||"AND").toUpperCase();return `<div class="condition-builder" id="condition-builder"><h3>Proposer « ${esc(first(choice,["Libelle","Valeur"],"cette modalité"))} » si…</h3>${conditionLogicHtml(logic)}<div id="condition-rules">${initial.map((r,i)=>conditionRuleHtml(r,i)).join("")}</div><button type="button" class="secondary-btn" id="add-condition-rule">+ Ajouter une règle</button><div class="form-actions"><button type="button" class="btn btn-primary" id="save-choice-condition">Enregistrer la condition</button>${cond?'<button type="button" class="secondary-btn" id="remove-choice-condition">Retirer la condition</button>':""}<button type="button" class="secondary-btn" id="cancel-condition">Annuler</button></div><p class="field-help">Cette condition filtre uniquement cette modalité ; elle ne masque pas la question elle-même.</p></div>`}
function bindChoiceConditionBuilder(choice){const box=$("#condition-builder");bindConditionLogic(box);[...box.querySelectorAll(".condition-rule")].forEach(r=>{bindConditionRule(r);const source=conditionSourceById(r.querySelector('[name="cond-source"]')?.value);if(source)refreshConditionRule(r,r.querySelector('[name="cond-op"]')?.value||"=",r.querySelector('[name="cond-value"]')?.value??"")});$("#add-condition-rule").onclick=()=>{const host=$("#condition-rules"),i=host.querySelectorAll(".condition-rule").length;host.insertAdjacentHTML("beforeend",conditionRuleHtml({},i));bindConditionRule(host.lastElementChild)};$("#save-choice-condition").onclick=async()=>{try{await saveChoiceCondition(choice)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};$("#cancel-condition").onclick=()=>box.remove();if($("#remove-choice-condition"))$("#remove-choice-condition").onclick=async()=>{try{await applyDesignerActions([["UpdateRecord","CHOIX_QUESTIONS",Number(choice.id),{Condition_Code:null}]]);await reload();const q=S.data.QUESTIONS.find(x=>String(x.id)===String(S.selected.row.id));if(q){S.selected={type:"question",row:q};renderEditor()}status("Condition de modalité retirée.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}}}
async function saveChoiceCondition(choice){const box=$("#condition-builder"),rows=[...box.querySelectorAll(".condition-rule")].map((r,i)=>({source:r.querySelector('[name="cond-source"]')?.value,op:r.querySelector('[name="cond-op"]')?.value||"=",val:r.querySelector('[name="cond-value"]')?.value??"",ordre:i+1}));if(!rows.length||rows.some(r=>!r.source))throw new Error("Sélectionnez une question source pour chaque règle.");const logic=readConditionLogic(box,rows.length);let cond=conditionByRef(choice.Condition_Code);if(!cond){const code=unique("COND");await applyDesignerActions([["AddRecord","CONDITIONS",null,{Condition_Code:code,Version_Code:versionRow().id,Nom:`Modalité — ${first(choice,["Libelle","Valeur"],"Choix")}`,Operateur_global:logic,Active:true}]]);await reload();cond=S.data.CONDITIONS.find(c=>codeOf(c.Condition_Code)===code);if(!cond)throw new Error("Condition créée mais introuvable après relecture.");await applyDesignerActions([["UpdateRecord","CHOIX_QUESTIONS",Number(choice.id),{Condition_Code:cond.id}]])}else await applyDesignerActions([["UpdateRecord","CONDITIONS",Number(cond.id),{Operateur_global:logic}]]);const old=rulesForCondition(cond),actions=[];rows.forEach((r,i)=>{const vals={Ordre:r.ordre,Source:"Question",Question_source_Code:Number(r.source),Operateur:r.op,Valeur_comparaison:r.val};if(old[i])actions.push(["UpdateRecord","REGLES_CONDITION",Number(old[i].id),vals]);else actions.push(["AddRecord","REGLES_CONDITION",null,{Regle_Code:unique("RCOND"),Condition_Code:cond.id,...vals}])});for(let i=rows.length;i<old.length;i++)actions.push(["RemoveRecord","REGLES_CONDITION",Number(old[i].id)]);if(actions.length)await applyDesignerActions(actions);await reload();const q=S.data.QUESTIONS.find(x=>String(x.id)===String(S.selected.row.id));if(q){S.selected={type:"question",row:q};renderEditor()}status("Condition de modalité enregistrée.")}
function refreshQuestionFields(){const form=$("#edit-form");if(!form)return;const t=String(form.elements.qtype?.value??"").toLowerCase(),isNum=t.includes("nombre")||t.includes("montant"),isText=t==="texte"||t.includes("texte long")||t.includes("email")||t.includes("téléphone")||t.includes("telephone"),isChoice=t.includes("radio")||t.includes("liste")||t.includes("déroul")||t.includes("case")||t.includes("checkbox")||t.startsWith("matrice_"),refWrap=form.querySelector('[data-kind="choice-ref"]'),direct=form.querySelector('[data-kind="direct-choices"]'),refPrec=form.querySelector('[data-kind="referential-precisions"]'),numeric=form.querySelector('[data-kind="numeric"]'),textLen=form.querySelector('[data-kind="text-length"]'),listMulti=form.querySelector('[data-kind="list-multiple"]'),isList=t.includes("liste")||t.includes("déroul")||t.includes("deroul");if(numeric)numeric.style.display=isNum?"":"none";if(listMulti)listMulti.style.display=isList?"":"none";if(textLen)textLen.style.display=isText?"":"none";if(refWrap)refWrap.style.display=isChoice?"":"none";const hasRef=Boolean(form.elements.referential?.value);if(direct)direct.style.display=isChoice?"":"none";if(refPrec)refPrec.style.display=isChoice&&hasRef?"":"none"}
function markEditorDirty(form=$("#edit-form")){if(!form)return;form.dataset.dirty="1";let note=form.querySelector("[data-unsaved-note]");if(!note){note=document.createElement("span");note.dataset.unsavedNote="1";note.className="field-help unsaved-note";note.style.cssText="display:inline-flex;align-items:center;gap:6px;font-weight:600;color:#8a5a00";note.textContent="● Modifications non enregistrées";const actions=form.querySelector(".form-actions");actions?actions.prepend(note):form.prepend(note)}}
function pendingPrecisionData(choiceRow){try{return JSON.parse(choiceRow?.dataset?.pendingPrecision||"")}catch{return null}}
function appendChoiceRows(values){const list=$("#choice-list");if(!list)return;for(const value of values){const tempCode=unique("CHOIX");list.insertAdjacentHTML("beforeend",`<div class="choice-row choice-card" data-new-choice-code="${esc(tempCode)}"><div class="choice-label"><input data-new-choice value="${esc(value)}"></div><div class="choice-tools"><label class="check choice-exclusive"><input type="checkbox" data-new-choice-exclusive> Exclusif</label><button type="button" class="secondary-btn" data-new-choice-precision title="Préparer une question de précision avant l’enregistrement">+ Précision</button><button type="button" class="choice-delete" data-remove-new title="Supprimer ce choix" aria-label="Supprimer ce choix">🗑</button></div></div>`)}markEditorDirty()}
function openPendingPrecisionBuilder(choiceRow,sourceQ){const inputEl=choiceRow?.querySelector("[data-new-choice]");if(!choiceRow||!inputEl)return;const choiceLabel=String(inputEl.value||"").trim()||"cette modalité",saved=pendingPrecisionData(choiceRow)||{},base=saved.variable||suggestPrecisionCode(sourceQ),title=saved.title||`Précisez : ${choiceLabel}`,required=saved.required!==false;$("#precision-builder")?.remove();$("#canvas").insertAdjacentHTML("beforeend",`<div class="condition-builder" id="precision-builder"><h3>Question de précision</h3><p class="field-help">Cette précision sera créée en même temps que le nouveau choix lors du prochain clic sur « Enregistrer ».</p>${input("pending-precision-title","Libellé de la question",title)}${input("pending-precision-variable","Nom de la variable",base)}<label class="check"><input name="pending-precision-required" type="checkbox" ${required?"checked":""}> Réponse obligatoire lorsque la question est affichée</label><div class="form-actions"><button type="button" class="btn btn-primary" id="save-pending-precision">Conserver ce réglage</button><button type="button" class="secondary-btn" id="cancel-precision">Annuler</button></div></div>`);$("#save-pending-precision").onclick=()=>{const title=String($("#pending-precision-title")?.value||"").trim(),variable=normalizeVariableName($("#pending-precision-variable")?.value||""),required=Boolean(document.querySelector('[name="pending-precision-required"]')?.checked);if(!title){status("Indiquez le libellé de la question de précision.",true,true);return}if(!variable){status("Indiquez le nom de la variable de précision.",true,true);return}choiceRow.dataset.pendingPrecision=JSON.stringify({title,variable,required});const b=choiceRow.querySelector("[data-new-choice-precision]");if(b)b.textContent="Précision ✓";$("#precision-builder")?.remove();markEditorDirty();status("Réglage de précision conservé dans le brouillon. Il sera créé à l’enregistrement.",false,true)};$("#cancel-precision").onclick=()=>$("#precision-builder")?.remove()}
function collectPendingPrecisions(){return [...document.querySelectorAll(".choice-row[data-new-choice-code]")].map(row=>{const cfg=pendingPrecisionData(row),value=String(row.querySelector("[data-new-choice]")?.value||"").trim();return cfg&&value?{...cfg,choiceCode:String(row.dataset.newChoiceCode||""),value}:null}).filter(Boolean)}
async function saveCurrentQuestionDraft(row){const form=$("#edit-form");if(!form||S.selected?.type!=="question"||String(S.selected.row.id)!==String(row.id))return row;if(isMatrixQuestion(row)&&matrixSupportsMultiHeaders(row))await ensureMatrixMultiHeaderColumns();const k={titleKey:field(row,["Libelle","Libellé","Question","Titre"]),descKey:field(row,["Aide","Description","Texte_aide"]),orderKey:field(row,["Ordre"]),activeKey:field(row,["Active"])},f=new FormData(form),ch={};if(k.titleKey)ch[k.titleKey]=f.get("title");if(k.descKey)ch[k.descKey]=f.get("description");if(k.orderKey)ch[k.orderKey]=Number(f.get("order")||0);if(k.activeKey)ch[k.activeKey]=f.get("active")==="on";ch.Libelle_gras=f.get("appearance-label-bold")==="on";ch.Libelle_italique=f.get("appearance-label-italic")==="on";ch.Libelle_souligne=f.get("appearance-label-underline")==="on";ch.Couleur_libelle=String(f.get("appearance-label-color")||"").trim();ch.Alignement_libelle=String(f.get("appearance-label-align")||"").trim();fillQuestionChanges(row,f,ch);await writeHideEmptyReadOnlyTextConfig(row,f,ch);if(f.has("referential")&&form.querySelector("[data-ref-exclusive-settings]")){const codes=[...form.querySelectorAll('[name="ref-exclusive"]:checked')].map(x=>String(x.value));if(codes.length||String(row[REF_EXCLUSIVE_COLUMN]||"")){await ensureReferenceExclusiveColumn();ch[REF_EXCLUSIVE_COLUMN]=JSON.stringify(codes)}}if(f.has("coherence-enabled")||f.has("coherence-source")){const enabled=f.get("coherence-enabled")==="on",source=String(f.get("coherence-source")||""),operator=String(f.get("coherence-op")||"<="),level=String(f.get("coherence-level")||"blocking"),message=String(f.get("coherence-message")||"").trim();if(enabled&&!source)throw new Error("Choisissez la question numérique à comparer.");if(enabled&&!coherenceSources(row).some(x=>String(codeOf(x.Question_Code))===source))throw new Error("Question source de cohérence invalide.");await ensureCoherenceColumn();ch[COHERENCE_COLUMN]=JSON.stringify({enabled,source,operator,level,message});}const choiceActions=collectChoiceActions(row),matrixActions=isMatrixQuestion(row)?await saveMatrixLines(row):[];await applyDesignerActions([["UpdateRecord","QUESTIONS",Number(row.id),ch],...choiceActions,...matrixActions]);await reload();const stable=codeOf(row.Question_Code),fresh=S.data.QUESTIONS.find(x=>stable&&codeOf(x.Question_Code)===stable)||S.data.QUESTIONS.find(x=>String(x.id)===String(row.id));if(!fresh)throw new Error("Question introuvable après l’enregistrement automatique.");S.selected={type:"question",row:fresh};return fresh}
function bindHideEmptyReadOnlyTextOption(form){
 const box=form?.querySelector("[data-hide-empty-readonly-setting]");
 if(!box)return;
 const input=box.querySelector('[name="hide-empty-readonly-text"]');
 const refresh=()=>{
  const qtype=form.querySelector('[name="qtype"]')?.value||"";
  const readOnly=!!form.querySelector('[name="readonly"]')?.checked;
  const eligible=isPlainTextQuestionType(qtype)&&readOnly;
  box.hidden=!eligible;
  if(input)input.disabled=!eligible;
 };
 form.querySelector('[name="qtype"]')?.addEventListener("change",refresh);
 form.querySelector('[name="readonly"]')?.addEventListener("change",refresh);
 refresh();
}
async function writeHideEmptyReadOnlyTextConfig(row,formData,changes){
 const eligible=isPlainTextQuestionType(formData.get("qtype"))&&formData.get("readonly")==="on";
 const enabled=eligible&&formData.get("hide-empty-readonly-text")==="on";
 if(enabled){
  const raw=await grist.docApi.fetchTable("QUESTIONS");
  if(!Object.prototype.hasOwnProperty.call(raw||{},HIDE_EMPTY_READONLY_COLUMN)){
   await applyDesignerActions([["AddColumn","QUESTIONS",HIDE_EMPTY_READONLY_COLUMN,{type:"Bool"}]]);
  }
  changes[HIDE_EMPTY_READONLY_COLUMN]=true;
 }else if(Object.prototype.hasOwnProperty.call(row,HIDE_EMPTY_READONLY_COLUMN)){
  changes[HIDE_EMPTY_READONLY_COLUMN]=false;
 }
}
function bindEditor(type,row,k){const form=$("#edit-form");const syncDraftPreview=()=>{const card=$("#canvas")?.querySelector(".preview-card"),title=String(form?.elements?.title?.value||"").trim();if(card&&title){const h=card.querySelector("h2");if(h)h.textContent=title}if(type==="question"&&card){const p=card.querySelector("p"),qt=String(form?.elements?.qtype?.selectedOptions?.[0]?.textContent||form?.elements?.qtype?.value||"").trim();if(p)p.textContent=qt?`Brouillon local · ${qt} · enregistrez pour valider définitivement.`:"Configurez la question et ses règles simples."}};if(form){const dirty=()=>{markEditorDirty(form);syncDraftPreview()};form.addEventListener("input",dirty);form.addEventListener("change",dirty)}bindCompletionBadgeFields(type,row,form);if(type==="question")bindHideEmptyReadOnlyTextOption(form);if(type==="question")bindIndicatorPicker(form);if(type==="question")bindReferenceExclusiveEditor(row);if($("#delete-element"))$("#delete-element").onclick=async()=>{try{await deleteElement(type,row)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};if($("#duplicate-question"))$("#duplicate-question").onclick=async()=>{try{await duplicateQuestion(row)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};if($("#duplicate-with-content"))$("#duplicate-with-content").onclick=async()=>{try{await duplicateContainerWithContent(type,row)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};if(type==="question"){if(displayBlockKind(row)==="description"){
 const add=$("#mp-add-rule"),save=$("#mp-save-all");
 if(add)add.onclick=()=>{const host=form.querySelector(".mp-rules"),i=host.querySelectorAll('[name^="mp-rule-value-"]').length;host.insertAdjacentHTML("beforeend",`<div class="mp-rule-card"><label class="mp-rule-value">Modalité<input name="mp-rule-value-${i}" placeholder="Modalité"></label><label class="mp-rule-message">Message<textarea name="mp-rule-text-${i}" rows="5" placeholder="Message personnalisé"></textarea></label></div>`);bindRichTextEditors(form);markEditorDirty(form)};
 if(save)save.onclick=()=>form.requestSubmit();
 const ib=$("#mp-import"),fi=$("#mp-file");if(ib&&fi){ib.onclick=()=>fi.click();fi.onchange=async()=>{const file=fi.files?.[0];if(!file)return;try{status("Import des messages…",false,true);await importPersonalizedMessages(row,file)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}}}}if(form.elements.qtype)form.elements.qtype.onchange=async()=>{refreshQuestionFields();const previous=questionType(row).toLowerCase(),next=String(form.elements.qtype.value||"").toLowerCase();if(next==="indicateurs"){try{await ensureIndicatorColumns()}catch(e){status(`Erreur : ${e?.message||e}`,true,true);return}}if(previous!==next&&(previous.startsWith("matrice_")||next.startsWith("matrice_"))){try{status("Changement de type…",false,true);const fresh=await saveCurrentQuestionDraft(row);renderTree();renderEditor();status("Type de question enregistré.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}}};if(form.elements.referential)form.elements.referential.onchange=refreshQuestionFields;refreshQuestionFields();const mh=form.elements["matrix-multilevel"],mhs=form.querySelector("[data-matrix-multilevel-settings]");if(mh&&mhs){const refreshMh=()=>{mhs.style.display=mh.checked?"block":"none"};mh.onchange=refreshMh;refreshMh()}}if($("#add-choice"))$("#add-choice").onclick=()=>{appendChoiceRows([""]);bindRemove()};if($("#delete-all-choices"))$("#delete-all-choices").onclick=()=>{if(!confirm("Supprimer toutes les modalités manuelles de cette question ? Elles ne seront réellement supprimées qu’au prochain enregistrement. ATTENTION : des réponses ou questions de précision peuvent déjà référencer ces modalités. Ne faites pas cette opération sur une enquête en cours."))return;document.querySelectorAll("#choice-list [data-choice-id]").forEach(el=>{const row=el.closest(".choice-row");row.dataset.deleted="1";row.classList.add("choice-deleted");const b=row.querySelector("[data-remove-choice]");if(b)b.textContent="↶"});document.querySelectorAll("#choice-list .choice-row[data-new-choice-code]").forEach(row=>row.remove());markEditorDirty();};if($("#paste-choices"))$("#paste-choices").onclick=()=>{$("#bulk-choices").style.display="block";$("#bulk-choices-text").focus()};if($("#cancel-bulk"))$("#cancel-bulk").onclick=()=>{$("#bulk-choices").style.display="none";$("#bulk-choices-text").value=""};if($("#import-choices"))$("#import-choices").onclick=()=>{const vals=$("#bulk-choices-text").value.split(/\r?\n/).map(x=>x.trim()).filter(Boolean);if(!vals.length)return;document.querySelectorAll("#choice-list [data-choice-id]").forEach(el=>{const row=el.closest(".choice-row");row.dataset.deleted="1";row.classList.add("choice-deleted");const b=row.querySelector("[data-remove-choice]");if(b)b.textContent="↶"});document.querySelectorAll("#choice-list .choice-row[data-new-choice-code]").forEach(row=>row.remove());appendChoiceRows(vals);$("#bulk-choices-text").value="";$("#bulk-choices").style.display="none";bindRemove();markEditorDirty()};document.querySelectorAll("[data-edit-condition]").forEach(b=>b.onclick=async()=>{try{const kind=b.dataset.editCondition,fresh=await saveCurrentQuestionDraft(row);renderTree();renderEditor();$("#canvas").insertAdjacentHTML("beforeend",conditionEditorHtml(kind,fresh));bindConditionBuilder(kind,fresh);status("Question enregistrée automatiquement.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}});document.querySelectorAll("[data-choice-condition]").forEach(b=>b.onclick=async()=>{try{const choiceId=b.dataset.choiceCondition;await saveCurrentQuestionDraft(row);renderTree();renderEditor();const choice=S.data.CHOIX_QUESTIONS.find(c=>String(c.id)===String(choiceId));if(!choice)return;$("#condition-builder")?.remove();$("#canvas").insertAdjacentHTML("beforeend",choiceConditionEditorHtml(choice));bindChoiceConditionBuilder(choice);status("Question enregistrée automatiquement.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}});document.querySelectorAll("[data-choice-precision]").forEach(b=>b.onclick=async()=>{try{const choiceId=b.dataset.choicePrecision,fresh=await saveCurrentQuestionDraft(row);renderTree();renderEditor();const choice=S.data.CHOIX_QUESTIONS.find(c=>String(c.id)===String(choiceId));if(!choice)return;$("#precision-builder")?.remove();$("#canvas").insertAdjacentHTML("beforeend",precisionEditorHtml(fresh,choice));bindPrecisionBuilder(fresh,choice);status("Question enregistrée automatiquement.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}});document.querySelectorAll("[data-ref-precision]").forEach(b=>b.onclick=async()=>{try{const value=b.dataset.refPrecision,labelText=b.dataset.refLabel||value,fresh=await saveCurrentQuestionDraft(row);renderTree();renderEditor();const choice={Valeur:value,Libelle:labelText};$("#precision-builder")?.remove();$("#canvas").insertAdjacentHTML("beforeend",precisionEditorHtml(fresh,choice));bindPrecisionBuilder(fresh,choice);status("Question enregistrée automatiquement.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}});if($("#add-matrix-line"))$("#add-matrix-line").onclick=async()=>{try{await saveCurrentQuestionDraft(row);const fresh=S.data.QUESTIONS.find(q=>String(q.id)===String(row.id))||row;await addMatrixLine(fresh)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};if($("#delete-all-matrix-lines"))$("#delete-all-matrix-lines").onclick=()=>{if(!confirm("Supprimer toutes les lignes de cette matrice ?"))return;document.querySelectorAll(".matrix-line-row").forEach(el=>{el.dataset.deleted="1";el.classList.add("choice-deleted");const b=el.querySelector("[data-remove-matrix-line]");if(b)b.textContent="↶"});markEditorDirty()};if($("#paste-matrix-lines"))$("#paste-matrix-lines").onclick=()=>{$("#bulk-matrix-lines").style.display="block";$("#bulk-matrix-lines-text").focus()};if($("#cancel-bulk-matrix-lines"))$("#cancel-bulk-matrix-lines").onclick=()=>{$("#bulk-matrix-lines").style.display="none";$("#bulk-matrix-lines-text").value=""};if($("#import-matrix-lines"))$("#import-matrix-lines").onclick=async()=>{try{const vals=$("#bulk-matrix-lines-text").value.split(/\r?\n/).map(x=>x.trim()).filter(Boolean);if(!vals.length)return;if(!confirm("Remplacer toutes les lignes actuelles par cette liste ?"))return;const acts=matrixLines(row).map(q=>["RemoveRecord","QUESTIONS",Number(q.id)]);if(acts.length)await applyDesignerActions(acts);await reload();const fresh=S.data.QUESTIONS.find(q=>String(q.id)===String(row.id))||row;await addMatrixLines(fresh,vals)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};document.querySelectorAll("[data-remove-matrix-line]").forEach(b=>b.onclick=()=>{const el=b.closest(".matrix-line-row");el.dataset.deleted=el.dataset.deleted==="1"?"0":"1";el.classList.toggle("choice-deleted",el.dataset.deleted==="1");b.textContent=el.dataset.deleted==="1"?"↶":"🗑"});if($("#add-matrix-column"))$("#add-matrix-column").onclick=async()=>{try{await saveCurrentQuestionDraft(row);const fresh=S.data.QUESTIONS.find(q=>String(q.id)===String(row.id))||row;await addMatrixColumns(fresh,["Nouvelle colonne"])}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};if($("#delete-all-matrix-columns"))$("#delete-all-matrix-columns").onclick=()=>{if(!confirm("Supprimer toutes les colonnes de cette matrice ?"))return;document.querySelectorAll(".matrix-input-column-row").forEach(el=>{el.dataset.deleted="1";el.classList.add("choice-deleted");const b=el.querySelector("[data-remove-matrix-column]");if(b)b.textContent="↶"});markEditorDirty()};if($("#paste-matrix-columns"))$("#paste-matrix-columns").onclick=()=>{$("#bulk-matrix-columns").style.display="block";$("#bulk-matrix-columns-text").focus()};if($("#cancel-bulk-matrix-columns"))$("#cancel-bulk-matrix-columns").onclick=()=>{$("#bulk-matrix-columns").style.display="none";$("#bulk-matrix-columns-text").value=""};if($("#import-matrix-columns"))$("#import-matrix-columns").onclick=async()=>{try{const vals=$("#bulk-matrix-columns-text").value.split(/\r?\n/).map(x=>x.trim()).filter(Boolean);if(!vals.length)return;if(!confirm("Remplacer toutes les colonnes actuelles par cette liste ?"))return;const acts=matrixColumns(row).map(c=>["RemoveRecord","COLONNES_MATRICE",Number(c.id)]);if(acts.length)await applyDesignerActions(acts);await reload();const fresh=S.data.QUESTIONS.find(q=>String(q.id)===String(row.id))||row;await addMatrixColumns(fresh,vals)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};document.querySelectorAll("[data-remove-matrix-column]").forEach(b=>b.onclick=()=>{const el=b.closest(".matrix-input-column-row");el.dataset.deleted=el.dataset.deleted==="1"?"0":"1";el.classList.toggle("choice-deleted",el.dataset.deleted==="1");b.textContent=el.dataset.deleted==="1"?"↶":"🗑"});if($("#edit-choice-filter"))$("#edit-choice-filter").onclick=async()=>{try{const fresh=await saveCurrentQuestionDraft(row);renderTree();renderEditor();$("#choice-filter-builder")?.remove();$("#canvas").insertAdjacentHTML("beforeend",choiceFilterEditorHtml(fresh));bindChoiceFilterBuilder(fresh);status("Question enregistrée automatiquement.")}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};if($("[data-edit-nav-condition]"))$("[data-edit-nav-condition]").onclick=()=>{try{$("#condition-builder")?.remove();$("#canvas").insertAdjacentHTML("beforeend",navConditionEditorHtml(row,type));bindNavConditionBuilder(row,type)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}};if(type==="page"&&form.elements["navigation-after"]){const mode=form.elements["navigation-after"],wrap=form.querySelector("[data-navigation-target]"),target=form.elements["navigation-target"],labelInput=form.elements["navigation-button-label"],help=form.querySelector("[data-navigation-label-help]");const refreshNav=()=>{if(wrap)wrap.style.display=mode.value==="retour_page"?"block":"none";if(help){let auto="Suivant";if(mode.value==="validation_finale")auto="Valider le questionnaire";else if(mode.value==="retour_page"){const txt=target?.selectedOptions?.[0]?.textContent?.trim();auto=txt&&target?.value?`Retour à ${txt}`:"Retour à la page choisie";}help.textContent=labelInput?.value?.trim()?`Le bouton affichera : « ${labelInput.value.trim()} »`:`Libellé automatique : « ${auto} »`;}};mode.onchange=refreshNav;if(target)target.onchange=refreshNav;if(labelInput)labelInput.oninput=refreshNav;refreshNav();}if(type==="question"&&isDataTableQuestion(row)){bindDataTableColumnArrows(form);bindDataTableConfigTabs(form);bindDataTableLivePreview(form,row)}if(type==="question"&&isDataTableQuestion(row)){const mode=form.elements["td-mode"],ctx=form.elements["td-context"];const refreshTd=()=>{const p=document.querySelector("[data-td-personalized]"),cq=document.querySelector("[data-td-context-question]");if(p)p.style.display=mode?.value==="personalized"?"block":"none";if(cq)cq.style.display=mode?.value==="personalized"&&ctx?.value==="question"?"block":"none"};if(mode)mode.onchange=refreshTd;if(ctx)ctx.onchange=refreshTd;refreshTd();const importInfo=$("#data-import-info"),sourceName=String(row?.[DATA_CFG.source]||"").trim();
 if(importInfo&&sourceName){grist.docApi.fetchTable(sourceName).then(raw=>{
  if(!importInfo.isConnected)return;
  const count=rowsFromTable(raw).length;
  const configured=dataColumns(row).length;
  importInfo.textContent=`Source actuelle : ${sourceName} · ${count} ligne(s) · ${configured} colonne(s) configurée(s).`;
 }).catch(()=>{if(importInfo.isConnected)importInfo.textContent=`Source actuelle : ${sourceName} (statistiques indisponibles).`})}
 const btn=$("#import-data-table"),inp=$("#data-table-file");if(btn&&inp){btn.onclick=()=>inp.click();inp.onchange=async()=>{const file=inp.files?.[0];if(!file)return;try{status("Import des données…",false,true);await importDataTable(row,file)}catch(e){status(`Erreur : ${e?.message||e}`,true,true)}}}};bindRemove();form.onsubmit=async e=>{e.preventDefault();const btn=form.querySelector('button[type="submit"]');if(btn)btn.disabled=true;status("Enregistrement…",false,true);try{const f=new FormData(form),ch={};if(type==="question"&&isMatrixQuestion(row)&&matrixSupportsMultiHeaders(row))await ensureMatrixMultiHeaderColumns();if(type==="question"&&String(f.get("qtype")||questionType(row)).toLowerCase().match(/liste|déroul|deroul/))await ensureListMultiColumn();if(type==="question"&&isDataTableQuestion(row))await ensureDataTableColumns();if(type==="question"&&displayBlockKind(row)==="description")await ensurePersonalizedMessageColumns();if(type==="question"&&(displayBlockKind(row)==="indicators"||String(f.get("qtype")||"").toLowerCase()==="indicateurs"))await ensureIndicatorColumns();if(k.titleKey)ch[k.titleKey]=f.get("title");if(k.descKey)ch[k.descKey]=f.get("description");if(k.orderKey)ch[k.orderKey]=Number(f.get("order")||0);if(k.activeKey)ch[k.activeKey]=f.get("active")==="on";if(type==="page"||type==="section")ch.Afficher_dans_sommaire=f.get("show-in-toc")==="on";if((type==="page"||type==="section")&&field(row,["Afficher_badge_completion"])){ch.Afficher_badge_completion=f.get("show-completion-badge")==="on";if(field(row,["Mode_badge_completion"]))ch.Mode_badge_completion=String(f.get("completion-badge-mode")||"automatique");if(field(row,["Question_badge_completion_Code"]))ch.Question_badge_completion_Code=String(f.get("completion-badge-question")||"");if(field(row,["Choix_badge_completion_Code"]))ch.Choix_badge_completion_Code=String(f.get("completion-badge-choice")||"");if(ch.Afficher_badge_completion&&["question","question_prioritaire"].includes(ch.Mode_badge_completion)&&(!ch.Question_badge_completion_Code||!ch.Choix_badge_completion_Code))throw new Error("Choisissez la question de confirmation et la réponse signifiant « Complété ».");}if(type==="page"){
 const showPrevious=f.get("show-previous-button")==="on",showNext=f.get("show-next-button")==="on";
 const navButtons=showPrevious?(showNext?"both":"previous"):(showNext?"next":"none");
 // Le champ doit être présent et lisible avant l'enregistrement du réglage.
 // Sans lui, le Questionnaire revient silencieusement au mode « both ».
 if(navButtons!=="both" || Object.prototype.hasOwnProperty.call(row,"Navigation_boutons")){
  await ensurePageNavigationButtonsColumn();
  ch.Navigation_boutons=navButtons;
 }
 const nav=String(f.get("navigation-after")||"");ch.Navigation_apres=nav;const raw=String(f.get("navigation-target")||"");if(nav==="retour_page"&&!raw)throw new Error("Choisissez la page cible.");ch.Page_cible_Code=nav==="retour_page"?Number(raw):null;ch.Libelle_bouton_suivant=String(f.get("navigation-button-label")||"").trim();ch.Afficher_retour_sommaire=f.get("show-return-toc")==="on";}if(type==="page"||type==="section"){ch.Style_titre=String(f.get("appearance-title-style")||"");ch.Titre_gras=f.get("appearance-title-bold")==="on";ch.Titre_souligne=f.get("appearance-title-underline")==="on";ch.Couleur_titre=String(f.get("appearance-title-color")||"").trim();ch.Alignement_titre=String(f.get("appearance-title-align")||"").trim();}if(type==="question"){ch.Libelle_gras=f.get("appearance-label-bold")==="on";ch.Libelle_italique=f.get("appearance-label-italic")==="on";ch.Libelle_souligne=f.get("appearance-label-underline")==="on";ch.Couleur_libelle=String(f.get("appearance-label-color")||"").trim();ch.Alignement_libelle=String(f.get("appearance-label-align")||"").trim();fillQuestionChanges(row,f,ch);await writeHideEmptyReadOnlyTextConfig(row,f,ch);if(f.has("referential")&&form.querySelector("[data-ref-exclusive-settings]")){const codes=[...form.querySelectorAll('[name="ref-exclusive"]:checked')].map(x=>String(x.value));if(codes.length||String(row[REF_EXCLUSIVE_COLUMN]||"")){await ensureReferenceExclusiveColumn();ch[REF_EXCLUSIVE_COLUMN]=JSON.stringify(codes)}}fillTocChanges(row,f,ch);fillIndicatorChanges(row,f,ch);fillPersonalizedMessageChanges(row,f,ch)}const pendingPrecisions=type==="question"?collectPendingPrecisions():[],choiceActions=type==="question"?collectChoiceActions(row):[],matrixActions=type==="question"&&isMatrixQuestion(row)?await saveMatrixLines(row):[],matrixColumnActions=type==="question"&&isMatrixQuestion(row)&&matrixInputType(row)!=="choice"?await saveMatrixInputColumns(row):[],ficheFilterActions=type==="question"?ficheQuestionFilterActions(row,f.get("use-as-fiche-filter")==="on"):[];await applyDesignerActions([["UpdateRecord",tableFor(type),Number(row.id),ch],...choiceActions,...matrixActions,...matrixColumnActions,...ficheFilterActions]);const stableCode=type==="question"?codeOf(row.Question_Code):type==="page"?codeOf(row.Page_Code):type==="section"?codeOf(row.Section_Code):"";await reload();let nr=rows(type).find(x=>String(x.id)===String(row.id))||rows(type).find(x=>stableCode&&codeOf(x[type==="question"?"Question_Code":type==="page"?"Page_Code":"Section_Code"])===stableCode);if(type==="question"&&nr&&pendingPrecisions.length){for(const cfg of pendingPrecisions){const owner=(S.data.QUESTIONS||[]).find(q=>String(q.id)===String(nr.id))||nr,choice=(S.data.CHOIX_QUESTIONS||[]).find(c=>String(codeOf(c.Choix_Code))===String(cfg.choiceCode));if(!choice)throw new Error(`Le choix « ${cfg.value} » a été enregistré mais la précision n’a pas pu être créée.`);await createPrecisionQuestion(owner,choice,cfg.title,cfg.required,cfg.variable);nr=(S.data.QUESTIONS||[]).find(q=>stableCode&&codeOf(q.Question_Code)===stableCode)||owner}}if(type==="page" && Object.prototype.hasOwnProperty.call(ch,"Navigation_boutons")){
 const actual=String(nr?.Navigation_boutons??"").trim().toLowerCase();
 if(actual!==ch.Navigation_boutons)throw new Error("Le réglage des boutons n'a pas été relu dans PAGES (Navigation_boutons). Vérifiez l'existence de cette colonne et les droits d'écriture du Concepteur. Les boutons restent inchangés.");
 }if(nr){S.selected={type,row:nr};renderTree();renderEditor()}status(pendingPrecisions.length?"Enregistré avec la ou les questions de précision.":"Enregistré.");}catch(err){status(`Erreur : ${err?.message||err}`,true,true);if(btn)btn.disabled=false;}}}
function bindRemove(){document.querySelectorAll("[data-remove-choice]").forEach(b=>b.onclick=()=>{const row=b.closest(".choice-row");row.dataset.deleted=row.dataset.deleted==="1"?"0":"1";row.classList.toggle("choice-deleted",row.dataset.deleted==="1");b.textContent=row.dataset.deleted==="1"?"↶":"×";b.title=row.dataset.deleted==="1"?"Annuler la suppression":"Supprimer";markEditorDirty()});document.querySelectorAll("[data-remove-new]").forEach(b=>b.onclick=()=>{b.closest(".choice-row")?.remove();markEditorDirty()});document.querySelectorAll("[data-new-choice-precision]").forEach(b=>b.onclick=()=>{const row=b.closest(".choice-row"),source=S.selected?.type==="question"?S.selected.row:null;if(row&&source)openPendingPrecisionBuilder(row,source)})}
function fillQuestionChanges(r,f,ch){const requested=f.get("variable");if(requested!==null){const clean=normalizeVariableName(requested);if(!clean)throw new Error("Le nom de variable ne peut pas être vide.");if(clean!==normalizeVariableName(codeOf(r.Question_Code))){if(variableExists(clean,r.id)||(isDisplayBlock(r)&&(S.data.QUESTIONS||[]).some(q=>String(q.id)!==String(r.id)&&String(codeOf(q.Question_Code)).toUpperCase()===clean.toUpperCase())))throw new Error("Ce code est déjà utilisé. Choisissez un code distinct.");ch.Question_Code=clean}}const map=[[["Type_question","Type_reponse","Type","Format"],"qtype"],[["Mode_obligation"],"required"],[["Valeur_min"],"min"],[["Valeur_max"],"max"],[["Longueur_min"],"lmin"],[["Longueur_max"],"lmax"],[["Nb_decimales"],"decimals"],[["Valeur_par_defaut"],"default"]];for(const [names,n] of map){const k=field(r,names);if(k)ch[k]=f.get(n)===""?null:(["min","max","lmin","lmax","decimals"].includes(n)?Number(f.get(n)):f.get(n))}for(const [names,n] of [[["Lecture_seule"],"readonly"],[["Masquee"],"hidden"],[["Masquer_si_choix_unique"],"hide-single-choice"]]){const k=field(r,names);if(k)ch[k]=f.get(n)==="on"}if(Object.prototype.hasOwnProperty.call(r,"Selection_multiple")||f.has("list-multiple"))ch.Selection_multiple=f.get("list-multiple")==="on";const rk=field(r,["Referentiel_Code"]);if(rk){const c=f.get("referential");ch[rk]=c?(S.data.REFERENTIELS.find(x=>codeOf(x.Referentiel_Code)===c)?.id??null):null}fillDataTableChanges(r,f,ch);const rowTotal=field(r,["Afficher_total_ligne"]),colTotal=field(r,["Afficher_total_colonne"]);if(rowTotal&&f.has("matrix-total-row"))ch[rowTotal]=f.get("matrix-total-row")==="on";else if(rowTotal&&matrixInputType(r)==="number")ch[rowTotal]=false;if(colTotal&&f.has("matrix-total-column"))ch[colTotal]=f.get("matrix-total-column")==="on";else if(colTotal&&matrixInputType(r)==="number")ch[colTotal]=false;if(f.has("matrix-multilevel")){ch[MATRIX_HEADER_CFG.enabled]=f.get("matrix-multilevel")==="on";const sep=String(f.get("matrix-level-separator")||"-").trim();if(ch[MATRIX_HEADER_CFG.enabled]&&!sep)throw new Error("Indiquez un séparateur pour les en-têtes multi-niveaux.");ch[MATRIX_HEADER_CFG.separator]=sep||"-"}}
function collectChoiceActions(q){const existing=choicesFor(q),acts=[];for(const el of document.querySelectorAll("[data-choice-id]")){const id=Number(el.dataset.choiceId),old=existing.find(c=>c.id===id),lk=field(old,["Libelle","Libellé","Valeur"]);if(el.closest(".choice-row").dataset.deleted==="1"){acts.push(["RemoveRecord","CHOIX_QUESTIONS",id]);continue}const ch={};if(lk&&String(old[lk]??"")!==el.value)ch[lk]=el.value;const ordEl=document.querySelector(`[data-choice-order="${id}"]`);if(ordEl&&Number(old.Ordre||0)!==Number(ordEl.value||0))ch.Ordre=Number(ordEl.value||0);const ex=document.querySelector(`[data-choice-exclusive="${id}"]`);if(ex&&Boolean(old.Exclusif)!==Boolean(ex.checked))ch.Exclusif=Boolean(ex.checked);if(isMatrixQuestion(q)&&matrixInputType(q)==="choice")Object.assign(ch,collectMatrixColumnPolicy(old,"choice"));if(Object.keys(ch).length)acts.push(["UpdateRecord","CHOIX_QUESTIONS",id,ch])}let order=Math.max(0,...existing.map(x=>Number(x.Ordre)||0));for(const el of document.querySelectorAll("[data-new-choice]"))if(el.value.trim()){const row=el.closest(".choice-row"),ex=row?.querySelector("[data-new-choice-exclusive]")?.checked||false,choiceCode=String(row?.dataset?.newChoiceCode||unique("CHOIX"));acts.push(["AddRecord","CHOIX_QUESTIONS",null,{Choix_Code:choiceCode,Question_Code:q.id,Libelle:el.value.trim(),Valeur:el.value.trim(),Ordre:++order,Exclusif:Boolean(ex),Fixe_si_melange:false,Actif:true}])}return acts}
function cloneRecordValues(row,exclude=[]){const skip=new Set(["id",...exclude]);const out={};for(const [k,v] of Object.entries(row||{})){if(skip.has(k)||String(k).startsWith("gristHelper_"))continue;if(v!==undefined)out[k]=v}return out}

function duplicateQuestionCodeForBlock(source,reserved){const base=normalizeVariableName(codeOf(source.Question_Code)||"QUESTION")||"QUESTION";let code=`${base}_COPIE`,n=2;const used=c=>reserved.has(String(c).toUpperCase())||(S.data.QUESTIONS||[]).some(q=>String(codeOf(q.Question_Code)||"").toUpperCase()===String(c).toUpperCase());while(used(code))code=`${base}_COPIE_${n++}`;reserved.add(code.toUpperCase());return code}
function remapDuplicatedChoiceValue(value,map){if(Array.isArray(value))return value.map(v=>remapDuplicatedChoiceValue(v,map));if(typeof value!=="string")return value;if(map.has(value))return map.get(value);try{const parsed=JSON.parse(value);if(Array.isArray(parsed))return JSON.stringify(remapDuplicatedChoiceValue(parsed,map))}catch{}return value}
function duplicateTitleValue(row,type){const key=field(row,type==="fiche"?["Libelle_singulier","Libellé_singulier","Libelle","Nom"]:["Titre","Nom","Libelle"]);return key?{key,value:`${row[key]||label(row,type)} — copie`}:null}
async function duplicateContainerWithContent(type,source){
 if(!["page","section","fiche"].includes(type))throw new Error("Type de duplication non pris en charge.");
 const v=versionRow();if(!v)throw new Error("Version introuvable.");
 if(!confirm(`Dupliquer ${type==="page"?"cette page":type==="section"?"cette section":"cette fiche"} avec tout son contenu ?`))return;
 status("Duplication avec contenu…",false,true);
 const pageSet=new Set(),sectionSet=new Set(),ficheSet=new Set();
 if(type==="page"){
  pageSet.add(String(source.id));
  for(const sec of (S.data.SECTIONS||[]).filter(x=>vm(x)&&String(codeOf(x.Page_Code)||x.Page_Code)===String(source.id)))sectionSet.add(String(sec.id));
 }else if(type==="section")sectionSet.add(String(source.id));
 else{
  ficheSet.add(String(source.id));
  if(!isSubFiche(source))for(const sf of (S.data.TYPES_FICHES||[]).filter(x=>vm(x)&&ficheParentCode(x)===codeOf(source.TypeFiche_Code)))ficheSet.add(String(sf.id));
 }
 // Sélection robuste des questions du bloc. Une page peut contenir des questions
 // rattachées directement à la page (sans section) ou via une section.
 // Les références Grist sont comparées sur leurs identifiants de lignes, pas sur
 // leurs libellés affichés, afin d'éviter les copies de conteneur sans questions.
 const pageIdSet=new Set(pageSet), sectionIdSet=new Set(sectionSet), ficheIdSet=new Set(ficheSet);
 let questions=(S.data.QUESTIONS||[]).filter(q=>{
  if(!vm(q))return false;
  const qp=String(codeOf(q.Page_Code)||""), qs=String(codeOf(q.Section_Code)||""), qf=String(codeOf(q.TypeFiche_Code)||"");
  if(type==="page")return pageIdSet.has(qp)||sectionIdSet.has(qs);
  if(type==="section")return sectionIdSet.has(qs);
  return ficheIdSet.has(qf);
 });
 // Les lignes de matrice et questions de précision utilisent les mêmes section/fiche et sont donc incluses.
 if(type!=="fiche"){
  const referenced=new Set(questions.map(q=>String(codeOf(q.TypeFiche_Code)||"")).filter(Boolean));
  for(const f of (S.data.TYPES_FICHES||[]).filter(x=>vm(x))){const id=String(f.id),code=String(codeOf(f.TypeFiche_Code)||"");if(referenced.has(id)||referenced.has(code))ficheSet.add(id)}
  // Si une sous-fiche est présente, sa fiche parente est nécessaire. Si une fiche parente est présente, ses sous-fiches visibles dans la copie le sont aussi.
  let changed=true;while(changed){changed=false;for(const f of (S.data.TYPES_FICHES||[]).filter(x=>vm(x))){const id=String(f.id),parent=ficheParentCode(f),parentRow=(S.data.TYPES_FICHES||[]).find(x=>codeOf(x.TypeFiche_Code)===parent);if(ficheSet.has(id)&&parentRow&&!ficheSet.has(String(parentRow.id))){ficheSet.add(String(parentRow.id));changed=true}}}
 }
 const pages=(S.data.PAGES||[]).filter(x=>pageSet.has(String(x.id))),sections=(S.data.SECTIONS||[]).filter(x=>sectionSet.has(String(x.id))),fiches=(S.data.TYPES_FICHES||[]).filter(x=>ficheSet.has(String(x.id)));
 const sourceQuestionIds=new Set(questions.map(q=>String(q.id))),sourceChoices=(S.data.CHOIX_QUESTIONS||[]).filter(c=>sourceQuestionIds.has(String(codeOf(c.Question_Code)||"")));
 if(type==="fiche"&&!questions.length&&!fiches.length)throw new Error("Aucun contenu à dupliquer.");
 const maps={page:new Map(),section:new Map(),fiche:new Map(),question:new Map(),choice:new Map(),condition:new Map()};
 const reservedQ=new Set();
 // 1. Conteneurs.
 for(const old of pages){const vals=cloneRecordValues(old,["Page_Code","Condition_Code","Page_cible_Code","Ordre"]);vals.Page_Code=unique("PAGE");vals.Version_Code=v.id;vals.Ordre=type==="page"&&String(old.id)===String(source.id)?maxOrder((S.data.PAGES||[]).filter(vm)):Number(old.Ordre)||0;const t=type==="page"&&String(old.id)===String(source.id)?duplicateTitleValue(old,"page"):null;if(t)vals[t.key]=t.value;await applyDesignerActions([["AddRecord","PAGES",null,vals]]);await reload();const created=(S.data.PAGES||[]).find(x=>codeOf(x.Page_Code)===vals.Page_Code);if(!created)throw new Error("Page copiée mais introuvable.");maps.page.set(String(old.id),created.id)}
 for(const old of sections){const vals=cloneRecordValues(old,["Section_Code","Page_Code","Condition_Code","Ordre"]);vals.Section_Code=unique("SEC");vals.Version_Code=v.id;vals.Page_Code=maps.page.get(String(codeOf(old.Page_Code)||old.Page_Code))||Number(codeOf(old.Page_Code)||old.Page_Code);vals.Ordre=type==="section"&&String(old.id)===String(source.id)?maxOrder((S.data.SECTIONS||[]).filter(x=>vm(x)&&String(codeOf(x.Page_Code)||x.Page_Code)===String(codeOf(old.Page_Code)||old.Page_Code))):Number(old.Ordre)||0;const t=type==="section"&&String(old.id)===String(source.id)?duplicateTitleValue(old,"section"):null;if(t)vals[t.key]=t.value;await applyDesignerActions([["AddRecord","SECTIONS",null,vals]]);await reload();const created=(S.data.SECTIONS||[]).find(x=>codeOf(x.Section_Code)===vals.Section_Code);if(!created)throw new Error("Section copiée mais introuvable.");maps.section.set(String(old.id),created.id)}
 for(const old of fiches){const vals=cloneRecordValues(old,["TypeFiche_Code","Parent_Code","Question_titre_Code","Question_resume_Code","Ordre"]);vals.TypeFiche_Code=unique("FICHE");vals.Version_Code=v.id;vals.Parent_Code=null;vals.Question_titre_Code=null;if(Array.isArray(old.Question_resume_Code))vals.Question_resume_Code=["L"];vals.Ordre=type==="fiche"&&String(old.id)===String(source.id)?maxOrder((S.data.TYPES_FICHES||[]).filter(x=>vm(x)&&Boolean(isSubFiche(x))===Boolean(isSubFiche(old)))):Number(old.Ordre)||0;const t=type==="fiche"&&String(old.id)===String(source.id)?duplicateTitleValue(old,"fiche"):null;if(t)vals[t.key]=t.value;await applyDesignerActions([["AddRecord","TYPES_FICHES",null,vals]]);await reload();const created=(S.data.TYPES_FICHES||[]).find(x=>codeOf(x.TypeFiche_Code)===vals.TypeFiche_Code);if(!created)throw new Error("Fiche copiée mais introuvable.");maps.fiche.set(String(old.id),created.id)}
 // 2. Questions sans dépendances, afin d'obtenir tous les nouveaux identifiants.
 for(const old of questions){const vals=cloneRecordValues(old,["Question_Code","Version_Code","Page_Code","Section_Code","TypeFiche_Code","Question_parente_Code","Condition_affichage_Code","Condition_obligation_Code"]);vals.Question_Code=duplicateQuestionCodeForBlock(old,reservedQ);vals.Version_Code=v.id;if(codeOf(old.Page_Code))vals.Page_Code=maps.page.get(String(codeOf(old.Page_Code)))||Number(codeOf(old.Page_Code));if(codeOf(old.Section_Code))vals.Section_Code=maps.section.get(String(codeOf(old.Section_Code)))||Number(codeOf(old.Section_Code));if(codeOf(old.TypeFiche_Code))vals.TypeFiche_Code=maps.fiche.get(String(codeOf(old.TypeFiche_Code)))||Number(codeOf(old.TypeFiche_Code));vals.Question_parente_Code=null;vals.Condition_affichage_Code=null;vals.Condition_obligation_Code=null;await applyDesignerActions([["AddRecord","QUESTIONS",null,vals]]);await reload();const created=(S.data.QUESTIONS||[]).find(x=>codeOf(x.Question_Code)===vals.Question_Code);if(!created)throw new Error(`Question « ${label(old,"question")} » copiée mais introuvable.`);maps.question.set(String(old.id),created.id)}
 if(maps.question.size!==questions.length)throw new Error(`Duplication incomplète : ${maps.question.size} question(s) créée(s) sur ${questions.length} attendue(s).`);
 // 3. Choix, colonnes de matrice et filtres de fiche/question.
 for(const old of sourceChoices){const vals=cloneRecordValues(old,["Choix_Code","Question_Code","Condition_Code"]);const nc=unique("CHOIX");vals.Choix_Code=nc;vals.Question_Code=maps.question.get(String(codeOf(old.Question_Code)));vals.Condition_Code=null;maps.choice.set(String(codeOf(old.Choix_Code)),nc);await applyDesignerActions([["AddRecord","CHOIX_QUESTIONS",null,vals]])}
 for(const old of (S.data.COLONNES_MATRICE||[]).filter(c=>maps.question.has(String(codeOf(c.Question_Code))))){const vals=cloneRecordValues(old,["ColonneMatrice_Code","Question_Code"]);vals.ColonneMatrice_Code=unique("COLMAT");vals.Question_Code=maps.question.get(String(codeOf(old.Question_Code)));await applyDesignerActions([["AddRecord","COLONNES_MATRICE",null,vals]])}
 for(const old of (S.data.FILTRES_CHOIX||[]).filter(f=>maps.question.has(String(codeOf(f.Question_Code))))){const vals=cloneRecordValues(old,["FiltreChoix_Code","Question_Code"]);if(field(old,["FiltreChoix_Code"]))vals.FiltreChoix_Code=unique("FCH");vals.Question_Code=maps.question.get(String(codeOf(old.Question_Code)));await applyDesignerActions([["AddRecord","FILTRES_CHOIX",null,vals]])}
 for(const old of (S.data.FILTRES_TYPES_FICHES||[]).filter(f=>maps.fiche.has(String(codeOf(f.TypeFiche_Code))))){const vals=cloneRecordValues(old,["TypeFiche_Code","Question_Code"]);vals.TypeFiche_Code=maps.fiche.get(String(codeOf(old.TypeFiche_Code)));vals.Question_Code=maps.question.get(String(codeOf(old.Question_Code)))||null;await applyDesignerActions([["AddRecord","FILTRES_TYPES_FICHES",null,vals]])}
 await reload();
 // 4. Conditions utilisées à l'intérieur du bloc copié.
 const condIds=new Set();const addCond=v=>{const id=String(codeOf(v)||"");if(id)condIds.add(id)};for(const p of pages)addCond(p.Condition_Code);for(const sec of sections)addCond(sec.Condition_Code);for(const fiche of fiches)addCond(fiche.Condition_Code);for(const q of questions){addCond(q.Condition_affichage_Code);addCond(q.Condition_obligation_Code)}for(const c of sourceChoices)addCond(c.Condition_Code)
 const sourceConditions=(S.data.CONDITIONS||[]).filter(c=>condIds.has(String(c.id)));
 for(const old of sourceConditions){const vals=cloneRecordValues(old,["Condition_Code","Version_Code"]);vals.Condition_Code=unique("COND");vals.Version_Code=v.id;await applyDesignerActions([["AddRecord","CONDITIONS",null,vals]]);await reload();const created=(S.data.CONDITIONS||[]).find(x=>codeOf(x.Condition_Code)===vals.Condition_Code);if(!created)throw new Error("Condition copiée mais introuvable.");maps.condition.set(String(old.id),created.id)}
 for(const old of (S.data.REGLES_CONDITION||[]).filter(r=>maps.condition.has(String(codeOf(r.Condition_Code))))){const vals=cloneRecordValues(old,["Regle_Code","Condition_Code","Question_source_Code","Question_comparaison_Code"]);if(field(old,["Regle_Code"]))vals.Regle_Code=unique("RCOND");vals.Condition_Code=maps.condition.get(String(codeOf(old.Condition_Code)));if(codeOf(old.Question_source_Code))vals.Question_source_Code=maps.question.get(String(codeOf(old.Question_source_Code)))||Number(codeOf(old.Question_source_Code));if(codeOf(old.Question_comparaison_Code))vals.Question_comparaison_Code=maps.question.get(String(codeOf(old.Question_comparaison_Code)))||Number(codeOf(old.Question_comparaison_Code));if(Object.prototype.hasOwnProperty.call(vals,"Valeur_comparaison"))vals.Valeur_comparaison=remapDuplicatedChoiceValue(vals.Valeur_comparaison,maps.choice);await applyDesignerActions([["AddRecord","REGLES_CONDITION",null,vals]])}
 // 5. Rattachements finaux.
 const updates=[];
 for(const old of pages){const ch={};if(codeOf(old.Condition_Code))ch.Condition_Code=maps.condition.get(String(codeOf(old.Condition_Code)))||null;if(codeOf(old.Page_cible_Code))ch.Page_cible_Code=maps.page.get(String(codeOf(old.Page_cible_Code)))||Number(codeOf(old.Page_cible_Code));if(Object.keys(ch).length)updates.push(["UpdateRecord","PAGES",maps.page.get(String(old.id)),ch])}
 for(const old of sections){const ch={};if(codeOf(old.Condition_Code))ch.Condition_Code=maps.condition.get(String(codeOf(old.Condition_Code)))||null;if(Object.keys(ch).length)updates.push(["UpdateRecord","SECTIONS",maps.section.get(String(old.id)),ch])}
 for(const old of fiches){const ch={};if(codeOf(old.Parent_Code))ch.Parent_Code=maps.fiche.get(String(codeOf(old.Parent_Code)))||null;if(codeOf(old.Condition_Code))ch.Condition_Code=maps.condition.get(String(codeOf(old.Condition_Code)))||null;if(codeOf(old.Question_titre_Code))ch.Question_titre_Code=maps.question.get(String(codeOf(old.Question_titre_Code)))||null;if(Array.isArray(old.Question_resume_Code)){const raw=old.Question_resume_Code[0]==="L"?old.Question_resume_Code.slice(1):old.Question_resume_Code;ch.Question_resume_Code=["L",...raw.map(x=>maps.question.get(String(x))).filter(Boolean)]}if(Object.keys(ch).length)updates.push(["UpdateRecord","TYPES_FICHES",maps.fiche.get(String(old.id)),ch])}
 for(const old of questions){const ch={};if(codeOf(old.Question_parente_Code))ch.Question_parente_Code=maps.question.get(String(codeOf(old.Question_parente_Code)))||null;if(codeOf(old.Condition_affichage_Code))ch.Condition_affichage_Code=maps.condition.get(String(codeOf(old.Condition_affichage_Code)))||null;if(codeOf(old.Condition_obligation_Code))ch.Condition_obligation_Code=maps.condition.get(String(codeOf(old.Condition_obligation_Code)))||null;const td=codeOf(old.TD_Context_Question);if(td&&maps.question.has(String(td)))ch.TD_Context_Question=maps.question.get(String(td));if(Object.keys(ch).length)updates.push(["UpdateRecord","QUESTIONS",maps.question.get(String(old.id)),ch])}
 if(updates.length)await applyDesignerActions(updates);
 await reload();
 // Vérification après relecture : toutes les nouvelles questions doivent exister.
 const createdQuestionIds=new Set([...maps.question.values()].map(String));
 const persistedQuestionCount=(S.data.QUESTIONS||[]).filter(q=>createdQuestionIds.has(String(q.id))).length;
 if(persistedQuestionCount!==questions.length)throw new Error(`Duplication incomplète après relecture : ${persistedQuestionCount} question(s) retrouvée(s) sur ${questions.length} attendue(s).`);
 // Conditions portées par les modalités.
 const choiceUpdates=[];for(const old of sourceChoices){const newCode=maps.choice.get(String(codeOf(old.Choix_Code)));if(!newCode)continue;const createdChoice=(S.data.CHOIX_QUESTIONS||[]).find(c=>String(codeOf(c.Choix_Code))===String(newCode));if(!createdChoice)continue;const oldCond=String(codeOf(old.Condition_Code)||"");if(oldCond&&maps.condition.has(oldCond))choiceUpdates.push(["UpdateRecord","CHOIX_QUESTIONS",Number(createdChoice.id),{Condition_Code:maps.condition.get(oldCond)}])}if(choiceUpdates.length){await applyDesignerActions(choiceUpdates);await reload()}
 // Sélectionne la nouvelle racine.
 let created=null;if(type==="page")created=(S.data.PAGES||[]).find(x=>String(x.id)===String(maps.page.get(String(source.id))));else if(type==="section")created=(S.data.SECTIONS||[]).find(x=>String(x.id)===String(maps.section.get(String(source.id))));else created=(S.data.TYPES_FICHES||[]).find(x=>String(x.id)===String(maps.fiche.get(String(source.id))));if(!created)throw new Error("Copie terminée mais racine introuvable.");S.selected={type,row:created};renderTree();renderEditor();requestAnimationFrame(()=>document.querySelector(`.tree-item[data-type="${type}"][data-id="${created.id}"]`)?.scrollIntoView({block:"nearest",behavior:"smooth"}));status(`${type==="page"?"Page":type==="section"?"Section":"Fiche"} dupliquée avec son contenu.`)
}
function duplicateVariableCode(source){const base=normalizeVariableName(codeOf(source.Question_Code)||"QUESTION")||"QUESTION";let code=`${base}_COPIE`,n=2;while(variableExists(code)){code=`${base}_COPIE_${n++}`}return code}
async function duplicateQuestion(source){
 if(!source||isMatrixLine(source))throw new Error("Cette ligne technique ne peut pas être dupliquée directement.");
 const v=versionRow();if(!v)throw new Error("Version introuvable.");
 status("Duplication de la question…",false,true);
 // Enregistre d’abord les éventuelles modifications visibles dans le formulaire.
 if(S.selected?.type==="question"&&String(S.selected.row.id)===String(source.id))source=await saveCurrentQuestionDraft(source);
 const sourceOrder=Number(source.Ordre)||0,sourceFiche=codeOf(source.TypeFiche_Code)||"";
 const siblings=(S.data.QUESTIONS||[]).filter(q=>String(q.id)!==String(source.id)&&vm(q)&&!isMatrixLine(q)&&sameRef(q.Section_Code,source.Section_Code)&&String(codeOf(q.TypeFiche_Code)||"")===String(sourceFiche)&&(Number(q.Ordre)||0)>sourceOrder);
 if(siblings.length)await applyDesignerActions(siblings.map(q=>["UpdateRecord","QUESTIONS",Number(q.id),{Ordre:(Number(q.Ordre)||0)+1}]));
 const vals=cloneRecordValues(source,["Question_Code","Ordre","Question_parente_Code","Condition_affichage_Code","Condition_obligation_Code","Version_Code","Page_Code","Section_Code","TypeFiche_Code"]);
 vals.Question_Code=duplicateVariableCode(source);vals.Ordre=sourceOrder+1;vals.Version_Code=v.id;
 // Réinjecte explicitement les références de placement sous forme d'IDs Grist.
 // Selon le contexte, Grist peut restituer une référence sous forme d'ID, de code ou d'objet ;
 // recopier la valeur brute peut créer une question qui n'apparaît plus au bon endroit dans l'arborescence.
 const resolveRefId=(raw,table,codeCol)=>{const x=codeOf(raw);if(!x)return null;const found=(table||[]).find(r=>String(r.id)===String(x)||String(codeOf(r[codeCol])||"")===String(x));return found?Number(found.id):null};
 const pageId=resolveRefId(source.Page_Code,S.data.PAGES,"Page_Code"),sectionId=resolveRefId(source.Section_Code,S.data.SECTIONS,"Section_Code"),ficheId=resolveRefId(source.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code");
 vals.Page_Code=pageId;vals.Section_Code=sectionId;vals.TypeFiche_Code=ficheId;
 // Une copie d'une question ordinaire ne doit jamais hériter du marqueur de ligne technique.
 if(field(source,["Est_ligne_matrice"]))vals.Est_ligne_matrice=false;
 if(field(source,["Active"]))vals.Active=true;
 if(field(source,["Actif"]))vals.Actif=true;
 // Les conditions de la question ne sont pas clonées : elles peuvent dépendre d’autres questions.
 if(field(source,["Question_parente_Code"]))vals.Question_parente_Code=null;
 const titleKey=field(source,["Libelle","Libellé","Question","Titre"]);if(titleKey)vals[titleKey]=`${source[titleKey]||label(source,"question")} — copie`;
 const newCode=vals.Question_Code;
 await applyDesignerActions([["AddRecord","QUESTIONS",null,vals]]);await reload();
 const created=(S.data.QUESTIONS||[]).find(q=>codeOf(q.Question_Code)===newCode);if(!created)throw new Error("Question dupliquée mais introuvable après relecture.");
 const createdPageId=resolveRefId(created.Page_Code,S.data.PAGES,"Page_Code"),createdSectionId=resolveRefId(created.Section_Code,S.data.SECTIONS,"Section_Code"),createdFicheId=resolveRefId(created.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code");
 if(String(createdPageId||"")!==String(pageId||"")||String(createdSectionId||"")!==String(sectionId||"")||String(createdFicheId||"")!==String(ficheId||""))throw new Error("La question a été créée mais son rattachement à la page, section ou fiche n'a pas été conservé.");
 const actions=[],choicePairs=[];
 for(const c of choicesFor(source)){const cv=cloneRecordValues(c,["Choix_Code","Question_Code","Condition_Code"]),newChoiceCode=unique("CHOIX");cv.Choix_Code=newChoiceCode;cv.Question_Code=Number(created.id);cv.Condition_Code=null;actions.push(["AddRecord","CHOIX_QUESTIONS",null,cv]);choicePairs.push({sourceChoice:c,newChoiceCode})}
 for(const f of choiceFiltersFor(source)){const fv=cloneRecordValues(f,["FiltreChoix_Code","Question_Code"]);fv.FiltreChoix_Code=unique("FCH");fv.Question_Code=Number(created.id);actions.push(["AddRecord","FILTRES_CHOIX",null,fv])}
 if(isMatrixQuestion(source)){
  for(const line of matrixLines(source)){const lv=cloneRecordValues(line,["Question_Code","Question_parente_Code"]);lv.Question_Code=unique("LIGNE");lv.Question_parente_Code=Number(created.id);lv.Version_Code=v.id;actions.push(["AddRecord","QUESTIONS",null,lv])}
  for(const col of matrixColumns(source)){const cv=cloneRecordValues(col,["ColonneMatrice_Code","Question_Code"]);cv.ColonneMatrice_Code=unique("COLMAT");cv.Question_Code=Number(created.id);actions.push(["AddRecord","COLONNES_MATRICE",null,cv])}
 }
 if(actions.length)await applyDesignerActions(actions);
 await reload();let fresh=(S.data.QUESTIONS||[]).find(q=>codeOf(q.Question_Code)===newCode);if(!fresh)throw new Error("Copie introuvable après finalisation.");
 // Une question peut être créée en base tout en restant absente de l'arborescence si Grist
 // a normalisé une référence de placement différemment. Vérifie la visibilité réelle et,
 // si nécessaire, répare explicitement tous les rattachements avant d'annoncer le succès.
 const questionVisibleInTree=q=>{if(!q)return false;const cq=current().questions.find(x=>String(x.id)===String(q.id));if(!cq)return false;const sec=sectionForQuestion(cq);if(!sec)return false;const expectedFiche=ficheId?String(codeOf((S.data.TYPES_FICHES||[]).find(f=>String(f.id)===String(ficheId))?.TypeFiche_Code)||""):"";const actualFiche=String(ref(cq.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")||"");return String(sec.id)===String(sectionId||"")&&actualFiche===expectedFiche};
 if(!questionVisibleInTree(fresh)){
  const repair={Version_Code:Number(v.id),Section_Code:sectionId||null,Page_Code:pageId||null,TypeFiche_Code:ficheId||null};
  if(field(fresh,["Active"]))repair.Active=active(source);
  await applyDesignerActions([["UpdateRecord","QUESTIONS",Number(fresh.id),repair]]);await reload();fresh=(S.data.QUESTIONS||[]).find(q=>String(q.id)===String(fresh.id))||(S.data.QUESTIONS||[]).find(q=>codeOf(q.Question_Code)===newCode);
 }
 if(!questionVisibleInTree(fresh))throw new Error(`La question a bien été créée (${newCode}) mais reste absente de l'arborescence après réparation. Page=${pageId||"-"}, section=${sectionId||"-"}, fiche=${ficheId||"-"}.`);
 // Duplique aussi les questions de précision liées aux modalités de la question source.
 for(const pair of choicePairs){const sourcePrecision=precisionQuestionFor(source,pair.sourceChoice);if(!sourcePrecision)continue;const newChoice=(S.data.CHOIX_QUESTIONS||[]).find(c=>codeOf(c.Choix_Code)===pair.newChoiceCode);if(!newChoice)continue;const precisionTitle=label(sourcePrecision,"question"),precisionRequired=String(sourcePrecision.Mode_obligation||"")==="Obligatoire",precisionVariable=suggestPrecisionCode(fresh);await createPrecisionQuestion(fresh,newChoice,precisionTitle,precisionRequired,precisionVariable);await reload();fresh=(S.data.QUESTIONS||[]).find(q=>codeOf(q.Question_Code)===newCode)||fresh}
 if(!questionVisibleInTree(fresh))throw new Error(`La question dupliquée (${newCode}) existe mais n'est plus visible après finalisation.`);S.selected={type:"question",row:fresh};renderTree();
 const treeEntry=[...document.querySelectorAll('#tree .tree-item[data-type="question"]')].find(el=>el.dataset.id===String(fresh.id));
 if(!treeEntry)throw new Error(`La question ${newCode} a été créée mais le rendu HTML ne contient pas son entrée. Vérifiez sa version et son statut.`);
 renderEditor();requestAnimationFrame(()=>{treeEntry.scrollIntoView({block:"nearest",behavior:"smooth"});treeEntry.focus()});
 status(treeEntry.classList.contains("tree-orphan")?"Question dupliquée, mais son rattachement est à vérifier dans la zone « Questions sans emplacement visible ».":"Question dupliquée et affichée dans l’arborescence.",treeEntry.classList.contains("tree-orphan"),true);
}
function questionChildren(q){return (S.data.QUESTIONS||[]).filter(x=>String(codeOf(x.Question_parente_Code)||"")===String(q.id))}
function externalRulesUsingQuestion(q){return (S.data.REGLES_CONDITION||[]).filter(r=>[r.Question_source_Code,r.Question_comparaison_Code].some(v=>String(codeOf(v)||"")===String(q.id))).filter(r=>{const c=conditionByRef(r.Condition_Code);if(!c)return true;const own=[conditionByRef(q.Condition_affichage_Code),conditionByRef(q.Condition_obligation_Code)].filter(Boolean).map(x=>String(x.id));const choiceConds=choicesFor(q).map(x=>conditionByRef(x.Condition_Code)).filter(Boolean).map(x=>String(x.id));return ![...own,...choiceConds].includes(String(c.id))})}
function dependencyChoiceLabel(raw){const v=String(raw??"");const c=(S.data.CHOIX_QUESTIONS||[]).find(x=>String(codeOf(x.Choix_Code))===v||String(x.id)===v);return c?first(c,["Libelle","Libellé","Valeur"],v):v}
function conditionUsage(c){if(!c)return null;const cid=String(c.id);for(const x of (S.data.QUESTIONS||[])){if(String(codeOf(x.Condition_affichage_Code)||"")===cid)return {kind:"question-affichage",row:x};if(String(codeOf(x.Condition_obligation_Code)||"")===cid)return {kind:"question-obligation",row:x}}for(const x of (S.data.TYPES_FICHES||[]))if(String(codeOf(x.Condition_Code)||"")===cid)return {kind:"fiche",row:x};for(const x of (S.data.PAGES||[]))if(String(codeOf(x.Condition_Code)||"")===cid)return {kind:"page",row:x};for(const x of (S.data.SECTIONS||[]))if(String(codeOf(x.Condition_Code)||"")===cid)return {kind:"section",row:x};for(const x of (S.data.CHOIX_QUESTIONS||[]))if(String(codeOf(x.Condition_Code)||"")===cid){const owner=(S.data.QUESTIONS||[]).find(q=>ref(x.Question_Code,S.data.QUESTIONS,"Question_Code")===codeOf(q.Question_Code));return {kind:"choix",row:x,owner}}return null}
function conditionDependencyDetail(r){const c=conditionByRef(r.Condition_Code),u=conditionUsage(c),src=(S.data.QUESTIONS||[]).find(x=>String(x.id)===String(codeOf(r.Question_source_Code))),cmp=(S.data.QUESTIONS||[]).find(x=>String(x.id)===String(codeOf(r.Question_comparaison_Code))),op=String(r.Operateur||"=");let rule="";if(src)rule=`${label(src,"question")} ${op} ${dependencyChoiceLabel(r.Valeur_comparaison)}`;else if(cmp)rule=`comparaison avec « ${label(cmp,"question")} »`;if(u?.kind==="question-affichage")return `Condition d’affichage de la question « ${label(u.row,"question")} »${rule?` — règle : ${rule}`:""}`;if(u?.kind==="question-obligation")return `Condition d’obligation de la question « ${label(u.row,"question")} »${rule?` — règle : ${rule}`:""}`;if(u?.kind==="fiche")return `Condition d’affichage de la fiche « ${label(u.row,"fiche")} »${rule?` — règle : ${rule}`:""}`;if(u?.kind==="page")return `Condition d’affichage de la page « ${label(u.row,"page")} »${rule?` — règle : ${rule}`:""}`;if(u?.kind==="section")return `Condition d’affichage de la section « ${label(u.row,"section")} »${rule?` — règle : ${rule}`:""}`;if(u?.kind==="choix")return `Condition de disponibilité du choix « ${first(u.row,["Libelle","Libellé","Valeur"],"Choix")} »${u.owner?` de la question « ${label(u.owner,"question")} »`:""}${rule?` — règle : ${rule}`:""}`;const name=c?first(c,["Nom","Libelle"],""):"";return `${name?`Condition « ${name} »`:"Condition"}${rule?` — règle : ${rule}`:""}`}
function orphanRulesUsingQuestion(q){return externalRulesUsingQuestion(q).filter(r=>{const c=conditionByRef(r.Condition_Code);return !c||!conditionUsage(c)})}
async function cleanOrphanDependenciesForQuestion(q){
 const orphan=orphanRulesUsingQuestion(q);if(!orphan.length)return false;
 const conds=[...new Map(orphan.map(r=>conditionByRef(r.Condition_Code)).filter(Boolean).map(c=>[String(c.id),c])).values()];
 const details=[...new Set(orphan.map(conditionDependencyDetail))];
 const msg=`Cette question est encore référencée par ${details.length>1?"des conditions orphelines":"une condition orpheline"}, qui n’est plus rattachée à aucun élément du questionnaire :\n\n${details.map(x=>`• ${x}`).join("\n")}\n\nNettoyer ${details.length>1?"ces dépendances orphelines":"cette dépendance orpheline"} puis poursuivre la suppression ?`;
 if(!confirm(msg))return false;
 const actions=[];
 for(const c of conds){for(const r of rulesForCondition(c))actions.push(["RemoveRecord","REGLES_CONDITION",Number(r.id)]);actions.push(["RemoveRecord","CONDITIONS",Number(c.id)])}
 for(const r of orphan.filter(r=>!conditionByRef(r.Condition_Code)))actions.push(["RemoveRecord","REGLES_CONDITION",Number(r.id)]);
 if(actions.length)await applyDesignerActions(actions);
 await reload();status(`${details.length} dépendance${details.length>1?"s":""} orpheline${details.length>1?"s":""} nettoyée${details.length>1?"s":""}.`);return true;
}
function questionDependencyDetails(q){
 const out=[],qid=String(q.id),qcode=codeOf(q.Question_Code);const add=x=>{if(x&&!out.includes(x))out.push(x)};
 for(const r of externalRulesUsingQuestion(q))add(conditionDependencyDetail(r));
 for(const f of (S.data.TYPES_FICHES||[])){if(String(codeOf(f.Question_titre_Code)||"")===qid)add(`Utilisée comme titre de la ${isSubFiche(f)?"sous-fiche":"fiche"} « ${label(f,"fiche")} »`);if(refListIds(f.Question_resume_Code).includes(qid))add(`Utilisée dans le résumé de la ${isSubFiche(f)?"sous-fiche":"fiche"} « ${label(f,"fiche")} »`)}
 for(const c of (S.data.CAMPAGNES||[])){if(String(codeOf(c.Question_personnalisation_Code)||"")===qid||String(codeOf(c.Question_personnalisation_Code)||"")===String(qcode))add(`Question de personnalisation de la campagne « ${campaignName(c)} »`)}
 for(const other of (S.data.QUESTIONS||[])){if(String(other.id)===qid)continue;const ctx=codeOf(other.TD_Context_Question);if(String(ctx||"")===qid||String(ctx||"")===String(qcode))add(`Question utilisée pour personnaliser le tableau de données « ${label(other,"question")} »`)}
 return out;
}
function ficheDependencyDetails(f){const out=[],fc=codeOf(f.TypeFiche_Code);for(const q of ficheQuestions(f))out.push(`Question « ${label(q,"question")} »`);for(const sf of (S.data.TYPES_FICHES||[]).filter(x=>ficheParentCode(x)===fc))out.push(`Sous-fiche « ${label(sf,"fiche")} »`);return out}
function dependencyError(title,items){return `${title}\n\n${items.map(x=>`• ${x}`).join("\n")}\n\nModifiez ou supprimez d’abord ${items.length>1?"ces dépendances":"cette dépendance"}.`}
async function deleteFicheDefinition(row){const deps=ficheDependencyDetails(row);if(deps.length)throw new Error(dependencyError(`Impossible de supprimer ${isSubFiche(row)?"cette sous-fiche":"cette fiche"} car elle contient encore :`,deps));const name=label(row,"fiche");if(!confirm(`Supprimer définitivement ${isSubFiche(row)?"la sous-fiche":"la fiche"} « ${name} » ?`))return;await applyDesignerActions([["RemoveRecord","TYPES_FICHES",Number(row.id)]]);S.selected=null;await reload();$("#properties").innerHTML='<div class="empty-state">Élément supprimé.</div>';$("#canvas").innerHTML='<div class="empty-state">Sélectionnez un élément.</div>';status(`${isSubFiche(row)?"Sous-fiche":"Fiche"} supprimée.`)}
function ownedConditionsForQuestion(q){const out=[conditionByRef(q.Condition_affichage_Code),conditionByRef(q.Condition_obligation_Code)];for(const c of choicesFor(q))out.push(conditionByRef(c.Condition_Code));return [...new Map(out.filter(Boolean).map(c=>[String(c.id),c])).values()]}
async function deleteElement(type,row){if(type==="page"){const pc=codeOf(row.Page_Code),hasSections=(S.data.SECTIONS||[]).some(s=>ref(s.Page_Code,S.data.PAGES,"Page_Code")===pc),hasQuestions=(S.data.QUESTIONS||[]).some(q=>ref(q.Page_Code,S.data.PAGES,"Page_Code")===pc);if(hasSections||hasQuestions)throw new Error("Cette page contient encore des sections ou des questions. Supprimez-les d’abord.")}
 if(type==="section"){const sc=codeOf(row.Section_Code),hasQuestions=(S.data.QUESTIONS||[]).some(q=>ref(q.Section_Code,S.data.SECTIONS,"Section_Code")===sc);if(hasQuestions)throw new Error("Cette section contient encore des questions. Supprimez-les d’abord.")}
 if(type==="question"){const children=questionChildren(row),nonMatrixChildren=children.filter(x=>!isMatrixLine(x));if(nonMatrixChildren.length)throw new Error(dependencyError("Impossible de supprimer cette question car elle possède encore :",nonMatrixChildren.map(x=>`Question complémentaire « ${label(x,"question")} »`)));if(orphanRulesUsingQuestion(row).length){const cleaned=await cleanOrphanDependenciesForQuestion(row);if(cleaned){const fresh=(S.data.QUESTIONS||[]).find(q=>String(q.id)===String(row.id));if(fresh)return deleteElement(type,fresh)}}const deps=questionDependencyDetails(row);if(deps.length)throw new Error(dependencyError("Impossible de supprimer cette question car elle est encore utilisée par :",deps))}
 const name=label(row,type);if(!confirm(`Supprimer définitivement « ${name} » ?`))return;const actions=[];
 if(type==="question"){for(const child of questionChildren(row).filter(isMatrixLine))actions.push(["RemoveRecord","QUESTIONS",Number(child.id)]);const conds=ownedConditionsForQuestion(row);for(const c of conds)for(const r of rulesForCondition(c))actions.push(["RemoveRecord","REGLES_CONDITION",Number(r.id)]);for(const f of choiceFiltersFor(row))actions.push(["RemoveRecord","FILTRES_CHOIX",Number(f.id)]);for(const c of choicesFor(row))actions.push(["RemoveRecord","CHOIX_QUESTIONS",Number(c.id)]);for(const c of matrixColumns(row))actions.push(["RemoveRecord","COLONNES_MATRICE",Number(c.id)]);for(const c of conds)actions.push(["RemoveRecord","CONDITIONS",Number(c.id)])}
 actions.push(["RemoveRecord",tableFor(type),Number(row.id)]);await applyDesignerActions(actions);S.selected=null;await reload();$("#properties").innerHTML='<div class="empty-state">Élément supprimé.</div>';$("#canvas").innerHTML='<div class="empty-state">Sélectionnez un élément.</div>';status("Élément supprimé.")}
const tableFor=t=>({page:"PAGES",section:"SECTIONS",question:"QUESTIONS"}[t]);
async function update(t,id,ch){try{await applyDesignerActions([["UpdateRecord",tableFor(t),Number(id),ch]]);status("Modification enregistrée.");await reload();const nr=rows(t).find(x=>String(x.id)===String(id));if(nr){S.selected={type:t,row:nr};renderTree();renderEditor()}}catch(e){status(e?.message||e,true)}}
const unique=p=>`${p}_${Date.now().toString(36).toUpperCase()}_${Math.random().toString(36).slice(2,6).toUpperCase()}`;
const versionRow=()=>S.data.VERSIONS_QUESTIONNAIRES.find(v=>codeOf(v.Version_Code)===S.version);
const maxOrder=a=>Math.max(0,...a.map(r=>Number(r.Ordre)||0))+1;
async function add(t){try{const {pages,sections,questions}=current(),v=versionRow();if(!v)throw new Error("Version introuvable.");let table,values;if(t==="page"){table="PAGES";const sm=S.data.PAGES[0]||{};values={Page_Code:unique("PAGE"),Version_Code:v.id,Ordre:maxOrder(pages)};const k=field(sm,["Titre","Nom","Libelle"]);if(k)values[k]="Nouvelle page";if(field(sm,["Active"]))values.Active=true}if(t==="section"){const p=S.selected?.type==="page"?S.selected.row:S.selected?.type==="section"?S.data.PAGES.find(x=>String(x.id)===String(S.selected.row.Page_Code)):S.selected?.type==="question"?S.data.PAGES.find(x=>String(x.id)===String(codeOf(S.selected.row.Page_Code)||codeOf(S.data.SECTIONS.find(s=>String(s.id)===String(codeOf(S.selected.row.Section_Code)))?.Page_Code))):null;if(!p)throw new Error("Sélectionnez d’abord une page, une section ou une question de cette page.");table="SECTIONS";const sm=S.data.SECTIONS[0]||{};values={Section_Code:unique("SEC"),Version_Code:v.id,Page_Code:p.id,Ordre:maxOrder(sections.filter(s=>String(s.Page_Code)===String(p.id)))};const k=field(sm,["Titre","Nom","Libelle"]);if(k)values[k]="Nouvelle section";if(field(sm,["Active"]))values.Active=true}if(t==="fiche"){
 const sec=S.selected?.type==="section"?S.selected.row:null;
 if(!sec)throw new Error("Sélectionnez d’abord la section.");
 const ficheSm=S.data.TYPES_FICHES[0]||{},ficheCode=unique("FICHE");
 const ficheValues={TypeFiche_Code:ficheCode,Version_Code:v.id,Ordre:maxOrder((S.data.TYPES_FICHES||[]).filter(f=>!isSubFiche(f)))};
 const sing=field(ficheSm,["Libelle_singulier","Libellé_singulier","Libelle","Nom"]),plur=field(ficheSm,["Libelle_pluriel","Libellé_pluriel"]);
 if(sing)ficheValues[sing]="Nouvelle fiche";
 if(plur)ficheValues[plur]="Nouvelles fiches";
 if(field(ficheSm,["Minimum"]))ficheValues.Minimum=0;
 if(field(ficheSm,["Autoriser_ajout"]))ficheValues.Autoriser_ajout=true;
 if(field(ficheSm,["Autoriser_suppression"]))ficheValues.Autoriser_suppression=true;
 if(field(ficheSm,["Active"]))ficheValues.Active=true;
 await applyDesignerActions([["AddRecord","TYPES_FICHES",null,ficheValues]]);
 await reload();
 const created=(S.data.TYPES_FICHES||[]).find(f=>codeOf(f.TypeFiche_Code)===ficheCode);
 if(!created)throw new Error("Fiche créée mais introuvable après relecture.");
 const qSm=S.data.QUESTIONS[0]||{},page=S.data.PAGES.find(x=>String(x.id)===String(sec.Page_Code));
 const qValues={Question_Code:unique("Q"),Version_Code:v.id,Section_Code:sec.id,TypeFiche_Code:created.id,Ordre:maxOrder(questions.filter(q=>String(q.Section_Code)===String(sec.id)))};
 if(page&&field(qSm,["Page_Code"]))qValues.Page_Code=page.id;
 const qLabel=field(qSm,["Libelle","Libellé","Question","Titre"]);if(qLabel)qValues[qLabel]="Nouvelle question";
 if(field(qSm,["Active"]))qValues.Active=true;
 if(field(qSm,["Mode_obligation"]))qValues.Mode_obligation="Facultative";
 const qType=field(qSm,["Type_question","Type_reponse","Type","Format"]);if(qType)qValues[qType]="Texte";
 await applyDesignerActions([["AddRecord","QUESTIONS",null,qValues]]);
 await reload();
 const fresh=(S.data.TYPES_FICHES||[]).find(f=>codeOf(f.TypeFiche_Code)===ficheCode);
 if(fresh){S.selected={type:"fiche",row:fresh};renderTree();renderEditor();}
 status("Fiche ajoutée.");
 return;
}
if(["question","description","sommaire"].includes(t)){const s=S.selected?.type==="section"?S.selected.row:S.selected?.type==="question"?S.data.SECTIONS.find(x=>String(x.id)===String(S.selected.row.Section_Code)):null;if(!s)throw new Error("Sélectionnez d’abord la section.");const p=S.data.PAGES.find(x=>String(x.id)===String(s.Page_Code));table="QUESTIONS";const sm=S.data.QUESTIONS[0]||{};values={Question_Code:unique(t==="description"?"DESC":t==="sommaire"?"TOC":"Q"),Version_Code:v.id,Section_Code:s.id,Ordre:maxOrder(questions.filter(q=>String(q.Section_Code)===String(s.id)))};if(p&&field(sm,["Page_Code"]))values.Page_Code=p.id;const k=field(sm,["Libelle","Libellé","Question","Titre"]);if(k)values[k]=t==="description"?"Texte / Description":t==="sommaire"?"Sommaire":"Nouvelle question";if(field(sm,["Active"]))values.Active=true;if(field(sm,["Mode_obligation"]))values.Mode_obligation="Facultative";const tk=field(sm,["Type_question","Type_reponse","Type","Format"]);if(tk)values[tk]=t==="description"?"Description":t==="sommaire"?"Sommaire":"Texte"}await applyDesignerActions([["AddRecord",table,null,values]]);status("Élément ajouté.");await reload();if(["question","description","sommaire"].includes(t)){const created=(S.data.QUESTIONS||[]).find(q=>String(codeOf(q.Question_Code))===String(values.Question_Code));if(!created)throw new Error("Question créée mais introuvable après relecture.");S.selected={type:"question",row:created};renderTree();renderEditor();requestAnimationFrame(()=>{document.querySelector(`.tree-item[data-type="question"][data-id="${created.id}"]`)?.scrollIntoView({block:"nearest",behavior:"smooth"})})}}catch(e){status(e?.message||e,true)}}

function campaignVersionRows(){const v=versionRow();if(!v)return[];const vc=String(codeOf(v.Version_Code)||""),vid=String(v.id||"");return (S.data.CAMPAGNES||[]).filter(c=>{const raw=String(codeOf(c.Version_Code)||"");const resolved=String(ref(c.Version_Code,S.data.VERSIONS_QUESTIONNAIRES,"Version_Code")||"");return Boolean((vc&&resolved===vc)||(vid&&raw===vid)||(vc&&raw===vc))})}
function campaignGroupCode(c){return String(c.Groupe_Campagne_Code||c.Campagne_Groupe_Code||c.Nom||c.Campagne_Code||"")}
function campaignName(c){return String(c.Nom||c.Libelle||c.Titre||campaignGroupCode(c)||"Campagne")}
function campaignMode(c){return String(c?.Mode_diffusion||"PERSONNALISE").trim().toUpperCase()||"PERSONNALISE"}
function campaignIsUnique(c){return campaignMode(c)==="LIEN_UNIQUE"}
function campaignStatus(c){const raw=String(c?.Statut??c?.Etat??"").trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");if(raw.includes("supprim"))return"Supprimée";if(raw.includes("clot"))return"Clôturée";if(raw.includes("brouillon"))return"Brouillon";if(raw.includes("ouvert")||raw.includes("active")||raw.includes("publ"))return"Ouverte";return active(c)?"Ouverte":"Brouillon"}
function campaignDateInput(v){if(v==null||v==="")return"";let d;if(typeof v==="number")d=new Date(v*1000);else d=new Date(v);return Number.isNaN(d.getTime())?"":d.toISOString().slice(0,10)}
function campaignDateValue(selector){const v=String($(selector)?.value||"").trim();return v?Date.parse(`${v}T00:00:00Z`)/1000:null}
function campaignStatusButton(c){const st=campaignStatus(c);if(st==="Brouillon")return`<button type="button" class="btn btn-primary" data-campaign-status="Ouverte">Ouvrir</button>`;if(st==="Ouverte")return`<button type="button" class="secondary-btn" data-campaign-status="Clôturée">Clôturer</button>`;if(st==="Clôturée")return`<button type="button" class="btn btn-primary" data-campaign-status="Ouverte">Réouvrir</button>`;return""}
function campaignPersonalizationQuestion(c){const raw=codeOf(c.Question_personnalisation_Code);return (S.data.QUESTIONS||[]).find(q=>String(q.id)===String(raw)||codeOf(q.Question_Code)===String(raw))}
function campaignLegacyStructure(c){const raw=codeOf(c?.Structure_Code);if(!raw)return null;return (S.data.STRUCTURES||[]).find(x=>String(x.id)===String(raw)||codeOf(x.Structure_Code)===String(raw))||null}
function campaignPersonalizationDisplay(c){
 const st=campaignLegacyStructure(c),q=campaignPersonalizationQuestion(c),raw=String(c?.Valeur_personnalisation??"").trim(),storedLabel=String(c?.Valeur_personnalisation_Libelle??"").trim();
 if(q&&raw){
  const choices=choicesFor(q),choice=choices.find(x=>String(codeOf(x.Choix_Code))===raw||String(x.id)===raw||String(x.Valeur??"")===raw);
  if(choice){const value=String(choice.Valeur??choice.Libelle??raw).trim()||raw,label=String(choice.Libelle??choice.Valeur??value).trim()||value;return{label,value}}
  const modality=conditionModalities(q).find(([value,label])=>String(value)===raw||String(label)===raw);
  if(modality)return{value:String(modality[0]||raw),label:String(modality[1]||modality[0]||raw)};
 }
 const fallback=storedLabel||raw||String(st?.Libelle||st?.Nom||st?.Structure_Code||codeOf(c?.Structure_Code)||"—");
 return{label:fallback,value:raw&&!raw.startsWith("CHOIX_")?raw:fallback};
}
function campaignParticipantLabel(c){return campaignPersonalizationDisplay(c).label}
function campaignParticipantValue(c){return campaignPersonalizationDisplay(c).value}
function campaignAccessUrl(c){const base=String(c.URL_reprise||c.URL_page_Grist||"").trim(),token=String(c.Jeton_acces||"").trim();if(!base||!token)return"";try{const u=new URL(base);u.searchParams.set("style","singlePage");u.searchParams.set("Acces_",token);u.searchParams.delete("Reprise_");return u.toString()}catch{return""}}
function campaignQuestionOptions(){return sortByOrder((S.data.QUESTIONS||[]).filter(q=>vm(q)&&!isMatrixLine(q)&&!isDataTableQuestion(q)&&conditionModalities(q).length)).map(q=>[String(q.id),label(q,"question")])}
function campaignModalities(questionId){const q=(S.data.QUESTIONS||[]).find(x=>String(x.id)===String(questionId));if(!q)return[];const refRow=referentialForQuestion(q);if(!refRow)return conditionModalities(q);const refCode=codeOf(refRow.Referentiel_Code),source=String(refRow.Type_source??"").toUpperCase();if(source==="STRUCTURES")return sortStructuresByOrder((S.data.STRUCTURES||[]).filter(active)).map(s=>[String(s.Structure_Code??""),String(first(s,["Nom","Libelle","Structure_Code"],s.Structure_Code??""))]).filter(x=>x[0]);return sortByOrder((S.data.VALEURS_REFERENTIELS||[]).filter(v=>ref(v.Referentiel_Code,S.data.REFERENTIELS,"Referentiel_Code")===refCode&&active(v))).map(v=>[String(v.ValeurRef_Code??v.Valeur_Code??v.Code??v.Valeur??v.Libelle??""),String(first(v,["Libelle","Nom","Valeur","Code","ValeurRef_Code","Valeur_Code"],""))]).filter(x=>x[0]||x[1])}
async function ensureCampaignQuestionnaireLinks(){const rows=S.data.CAMPAGNES||[],actions=[];for(const c of rows){if(codeOf(c.Questionnaire_Code))continue;const vc=ref(c.Version_Code,S.data.VERSIONS_QUESTIONNAIRES,"Version_Code"),v=(S.data.VERSIONS_QUESTIONNAIRES||[]).find(x=>codeOf(x.Version_Code)===vc);const qid=Number(codeOf(v?.Questionnaire_Code));if(qid)actions.push(["UpdateRecord","CAMPAGNES",Number(c.id),{Questionnaire_Code:qid}])}if(actions.length){await applyDesignerActions(actions);await reload()}return actions.length}
async function ensureCampaignColumns(){let raw;try{raw=await grist.docApi.fetchTable("CAMPAGNES")}catch{throw new Error("La table CAMPAGNES est introuvable.")}const have=new Set(Object.keys(raw||{}));const specs=[["Groupe_Campagne_Code","Text"],["Nom","Text"],["Mode_diffusion","Text"],["Question_personnalisation_Code","Ref:QUESTIONS"],["Valeur_personnalisation","Text"],["Valeur_personnalisation_Libelle","Text"],["Jeton_acces","Text"],["Statut","Text"],["Actif","Bool"],["URL_reprise","Text"],["Suivi_identification_question","Ref:QUESTIONS"],["Suivi_identification_detail","Ref:QUESTIONS"]];const actions=specs.filter(([n])=>!have.has(n)).map(([n,t])=>["AddColumn","CAMPAGNES",n,{type:t}]);if(actions.length){await applyDesignerActions(actions);await reload()}}
function renderCampaignParticipantChoices(questionId){const box=$("#campaign-participants");if(!box)return;const mods=campaignModalities(questionId);box.innerHTML=mods.length?`<div class="campaign-select-actions"><button type="button" class="secondary-btn" id="campaign-select-all">Tout sélectionner</button><button type="button" class="secondary-btn" id="campaign-select-none">Tout désélectionner</button></div>${mods.map(([value,lab])=>`<label class="check"><input type="checkbox" data-campaign-value="${esc(value)}" data-campaign-label="${esc(lab)}"> ${esc(lab)}</label>`).join("")}`:'<p class="hint">Cette question ne propose aucune modalité utilisable.</p>';const all=$("#campaign-select-all"),none=$("#campaign-select-none");if(all)all.onclick=()=>box.querySelectorAll('[data-campaign-value]').forEach(x=>x.checked=true);if(none)none.onclick=()=>box.querySelectorAll('[data-campaign-value]').forEach(x=>x.checked=false)}
function renderCampaigns(editGroup=""){const box=$("#campaigns-content"),v=versionRow();if(!box)return;if(!v){box.innerHTML='<p class="hint">Sélectionnez une version.</p>';return}const rows=campaignVersionRows(),groups=new Map();for(const c of rows){const g=campaignGroupCode(c);if(!groups.has(g))groups.set(g,[]);groups.get(g).push(c)}const qopts=campaignQuestionOptions(),editRows=editGroup?(groups.get(editGroup)||[]):[],edit=editRows[0]||null,editMode=edit?campaignMode(edit):"PERSONNALISE",editQ=edit?campaignPersonalizationQuestion(edit):null,editQId=editQ?String(editQ.id):"";const identityQuestions=sortByOrder((S.data.QUESTIONS||[]).filter(q=>vm(q)&&!isMatrixLine(q)&&!isDisplayBlock(q)&&!isMatrixQuestion(q)&&!isDataTableQuestion(q)&&!codeOf(q.TypeFiche_Code))).map(q=>[String(q.id),`${label(q,"question")} (${codeOf(q.Question_Code)||q.id})`]);const identityOptions=(selected)=>`<option value="">— Aucun —</option>${identityQuestions.map(([id,lab])=>`<option value="${esc(id)}" ${String(id)===String(codeOf(selected))?"selected":""}>${esc(lab)}</option>`).join("")}`;const cards=groups.size?[...groups.values()].map(gr=>{const c0=gr[0],uniqueMode=campaignIsUnique(c0),modeLabel=uniqueMode?"Lien unique":"Liens personnalisés",links=uniqueMode?gr.slice(0,1):gr,st=campaignStatus(c0),dates=[c0.Date_ouverture?`Ouverture : ${campaignDateInput(c0.Date_ouverture)}`:"",c0.Date_limite?`Limite : ${campaignDateInput(c0.Date_limite)}`:""].filter(Boolean).join(" · ");return `<div class="campaign-card"><div class="campaign-card-head gr-campaign-head"><div class="gr-campaign-identity"><strong class="gr-campaign-name">${esc(campaignName(c0))}</strong><div class="gr-campaign-badges"><span class="badge">${esc(modeLabel)}</span><span class="badge">${esc(st)}</span></div></div><div class="gr-campaign-status-action">${campaignStatusButton(c0)}</div></div><div class="gr-campaign-actions"><div class="gr-primary-actions">${!uniqueMode?`<button type="button" class="secondary-btn" data-distribution-open-v441="${esc(campaignGroupCode(c0))}">Diffuser les liens</button><button type="button" class="secondary-btn" data-space-open-v440="${esc(campaignGroupCode(c0))}">Gérer les espaces</button>`:""}<button type="button" class="secondary-btn" data-edit-campaign-group="${esc(campaignGroupCode(c0))}">Modifier la campagne</button></div><details class="gr-more-actions"><summary>Autres actions</summary><div class="gr-more-buttons">${!uniqueMode?`<button type="button" class="secondary-btn" data-copy-campaign-group="${esc(campaignGroupCode(c0))}">Copier les liens individuels (admin)</button>`:""}<button type="button" class="secondary-btn" data-delete-campaign-group="${esc(campaignGroupCode(c0))}">Supprimer la campagne</button></div></details></div><div class="hint">${uniqueMode?"Un même lien est diffusé à tous ; chaque répondant obtient sa propre réponse.":`Question : ${escapeDisplayText(label(campaignPersonalizationQuestion(c0),"question"))}`} · Page répondant : ${esc(String(c0.URL_reprise||c0.URL_page_Grist||"—"))}${dates?` · ${esc(dates)}`:""}</div>${links.map(c=>{const url=campaignAccessUrl(c),who=uniqueMode?"Lien unique":campaignParticipantLabel(c);return `<div class="campaign-link-row" style="display:grid;grid-template-columns:minmax(120px,180px) minmax(280px,1fr) auto auto;gap:8px;align-items:center;margin-top:8px"><span style="min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(who)}</span><input style="min-width:0;width:100%" readonly value="${esc(url||'Lien non configuré')}">${url?`<button type="button" class="secondary-btn" style="white-space:nowrap" data-copy-campaign="${esc(url)}">Copier</button>`:"<span></span>"}<button type="button" class="secondary-btn" style="white-space:nowrap" data-delete-campaign-access="${esc(String(c.id))}">Supprimer</button></div>`}).join("")}</div>`}).join(""):'<p class="hint">Aucune campagne créée pour cette version.</p>';box.innerHTML=`<div class="campaign-create editor-section"><h3>${edit?"Modifier la campagne":"Nouvelle campagne"}</h3><div class="form-field"><label>Nom de la campagne <input id="campaign-name" placeholder="Ex. Frais de déplacement 2026-2027" value="${esc(edit?campaignName(edit):"")}"></label></div><div class="form-field"><label>Adresse de la page répondant Grist <input id="campaign-url" placeholder="https://grist.../p/..." value="${esc(edit?String(edit.URL_reprise||edit.URL_page_Grist||""):"https://grist.numerique.gouv.fr/o/docs/wquFLHYyyedo/Gristionnaire/p/38?style=singlePage")}"></label><div class="hint">Utilisée pour générer les liens de diffusion et les liens de reprise.</div></div><div class="two-cols"><div class="form-field"><label>Date d’ouverture (facultative) <input id="campaign-open-date" type="date" value="${esc(edit?campaignDateInput(edit.Date_ouverture):"")}"></label></div><div class="form-field"><label>Date limite (facultative) <input id="campaign-limit-date" type="date" value="${esc(edit?campaignDateInput(edit.Date_limite):"")}"></label></div></div><div class="hint">Une campagne ouverte avec une date d’ouverture future reste inaccessible jusqu’à cette date. Après la date limite, la saisie est automatiquement bloquée.</div><div class="form-field"><label>Mode de diffusion <select id="campaign-mode" ${edit?"disabled":""}><option value="PERSONNALISE" ${editMode==="PERSONNALISE"?"selected":""}>Liens personnalisés</option><option value="LIEN_UNIQUE" ${editMode==="LIEN_UNIQUE"?"selected":""}>Lien unique — une réponse par répondant</option></select></label><div class="hint">Lien unique : le même lien est envoyé à tous, mais chaque répondant reçoit une réponse et un lien de reprise privés.</div></div><div id="campaign-identity-fields" ${editMode==="LIEN_UNIQUE"?'':'style="display:none"'}><h4>Identification dans le suivi des résultats</h4><p class="field-help">Affiche les réponses saisies dans deux colonnes du suivi (sans modifier le lien ni les réponses). Pour une question conditionnelle, la seconde colonne reste vide si elle n’a pas été renseignée.</p><div class="two-cols"><div class="form-field"><label>Variable principale <select id="campaign-identity-main">${identityOptions(edit?.Suivi_identification_question)}</select></label></div><div class="form-field"><label>Variable de détail (facultative) <select id="campaign-identity-detail">${identityOptions(edit?.Suivi_identification_detail)}</select></label></div></div></div><div id="campaign-personalization-fields" ${editMode==="LIEN_UNIQUE"?'style="display:none"':""}><div class="form-field"><label>Question de personnalisation <select id="campaign-question" ${edit?"disabled":""}><option value="">— Sélectionner —</option>${qopts.map(([id,lab])=>`<option value="${esc(id)}" ${String(id)===editQId?"selected":""}>${esc(lab)}</option>`).join("")}</select></label><div class="hint">Le lien préremplira cette question et empêchera le répondant de modifier sa valeur.</div></div>${edit?'<div class="hint">Les participants et jetons déjà créés sont conservés.</div>':`<div class="campaign-structures"><div class="field-help">Participants / valeurs autorisées</div><div id="campaign-participants"><p class="hint">Choisissez d’abord la question de personnalisation.</p></div></div>`}</div><div class="form-actions"><button type="button" class="btn btn-primary" id="create-campaign">${edit?"Enregistrer les modifications":"Créer la campagne en brouillon"}</button>${edit?'<button type="button" class="secondary-btn" id="cancel-campaign-edit">Annuler</button>':""}</div></div><div class="editor-section"><h3>Campagnes de cette version</h3>${cards}</div><div class="editor-section" id="space-manager-v440" hidden></div>`;const modeSel=$("#campaign-mode"),pers=$("#campaign-personalization-fields"),ident=$("#campaign-identity-fields");if(!edit&&modeSel)modeSel.onchange=()=>{const uniqueMode=modeSel.value==="LIEN_UNIQUE";if(pers)pers.style.display=uniqueMode?"none":"";if(ident)ident.style.display=uniqueMode?"":"none";if(!uniqueMode)renderCampaignParticipantChoices($("#campaign-question")?.value||"")};if(!edit){const cq=$("#campaign-question");if(cq)cq.onchange=e=>renderCampaignParticipantChoices(e.target.value)}$("#create-campaign").onclick=async()=>{try{edit?await updateCampaignGroup(editGroup):await createCampaign()}catch(e){status(`Campagnes : ${e?.message||e}`,true,true)}};if(edit)$("#cancel-campaign-edit").onclick=()=>renderCampaigns();initSpacesCampaignButtons();initSpaceDistributionButtons();box.querySelectorAll("[data-campaign-status]").forEach(b=>b.onclick=async()=>{try{const card=b.closest(".campaign-card"),group=card?.querySelector("[data-edit-campaign-group]")?.dataset.editCampaignGroup||"";await setCampaignGroupStatus(group,b.dataset.campaignStatus)}catch(e){status(`Changement d’état impossible : ${e?.message||e}`,true,true)}});box.querySelectorAll("[data-edit-campaign-group]").forEach(b=>b.onclick=()=>renderCampaigns(b.dataset.editCampaignGroup||""));box.querySelectorAll("[data-delete-campaign-access]").forEach(b=>b.onclick=async()=>{try{await deleteCampaignAccess(b.dataset.deleteCampaignAccess)}catch(e){status(`Suppression impossible : ${e?.message||e}`,true,true)}});box.querySelectorAll("[data-delete-campaign-group]").forEach(b=>b.onclick=async()=>{try{await deleteCampaignGroup(b.dataset.deleteCampaignGroup)}catch(e){status(`Suppression impossible : ${e?.message||e}`,true,true)}});box.querySelectorAll("[data-copy-campaign]").forEach(b=>b.onclick=async()=>{try{await navigator.clipboard.writeText(b.dataset.copyCampaign);const old=b.textContent;b.textContent="✓ Copié";setTimeout(()=>b.textContent=old,1200)}catch(e){status(`Copie impossible : ${e?.message||e}`,true,true)}});box.querySelectorAll("[data-copy-campaign-group]").forEach(b=>b.onclick=async()=>{try{const group=b.dataset.copyCampaignGroup||"",gr=campaignVersionRows().filter(c=>campaignGroupCode(c)===group),lines=[["Participant","Lien personnalisé"],...gr.map(c=>[campaignParticipantLabel(c),campaignAccessUrl(c)||""])],txt=lines.map(cols=>cols.join("\t")).join("\n");await navigator.clipboard.writeText(txt);const old=b.textContent;b.textContent=`✓ ${gr.length} liens copiés`;setTimeout(()=>b.textContent=old,1500)}catch(e){status(`Copie impossible : ${e?.message||e}`,true,true)}})}
// Portail des structures V4.4.0 TEST : gestion interne uniquement, sans émission de liens d'accès.
const SPACE_TABLE="ESPACES_STRUCTURES", SPACE_MEMBERS="ESPACES_MEMBRES";
// Droit distinct de Peut_modifier, jusqu'ici réservé à une fonctionnalité future.
// Ne jamais transformer silencieusement une ancienne case en accès à un jeton de réponse.
const SPACE_QUESTIONNAIRE_SHARE="Partager_lien_questionnaire";
async function ensureSpaceQuestionnaireShareColumn(){
 const raw=await grist.docApi.fetchTable(SPACE_MEMBERS);
 if(!Object.prototype.hasOwnProperty.call(raw,SPACE_QUESTIONNAIRE_SHARE)){
  await applyDesignerActions([["AddColumn",SPACE_MEMBERS,SPACE_QUESTIONNAIRE_SHARE,{type:"Bool"}]]);
 }
}
function spaceQuestionnaireLinks(summary){
 return summary.items.map(item=>({
  member:item.member,
  campaign:item.campaign,
  // Un lien de campagne est un jeton d'édition. Autorisation explicite indépendante.
  lien:isTrue(item.member?.[SPACE_QUESTIONNAIRE_SHARE])?campaignAccessUrl(item.campaign):""
 }));
}
// V4.4.4.1 TEST : ne jamais annoncer un succès sans preuve de persistance dans Grist.
async function verifySpaceColumnAndValue(spaceId,column,expected){
 const raw=await grist.docApi.fetchTable(SPACE_TABLE);
 if(!Object.prototype.hasOwnProperty.call(raw||{},column)){
  throw new Error(`La colonne ${column} est introuvable dans ${SPACE_TABLE}. Vérifiez son nom exact et les droits du Concepteur.`);
 }
 const row=rowsFromTable(raw).find(item=>String(item.id)===String(spaceId));
 if(!row)throw new Error(`Espace ${spaceId} introuvable à la relecture. Enregistrement non confirmé.`);
 if(String(row[column]??"")!==String(expected??"")){
  throw new Error(`La valeur de ${column} n'a pas été enregistrée dans l'espace ${spaceId}. Vérifiez le type de colonne (Texte), les ACL et les autorisations du widget. Aucun succès n'est confirmé.`);
 }
 return row;
}
async function ensureSpaceAccessColumn(){
  // Ajout explicite uniquement sur l'action de préparation, jamais au chargement du Concepteur.
  const raw=await grist.docApi.fetchTable(SPACE_TABLE);
  if(!Object.prototype.hasOwnProperty.call(raw,"Jeton_portail")){
    await applyDesignerActions([["AddColumn",SPACE_TABLE,"Jeton_portail",{type:"Text"}]]);
  }
}
async function ensureSpacePublicationColumn(){
 const raw=await grist.docApi.fetchTable(SPACE_TABLE);
 if(!Object.prototype.hasOwnProperty.call(raw,"Suivi_public_JSON")){
  await applyDesignerActions([["AddColumn",SPACE_TABLE,"Suivi_public_JSON",{type:"Text"}]]);
 }
}
// Ne jamais reconstituer l'URL manuellement : seule SELF_HYPERLINK() produit ici
// une URL de clé de lien acceptée par Grist, avec le mode singlePage ajouté.
async function ensureSpaceLinkColumn(){
 if (!PORTAIL_PAGE_PROD) throw new Error("Page du portail PROD non configurée. Aucun lien ne peut être diffusé.");
 const raw=await grist.docApi.fetchTable(SPACE_TABLE);
 if(!Object.prototype.hasOwnProperty.call(raw,PORTAIL_LINK_COLUMN)){
  await applyDesignerActions([["AddColumn",SPACE_TABLE,PORTAIL_LINK_COLUMN,{type:"Text",isFormula:true,formula:PORTAIL_LINK_FORMULA}]]);
 }
}
async function spacePublishedLink(space){
 if (!PORTAIL_PAGE_PROD) throw new Error("Page du portail PROD non configurée. Aucun lien ne peut être diffusé.");
 if(!space?.Jeton_portail)throw new Error("Préparez d'abord le jeton de cet espace.");
 if(!space.Suivi_public_JSON)throw new Error("Publiez d'abord le suivi de cet espace.");
 if(!active(space))throw new Error("Cet espace est désactivé.");
 await ensureSpaceLinkColumn();
 const raw=await grist.docApi.fetchTable(SPACE_TABLE);
 if(!Object.prototype.hasOwnProperty.call(raw,PORTAIL_LINK_COLUMN))throw new Error("La colonne formule Lien_portail est introuvable après création.");
 const row=rowsFromTable(raw).find(r=>String(r.id)===String(space.id));
 if(!row)throw new Error("L'espace n'est plus accessible. Actualisez le Concepteur.");
 if(String(row.Jeton_portail||"")!==String(space.Jeton_portail))throw new Error("Le jeton a changé : rechargez les espaces.");
 return verifierLienPortailGrist(row[PORTAIL_LINK_COLUMN],row.Jeton_portail);
}
async function copySpaceLink(space){
 const url=await spacePublishedLink(space);
 await navigator.clipboard.writeText(url);
 return url;
}
async function loadSpaceTables(){
 const out={};
 for(const name of [SPACE_TABLE,SPACE_MEMBERS]){
  try{out[name]=rowsFromTable(await grist.docApi.fetchTable(name))}
  catch{throw new Error(`Table ${name} absente ou non autorisée. Importez le modèle CSV et sécurisez ses ACL avant utilisation.`)}
 }
 return out;
}
function spaceCampaignRows(group){
 return campaignVersionRows().filter(c=>campaignGroupCode(c)===group&&!campaignIsUnique(c)&&campaignStatus(c)!=="Supprimée");
}
function spaceRowsFor(group,all){return all[SPACE_TABLE].filter(e=>String(e.Campagne_Groupe||"")===group&&String(e.Version_Id||"")===String(versionRow()?.id||""))}
function spaceMemberRows(space,all){return all[SPACE_MEMBERS].filter(m=>String(m.Espace_Id)===String(space.id))}
function spaceName(e){return String(e.Nom||"Espace sans nom")}
function memberRowId(m){return String(m.Campagne_Lien_Id||"")}
// Une ligne CAMPAGNES représente un destinataire personnalisé et possède déjà son propre jeton.
// On conserve seulement son id : aucun jeton de saisie n'est recopié dans les nouvelles tables.
async function renderSpaceManager(group){
 const host=$("#space-manager-v440");if(!host)return;
 const campaigns=spaceCampaignRows(group);
 if(!campaigns.length){host.innerHTML='<p class="hint">Espaces disponibles uniquement pour les campagnes à liens personnalisés non supprimées.</p>';return}
 let all;
 try{await ensureSpaceQuestionnaireShareColumn();all=await loadSpaceTables()}catch(err){host.innerHTML=`<p class="hint">${esc(err.message)}</p>`;return}
 const spaces=spaceRowsFor(group,all),members=all[SPACE_MEMBERS],v=versionRow();
 const memberIndex=new Map();
 for(const space of spaces)for(const m of spaceMemberRows(space,all)){
  const key=memberRowId(m);
  if(!memberIndex.has(key))memberIndex.set(key,space);
 }
 host.innerHTML=`<p class="hint">Configuration PROD. Publication du suivi uniquement après contrôle des ACL ; aucune réponse détaillée n’est publiée. Chaque lien personnalisé peut appartenir à un seul espace dans cette campagne.</p>
 <div class="gr-space-create"><label class="field">Nouvel espace<input id="space-new-name-v440" maxlength="120" placeholder="Ex. Service A"></label><button type="button" class="secondary-btn" id="space-create-v440">Créer l’espace</button></div>
 ${spaces.length?spaces.map(space=>{
  const selected=spaceMemberRows(space,all),own=new Map(selected.map(m=>[memberRowId(m),m]));
  return `<div class="campaign-card gr-space-card" data-space-card="${space.id}">
    <div class="gr-space-heading"><div class="gr-space-title"><strong>${esc(spaceName(space))}</strong><span class="badge">${selected.length} structure(s)</span></div><span class="gr-space-state">${esc(space.Jeton_portail?(space.Suivi_public_JSON?"Suivi publié":"À publier"):"Jeton à préparer")}</span></div>
    <div class="gr-space-lead">${esc(etatAccesPortail(space))} · Lien portail en page unique</div>
    <div class="gr-space-actions"><button type="button" class="secondary-btn" data-space-preview="${space.id}">Prévisualiser</button><button type="button" class="secondary-btn" data-space-publish="${space.id}">Publier le suivi</button>${space.Jeton_portail&&space.Suivi_public_JSON&&active(space)?`<button type="button" class="secondary-btn gr-action-primary" data-space-copy-link="${space.id}">Copier le lien</button>`:""}</div>
    <details class="gr-space-detail"><summary>Structures rattachées (${selected.length}) et accès aux questionnaires</summary>
    <p class="field-help">Chaque structure appartient à un seul espace par campagne. Le partage du lien personnalisé permet potentiellement la saisie : à autoriser explicitement.</p>
    <div class="campaign-structures gr-member-list">
    ${campaigns.map(c=>{
      const id=String(c.id),taken=memberIndex.get(id),owned=own.has(id),name=campaignParticipantLabel(c),code=campaignParticipantValue(c),m=own.get(id);
      return `<div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin:6px 0"><label class="check" style="flex:1;min-width:180px"><input type="checkbox" data-space-check="${space.id}" value="${esc(id)}" ${owned?"checked":""} ${taken&&!owned?"disabled":""}> ${esc(name)}${code&&code!==name?` (${esc(code)})`:""}${taken&&!owned?` — déjà dans ${esc(spaceName(taken))}`:""}</label>${owned?`<label class="check"><input type="checkbox" data-space-edit="${space.id}" value="${esc(id)}" ${isTrue(m.Peut_modifier)?"checked":""}> Modification future autorisée</label><label class="check"><input type="checkbox" data-space-share="${space.id}" value="${esc(id)}" ${isTrue(m[SPACE_QUESTIONNAIRE_SHARE])?"checked":""}> Accès au questionnaire (jeton de saisie)</label>`:""}</div>`
    }).join("")}</div>
    <div class="gr-detail-footer"><button type="button" class="secondary-btn gr-action-primary" data-space-save="${space.id}">Enregistrer les rattachements</button></div>
    </details>
    <details class="gr-space-detail gr-space-settings"><summary>Paramètres, contrôle et sécurité</summary>
      <div class="gr-space-settings-row"><label class="field">Nom de l'espace<input data-space-title="${space.id}" value="${esc(spaceName(space))}" maxlength="120"></label><button type="button" class="secondary-btn" data-space-rename="${space.id}">Renommer</button></div>
      <div class="gr-space-settings-row"><button type="button" class="secondary-btn" data-space-check-publication="${space.id}">Vérifier si le suivi est à jour</button><span class="hint" data-space-publication-result="${space.id}" aria-live="polite">Contrôle à la demande, sans écriture.</span></div>
      <div class="gr-space-settings-row"><button type="button" class="secondary-btn" data-space-prepare-access="${space.id}">Renouveler / préparer un jeton</button>${space.Jeton_portail?`<button type="button" class="secondary-btn" data-space-revoke-access="${space.id}">Révoquer le jeton</button>`:""}</div>
      <div class="gr-space-danger"><button type="button" class="secondary-btn" data-space-remove="${space.id}">Supprimer l'espace</button></div>
    </details>
    </div>`
 }).join(""):'<p class="hint">Aucun espace créé pour cette campagne.</p>'}`;
 // Copie du lien issu de la colonne formule native, jamais d'une URL recomposée en JS.
 host.querySelectorAll("[data-space-copy-link]").forEach(button=>button.onclick=async()=>{
  try{
   const space=spaces.find(e=>String(e.id)===String(button.dataset.spaceCopyLink));
   if(!space)throw new Error("Espace introuvable.");
   await copySpaceLink(space);
   status(`Lien du portail de « ${spaceName(space)} » copié (singlePage). Testez-le en navigation privée.`,false,true);
  }catch(err){status(`Copie du lien : ${err?.message||err}`,true,true)}
 });
 // Contrôle de fraîcheur à la demande : aucune écriture, aucun lien de réponse exposé.
 host.querySelectorAll("[data-space-check-publication]").forEach(button=>button.onclick=async()=>{
  const id=String(button.dataset.spaceCheckPublication||"");
  const space=spaces.find(e=>String(e.id)===id);
  const result=host.querySelector(`[data-space-publication-result="${id}"]`);
  if(!space||!result)return;
  button.disabled=true;result.textContent="Vérification en cours…";
  try{
   const fresh=await loadSpaceTables();
   const live=spaceRowsFor(group,fresh).find(e=>String(e.id)===id);
   if(!live)throw new Error("L'espace n'est plus accessible.");
   const responses=rowsFromTable(await grist.docApi.fetchTable("REPONSES"));
   const byId=new Map(spaceCampaignRows(group).map(c=>[String(c.id),c]));
   const entries=spaceMemberRows(live,fresh).map(m=>({member:m,campaign:byId.get(memberRowId(m))}));
   const summary=resumeEspace(entries,responses,responseMatchesCampaign,resultStatus);
   const snapshot=creerPublicationSuivi(summary,spaceName(live),campaignName(campaigns[0]),spaceQuestionnaireLinks(summary));
   const check=verifierPublicationCourante(live.Suivi_public_JSON,snapshot);
   result.textContent=check.message;
   result.dataset.etat=check.etat;
  }catch(error){result.textContent=`Contrôle impossible : ${error?.message||error}`;result.dataset.etat="erreur"}
  finally{button.disabled=false}
 });
 // Préparation administrative d'un identifiant aléatoire distinct des jetons de saisie.
 // La création d’un jeton n’ouvre aucun accès en soi ; l’ACL contrôle chaque lecture.
 host.querySelectorAll("[data-space-prepare-access]").forEach(b=>b.onclick=async()=>{
  try{
   const space=spaces.find(e=>String(e.id)===String(b.dataset.spacePrepareAccess));
   if(!space)throw new Error("Espace introuvable.");
   if(!confirm(`Préparer un nouveau jeton pour « ${spaceName(space)} » ?\nCela invalidera tout jeton précédemment préparé. Aucun lien public ne sera activé.`))return;
   const token=genererJetonPortail();
   await ensureSpaceAccessColumn();
   await applyDesignerActions([["UpdateRecord",SPACE_TABLE,space.id,{Jeton_portail:token, ...(Object.prototype.hasOwnProperty.call(space,"Suivi_public_JSON")?{Suivi_public_JSON:""}:{})}]]);
   await verifySpaceColumnAndValue(space.id,"Jeton_portail",token);
   status("Jeton enregistré et vérifié dans PROD. Publiez le suivi, puis testez le nouveau lien.",false,true);
   await renderSpaceManager(group);
  }catch(err){status(`Préparation d'accès : ${err?.message||err}`,true,true)}
 });
 host.querySelectorAll("[data-space-revoke-access]").forEach(b=>b.onclick=async()=>{
  try{
   const space=spaces.find(e=>String(e.id)===String(b.dataset.spaceRevokeAccess));
   if(!space)throw new Error("Espace introuvable.");
   if(!confirm(`Révoquer le jeton préparé pour « ${spaceName(space)} » ?`))return;
   await applyDesignerActions([["UpdateRecord",SPACE_TABLE,space.id,{Jeton_portail:"", ...(Object.prototype.hasOwnProperty.call(space,"Suivi_public_JSON")?{Suivi_public_JSON:""}:{})}]]);
   await verifySpaceColumnAndValue(space.id,"Jeton_portail","");
   status("Jeton révoqué et révocation vérifiée. Aucun lien de saisie n'a été modifié.",false,true);
   await renderSpaceManager(group);
  }catch(err){status(`Révocation : ${err?.message||err}`,true,true)}
 });
 // Publication contrôlée : snapshot minimal, pas d'identifiant technique ni de lien répondant.
 host.querySelectorAll("[data-space-publish]").forEach(button=>button.onclick=async()=>{
  try{
   const space=spaces.find(e=>String(e.id)===String(button.dataset.spacePublish));
   if(!space?.Jeton_portail)throw new Error("Préparez d'abord un jeton d'espace.");
   const shared=spaceMemberRows(space,all).filter(m=>isTrue(m[SPACE_QUESTIONNAIRE_SHARE])).length;
   if(!confirm(`Actualiser la synthèse publiée de « ${spaceName(space)} » ?\nLes noms et statuts seront visibles aux détenteurs du lien.\n${shared} lien(s) de saisie autorisé(s) seront transmis par le portail : leurs détenteurs pourront modifier les réponses correspondantes.\nLa révocation du lien du portail n'annule PAS les jetons de questionnaire déjà transmis.`))return;
   const responses=rowsFromTable(await grist.docApi.fetchTable("REPONSES"));
   const byId=new Map(campaigns.map(c=>[String(c.id),c]));
   const entries=spaceMemberRows(space,all).map(m=>({member:m,campaign:byId.get(memberRowId(m))}));
   const summary=resumeEspace(entries,responses,responseMatchesCampaign,resultStatus);
   const snapshot=creerPublicationSuivi(summary,spaceName(space),campaignName(campaigns[0]),spaceQuestionnaireLinks(summary));
   await ensureSpacePublicationColumn();
   await applyDesignerActions([["UpdateRecord",SPACE_TABLE,space.id,{Suivi_public_JSON:snapshot}]]);
   await verifySpaceColumnAndValue(space.id,"Suivi_public_JSON",snapshot);
   status("Synthèse enregistrée et vérifiée dans PROD. Le lien peut être copié pour des tests d’accès.",false,true);
   await renderSpaceManager(group);
  }catch(err){status(`Publication : ${err?.message||err}`,true,true)}
 });
 // Vue exclusivement interne, sans transmission de jeton ni lien vers une réponse.
 host.querySelectorAll("[data-space-preview]").forEach(button=>button.onclick=async()=>{
  const id=String(button.dataset.spacePreview||"");
  const space=spaces.find(e=>String(e.id)===id);
  if(!space)return;
  let box=host.querySelector("[data-space-preview-result]");
  if(!box){box=document.createElement("div");box.dataset.spacePreviewResult="1";box.className="editor-section";host.appendChild(box)}
  box.innerHTML='<p class="hint">Chargement du suivi interne…</p>';
  try{
   // Contrairement à fetchOptionalTable, l'échec de lecture ne doit jamais produire un faux statut « Pas commencé ».
   const raw=await grist.docApi.fetchTable("REPONSES");
   const responses=rowsFromTable(raw);
   const byId=new Map(campaigns.map(c=>[String(c.id),c]));
   const entries=spaceMemberRows(space,all).map(m=>({member:m,campaign:byId.get(memberRowId(m))}));
   const summary=resumeEspace(entries,responses,responseMatchesCampaign,resultStatus);
   box.innerHTML=`<div class="campaign-card"><div class="campaign-card-head"><strong>Suivi interne — ${esc(spaceName(space))}</strong><span class="badge">${summary.total} structure(s)</span></div>
    <p class="hint">Prévisualisation réservée au Concepteur. Aucun lien d'espace public, aucun droit supplémentaire et aucun accès aux réponses détaillées.</p>
    <div style="display:flex;gap:16px;flex-wrap:wrap;margin:12px 0"><strong>Pas commencé : ${summary.notStarted}</strong><strong>En cours : ${summary.inProgress}</strong><strong>Complété : ${summary.completed}</strong></div>
    <div style="overflow-x:auto"><table style="width:100%;border-collapse:collapse"><thead><tr><th>Structure</th><th>État</th><th>Réponses enregistrées</th><th>Modification future</th></tr></thead><tbody>${summary.items.map(item=>`<tr><td>${esc(campaignParticipantLabel(item.campaign))}</td><td>${esc(resultStatusLabel(item.state))}</td><td>${item.count}</td><td>${isTrue(item.member.Peut_modifier)?"Prévue (non activée)":"Non"}</td></tr>`).join("")}</tbody></table></div>
    <div class="form-actions"><button type="button" class="secondary-btn" data-close-space-preview>Fermer le suivi</button></div></div>`;
   box.querySelector("[data-close-space-preview]").onclick=()=>box.remove();
  }catch(error){box.innerHTML=`<p class="hint">Suivi indisponible : ${esc(error?.message||error)}. Aucun statut n'est affiché tant que les réponses ne sont pas lisibles.</p>`}
  box.scrollIntoView({block:"nearest",behavior:"smooth"});
 });
 const run=async action=>{try{await action();await renderSpaceManager(group)}catch(err){status(`Espaces : ${err?.message||err}`,true,true)}};
 $("#space-create-v440").onclick=()=>run(async()=>{
  const name=String($("#space-new-name-v440").value||"").trim();if(!name)throw new Error("Indiquez un nom d’espace.");
  if(spaces.some(e=>spaceName(e).toLocaleLowerCase()===name.toLocaleLowerCase()))throw new Error("Ce nom d’espace est déjà utilisé dans cette campagne.");
  await applyDesignerActions([["AddRecord",SPACE_TABLE,null,{Nom:name,Campagne_Groupe:group,Version_Id:String(v.id),Actif:true}]]);
 });
 host.querySelectorAll("[data-space-rename]").forEach(b=>b.onclick=()=>run(async()=>{
  const space=spaces.find(e=>String(e.id)===b.dataset.spaceRename),name=String(host.querySelector(`[data-space-title="${b.dataset.spaceRename}"]`)?.value||"").trim();
  if(!space||!name)throw new Error("Nom d'espace invalide.");
  if(spaces.some(e=>e.id!==space.id&&spaceName(e).toLocaleLowerCase()===name.toLocaleLowerCase()))throw new Error("Nom déjà utilisé.");
  // Le nom figure dans le JSON public : l'ancien instantané doit être invalidé.
  const changes={Nom:name};
  if(name!==spaceName(space)&&Object.prototype.hasOwnProperty.call(space,"Suivi_public_JSON"))changes.Suivi_public_JSON="";
  await applyDesignerActions([["UpdateRecord",SPACE_TABLE,space.id,changes]]);
  if(Object.prototype.hasOwnProperty.call(changes,"Suivi_public_JSON"))await verifySpaceColumnAndValue(space.id,"Suivi_public_JSON","");
 }));
 host.querySelectorAll("[data-space-remove]").forEach(b=>b.onclick=()=>run(async()=>{
  const space=spaces.find(e=>String(e.id)===b.dataset.spaceRemove);if(!space)return;
  if(!confirm(`Supprimer l'espace « ${spaceName(space)} » et ses rattachements ?\nAucune campagne ni réponse ne sera supprimée.`))return;
  const actions=[...spaceMemberRows(space,all).map(m=>["RemoveRecord",SPACE_MEMBERS,m.id]),["RemoveRecord",SPACE_TABLE,space.id]];
  await applyDesignerActions(actions);
 }));
 host.querySelectorAll("[data-space-save]").forEach(b=>b.onclick=()=>run(async()=>{
  // Relecture obligatoire pour empêcher les doubles rattachements si un autre éditeur a modifié l'espace.
  const fresh=await loadSpaceTables(),space=spaceRowsFor(group,fresh).find(e=>String(e.id)===b.dataset.spaceSave);
  if(!space)throw new Error("Espace supprimé entre-temps. Rechargez.");
  const relevant=spaceRowsFor(group,fresh),owned=spaceMemberRows(space,fresh),ownedIds=new Set(owned.map(memberRowId));
  const checked=[...host.querySelectorAll(`[data-space-check="${space.id}"]:checked`)].map(input=>String(input.value));
  const candidate=new Set(checked);
  verifierRattachements({
   selection:checked,
   liensCampagne:spaceCampaignRows(group).map(c=>c.id),
   rattachements:relevant.flatMap(e=>spaceMemberRows(e,fresh).map(m=>({lienId:memberRowId(m),espaceId:e.id}))),
   espaceId:space.id
  });
  const actions=[];
  for(const m of owned)if(!candidate.has(memberRowId(m)))actions.push(["RemoveRecord",SPACE_MEMBERS,m.id]);
  for(const id of candidate){
   const existing=owned.find(m=>memberRowId(m)===id),edit=!!host.querySelector(`[data-space-edit="${space.id}"][value="${id}"]:checked`);
   const share=!!host.querySelector(`[data-space-share="${space.id}"][value="${id}"]:checked`);
   if(existing){
    const changes={};
    if(isTrue(existing.Peut_modifier)!==edit)changes.Peut_modifier=edit;
    if(isTrue(existing[SPACE_QUESTIONNAIRE_SHARE])!==share)changes[SPACE_QUESTIONNAIRE_SHARE]=share;
    if(Object.keys(changes).length)actions.push(["UpdateRecord",SPACE_MEMBERS,existing.id,changes]);
   }
   else actions.push(["AddRecord",SPACE_MEMBERS,null,{Espace_Id:space.id,Campagne_Lien_Id:Number(id),Peut_modifier:false,[SPACE_QUESTIONNAIRE_SHARE]:false}]);
  }
  // Ajouter ou retirer un membre change le périmètre visible du portail.
  // Invalidation dans le même lot pour éviter de laisser un ancien suivi accessible.
  const perimetreChange=doitInvaliderPublication(actions,SPACE_MEMBERS);
  if(perimetreChange && Object.prototype.hasOwnProperty.call(space,"Suivi_public_JSON")){
   actions.push(["UpdateRecord",SPACE_TABLE,space.id,{Suivi_public_JSON:""}]);
  }
  if(actions.length)await applyDesignerActions(actions);
  if(perimetreChange && Object.prototype.hasOwnProperty.call(space,"Suivi_public_JSON")){
   await verifySpaceColumnAndValue(space.id,"Suivi_public_JSON","");
  }
  status(perimetreChange
   ? "Rattachements enregistrés. Ancien suivi désactivé : republiez le suivi de l'espace avant de recopier son lien."
   : "Rattachements enregistrés dans PROD. Le suivi reste inchangé si seules les options futures ont été modifiées.",false,true);
 }));
}
function initSpacesCampaignButtons(){
 const content=$("#campaigns-content");if(!content)return;
 content.querySelectorAll("[data-space-open-v440]").forEach(b=>b.onclick=async()=>{
  const group=b.dataset.spaceOpenV440,host=$("#space-manager-v440");if(!host)return;
  host.dataset.group=group;host.hidden=false;host.innerHTML='<p class="hint">Chargement des espaces…</p>';
  await renderSpaceManager(group);
  host.scrollIntoView({block:"nearest",behavior:"smooth"});
 });
}

// Portail V4.4.5 TEST — diffusion administrative des liens, créés par formule native Grist.
function distributionData(group,all){
 const campaigns=spaceCampaignRows(group),spaces=spaceRowsFor(group,all);
 const members=spaces.flatMap(space=>spaceMemberRows(space,all));
 const validated=verifierDiffusion({liens:campaigns,espaces:spaces,membres:members});
 const indexed=new Map();
 for(const [linkId,spaceId] of validated.attribution){
  indexed.set(linkId,spaces.find(e=>String(e.id)===spaceId));
 }
 return {campaigns,spaces,indexed};
}
async function renderSpaceDistribution(group){
 const host=$("#space-manager-v440");if(!host)return;
 let all;try{all=await loadSpaceTables()}catch(err){host.innerHTML=`<p class="hint">${esc(err.message)}</p>`;return}
 let data;try{data=distributionData(group,all)}catch(err){host.innerHTML=`<p class="hint">${esc(err.message)}</p>`;return}
 const {campaigns,spaces,indexed}=data;
 const ungrouped=campaigns.filter(c=>!indexed.has(String(c.id)));
 const grouped=campaigns.filter(c=>indexed.has(String(c.id)));
 host.innerHTML=`<div class="editor-section"><h3>Diffusion des liens — ${esc(campaignName(campaigns[0]||{}))}</h3>
 <p class="hint">Un lien par espace et un lien direct par structure non rattachée. Les liens internes aux espaces restent accessibles uniquement depuis chaque portail.</p>
 <div class="gr-distribution-top"><button type="button" class="secondary-btn gr-action-primary" id="space-distribution-copy-all-v441">Copier tous les liens de diffusion</button><button type="button" class="secondary-btn" id="space-distribution-export-targeted-v441">Exporter la diffusion (.xlsx)</button><span class="hint" id="space-distribution-count-v441" aria-live="polite"></span></div>
 <div class="form-row gr-distribution-filters"><label class="field">Rechercher un destinataire<input id="space-distribution-search-v441" placeholder="Structure ou service…" autocomplete="off"></label>
 <label class="field">Afficher<select id="space-distribution-filter-v441"><option value="all">Tous</option><option value="space">Espaces</option><option value="direct">Liens directs</option></select></label></div>
 <div id="space-distribution-rows-v441"></div>
 <div class="form-actions"><button class="secondary-btn" type="button" id="space-distribution-export-v441">Export confidentiel de tous les liens individuels (.xlsx) — administrateur</button><button class="secondary-btn" type="button" id="space-distribution-close-v441">Fermer</button></div>
 <p class="hint">L'export complet contient des jetons de saisie : à conserver et diffuser uniquement à des personnes autorisées.</p></div>`;
 const render=()=>{
  const search=String($("#space-distribution-search-v441")?.value||"").trim().toLocaleLowerCase(),filter=$("#space-distribution-filter-v441")?.value||"all";
  const rows=[...spaces.map(space=>({type:"space",name:spaceName(space),detail:`${spaceMemberRows(space,all).length} destinataire(s)`,space})),...ungrouped.map(c=>({type:"direct",name:campaignParticipantLabel(c),detail:campaignParticipantValue(c)||"",c}))];
  const show=rows.filter(r=>(filter==="all"||r.type===filter)&&`${r.name} ${r.detail}`.toLocaleLowerCase().includes(search));
  const target=$("#space-distribution-rows-v441");if(!target)return;
  const count=$("#space-distribution-count-v441");if(count)count.textContent=`${spaces.length} espace(s) · ${ungrouped.length} lien(s) direct(s) · ${show.length} affiché(s)`;
  target.innerHTML=show.map(r=>`<div class="campaign-link-row gr-distribution-row"><div class="gr-distribution-name"><strong>${esc(r.name)}</strong><div class="hint">${r.type==="space"?"Espace · ":"Lien direct · "}${esc(r.detail)}</div></div>${r.type==="space"?(r.space.Jeton_portail&&r.space.Suivi_public_JSON&&active(r.space)?`<button type="button" class="secondary-btn" data-distribution-copy-space="${esc(String(r.space.id))}">Copier le lien espace</button>`:'<span class="hint">Préparer le jeton et publier le suivi</span>'):`<button type="button" class="secondary-btn" data-distribution-copy-v441="${esc(String(r.c.id))}">Copier le lien</button>`}</div>`).join("")||'<p class="hint">Aucun destinataire.</p>';
  target.querySelectorAll("[data-distribution-copy-space]").forEach(b=>b.onclick=async()=>{
   try{
    const space=spaces.find(s=>String(s.id)===String(b.dataset.distributionCopySpace));
    if(!space)throw new Error("Espace introuvable.");
    await copySpaceLink(space);
    status(`Lien du portail de « ${spaceName(space)} » copié (singlePage).`,false,true);
   }catch(e){status(`Copie de l'espace : ${e?.message||e}`,true,true)}
  });
  target.querySelectorAll("[data-distribution-copy-v441]").forEach(b=>b.onclick=async()=>{
   const c=ungrouped.find(x=>String(x.id)===b.dataset.distributionCopyV441),url=c?campaignAccessUrl(c):"";
   if(!url){status("Le lien de ce destinataire est indisponible.",true,true);return}
   try{await navigator.clipboard.writeText(url);status("Lien copié.",false,true)}catch(e){status(`Copie impossible : ${e?.message||e}`,true,true)}
  });
 };
 $("#space-distribution-search-v441").oninput=render;
 $("#space-distribution-filter-v441").onchange=render;
 $("#space-distribution-close-v441").onclick=()=>{host.hidden=true;host.innerHTML=""};
 const diffusionEntries=async()=>{
  // Recharger à chaque copie : ne jamais diffuser une attribution ou un jeton devenu obsolète.
  const current=distributionData(group,await loadSpaceTables());
  const published=[];
  for(const space of current.spaces){
   if(!space.Jeton_portail||!space.Suivi_public_JSON||!active(space))throw new Error(`Le suivi de « ${spaceName(space)} » n'est pas publié : diffusion interrompue.`);
   published.push({name:spaceName(space),url:await spacePublishedLink(space)});
  }
  const direct=current.campaigns.filter(c=>!current.indexed.has(String(c.id))).map(c=>({name:campaignParticipantLabel(c),url:campaignAccessUrl(c)}));
  return construireDiffusion(published,direct);
 };
 $("#space-distribution-copy-all-v441").onclick=async()=>{
  const button=$("#space-distribution-copy-all-v441");button.disabled=true;
  try{
   const entries=await diffusionEntries();
   if(!entries.length)throw new Error("Aucun lien de diffusion disponible.");
   await navigator.clipboard.writeText(texteDiffusion(entries));
   status(`${entries.length} lien(s) de diffusion copiés : espaces + structures hors espace. Contenu confidentiel.`,false,true);
  }catch(e){status(`Copie groupée impossible : ${e?.message||e}`,true,true)}finally{button.disabled=false}
 };
 $("#space-distribution-export-targeted-v441").onclick=async()=>{
  const button=$("#space-distribution-export-targeted-v441");button.disabled=true;
  try{
   const entries=await diffusionEntries();
   if(!entries.length)throw new Error("Aucun lien de diffusion disponible.");
   const rows=[["Type de diffusion","Destinataire","Lien"],...entries.map(e=>[e.type,e.name,e.url])];
   downloadBlob(writeWorkbook([{name:"Diffusion",rows}]),`Diffusion_espaces_${safeVar(campaignName(campaigns[0]||{}))}_${new Date().toISOString().slice(0,10)}.xlsx`);
   status(`${entries.length} lien(s) de diffusion exportés : fichier confidentiel.`,false,true);
  }catch(e){status(`Export de diffusion impossible : ${e?.message||e}`,true,true)}finally{button.disabled=false}
 };
 $("#space-distribution-export-v441").onclick=()=>{
  try{
   const rows=[["Campagne","Destinataire","Type de diffusion","Espace","Code / valeur","Lien personnalisé"]];
   // Export ADMINISTRATIF : y compris les liens des structures regroupées.
   for(const c of campaigns){const space=indexed.get(String(c.id));rows.push([campaignName(c),campaignParticipantLabel(c),space?"Dans un espace (lien individuel confidentiel)":"Direct",space?spaceName(space):"",campaignParticipantValue(c)||"",campaignAccessUrl(c)||""])}
   const filename=`Diffusion_complete_${safeVar(campaignName(campaigns[0]||{}))}_${new Date().toISOString().slice(0,10)}.xlsx`;
   downloadBlob(writeWorkbook([{name:"Liens personnalisés",rows}]),filename);
   status("Export complet généré : document confidentiel contenant des liens de saisie.",false,true);
  }catch(e){status(`Export impossible : ${e?.message||e}`,true,true)}
 };
 render();
}
function initSpaceDistributionButtons(){
 const content=$("#campaigns-content");if(!content)return;
 content.querySelectorAll("[data-distribution-open-v441]").forEach(b=>b.onclick=async()=>{
  const host=$("#space-manager-v440");if(!host)return;
  host.hidden=false;host.innerHTML='<p class="hint">Chargement de la diffusion…</p>';
  await renderSpaceDistribution(b.dataset.distributionOpenV441);
  host.scrollIntoView({block:"nearest",behavior:"smooth"});
 });
}

async function updateCampaignGroup(group){const rows=campaignVersionRows().filter(c=>campaignGroupCode(c)===String(group)),name=String($("#campaign-name")?.value||"").trim(),url=String($("#campaign-url")?.value||"").trim(),openDate=campaignDateValue("#campaign-open-date"),limitDate=campaignDateValue("#campaign-limit-date");if(!rows.length)throw new Error("Campagne introuvable.");if(!name)throw new Error("Indiquez un nom de campagne.");if(!url)throw new Error("Indiquez l’adresse de la page répondant Grist.");try{const u=new URL(url);if(!/^https?:$/.test(u.protocol))throw 0}catch{throw new Error("L’adresse de la page répondant n’est pas valide.")}if(campaignIsUnique(rows[0]))await ensureCampaignColumns();const idMain=String($("#campaign-identity-main")?.value||"").trim(),idDetail=String($("#campaign-identity-detail")?.value||"").trim();if(idMain&&idMain===idDetail)throw new Error("Choisissez deux variables différentes.");await applyDesignerActions(rows.map(c=>["UpdateRecord","CAMPAGNES",Number(c.id),{Nom:name,URL_reprise:url,Date_ouverture:openDate,Date_limite:limitDate,...(campaignIsUnique(c)?{Suivi_identification_question:idMain?Number(idMain):null,Suivi_identification_detail:idDetail?Number(idDetail):null}:{})}]));await reload();renderCampaigns();status("Campagne enregistrée.",false,true)}
async function setCampaignGroupStatus(group,nextStatus){const rows=campaignVersionRows().filter(c=>campaignGroupCode(c)===String(group||""));if(!rows.length)throw new Error("Campagne introuvable.");const current=campaignStatus(rows[0]),next=String(nextStatus||"");if(!["Ouverte","Clôturée"].includes(next))throw new Error("État de campagne invalide.");const verb=next==="Clôturée"?"clôturer":current==="Clôturée"?"réouvrir":"ouvrir";if(!confirm(`${verb.charAt(0).toUpperCase()+verb.slice(1)} la campagne « ${campaignName(rows[0])} » ?`))return;await applyDesignerActions(rows.map(c=>["UpdateRecord","CAMPAGNES",Number(c.id),{Statut:next,Actif:next==="Ouverte"}]));await reload();renderCampaigns();status(next==="Ouverte"?"Campagne ouverte : les liens répondants sont utilisables.":"Campagne clôturée : les liens restent identifiables mais toute saisie est bloquée.",false,true)}
async function deleteCampaignAccess(id){const c=(S.data.CAMPAGNES||[]).find(x=>String(x.id)===String(id));if(!c)throw new Error("Lien introuvable.");const who=campaignParticipantLabel(c);if(!confirm(`Supprimer le lien de « ${who} » ?\n\nLe jeton sera supprimé. Les réponses déjà enregistrées ne seront pas supprimées.`))return;await applyDesignerActions([["RemoveRecord","CAMPAGNES",Number(c.id)]]);await reload();renderCampaigns();status(`Lien de « ${who} » supprimé.`,false,true)}
async function deleteCampaignGroup(group){const rows=campaignVersionRows().filter(c=>campaignGroupCode(c)===String(group||""));if(!rows.length)throw new Error("Campagne introuvable.");const name=campaignName(rows[0]),responses=await fetchOptionalTable("REPONSES"),linked=responses.filter(r=>rows.some(c=>responseMatchesCampaign(r,c)));if(!linked.length){if(!confirm(`Supprimer définitivement la campagne « ${name} » et ses ${rows.length} lien(s) ?\n\nAucune réponse n'est rattachée à cette campagne. Cette action est irréversible.`))return;await applyDesignerActions(rows.map(c=>["RemoveRecord","CAMPAGNES",Number(c.id)]));await reload();renderCampaigns();status(`Campagne « ${name} » supprimée.`,false,true);return}if(!confirm(`La campagne « ${name} » possède ${linked.length} réponse(s).\n\nPour conserver leur rattachement historique, les réponses ne seront pas supprimées. Tous les liens de la campagne vont être révoqués et la campagne sera désactivée. Continuer ?`))return;const actions=rows.map(c=>["UpdateRecord","CAMPAGNES",Number(c.id),{Jeton_acces:unique("REVOKED"),Actif:false,Statut:"Supprimée"}]);await applyDesignerActions(actions);await reload();renderCampaigns();status(`Campagne « ${name} » désactivée et tous ses liens ont été révoqués. Les ${linked.length} réponse(s) sont conservées.`,false,true)}
async function openCampaigns(){try{await ensureCampaignColumns();await ensureCampaignQuestionnaireLinks();renderCampaigns();$("#campaigns-dialog").showModal()}catch(e){status(`Campagnes : ${e?.message||e}`,true,true)}}

async function ensureResponseTrackingColumns(){let raw;try{raw=await grist.docApi.fetchTable("REPONSES")}catch{throw new Error("La table REPONSES est introuvable.")}const have=new Set(Object.keys(raw||{}));const specs=[["Date_creation","DateTime"],["Date_modification","DateTime"],["Date_validation","DateTime"]];const actions=specs.filter(([n])=>!have.has(n)).map(([n,t])=>["AddColumn","REPONSES",n,{type:t}]);if(actions.length){await applyDesignerActions(actions);return grist.docApi.fetchTable("REPONSES")}return raw}
function responseMatchesCampaign(r,c){if(!r||!c||Boolean(r.Supprime_logiquement))return false;const token=String(c.Jeton_acces||"").trim(),rt=String(r.Jeton_acces_ACL||"").trim();if(token&&rt&&rt===token)return true;const rc=String(codeOf(r.Campagne_Code)||""),cid=String(c.id),cc=String(codeOf(c.Campagne_Code)||"");return Boolean(rc)&&(rc===cid||rc===cc)}
function responseCollectiveDate(r){return Number(r?.Date_modification??r?.Modifie_le??r?.Date_creation??r?.Cree_le??0)||0}
function resultResponseForCampaign(c,responses){return (responses||[]).filter(r=>responseMatchesCampaign(r,c)).sort((a,b)=>responseCollectiveDate(b)-responseCollectiveDate(a)||Number(b?.Revision||0)-Number(a?.Revision||0)||Number(b?.id||0)-Number(a?.id||0))[0]||null}
function resultCampaignForResponse(r,campaigns){return (campaigns||[]).find(c=>responseMatchesCampaign(r,c))||null}
function resultStatus(r){if(!r)return"not-started";const s=String(r.Statut||"").toLowerCase();return s.includes("valid")||s.includes("termin")?"completed":"in-progress"}
// Suivi de saisie propre aux périodes : lecture seule, aucun statut Grist modifié.
// Les règles conditionnelles et matrices complexes ne sont pas réputées complètes sans validation dédiée.
// En mode permanent, le suivi ne simule pas une validation finale.
// La période indique seulement si une fiche a commencé à être enregistrée.
function periodTrackingStatus(response,periodCode,data){
 if(!response)return "not-started";
 const belongs=e=>String(codeOf(e.Reponse_Code))===String(response.id)||String(codeOf(e.Reponse_Code))===String(codeOf(response.Reponse_Code));
 const recorded=data.periodIndex?data.periodIndex.has(response,periodCode):(data.elements||[]).some(e=>belongs(e)&&!isTrue(e.Supprime_logiquement)&&String(codeOf(e.Periode_Code)||"")===String(periodCode));
 return recorded?"in-progress":"not-started";
}
function resultStatusLabel(st){return st==="completed"?"Complété":st==="in-progress"?"En cours":"Pas commencé"}
function formatTrackingDate(v){if(v==null||v==="")return"—";let d;if(typeof v==="number")d=new Date(v*1000);else{d=new Date(v);if(Number.isNaN(d.getTime())&&!Number.isNaN(Number(v)))d=new Date(Number(v)*1000)}return d&&!Number.isNaN(d.getTime())?new Intl.DateTimeFormat("fr-FR",{dateStyle:"short",timeStyle:"short"}).format(d):"—"}
function resultOpenUrl(c,r){const base=campaignAccessUrl(c);if(!base)return"";try{const u=new URL(base);u.searchParams.set("Campagne_",String(c.Campagne_Code||c.id||""));if(r?.Reponse_Code)u.searchParams.set("Reponse_",String(r.Reponse_Code));if(r?.Jeton_reprise)u.searchParams.set("Reprise_",String(r.Jeton_reprise));return u.toString()}catch{return base}}

function responseRefMatches(raw,response){
  const v=codeOf(raw),rc=codeOf(response?.Reponse_Code);
  return String(v)===String(response?.id)||String(v)===String(rc);
}
async function removeResponseCascade(response){
  if(!response?.id)return;
  const [elements,values,selections]=await Promise.all([
    fetchOptionalTable("ELEMENTS_REPONSE"),
    fetchOptionalTable("VALEURS_REPONSE"),
    fetchOptionalTable("SELECTIONS_REPONSE")
  ]);
  const els=elements.filter(e=>responseRefMatches(e.Reponse_Code,response));
  const elIds=new Set(els.map(e=>String(e.id)));
  const elCodes=new Set(els.map(e=>String(codeOf(e.Element_Code))));
  const vals=values.filter(v=>{
    const raw=codeOf(v.Element_Code);
    return elIds.has(String(raw))||elCodes.has(String(raw));
  });
  const valIds=new Set(vals.map(v=>String(v.id)));
  const valCodes=new Set(vals.map(v=>String(codeOf(v.Valeur_Code))));
  const sels=selections.filter(s=>{
    const raw=codeOf(s.Valeur_Code);
    return valIds.has(String(raw))||valCodes.has(String(raw));
  });
  const actions=[];
  for(const s of sels)actions.push(["RemoveRecord","SELECTIONS_REPONSE",Number(s.id)]);
  for(const v of vals)actions.push(["RemoveRecord","VALEURS_REPONSE",Number(v.id)]);
  for(const e of els)actions.push(["RemoveRecord","ELEMENTS_REPONSE",Number(e.id)]);
  actions.push(["RemoveRecord","REPONSES",Number(response.id)]);
  if(actions.length)await applyDesignerActions(actions);
}
async function refreshResultsAfterReset(){
  await reload();
  const campaigns=campaignVersionRows();
  const responsesAll=await fetchOptionalTable("REPONSES");
  const elements=await fetchOptionalTable("ELEMENTS_REPONSE");
  const values=await fetchOptionalTable("VALEURS_REPONSE");
  const selections=await fetchOptionalTable("SELECTIONS_REPONSE");
  S.resultsExportData={responsesAll,elements,values,selections};
  S.resultsIdentityIndex=creerIndexIdentites({responses:responsesAll,elements,values,selections,questions:S.data.QUESTIONS||[],codeOf,isDeleted:exportTrue});
  renderResults({campaigns,responses:responsesAll});
}
async function resetSingleResponse(response,labelText="cette réponse"){
  if(!response?.id)return;
  if(!confirm(`Réinitialiser ${labelText} ?\n\nToutes les réponses saisies seront supprimées. Le participant, la campagne et son lien seront conservés.`))return;
  try{
    await removeResponseCascade(response);
    await refreshResultsAfterReset();
    status("Réponse réinitialisée.",false,true);
  }catch(e){
    console.error("Réinitialisation réponse",e);
    const msg=`Réinitialisation impossible : ${e?.message||e}`;
    status(msg,true,true);alert(msg);
  }
}
async function resetCampaignResponses(rows,responses){
  const targets=(responses||[]).filter(r=>rows.some(c=>responseMatchesCampaign(r,c)));
  if(!targets.length){alert("Cette campagne ne contient aucune réponse à réinitialiser.");return;}
  const confirmation=prompt(`ATTENTION : ${targets.length} réponse(s) vont être supprimée(s) définitivement.\n\nLes participants, la campagne et les liens seront conservés.\n\nTapez REINITIALISER pour confirmer.`);
  if(String(confirmation||"").trim().toUpperCase()!=="REINITIALISER")return;
  try{
    for(const r of targets)await removeResponseCascade(r);
    await refreshResultsAfterReset();
    status(`${targets.length} réponse(s) réinitialisée(s).`,false,true);
  }catch(e){
    console.error("Réinitialisation campagne",e);
    const msg=`Réinitialisation globale impossible : ${e?.message||e}`;
    status(msg,true,true);alert(msg);
  }
}

function renderResults(data){const box=$("#results-content"),campaigns=data.campaigns||[],responses=(data.responses||[]).filter(r=>!Boolean(r.Supprime_logiquement));if(!campaigns.length&&!responses.length){box.innerHTML='<div class="empty-state">Aucune campagne ni réponse pour cette version.</div>';return}const groups=new Map;for(const c of campaigns){const g=campaignGroupCode(c);if(!groups.has(g))groups.set(g,[]);groups.get(g).push(c)}const version=versionRow(),vc=codeOf(version?.Version_Code),versionResponses=responses.filter(r=>{const rv=ref(r.Version_Code,S.data.VERSIONS_QUESTIONNAIRES,"Version_Code");if(rv&&vc&&rv===vc)return true;return campaigns.some(c=>responseMatchesCampaign(r,c))});const qrow=questionnaireRow(),isPermanent=isTrue(qrow?.Mode_permanent);if(isPermanent)data.periodIndex=creerIndexPeriodes({elements:data.elements||[],codeOf,isDeleted:isTrue});
 const ownedPeriods=isPermanent?(data.periods||[]).filter(p=>String(codeOf(p.Questionnaire_Code))===String(qrow?.id)||String(codeOf(p.Questionnaire_Code))===String(codeOf(qrow?.Questionnaire_Code))):[];
 const periodPicker=ownedPeriods.length?`<div class="form-field"><label>Période du suivi <select id="results-period"><option value="">Suivi global historique</option>${ownedPeriods.map(p=>`<option value="${esc(codeOf(p.Periode_Code))}">${esc(p.Libelle||codeOf(p.Periode_Code))}</option>`).join("")}</select></label></div>`:"";
 const groupOptions=[...groups.entries()].map(([g,rows])=>`<option value="${esc(g)}">${esc(campaignName(rows[0]))}</option>`).join("");box.innerHTML=`<div class="editor-section"><div class="results-filters"><div class="form-field"><label>Campagne <select id="results-campaign">${groupOptions}</select></label></div><div class="form-field"><label>État des réponses <select id="results-status-select"><option value="all">Tous les états</option><option value="completed">Complétées</option><option value="in-progress">En cours</option><option value="not-started">Pas commencées</option></select></label></div><div class="form-field"><label><span id="results-search-label">Rechercher un participant</span> <input id="results-search" type="search" autocomplete="off" placeholder="Ex. A1, Versailles…"></label></div></div>${periodPicker}<div id="results-dashboard"></div></div>`;let currentItems=[],includeParticipantIndicators=false,currentPage=1,pageSize=SUIVI_PAGE_SIZE;
 const cachedItems=new Map(),responsesById=new Map(versionResponses.map(r=>[String(r.id),r]));
 const renderGroup=()=>{const g=$("#results-campaign").value,rows=groups.get(g)||[],uniqueMode=campaignIsUnique(rows[0]);
 const selectedPeriod=String($("#results-period")?.value||"");const cacheKey=JSON.stringify([g,selectedPeriod]);
 let items=cachedItems.get(cacheKey);
 if(!items){items=resultItemsForCampaignRows(rows,versionResponses);
  if(selectedPeriod)items=items.map(item=>({...item,st:periodTrackingStatus(item.r,selectedPeriod,data)}));
  items.forEach(item=>{item.searchText=[item.label,item.value,item.detail].map(x=>String(x??"")).join(" ").toLocaleLowerCase("fr")});
  cachedItems.set(cacheKey,items);
 }const searchInput=$("#results-search"),searchLabel=$("#results-search-label");if(searchInput)searchInput.placeholder=uniqueMode?"Ex. code, structure, académie…":"Ex. A1, Versailles…";if(searchLabel)searchLabel.textContent=uniqueMode?"Rechercher une réponse":"Rechercher un participant";const search=String(searchInput?.value||"").trim().toLowerCase(),current=box.dataset.statusFilter||"all";const statusSelect=$("#results-status-select");if(statusSelect&&statusSelect.value!==current)statusSelect.value=current;const counts={all:items.length,"not-started":0,"in-progress":0,completed:0};items.forEach(x=>{counts[x.st==="review"?"in-progress":x.st]++});const shown=filtrerSuivi(items,{status:current,search});currentItems=shown;const pageData=pageSuivi(shown,currentPage,pageSize);currentPage=pageData.page;const recordedCount=counts["in-progress"]+counts.completed;const pct=counts.all?Math.round((selectedPeriod?recordedCount:counts.completed)*100/counts.all):0;const stats=uniqueMode?`<div style="display:grid;grid-template-columns:repeat(4,minmax(120px,1fr));gap:10px;margin:12px 0"><button type="button" class="secondary-btn result-stat" data-result-status="all"><strong>${counts.all}</strong><br>Réponses reçues</button><button type="button" class="secondary-btn result-stat" data-result-status="in-progress"><strong>${counts["in-progress"]}</strong><br>En cours</button>${selectedPeriod?`<div class="result-stat" style="padding:10px;border:1px solid #ddd;border-radius:8px;text-align:center"><strong>${recordedCount}</strong><br>Saisies enregistrées</div>`:`<button type="button" class="secondary-btn result-stat" data-result-status="completed"><strong>${counts.completed}</strong><br>Terminées</button>`}<div style="padding:10px;border:1px solid #ddd;border-radius:8px;text-align:center"><strong>${pct} %</strong><br>${selectedPeriod?"Taux de saisie":"Part terminée"}</div></div>`:`<div style="display:grid;grid-template-columns:repeat(5,minmax(120px,1fr));gap:10px;margin:12px 0"><button type="button" class="secondary-btn result-stat" data-result-status="all"><strong>${counts.all}</strong><br>Attendus</button><button type="button" class="secondary-btn result-stat" data-result-status="not-started"><strong>${counts["not-started"]}</strong><br>Pas commencés</button><button type="button" class="secondary-btn result-stat" data-result-status="in-progress"><strong>${counts["in-progress"]}</strong><br>En cours</button>${selectedPeriod?`<div class="result-stat" style="padding:10px;border:1px solid #ddd;border-radius:8px;text-align:center"><strong>${recordedCount}</strong><br>Saisies enregistrées</div>`:`<button type="button" class="secondary-btn result-stat" data-result-status="completed"><strong>${counts.completed}</strong><br>Terminés</button>`}<div style="padding:10px;border:1px solid #ddd;border-radius:8px;text-align:center"><strong>${pct} %</strong><br>${selectedPeriod?"Taux de saisie":"Taux de complétion"}</div></div>`;const periodNotice=selectedPeriod?`<p class="field-help">Le taux de saisie indique la proportion de réponses pour lesquelles au moins une fiche a été enregistrée sur cette période. Il ne mesure pas la complétude des champs obligatoires. Il n’y a pas de validation globale en mode permanent.</p>`:"";
 const identityMain=uniqueMode?qRefRow(rows[0]?.Suivi_identification_question):null,identityDetail=uniqueMode?qRefRow(rows[0]?.Suivi_identification_detail):null,identityHeaders=`${identityMain?`<th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">${escapeDisplayText(label(identityMain,"question"))}</th>`:""}${identityDetail?`<th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">${escapeDisplayText(label(identityDetail,"question"))}</th>`:""}`;const head=uniqueMode?`<tr><th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">Réponse</th>${identityHeaders}<th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">Statut</th><th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">Création</th><th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">Dernière modification</th><th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">${selectedPeriod?"Validation (non requise)":"Validation"}</th><th style="padding:8px;border-bottom:1px solid #ddd"></th></tr>`:`<tr><th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">Participant</th><th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">Personnalisation</th><th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">Statut</th><th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">Création</th><th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">Dernière modification</th><th style="text-align:left;padding:8px;border-bottom:1px solid #ddd">${selectedPeriod?"Validation (non requise)":"Validation"}</th><th style="padding:8px;border-bottom:1px solid #ddd"></th></tr>`;const body=pageData.items.map(x=>{const open=x.c&&x.r?resultOpenUrl(x.c,x.r):"";if(uniqueMode)return `<tr><td style="padding:8px;border-bottom:1px solid #eee"><strong>${esc(x.label)}</strong></td>${identityMain?`<td style="padding:8px;border-bottom:1px solid #eee">${esc(x.value||"")}</td>`:""}${identityDetail?`<td style="padding:8px;border-bottom:1px solid #eee">${esc(x.detail||"")}</td>`:""}<td style="padding:8px;border-bottom:1px solid #eee">${esc(resultStatusLabel(x.st))}</td><td style="padding:8px;border-bottom:1px solid #eee">${esc(formatTrackingDate(x.r?.Date_creation||x.r?.Cree_le))}</td><td style="padding:8px;border-bottom:1px solid #eee">${esc(formatTrackingDate(x.r?.Date_modification||x.r?.Modifie_le))}</td><td style="padding:8px;border-bottom:1px solid #eee">${esc(formatTrackingDate(x.r?.Date_validation||x.r?.Valide_le))}</td><td class="result-actions-cell" style="padding:8px;border-bottom:1px solid #eee;text-align:right">${open?`<div class="result-row-actions"><button type="button" class="secondary-btn" data-open-result="${esc(open)}">Consulter</button><button type="button" class="secondary-btn" data-reset-result="${esc(x.r.id)}">Réinitialiser</button></div>`:"—"}</td></tr>`;return `<tr><td style="padding:8px;border-bottom:1px solid #eee"><strong>${esc(x.label)}</strong></td><td style="padding:8px;border-bottom:1px solid #eee">${esc(x.value)}</td><td style="padding:8px;border-bottom:1px solid #eee">${esc(resultStatusLabel(x.st))}</td><td style="padding:8px;border-bottom:1px solid #eee">${esc(formatTrackingDate(x.r?.Date_creation||x.r?.Cree_le))}</td><td style="padding:8px;border-bottom:1px solid #eee">${esc(formatTrackingDate(x.r?.Date_modification||x.r?.Modifie_le))}</td><td style="padding:8px;border-bottom:1px solid #eee">${esc(formatTrackingDate(x.r?.Date_validation||x.r?.Valide_le))}</td><td class="result-actions-cell" style="padding:8px;border-bottom:1px solid #eee;text-align:right">${open?`<div class="result-row-actions"><button type="button" class="secondary-btn" data-open-result="${esc(open)}">Consulter</button><button type="button" class="secondary-btn" data-reset-result="${esc(x.r.id)}">Réinitialiser</button></div>`:"—"}</td></tr>`}).join("")||`<tr><td colspan="${uniqueMode?6+Number(Boolean(identityMain))+Number(Boolean(identityDetail)):7}" class="hint" style="padding:14px">Aucune réponse correspondant au filtre.</td></tr>`;$("#results-dashboard").innerHTML=`${periodNotice}${stats}<div class="hint" style="margin-bottom:8px">${uniqueMode?'Mode lien unique · le nombre de répondants attendus est inconnu. · ':''}Filtre : <strong>${esc(current==="all"?"Tous":resultStatusLabel(current))}</strong> · ${shown.length} résultat(s) correspondant aux filtres</div><div class="result-pagination" role="group" aria-label="Pagination des réponses"><label>Afficher <select id="results-page-size"><option value="25"${pageSize===25?" selected":""}>25</option><option value="50"${pageSize===50?" selected":""}>50</option><option value="100"${pageSize===100?" selected":""}>100</option></select> lignes par page</label><span>Page ${pageData.page} sur ${pageData.pages}</span><button type="button" class="secondary-btn" id="results-prev-page"${pageData.page<=1?" disabled":""}>Précédente</button><button type="button" class="secondary-btn" id="results-next-page"${pageData.page>=pageData.pages?" disabled":""}>Suivante</button></div><label style="display:flex;align-items:center;gap:8px;margin:8px 0 12px"><input type="checkbox" id="export-participant-indicators"${includeParticipantIndicators?" checked":""}> Inclure les indicateurs par participant</label><div class="form-actions" style="margin-bottom:10px"><button type="button" class="btn btn-primary" id="export-results-filtered">Exporter les résultats filtrés (.xlsx)</button><button type="button" class="secondary-btn" id="export-results-all">Exporter toutes les réponses de la campagne</button><button type="button" class="secondary-btn" id="reset-results-all">Réinitialiser toutes les réponses</button></div><div style="overflow:auto"><table style="width:100%;border-collapse:collapse"><thead>${head}</thead><tbody>${body}</tbody></table></div>`;box.querySelectorAll("[data-result-status]").forEach(b=>b.onclick=()=>{box.dataset.statusFilter=b.dataset.resultStatus;currentPage=1;renderGroup()});
 const pageSizeField=$("#results-page-size"),prev=$("#results-prev-page"),next=$("#results-next-page");
 if(pageSizeField)pageSizeField.onchange=()=>{pageSize=Number(pageSizeField.value);currentPage=1;renderGroup()};
 if(prev)prev.onclick=()=>{currentPage=Math.max(1,currentPage-1);renderGroup()};
 if(next)next.onclick=()=>{currentPage++;renderGroup()};box.querySelectorAll("[data-open-result]").forEach(b=>b.onclick=()=>window.open(b.dataset.openResult,"_blank","noopener"));box.querySelectorAll("[data-reset-result]").forEach(b=>b.onclick=()=>{const r=responsesById.get(String(b.dataset.resetResult));if(r)resetSingleResponse(r,"la réponse sélectionnée")});const groupName=campaignName(rows[0]||{}),pi=$("#export-participant-indicators");if(pi)pi.onchange=()=>{includeParticipantIndicators=pi.checked};const ef=$("#export-results-filtered"),ea=$("#export-results-all"),exportOptions=()=>({includeParticipantIndicators});if(ef)ef.onclick=()=>exportResults(currentItems,groupName,`Filtre affiché : ${current==="all"?"Tous":resultStatusLabel(current)}${search?` ; recherche : ${search}`:""}`,exportOptions());if(ea)ea.onclick=()=>exportResults(exportCampaignItems(g,rows,versionResponses,"all",""),groupName,"Toutes les réponses de la campagne",exportOptions());const ra=$("#reset-results-all");if(ra)ra.onclick=()=>resetCampaignResponses(rows,versionResponses)};$("#results-campaign").onchange=()=>{box.dataset.statusFilter="all";currentPage=1;$("#results-search").value="";renderGroup()};
 if($("#results-period"))$("#results-period").onchange=()=>{box.dataset.statusFilter="all";currentPage=1;renderGroup()};
 const stateSelect=$("#results-status-select");if(stateSelect)stateSelect.onchange=()=>{box.dataset.statusFilter=stateSelect.value;currentPage=1;renderGroup()};
 const delayedSearch=debounceSuivi(()=>{currentPage=1;renderGroup()},180);
 $("#results-search").oninput=delayedSearch;
 box.dataset.statusFilter="all";renderGroup()}

function exportDate(v){if(v===null||v===undefined||v==="")return"";if(v instanceof Date)return v;const n=Number(v);if(Number.isFinite(n)&&n>100000000)return new Date(n*(n<100000000000?1000:1));const d=new Date(v);return isNaN(d)?String(v):d}
function safeVar(v){let s=String(v||"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^A-Za-z0-9_]+/g,"_").replace(/^_+|_+$/g,"");if(!s)s="VAR";if(/^\d/.test(s))s="V_"+s;return s.slice(0,80)}
function qRefRow(raw){const x=codeOf(raw);return (S.data.QUESTIONS||[]).find(q=>String(q.id)===String(x)||codeOf(q.Question_Code)===String(x))||null}
function choiceRefRow(raw){const x=codeOf(raw);return (S.data.CHOIX_QUESTIONS||[]).find(c=>String(c.id)===String(x)||codeOf(c.Choix_Code)===String(x))||null}
function structureRefRow(raw){const x=codeOf(raw);return (S.data.STRUCTURES||[]).find(r=>String(r.id)===String(x)||codeOf(r.Structure_Code)===String(x))||null}
function refValueRow(raw){const x=codeOf(raw);return (S.data.VALEURS_REFERENTIELS||[]).find(r=>String(r.id)===String(x)||codeOf(r.ValeurRef_Code)===String(x))||null}
function elementRefRow(raw,elements){const x=codeOf(raw);return (elements||[]).find(e=>String(e.id)===String(x)||codeOf(e.Element_Code)===String(x))||null}
function responseRefRow(raw,responses){const x=codeOf(raw);return (responses||[]).find(r=>String(r.id)===String(x)||codeOf(r.Reponse_Code)===String(x))||null}
function valueRefRow(raw,values){const x=codeOf(raw);return (values||[]).find(v=>String(v.id)===String(x)||codeOf(v.Valeur_Code)===String(x))||null}
function ficheTypeRefRow(raw){const x=codeOf(raw);return (S.data.TYPES_FICHES||[]).find(f=>String(f.id)===String(x)||codeOf(f.TypeFiche_Code)===String(x))||null}
function matrixColumnRefRow(raw){const x=codeOf(raw);return (S.data.COLONNES_MATRICE||[]).find(c=>String(c.id)===String(x)||codeOf(c.ColonneMatrice_Code)===String(x))||null}
function sameResponseRef(raw,row,responses){return responseRefRow(raw,responses)?.id===row?.id}
function sameElementRef(raw,row,elements){return elementRefRow(raw,elements)?.id===row?.id}
function sameValueRef(raw,row,values){return valueRefRow(raw,values)?.id===row?.id}
function readableChoice(c){return c?String(c.Libelle??c.Valeur??codeOf(c.Choix_Code)??""):""}
function readableRefValue(r){return r?String(r.Libelle??r.Valeur??r.Nom??codeOf(r.ValeurRef_Code)??""):""}
function readableStructure(r){return r?String(r.Libelle??r.Nom??r.Structure_Code??""):""}
function exportReferentialSource(q){const raw=codeOf(q?.Referentiel_Code);if(!raw)return"";const rr=(S.data.REFERENTIELS||[]).find(r=>String(r.id)===String(raw)||codeOf(r.Referentiel_Code)===String(raw));return String(rr?.Type_source||"VALEURS_REFERENTIELS").toUpperCase()}
function valueForQuestion(q,v){if(!q||!v)return"";const t=questionType(q).trim().toLowerCase(),refCode=codeOf(q.Referentiel_Code),directChoices=choicesFor(q);if(refCode){if(exportReferentialSource(q)==="STRUCTURES"){const r=structureRefRow(v.Valeur_structure_Code);return readableStructure(r)||codeOf(v.Valeur_structure_Code)||""}const r=refValueRow(v.Valeur_reference_Code);return readableRefValue(r)||codeOf(v.Valeur_reference_Code)||""}if(directChoices.length){const c=choiceRefRow(v.Valeur_texte);return c?readableChoice(c):(v.Valeur_texte??"")}if(t.includes("nombre")||t.includes("numérique")||t.includes("numerique")||t.includes("montant"))return v.Valeur_nombre===null||v.Valeur_nombre===undefined||v.Valeur_nombre===""?"":Number(v.Valeur_nombre);if(t.includes("date"))return v.Valeur_date===null||v.Valeur_date===undefined||v.Valeur_date===""?"":exportDate(v.Valeur_date);if(t.includes("bool")||t.includes("oui/non"))return v.Valeur_booleen===null||v.Valeur_booleen===undefined||v.Valeur_booleen===""?"":exportTrue(v.Valeur_booleen);return v.Valeur_texte??""}
function exportQuestionMeta(q){const sec=(S.data.SECTIONS||[]).find(s=>String(s.id)===String(codeOf(q.Section_Code))),page=sec?(S.data.PAGES||[]).find(p=>String(p.id)===String(codeOf(sec.Page_Code))):null,fiche=(S.data.TYPES_FICHES||[]).find(f=>String(f.id)===String(codeOf(q.TypeFiche_Code)));return{page:page?label(page,"page"):"",section:sec?label(sec,"section"):"",fiche:fiche?label(fiche,"fiche"):""}}
function exportTrue(v){return v===true||v===1||String(v).toLowerCase()==="true"}
function isMultiQuestion(q){const t=questionType(q).toLowerCase();return t.includes("case")||t.includes("checkbox")||((t.includes("liste")||t.includes("déroul")||t.includes("deroul"))&&isTrue(q?.Selection_multiple))}
function trackingIdentityAnswer(response,questionRaw){
 const question=qRefRow(questionRaw);if(!response||!question)return"";
 const entries=S.resultsIdentityIndex?.get(response,question)||[];
 const parts=[];
 for(const {value:v,selections:ss} of entries){
  if(ss.length){for(const sel of ss){const readable=readableChoice(choiceRefRow(sel.Choix_Code))||readableRefValue(refValueRow(sel.ValeurRef_Code))||readableStructure(structureRefRow(sel.Structure_Code));if(readable)parts.push(readable)}}
  else{const val=valueForQuestion(question,v);if(val!==null&&val!==undefined&&String(val).trim())parts.push(String(val))}
 }
 return [...new Set(parts)].join(" ; ");
}
function resultItemsForCampaignRows(rows,responses){const groupRows=rows||[],uniqueMode=campaignIsUnique(groupRows[0]);if(uniqueMode){const c=groupRows[0];return (responses||[]).filter(r=>responseMatchesCampaign(r,c)).sort((a,b)=>responseCollectiveDate(b)-responseCollectiveDate(a)||Number(b?.Revision||0)-Number(a?.Revision||0)||Number(b?.id||0)-Number(a?.id||0)).map(r=>{const code=String(codeOf(r.Reponse_Code)||r.id||"");return{c,r,st:resultStatus(r),label:code?`Réponse ${code}`:"Réponse",value:trackingIdentityAnswer(r,c.Suivi_identification_question),detail:trackingIdentityAnswer(r,c.Suivi_identification_detail)}})}return groupRows.map(c=>{const r=resultResponseForCampaign(c,responses),st=resultStatus(r);return{c,r,st,label:campaignParticipantLabel(c),value:campaignParticipantValue(c)}})}
function exportUnitCode(it){return codeOf(it?.c?.Campagne_Code)||String(it?.c?.id||"")}
function exportCampaignItems(group,campaigns,responses,statusFilter="all",search=""){const groupRows=(campaigns||[]).filter(c=>campaignGroupCode(c)===group),items=resultItemsForCampaignRows(groupRows,responses),needle=String(search||"").trim().toLowerCase();return items.filter(x=>(statusFilter==="all"||x.st===statusFilter)&&(!needle||x.label.toLowerCase().includes(needle)||x.value.toLowerCase().includes(needle)))}
function exportSummaryRows(items,selectedResponses,base,baseDefs,groupName,filterLabel,complex={}){
 const total=selectedResponses.length,completed=selectedResponses.filter(r=>resultStatus(r)==="completed").length,inProgress=selectedResponses.filter(r=>resultStatus(r)==="in-progress").length,notStarted=items.filter(x=>!x.r).length,hasExpected=notStarted>0||items.length>total;
 const rows=[["SYNTHÈSE DESCRIPTIVE"],["Questionnaire",label(questionnaireRow(),"questionnaire")],["Version",label(versionRow(),"version")],["Campagne",groupName],["Périmètre",filterLabel],["Exporté le",new Date()],[],["INDICATEURS GLOBAUX"],["Indicateur","Valeur"],["Réponses reçues",total],["Terminées",completed],["En cours",inProgress]];
 if(hasExpected){rows.push(["Participants attendus",items.length],["Pas commencés",notStarted],["Taux de réponse (%)",items.length?Math.round(total/items.length*10000)/100:0],["Taux de complétion (%)",items.length?Math.round(completed/items.length*10000)/100:0])}else rows.push(["Part terminée parmi les réponses reçues (%)",total?Math.round(completed/total*10000)/100:0]);
 const data=base.slice(1),offset=10;
 const nonEmpty=v=>v!==null&&v!==undefined&&String(v).trim()!=='';
 const pct=(n,d)=>d?Math.round(n/d*10000)/100:0;
 const median=a=>{const x=[...a].sort((m,n)=>m-n),n=x.length;if(!n)return"";return n%2?x[(n-1)/2]:(x[n/2-1]+x[n/2])/2};
 const groups=[];for(let i=0;i<baseDefs.length;i++){const d=baseDefs[i],key=codeOf(d.q.Question_Code)||String(d.q.id);let g=groups.find(x=>x.key===key);if(!g){g={key,q:d.q,defs:[]};groups.push(g)}g.defs.push({d,col:offset+i})}
 rows.push([], ["ANALYSE PAR QUESTION"]);
 for(const g of groups){const q=g.q,type=String(questionType(q)||"").toLowerCase(),title=label(q,"question"),code=codeOf(q.Question_Code),defs=g.defs;rows.push([], [`${code} — ${title}`],["Type",questionType(q)]);
  if(defs.some(x=>x.d.choice)){
   rows.push(["Modalité","Sélections","% des réponses"]);for(const {d,col} of defs){const n=data.reduce((a,r)=>a+(Number(r[col])===1?1:0),0);rows.push([readableChoice(d.choice),n,pct(n,total)])}continue;
  }
  const col=defs[0]?.col,vals=col==null?[]:data.map(r=>r[col]),answered=vals.filter(nonEmpty),missing=Math.max(0,total-answered.length),numeric=/(nombre|num|montant|decimal|décimal|entier|float|currency)/.test(type);
  if(numeric){const nums=answered.map(v=>typeof v==="number"?v:Number(String(v).replace(/\s/g,"").replace(",","."))).filter(Number.isFinite);const sum=nums.reduce((a,b)=>a+b,0);rows.push(["Indicateur","Valeur"],["Renseigné",nums.length],["Manquant",Math.max(0,total-nums.length)],["Moyenne",nums.length?sum/nums.length:""],["Médiane",median(nums)],["Minimum",nums.length?Math.min(...nums):""],["Maximum",nums.length?Math.max(...nums):""],["Somme",nums.length?sum:""]);continue}
  const categorical=/(radio|liste|déroul|deroul|choix|refer|référ|structure)/.test(type)||choicesFor(q).length>0;
  if(categorical){const counts=new Map;for(const v of answered){const k=String(v);counts.set(k,(counts.get(k)||0)+1)}rows.push(["Modalité","Effectif","% des renseignés","% des réponses"]);for(const [v,n] of [...counts.entries()].sort((a,b)=>b[1]-a[1]||a[0].localeCompare(b[0],"fr")))rows.push([v,n,pct(n,answered.length),pct(n,total)]);rows.push(["(Manquant)",missing,"",pct(missing,total)]);continue}
  rows.push(["Indicateur","Valeur","% des réponses"],["Renseigné",answered.length,pct(answered.length,total)],["Manquant",missing,pct(missing,total)]);
 }
 const ficheStats=complex.ficheStats||[],matrixStats=complex.matrixStats||[];
 if(ficheStats.length){rows.push([], ["FICHES ET SOUS-FICHES"]);for(const fs of ficheStats){rows.push([], [`${fs.kind} — ${fs.label}`],["Indicateur","Valeur"],["Éléments enregistrés",fs.count],["Réponses avec au moins un élément",fs.responses],["Moyenne par réponse",total?fs.count/total:0],["Médiane par réponse",median(fs.perResponse)],["Minimum par réponse",fs.perResponse.length?Math.min(...fs.perResponse):0],["Maximum par réponse",fs.perResponse.length?Math.max(...fs.perResponse):0]);for(const qs of fs.questions){rows.push([], [`${qs.code} — ${qs.label}`],["Type",qs.type]);if(qs.numeric){const nums=qs.values.map(v=>typeof v==="number"?v:Number(String(v).replace(/\s/g,"").replace(",","."))).filter(Number.isFinite),sum=nums.reduce((a,b)=>a+b,0);rows.push(["Indicateur","Valeur"],["Renseigné",nums.length],["Manquant",Math.max(0,fs.count-nums.length)],["Moyenne",nums.length?sum/nums.length:""] ,["Médiane",median(nums)],["Minimum",nums.length?Math.min(...nums):""],["Maximum",nums.length?Math.max(...nums):""],["Somme",nums.length?sum:""])}else if(qs.categorical){const counts=new Map;for(const v of qs.values.filter(nonEmpty)){const k=String(v);counts.set(k,(counts.get(k)||0)+1)}rows.push(["Modalité","Effectif","% des éléments"]);for(const [v,n] of [...counts.entries()].sort((a,b)=>b[1]-a[1]||a[0].localeCompare(b[0],"fr")))rows.push([v,n,pct(n,fs.count)])}else{const n=qs.values.filter(nonEmpty).length;rows.push(["Indicateur","Valeur","% des éléments"],["Renseigné",n,pct(n,fs.count)],["Manquant",Math.max(0,fs.count-n),pct(Math.max(0,fs.count-n),fs.count)])}}}}
 if(matrixStats.length){rows.push([], ["MATRICES"]);for(const ms of matrixStats){rows.push([], [`${ms.code} — ${ms.label}`],["Type",ms.type],["Cellules enregistrées",ms.cells]);if(ms.numeric){rows.push(["Ligne","Colonne","N","Moyenne","Médiane","Minimum","Maximum","Somme"]);for(const c of ms.groups){const nums=c.values.map(Number).filter(Number.isFinite),sum=nums.reduce((a,b)=>a+b,0);rows.push([c.line,c.column,nums.length,nums.length?sum/nums.length:"",median(nums),nums.length?Math.min(...nums):"",nums.length?Math.max(...nums):"",nums.length?sum:""])}}else{rows.push(["Ligne","Colonne / modalité","Effectif","% des réponses"]);for(const c of ms.groups)rows.push([c.line,c.column,c.count,pct(c.count,total)])}}}
 return rows;
}
function exportStructureFallbackForFicheQuestion(q,it){
 const source=exportReferentialSource(q);
 if(source!=="STRUCTURES")return"";
 const raw=String(it?.value??"").trim();
 if(!raw)return"";
 const st=(S.data.STRUCTURES||[]).find(x=>active(x)&&String(codeOf(x.Structure_Code))===raw);
 return st?readableStructure(st):"";
}
function buildResultsWorkbook(items,groupName,filterLabel,options={}){const cached=S.resultsExportData;if(!cached)throw new Error("Les données d’export ne sont pas chargées. Fermez puis rouvrez Résultats.");const {responsesAll,elements,values,selections}=cached;const selectedResponses=items.map(x=>x.r).filter(Boolean),selectedResponseIds=new Set(selectedResponses.map(r=>String(r.id))),els=elements.filter(e=>{const r=responseRefRow(e.Reponse_Code,responsesAll);return r&&selectedResponseIds.has(String(r.id))&&!exportTrue(e.Supprime_logiquement)}),elIds=new Set(els.map(e=>String(e.id))),vals=values.filter(v=>{const e=elementRefRow(v.Element_Code,elements);return e&&elIds.has(String(e.id))}),valIds=new Set(vals.map(v=>String(v.id))),sels=selections.filter(s=>{const v=valueRefRow(s.Valeur_Code,values);return v&&valIds.has(String(v.id))});const itemByResponse=new Map(items.filter(x=>x.r).map(x=>[String(x.r.id),x]));const principalByResp=new Map;for(const e of els.filter(e=>String(e.Type_element||"").toLowerCase()==="principal"))principalByResp.set(String(responseRefRow(e.Reponse_Code,responsesAll)?.id||""),e);
 const questions=sortByOrder((S.data.QUESTIONS||[]).filter(q=>vm(q)&&!isDataTableQuestion(q)&&!isMatrixLine(q)&&!isDisplayBlock(q)&&!codeOf(q.TypeFiche_Code))),baseDefs=[];for(const q of questions){const qc=codeOf(q.Question_Code),cs=choicesFor(q);if(isMultiQuestion(q)&&cs.length){for(const c of cs)baseDefs.push({key:`${safeVar(qc)}__${safeVar(c.Valeur??c.Choix_Code)}`,q,choice:c})}else if(!isMatrixQuestion(q))baseDefs.push({key:safeVar(qc),q})}
 const baseHead=["Reponse_Code","Unite_diffusion_Code","Participant","Personnalisation","Campagne","Statut","Date_creation","Date_modification","Date_validation","Est_simulation",...baseDefs.map(d=>d.key)],base=[baseHead];for(const r of selectedResponses){const it=itemByResponse.get(String(r.id)),el=principalByResp.get(String(r.id))||els.find(e=>sameResponseRef(e.Reponse_Code,r,responsesAll)),ev=el?vals.filter(v=>sameElementRef(v.Element_Code,el,elements)):[];const row=[codeOf(r.Reponse_Code)||String(r.id),exportUnitCode(it),it?.label||"",it?.value||"",groupName,resultStatusLabel(resultStatus(r)),exportDate(r.Date_creation||r.Cree_le),exportDate(r.Date_modification||r.Modifie_le),exportDate(r.Date_validation||r.Valide_le),Boolean(r.Est_simulation??r.Est_test)];for(const d of baseDefs){const v=ev.find(v=>qRefRow(v.Question_Code)?.id===d.q.id);if(d.choice){const selected=v?sels.filter(s=>sameValueRef(s.Valeur_Code,v,values)).some(s=>choiceRefRow(s.Choix_Code)?.id===d.choice.id):false;row.push(selected?1:0)}else row.push(v?valueForQuestion(d.q,v):"")}base.push(row)}
 const respRows=[["Reponse_Code","Unite_diffusion_Code","Participant","Personnalisation","Campagne","Statut","Date_creation","Date_modification","Date_validation","Revision","Est_simulation"]];for(const it of items){if(!it.r)continue;const r=it.r;respRows.push([codeOf(r.Reponse_Code)||String(r.id),exportUnitCode(it),it.label,it.value,groupName,resultStatusLabel(it.st),exportDate(r.Date_creation||r.Cree_le),exportDate(r.Date_modification||r.Modifie_le),exportDate(r.Date_validation||r.Valide_le),Number(r.Revision||0),Boolean(r.Est_simulation??r.Est_test)])}
 const multi=[["Reponse_Code","Unite_diffusion_Code","Participant","Question_Code","Variable","Question","Modalite_Code","Valeur","Libelle"]],matrix=[["Reponse_Code","Unite_diffusion_Code","Participant","Question_Code","Question","Type_matrice","Ligne_Code","Ligne","Colonne_Code","Colonne","Valeur"]],ficheQuestions=sortByOrder((S.data.QUESTIONS||[]).filter(q=>vm(q)&&codeOf(q.TypeFiche_Code)&&!isMatrixLine(q)&&!isMatrixQuestion(q))),ficheHead=["Reponse_Code","Unite_diffusion_Code","Participant","Element_Code","TypeFiche_Code","Fiche","Ordre","Statut","Parent_Element_Code",...ficheQuestions.map(q=>safeVar(codeOf(q.Question_Code)))],fiche=[ficheHead],subfiche=[ficheHead];for(const e of els){const r=responseRefRow(e.Reponse_Code,responsesAll),it=r?itemByResponse.get(String(r.id)):null;if(!r||!it)continue;const typ=String(e.Type_element||"").toLowerCase(),ft=ficheTypeRefRow(e.TypeFiche_Code);if(typ==="fiche"||typ==="sous-fiche"){const pr=elementRefRow(e.Parent_Code,elements),dest=typ==="sous-fiche"?subfiche:fiche,ev=vals.filter(v=>sameElementRef(v.Element_Code,e,elements)),ftCode=codeOf(ft?.TypeFiche_Code),answerCells=ficheQuestions.map(q=>{if(codeOf(ficheTypeRefRow(q.TypeFiche_Code)?.TypeFiche_Code)!==ftCode)return"";const v=ev.find(v=>qRefRow(v.Question_Code)?.id===q.id);if(!v)return exportStructureFallbackForFicheQuestion(q,it);if(isMultiQuestion(q)){const labs=sels.filter(s=>sameValueRef(s.Valeur_Code,v,values)).map(s=>readableChoice(choiceRefRow(s.Choix_Code))||readableRefValue(refValueRow(s.ValeurRef_Code))||readableStructure(structureRefRow(s.Structure_Code))).filter(Boolean);return labs.join(" | ")}return valueForQuestion(q,v)});dest.push([codeOf(r.Reponse_Code)||String(r.id),exportUnitCode(it),it.label,codeOf(e.Element_Code)||String(e.id),ftCode,ft?label(ft,"fiche"):"",Number(e.Ordre||0),e.Statut||"",pr?(codeOf(pr.Element_Code)||String(pr.id)):"",...answerCells])}for(const v of vals.filter(v=>sameElementRef(v.Element_Code,e,elements))){const q=qRefRow(v.Question_Code);if(!q)continue;if(exportTrue(q.Est_ligne_matrice)){const parent=qRefRow(q.Question_parente_Code);if(!parent)continue;const ss=sels.filter(s=>sameValueRef(s.Valeur_Code,v,values));if(ss.length){for(const sel of ss){const c=choiceRefRow(sel.Choix_Code);matrix.push([codeOf(r.Reponse_Code)||String(r.id),exportUnitCode(it),it.label,codeOf(parent.Question_Code),label(parent,"question"),questionType(parent),codeOf(q.Question_Code),label(q,"question"),codeOf(c?.Choix_Code),readableChoice(c),1])}}else{const col=matrixColumnRefRow(v.ColonneMatrice_Code);matrix.push([codeOf(r.Reponse_Code)||String(r.id),exportUnitCode(it),it.label,codeOf(parent.Question_Code),label(parent,"question"),questionType(parent),codeOf(q.Question_Code),label(q,"question"),codeOf(col?.ColonneMatrice_Code),String(col?.Libelle??col?.Nom??""),valueForQuestion(parent,v)])}}else if(isMultiQuestion(q)){for(const sel of sels.filter(s=>sameValueRef(s.Valeur_Code,v,values))){const c=choiceRefRow(sel.Choix_Code),rv=refValueRow(sel.ValeurRef_Code),st=structureRefRow(sel.Structure_Code);multi.push([codeOf(r.Reponse_Code)||String(r.id),exportUnitCode(it),it.label,codeOf(q.Question_Code),safeVar(codeOf(q.Question_Code)),label(q,"question"),codeOf(c?.Choix_Code)||codeOf(rv?.ValeurRef_Code)||codeOf(st?.Structure_Code),String(c?.Valeur??rv?.Valeur??st?.Structure_Code??""),readableChoice(c)||readableRefValue(rv)||readableStructure(st)])}}}}
 const dict=[["Variable","Question_Code","Libelle_question","Type_question","Page","Section","Fiche","Obligatoire","Type_donnee","Modalites","Source_detail"]];
 const technicalDict=[
  ["Reponse_Code","","Identifiant stable de la réponse","Technique","","","","","Texte","","REPONSES.Reponse_Code"],
  ["Unite_diffusion_Code","","Identifiant stable du lien / de l’unité de diffusion personnalisée","Contexte","","","","","Texte","","CAMPAGNES.Campagne_Code"],
  ["Participant","","Libellé du participant / de la réponse","Contexte","","","","","Texte","","CAMPAGNES / REPONSES"],
  ["Personnalisation","","Valeur de personnalisation de la campagne","Contexte","","","","","Texte","","CAMPAGNES.Valeur_personnalisation"],
  ["Campagne","","Nom de la campagne","Contexte","","","","","Texte","","CAMPAGNES"],
  ["Statut","","Statut lisible de la réponse","Technique","","","","","Texte","","REPONSES.Statut"],
  ["Date_creation","","Date de création de la réponse","Technique","","","","","Date/heure","","REPONSES"],
  ["Date_modification","","Dernière modification de la réponse","Technique","","","","","Date/heure","","REPONSES"],
  ["Date_validation","","Date de validation de la réponse","Technique","","","","","Date/heure","","REPONSES"],
  ["Est_simulation","","Indique une réponse de simulation / test","Technique","","","","","Booléen","FALSE / TRUE","REPONSES.Est_simulation / Est_test"]
 ];dict.push(...technicalDict);for(const d of baseDefs){const m=exportQuestionMeta(d.q),cs=choicesFor(d.q),refSource=exportReferentialSource(d.q);dict.push([d.key,codeOf(d.q.Question_Code),label(d.q,"question"),questionType(d.q),m.page,m.section,m.fiche,String(d.q.Mode_obligation||""),d.choice?"0/1":questionType(d.q),d.choice?readableChoice(d.choice):cs.map(readableChoice).join(" | "),d.choice?`CHOIX_QUESTIONS:${codeOf(d.choice.Choix_Code)}`:(codeOf(d.q.Referentiel_Code)?`REFERENTIEL:${refSource}`:"VALEURS_REPONSE")])}
 const mods=[["Question_Code","Variable","Modalite_Code","Valeur","Libelle","Ordre","Source"]];for(const q of (S.data.QUESTIONS||[]).filter(q=>vm(q))){const qc=codeOf(q.Question_Code),variable=safeVar(qc),direct=choicesFor(q);for(const c of direct)mods.push([qc,variable,codeOf(c.Choix_Code),c.Valeur??"",c.Libelle??c.Valeur??"",Number(c.Ordre||0),"CHOIX_QUESTIONS"]);if(direct.length||!codeOf(q.Referentiel_Code))continue;const source=exportReferentialSource(q);if(source==="STRUCTURES"){for(const st of sortStructuresByOrder((S.data.STRUCTURES||[]).filter(active)))mods.push([qc,variable,codeOf(st.Structure_Code),codeOf(st.Structure_Code),readableStructure(st),Number(st.Ordre||st.manualSort||0),"STRUCTURES"])}else{const rr=(S.data.REFERENTIELS||[]).find(r=>String(r.id)===String(codeOf(q.Referentiel_Code))||codeOf(r.Referentiel_Code)===String(codeOf(q.Referentiel_Code))),rc=codeOf(rr?.Referentiel_Code);for(const rv of sortByOrder((S.data.VALEURS_REFERENTIELS||[]).filter(v=>active(v)&&ref(v.Referentiel_Code,S.data.REFERENTIELS,"Referentiel_Code")===rc)))mods.push([qc,variable,codeOf(rv.ValeurRef_Code)||codeOf(rv.Valeur_Code),rv.Valeur??codeOf(rv.ValeurRef_Code)??"",readableRefValue(rv),Number(rv.Ordre||0),"VALEURS_REFERENTIELS"])}}
 const responseCodes=selectedResponses.map(r=>codeOf(r.Reponse_Code)||String(r.id));
 const ficheStats=[];for(const ft of sortByOrder((S.data.TYPES_FICHES||[]).filter(f=>vm(f)))){const ftCode=codeOf(ft.TypeFiche_Code),kind=isSubFiche(ft)?"Sous-fiche":"Fiche",src=isSubFiche(ft)?subfiche:fiche,head=src[0]||[],rows=src.slice(1).filter(r=>String(r[4])===String(ftCode)),counts=responseCodes.map(rc=>rows.filter(r=>String(r[0])===String(rc)).length),qs=ficheQuestions.filter(q=>codeOf(ficheTypeRefRow(q.TypeFiche_Code)?.TypeFiche_Code)===ftCode),questionStats=qs.map(q=>{const key=safeVar(codeOf(q.Question_Code)),idx=head.indexOf(key),values=idx>=0?rows.map(r=>r[idx]):[],type=questionType(q),tl=String(type||"").toLowerCase();return{code:codeOf(q.Question_Code),label:label(q,"question"),type,values,numeric:/(nombre|num|montant|decimal|décimal|entier|float|currency)/.test(tl),categorical:/(radio|liste|déroul|deroul|choix|refer|référ|structure|case|checkbox)/.test(tl)||choicesFor(q).length>0}});ficheStats.push({code:ftCode,label:label(ft,"fiche"),kind,count:rows.length,responses:counts.filter(n=>n>0).length,perResponse:counts,questions:questionStats})}
 const matrixStats=[];const mh=matrix[0]||[],mrows=matrix.slice(1);for(const parent of sortByOrder((S.data.QUESTIONS||[]).filter(q=>vm(q)&&isMatrixQuestion(q)))){const code=codeOf(parent.Question_Code),rows=mrows.filter(r=>String(r[3])===String(code)),type=questionType(parent),numeric=String(type||"").toLowerCase().includes("nombre"),groupsMap=new Map;for(const r of rows){const k=`${r[7]}\u0001${r[9]}`,g=groupsMap.get(k)||{line:r[7],column:r[9],values:[],count:0};g.count++;if(numeric&&r[10]!==""&&r[10]!=null)g.values.push(r[10]);groupsMap.set(k,g)}matrixStats.push({code,label:label(parent,"question"),type,cells:rows.length,numeric,groups:[...groupsMap.values()]})}
 const participantHead=["Unite_diffusion_Code","Participant","Personnalisation","Reponse_Code","Statut","Date_validation",...baseDefs.map(d=>d.key)],participantRows=[participantHead];for(const it of items){const r=it.r,el=r?(principalByResp.get(String(r.id))||els.find(e=>sameResponseRef(e.Reponse_Code,r,responsesAll))):null,ev=el?vals.filter(v=>sameElementRef(v.Element_Code,el,elements)):[],row=[exportUnitCode(it),it.label||"",it.value||"",r?(codeOf(r.Reponse_Code)||String(r.id)):"",r?resultStatusLabel(resultStatus(r)):"Pas commencé",r?exportDate(r.Date_validation||r.Valide_le):""];for(const d of baseDefs){if(!r){row.push("");continue}const v=ev.find(v=>qRefRow(v.Question_Code)?.id===d.q.id);if(d.choice){const selected=v?sels.filter(s=>sameValueRef(s.Valeur_Code,v,values)).some(s=>choiceRefRow(s.Choix_Code)?.id===d.choice.id):false;row.push(selected?1:0)}else row.push(v?valueForQuestion(d.q,v):"")}participantRows.push(row)}
 const participantIndicators=[["Unite_diffusion_Code","Participant","Bloc","Question_Code","Question","Indicateur","Modalite","Valeur"]];
 if(options.includeParticipantIndicators){
  const numericType=q=>/(nombre|num|montant|decimal|décimal|entier|float|currency)/.test(String(questionType(q)||"").toLowerCase());
  for(const it of items){
   const unit=exportUnitCode(it),participant=it.label||"",r=it.r;if(!r){participantIndicators.push([unit,participant,"Participation","","","Statut","","Pas commencé"]);continue}
   participantIndicators.push([unit,participant,"Participation","","","Statut","",resultStatusLabel(resultStatus(r))]);
   const el=principalByResp.get(String(r.id))||els.find(e=>sameResponseRef(e.Reponse_Code,r,responsesAll)),ev=el?vals.filter(v=>sameElementRef(v.Element_Code,el,elements)):[];
   for(const q of questions){const qc=codeOf(q.Question_Code),v=ev.find(v=>qRefRow(v.Question_Code)?.id===q.id),cs=choicesFor(q);if(isMultiQuestion(q)&&cs.length){const selected=v?new Set(sels.filter(s=>sameValueRef(s.Valeur_Code,v,values)).map(s=>choiceRefRow(s.Choix_Code)?.id)):new Set;for(const c of cs)participantIndicators.push([unit,participant,"Question",qc,label(q,"question"),"Sélection",readableChoice(c),selected.has(c.id)?1:0])}else if(!isMatrixQuestion(q)){const val=v?valueForQuestion(q,v):"";participantIndicators.push([unit,participant,"Question",qc,label(q,"question"),numericType(q)?"Valeur numérique":"Réponse","",val])}}
   const rc=codeOf(r.Reponse_Code)||String(r.id);for(const fs of ficheStats){const src=fs.kind==="Sous-fiche"?subfiche:fiche,rows=src.slice(1).filter(x=>String(x[0])===String(rc)&&String(x[4])===String(fs.code));participantIndicators.push([unit,participant,fs.kind,fs.code,fs.label,"Nombre d’éléments","",rows.length])}
   for(const ms of matrixStats){const rows=mrows.filter(x=>String(x[0])===String(rc)&&String(x[3])===String(ms.code));participantIndicators.push([unit,participant,"Matrice",ms.code,ms.label,"Nombre de cellules renseignées","",rows.length])}
  }
 }
 const summary=exportSummaryRows(items,selectedResponses,base,baseDefs,groupName,filterLabel,{ficheStats,matrixStats});
 const readme=[["EXPORT GRISTIONNAIRE"],["Questionnaire",label(questionnaireRow(),"questionnaire")],["Version",label(versionRow(),"version")],["Campagne",groupName],["Exporté le",new Date()],["Périmètre",filterLabel],["Réponses exportées",selectedResponses.length],["Lignes attendues affichées",items.length],[],["Feuille","Utilisation"],["SYNTHESE","Analyse descriptive automatique : indicateurs globaux, questions simples, fiches, sous-fiches et matrices."],["BASE_ANALYSE","Restitution globale exploitable : une ligne par réponse, avec identifiant stable de l’unité de diffusion puis variables principales. Les choix multiples sont dépliés en indicateurs 0/1."],["RESTITUTION_PARTICIPANTS","Restitution par unité de diffusion : une ligne par lien personnalisé, y compris les non-répondants, avec statut et variables principales. En LIEN_UNIQUE, une ligne par réponse reçue."],["INDICATEURS_PARTICIPANTS","Optionnel : indicateurs structurés par unité de diffusion lorsque l’option est cochée au moment de l’export."],["DICTIONNAIRE","Dictionnaire des variables de BASE_ANALYSE."],["MODALITES","Codes, valeurs et libellés des modalités."],["REPONSES","Métadonnées lisibles des réponses."],["CHOIX_MULTIPLES","Format long des sélections multiples."],["FICHES","Éléments répétés de niveau fiche."],["SOUS_FICHES","Éléments répétés de niveau sous-fiche."],["MATRICES","Format long des cellules de matrices, avec type de matrice explicite."],[],["Règles d'analyse","Une cellule vide signifie absence de valeur enregistrée ; elle ne doit pas être assimilée à 0 ou Non. Les colonnes 0/1 de choix multiples valent 1 si la modalité est sélectionnée, 0 sinon. Les fiches et matrices sont conservées en tables longues afin de ne pas perdre leur structure répétée."],["Tableau_donnees","Les questions Tableau_donnees sont des données de contexte en lecture seule : elles ne constituent pas des réponses et sont donc volontairement exclues de BASE_ANALYSE. Leur définition reste portée par le questionnaire."]];const sheets=[{name:"SYNTHESE",rows:summary},{name:"README",rows:readme},{name:"BASE_ANALYSE",rows:base},{name:"RESTITUTION_PARTICIPANTS",rows:participantRows}];if(options.includeParticipantIndicators)sheets.push({name:"INDICATEURS_PARTICIPANTS",rows:participantIndicators});sheets.push({name:"DICTIONNAIRE",rows:dict},{name:"MODALITES",rows:mods},{name:"REPONSES",rows:respRows},{name:"CHOIX_MULTIPLES",rows:multi},{name:"FICHES",rows:fiche},{name:"SOUS_FICHES",rows:subfiche},{name:"MATRICES",rows:matrix});return sheets}
function downloadBlob(blob,name){const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},1000)}
function wordText(v=""){return richTextHtml(v)}
function wordQuestionCode(q){return String(codeOf(q?.Question_Code)||q?.id||"")}
function wordQuestionHelp(q){return first(q,["Aide","Description","Texte_aide"],"")}
function wordRequired(q){return String(q?.Mode_obligation||"").trim().toLowerCase()==="obligatoire"}
function wordChoiceLabel(c){return first(c,["Libelle","Libellé","Nom","Valeur"],codeOf(c?.Choix_Code)||"")}
function wordReferentialValues(q){const rc=ref(q?.Referentiel_Code,S.data.REFERENTIELS,"Referentiel_Code");if(!rc)return[];const rr=(S.data.REFERENTIELS||[]).find(r=>codeOf(r.Referentiel_Code)===rc);if(!rr)return[];return sortByOrder((S.data.VALEURS_REFERENTIELS||[]).filter(v=>active(v)&&ref(v.Referentiel_Code,S.data.REFERENTIELS,"Referentiel_Code")===rc)).map(v=>first(v,["Libelle","Libellé","Nom","Valeur"],codeOf(v.Valeur_Code)||""))}
function wordAnswerMarkup(q){const t=questionType(q).toLowerCase(),choices=choicesFor(q);if(t==="description")return"";if(t==="sommaire")return'<div class="note">Sommaire du questionnaire</div>';if(isMatrixQuestion(q)){const lines=matrixLines(q),cols=(t==="matrice_radio"||t==="matrice_checkbox")?choices.map(wordChoiceLabel):matrixColumns(q).map(c=>first(c,["Libelle","Libellé","Nom","Titre","ColonneMatrice_Code"],codeOf(c.ColonneMatrice_Code)||""));let h='<table class="matrix"><tr><th></th>'+cols.map(c=>`<th>${wordText(c)}</th>`).join("")+'</tr>';for(const l of lines)h+=`<tr><th>${wordText(label(l,"question"))}</th>${cols.map(()=>`<td>${t==="matrice_radio"?'○':t==="matrice_checkbox"?'☐':'&nbsp;'}</td>`).join("")}</tr>`;return h+'</table>'}if((t.includes("liste")||t.includes("déroul")||t.includes("deroul"))&&isTrue(q?.Selection_multiple)){const vals=choices.length?choices.map(wordChoiceLabel):wordReferentialValues(q);return vals.length?`<div class="choices">${vals.map(x=>`☐ ${wordText(x)}`).join("<br>")}</div>`:'<div class="answer">&nbsp;</div>'}if(t.includes("radio")||t.includes("liste")){const vals=choices.length?choices.map(wordChoiceLabel):wordReferentialValues(q);return vals.length?`<div class="choices">${vals.map(x=>`○ ${wordText(x)}`).join("<br>")}</div>`:'<div class="answer">&nbsp;</div>'}if(t.includes("case")||t.includes("checkbox")){const vals=choices.length?choices.map(wordChoiceLabel):wordReferentialValues(q);return vals.length?`<div class="choices">${vals.map(x=>`☐ ${wordText(x)}`).join("<br>")}</div>`:'<div class="answer">&nbsp;</div>'}if(t==="tableau_donnees")return'<div class="note">Tableau de données en lecture seule (contenu alimenté depuis Grist).</div>';return'<div class="answer">&nbsp;</div>'}
// Conditions documentées dans l’export Word, sans évaluer ni modifier les règles.
function wordConditionSource(rule){
 const id=codeOf(rule.Question_source_Code);
 const q=(S.data.QUESTIONS||[]).find(x=>String(x.id)===String(id)||codeOf(x.Question_Code)===String(id));
 if(!q)return "Question source inconnue";
 if(isMatrixLine(q)){
  const parent=conditionMatrixParent(q);
  return `${parent?label(parent,"question")+" › ":""}${label(q,"question")} (${wordQuestionCode(q)})`;
 }
 return `${label(q,"question")} (${wordQuestionCode(q)})`;
}
function wordConditionValue(rule){
 const value=String(rule.Valeur_comparaison??"");
 const source=(S.data.QUESTIONS||[]).find(q=>String(q.id)===String(codeOf(rule.Question_source_Code)));
 const possibilities=source?conditionModalities(source):[];
 const found=possibilities.find(([code,lab])=>String(code)===value||String(lab)===value);
 return found?String(found[1]):value;
}
function wordConditionDetails(reference,heading="Condition d’affichage"){
 const cond=conditionByRef(reference);
 if(!cond)return "";
 const rules=rulesForCondition(cond);
 if(!rules.length)return "";
 const lines=rules.map((r,i)=>{
  const op=String(r.Operateur||"=");
  const names={"=":"est égal à","!=":"est différent de",">":"est supérieur à",">=":"est supérieur ou égal à","<":"est inférieur à","<=":"est inférieur ou égal à","contient":"contient","ne contient pas":"ne contient pas","vide":"est vide","non vide":"n’est pas vide"};
  const value=["vide","non vide"].includes(op)?"":` « ${wordText(wordConditionValue(r))} »`;
  return `<div class="condition-rule-export"><strong>${i+1}.</strong> ${wordText(wordConditionSource(r))} — ${wordText(names[op]||op)}${value}</div>`;
 }).join("");
 const logic=String(cond.Operateur_global||"AND");
 const expression=logic.toUpperCase().startsWith("EXPR:")?logic.slice(5):logic.toUpperCase()==="OR"?"Au moins une règle (OU)":"Toutes les règles (ET)";
 return `<div class="condition-export"><strong>${wordText(heading)} :</strong> ${wordText(expression)}${lines}</div>`;
}
function wordElementVisibility(row){return wordConditionDetails(row?.Condition_Code,"Afficher cet élément si");}
function wordChoiceConditions(q){return choicesFor(q).map(c=>{
 const details=wordConditionDetails(c.Condition_Code,`Afficher la modalité « ${wordChoiceLabel(c)} » si`);
 return details;
}).filter(Boolean).join("");}
function wordQuestionBlock(q){const kind=displayBlockKind(q),help=wordQuestionHelp(q);if(kind==="description")return`<div class="description">${wordText(label(q,"question"))}${help?`<div>${wordText(help)}</div>`:""}</div>`;if(kind==="toc")return`<div class="description"><strong>${wordText(label(q,"question")||"Sommaire")}</strong><div class="note">Sommaire du questionnaire</div></div>`;return`<div class="question"><div class="qhead"><span class="qcode">${wordText(wordQuestionCode(q))}</span><strong>${wordText(label(q,"question"))}${wordRequired(q)?' <span class="required">*</span>':""}</strong></div>${help?`<div class="help">${wordText(help)}</div>`:""}<div class="qtype">Type : ${wordText(questionType(q)||"Question")}</div>${wordAnswerMarkup(q)}${wordConditionDetails(q.Condition_affichage_Code)}${wordConditionDetails(q.Condition_obligation_Code,"Rendre obligatoire si")}${wordChoiceConditions(q)}<div class="remarks"><strong>Remarques :</strong><br>&nbsp;<br>&nbsp;</div></div>`}
function wordFicheBlock(f,sectionQuestions){const fc=codeOf(f.TypeFiche_Code),qs=sectionQuestions.filter(q=>!isMatrixLine(q)&&ref(q.TypeFiche_Code,S.data.TYPES_FICHES,"TypeFiche_Code")===fc);let h=`<div class="fiche"><h4>${isSubFiche(f)?"Sous-fiche":"Fiche"} : ${wordText(label(f,"fiche"))}</h4>${wordElementVisibility(f)}`;for(const q of qs)h+=wordQuestionBlock(q);for(const sf of (S.data.TYPES_FICHES||[]).filter(x=>active(x)&&vm(x)&&ficheParentCode(x)===fc))h+=wordFicheBlock(sf,sectionQuestions);return h+'</div>'}
function buildQuestionnaireWordHtml(){const q=questionnaireRow(),v=versionRow();if(!q||!v)throw new Error("Sélectionnez d’abord un questionnaire et une version.");const {pages,sections,questions,fiches}=current(),title=first(v,["Titre","Titre_affiche","Nom"],label(q,"questionnaire")),intro=first(v,["Introduction","Texte_introduction"],""),footer=first(v,["Pied_de_page","Pied_page","Footer"],"");let body=`<h1>${wordText(title)}</h1><div class="meta"><strong>Questionnaire :</strong> ${wordText(label(q,"questionnaire"))}<br><strong>Version :</strong> ${wordText(label(v,"version"))}<br><strong>Document de relecture généré le :</strong> ${new Date().toLocaleDateString("fr-FR")}</div>${intro?`<div class="intro">${wordText(intro)}</div>`:""}<div class="review-note"><strong>Document de relecture</strong><br>Vous pouvez saisir vos remarques directement dans les zones prévues sous chaque question ou utiliser les commentaires et le suivi des modifications de Word.</div>`;for(const p of pages){const pc=codeOf(p.Page_Code);body+=`<div class="page"><h2>${wordText(label(p,"page"))}</h2>${wordElementVisibility(p)}`;for(const sec of sections.filter(x=>ref(x.Page_Code,S.data.PAGES,"Page_Code")===pc)){const sc=codeOf(sec.Section_Code),sq=questions.filter(x=>ref(x.Section_Code,S.data.SECTIONS,"Section_Code")===sc);body+=`<div class="section"><h3>${wordText(label(sec,"section"))}</h3>${wordElementVisibility(sec)}`;for(const x of sq.filter(x=>!isMatrixLine(x)&&!ref(x.TypeFiche_Code,fiches,"TypeFiche_Code")))body+=wordQuestionBlock(x);const used=new Set(sq.map(x=>ref(x.TypeFiche_Code,fiches,"TypeFiche_Code")).filter(Boolean));for(const f of fiches.filter(f=>!isSubFiche(f)&&(used.has(codeOf(f.TypeFiche_Code))||fiches.some(sf=>ficheParentCode(sf)===codeOf(f.TypeFiche_Code)&&used.has(codeOf(sf.TypeFiche_Code))))))body+=wordFicheBlock(f,sq);body+='</div>'}body+='</div>'}if(footer)body+=`<div class="footer">${wordText(footer)}</div>`;return`<!DOCTYPE html><html><head><meta charset="utf-8"><title>${wordText(title)}</title><style>@page{size:A4;margin:1.6cm}body{font-family:Arial,sans-serif;font-size:10.5pt;line-height:1.35;color:#222}h1{font-size:22pt;margin:0 0 12pt}h2{font-size:17pt;border-bottom:2px solid #555;padding-bottom:4pt;margin-top:24pt;page-break-after:avoid}h3{font-size:13.5pt;margin:18pt 0 8pt;page-break-after:avoid}h4{font-size:11.5pt;margin:12pt 0 6pt}.meta,.intro,.review-note{margin:10pt 0;padding:9pt;border:1px solid #bbb}.review-note{background:#f3f3f3}.question{border:1px solid #ccc;padding:9pt;margin:8pt 0;page-break-inside:avoid;break-inside:avoid}.qhead{font-size:11pt;page-break-after:avoid;break-after:avoid}.qcode{float:right;color:#777;font-size:8.5pt;font-weight:normal}.required{color:#a00}.help,.qtype,.note{color:#666;font-size:9pt;margin-top:4pt;page-break-after:avoid;break-after:avoid}.choices{margin:7pt 0 4pt 12pt;page-break-inside:avoid;break-inside:avoid}.answer{height:20pt;border-bottom:1px solid #999;margin:7pt 0;page-break-inside:avoid;break-inside:avoid}.condition-export{margin:8pt 0;padding:7pt 9pt;border-left:3px solid #6685a0;background:#edf4fa;font-size:9pt;page-break-inside:avoid}.condition-rule-export{margin:3pt 0 0 9pt}.remarks{margin-top:9pt;padding:6pt;border-top:1px dashed #aaa;color:#555;min-height:28pt;page-break-inside:avoid;break-inside:avoid}.description{margin:9pt 0;padding:7pt;background:#f7f7f7}.fiche{margin:10pt 0 10pt 10pt;padding-left:9pt;border-left:3px solid #aaa;page-break-inside:auto;break-inside:auto}.fiche h4{page-break-after:avoid;break-after:avoid}.matrix{border-collapse:collapse;width:100%;margin:8pt 0;font-size:9pt;page-break-inside:auto;break-inside:auto}.matrix tr{page-break-inside:avoid;break-inside:avoid}.matrix th,.matrix td{border:1px solid #999;padding:4pt;text-align:center}.matrix th:first-child{text-align:left}.footer{margin-top:24pt;padding-top:8pt;border-top:1px solid #aaa;color:#666;font-size:9pt}</style></head><body>${body}</body></html>`}
function exportQuestionnaireWord(){try{const html=buildQuestionnaireWordHtml(),blob=new Blob(["\ufeff",html],{type:"application/msword;charset=utf-8"}),name=`Questionnaire_${safeVar(label(questionnaireRow(),"questionnaire"))}_${safeVar(label(versionRow(),"version"))}.doc`;downloadBlob(blob,name);status("Document Word de relecture généré.",false,true)}catch(e){console.error("Export Word questionnaire",e);status(`Export Word impossible : ${e?.message||e}`,true,true);alert(`Export Word impossible : ${e?.message||e}`)}}
function ensureWordExportButton(){const general=$("#general-info");if(!general||$("#export-questionnaire-word"))return;const b=document.createElement("button");b.type="button";b.id="export-questionnaire-word";b.className=general.className||"btn";b.textContent="Exporter Word";b.title="Exporter le questionnaire vierge en document Word de relecture";general.insertAdjacentElement("afterend",b);b.onclick=exportQuestionnaireWord}
function exportResults(items,groupName,filterLabel,options={}){try{if(!items.some(x=>x.r)){alert("Aucune réponse à exporter dans le périmètre sélectionné.");return}const sheets=buildResultsWorkbook(items,groupName,filterLabel,options),blob=writeWorkbook(sheets),stamp=new Date().toISOString().slice(0,10),name=`Export_${safeVar(label(questionnaireRow(),"questionnaire"))}_${stamp}.xlsx`;downloadBlob(blob,name);status(`Export Excel généré : ${items.filter(x=>x.r).length} réponse(s).`,false,true)}catch(e){console.error("Export Excel",e);const msg=`Export Excel impossible : ${e?.message||e}`;status(msg,true,true);alert(msg)}}

async function openResults(){
 try{
  // Ne recharge pas toutes les tables du Concepteur séquentiellement à chaque ouverture.
  await ensureCampaignQuestionnaireLinks();
  const [responsesRaw,campaignRaw,elements,values,selections,periods]=await Promise.all([
   ensureResponseTrackingColumns(),grist.docApi.fetchTable("CAMPAGNES"),
   fetchOptionalTable("ELEMENTS_REPONSE"),fetchOptionalTable("VALEURS_REPONSE"),
   fetchOptionalTable("SELECTIONS_REPONSE"),fetchOptionalTable("PERIODES_QUESTIONNAIRE")
  ]);
  S.data.CAMPAGNES=rowsFromTable(campaignRaw);
  const campaigns=campaignVersionRows(),responsesAll=rowsFromTable(responsesRaw);
  S.resultsExportData={responsesAll,elements,values,selections};
  S.resultsIdentityIndex=creerIndexIdentites({responses:responsesAll,elements,values,selections,
   questions:S.data.QUESTIONS||[],codeOf,isDeleted:exportTrue});
  renderResults({campaigns,responses:responsesAll,periods,elements,values,selections});
  $("#results-dialog").showModal();
 }catch(e){S.resultsExportData=null;S.resultsIdentityIndex=null;status(`Résultats : ${e?.message||e}`,true,true)}
}
async function createCampaign(){const name=String($("#campaign-name")?.value||"").trim(),url=String($("#campaign-url")?.value||"").trim(),mode=String($("#campaign-mode")?.value||"PERSONNALISE").trim().toUpperCase(),questionId=String($("#campaign-question")?.value||"").trim(),openDate=campaignDateValue("#campaign-open-date"),limitDate=campaignDateValue("#campaign-limit-date"),selected=[...document.querySelectorAll("[data-campaign-value]:checked")].map(x=>({value:String(x.dataset.campaignValue||""),label:String(x.dataset.campaignLabel||x.dataset.campaignValue||"")}));if(!name)throw new Error("Indiquez un nom de campagne.");if(!url)throw new Error("Indiquez l’adresse de la page répondant Grist.");try{const u=new URL(url);if(!/^https?:$/.test(u.protocol))throw 0}catch{throw new Error("L’adresse de la page répondant n’est pas valide.")}const v=versionRow(),questionnaireId=Number(codeOf(v?.Questionnaire_Code)),group=unique("CAMPGRP");if(mode==="LIEN_UNIQUE"){const values={Campagne_Code:unique("CAMP"),Groupe_Campagne_Code:group,Nom:name,Mode_diffusion:"LIEN_UNIQUE",Questionnaire_Code:questionnaireId||null,Version_Code:v.id,Jeton_acces:unique("ACC"),Statut:"Brouillon",Actif:false,Date_ouverture:openDate,Date_limite:limitDate,URL_reprise:url,Suivi_identification_question:Number($("#campaign-identity-main")?.value)||null,Suivi_identification_detail:Number($("#campaign-identity-detail")?.value)||null};if(values.Suivi_identification_question&&values.Suivi_identification_question===values.Suivi_identification_detail)throw new Error("Choisissez deux variables différentes.");await ensureCampaignColumns();await applyDesignerActions([["AddRecord","CAMPAGNES",null,values]]);await reload();renderCampaigns();status("Campagne créée en brouillon. Ouvrez-la lorsque vous souhaitez rendre le lien utilisable.",false,true);return}if(!questionId)throw new Error("Sélectionnez la question de personnalisation.");const q=(S.data.QUESTIONS||[]).find(x=>String(x.id)===questionId);if(!q)throw new Error("Question de personnalisation introuvable.");if(!selected.length)throw new Error("Sélectionnez au moins un participant / une valeur.");const actions=selected.map(item=>["AddRecord","CAMPAGNES",null,{Campagne_Code:unique("CAMP"),Groupe_Campagne_Code:group,Nom:name,Mode_diffusion:"PERSONNALISE",Questionnaire_Code:questionnaireId||null,Version_Code:v.id,Question_personnalisation_Code:q.id,Valeur_personnalisation:item.value,Valeur_personnalisation_Libelle:item.label,Jeton_acces:unique("ACC"),Statut:"Brouillon",Actif:false,Date_ouverture:openDate,Date_limite:limitDate,URL_reprise:url}]);await applyDesignerActions(actions);await reload();renderCampaigns();status(`Campagne créée en brouillon avec ${selected.length} lien(s). Ouvrez-la lorsque vous souhaitez la diffuser.`,false,true)}

function status(m,err=false,persistent=false){const node=$("#status");node.innerHTML=`<div class="${err?"status-error":"status-ok"}">${esc(m)}</div>`;if(!err&&!persistent)setTimeout(()=>{if(node.textContent===m)node.innerHTML=""},3500)}
function bind(){initPeriodManager(()=>S.questionnaire);ensureWordExportButton();const inactiveToggle=$("#show-inactive");if(inactiveToggle){inactiveToggle.checked=S.showInactive;inactiveToggle.onchange=e=>{S.showInactive=Boolean(e.target.checked);renderTree()}};$("#manage-results").onclick=openResults;$("#close-results").onclick=()=>$("#results-dialog").close();$("#manage-campaigns").onclick=openCampaigns;$("#close-campaigns").onclick=()=>$("#campaigns-dialog").close();$("#manage-questionnaires").onclick=()=>{renderQuestionnaireManager();$("#manage-questionnaires-dialog").showModal()};$("#close-manage-questionnaires").onclick=()=>$("#manage-questionnaires-dialog").close();$("#respondent-preview").onclick=renderRespondentPreview;$("#close-respondent-preview").onclick=()=>$("#respondent-preview-dialog").close();$("#questionnaire-select").onchange=e=>{if(!confirmDraftDiscard()){e.target.value=S.questionnaire;return}S.questionnaire=e.target.value;S.version=null;S.selected=null;renderSelectors();rememberRespondentPreview()};$("#version-select").onchange=e=>{if(!confirmDraftDiscard()){e.target.value=S.version;return}S.version=e.target.value;S.selected=null;rememberRespondentPreview();renderTree()};$("#add-page").onclick=()=>add("page");$("#add-section").onclick=()=>add("section");$("#add-question").onclick=()=>add("question");$("#add-description").onclick=()=>add("description");$("#add-toc").onclick=()=>add("sommaire");$("#general-info").onclick=openGeneralInfoDialog;$("#cancel-general-info").onclick=()=>$("#general-info-dialog").close();$("#cancel-general-info-2").onclick=()=>$("#general-info-dialog").close();$("#general-info-form").elements["logo-file"].onchange=e=>{const f=e.target.files?.[0];if(f){if(f.size>750*1024){status("Le logo dépasse 750 Ko.",true,true);e.target.value="";refreshLogoPreview();return}const r=new FileReader();r.onload=()=>refreshLogoPreview(String(r.result||""));r.readAsDataURL(f)}};$("#general-info-form").elements["remove-logo"].onchange=e=>refreshLogoPreview(e.target.checked?"":currentLogo());$("#general-info-form").elements["logo-size"].onchange=()=>refreshLogoPreview($("#general-info-form").elements["remove-logo"].checked?"":($("#logo-preview").getAttribute("src")||currentLogo()));$("#general-info-form").elements["logo-align"].onchange=()=>refreshLogoPreview($("#general-info-form").elements["remove-logo"].checked?"":($("#logo-preview").getAttribute("src")||currentLogo()));$("#general-info-form").onsubmit=async e=>{e.preventDefault();const btn=e.currentTarget.querySelector('button[type="submit"]');btn.disabled=true;try{await saveGeneralInfo(new FormData(e.currentTarget));$("#general-info-dialog").close()}catch(err){status(`Erreur : ${err?.message||err}`,true,true)}finally{btn.disabled=false}};$("#new-questionnaire").onclick=openNewQuestionnaireDialog;$("#cancel-new-questionnaire").onclick=()=>$("#new-questionnaire-dialog").close();$("#cancel-new-questionnaire-2").onclick=()=>$("#new-questionnaire-dialog").close();$("#new-questionnaire-form").onsubmit=async e=>{e.preventDefault();const btn=e.currentTarget.querySelector('button[type="submit"]');btn.disabled=true;try{await createQuestionnaire(new FormData(e.currentTarget));$("#new-questionnaire-dialog").close()}catch(err){status(`Erreur : ${err?.message||err}`,true,true)}finally{btn.disabled=false}}}
async function start(){try{grist.ready({requiredAccess:"full"});await reload();await ensureQuestionHelpColumn();bind()}catch(e){status(`Impossible de charger le Concepteur : ${e?.message||e}`,true)}}start();

// The existing editor owns the form, bindings and saves. Presentation only moves its nodes.
function bindRichTextEditors(form=document.querySelector("#edit-form")){
 if(!form)return;
 const fieldNames=["title","description","display-title","introduction","footer","fiche-singulier","fiche-pluriel","fiche-empty-message","mp-default-text","final-validation-message",...Array.from(form.querySelectorAll('[name^="mp-rule-text-"]')).map(el=>el.name)];
 for(const name of fieldNames){
  const source=form.elements.namedItem(name);
  if(!source||source.dataset.richAttached)continue;
  source.dataset.richAttached="1";
  const outer=document.createElement("div");outer.className="rich-text-wrap";
  const toolbar=document.createElement("div");toolbar.className="rich-text-toolbar";
  toolbar.setAttribute("aria-label","Mise en forme du texte sélectionné");
  const editor=document.createElement("div");editor.className="rich-text-editor";
  editor.contentEditable="true";editor.setAttribute("role","textbox");editor.setAttribute("aria-label",`Éditer ${name}`);
  editor.setAttribute("aria-multiline","true");
  editor.innerHTML=richTextHtml(source.value);
  // La vraie valeur du formulaire demeure celle de l'input/textarea historique.
  let savedRange=null;
  const captureRange=()=>{const sel=window.getSelection();if(sel&&sel.rangeCount&&editor.contains(sel.anchorNode)&&editor.contains(sel.focusNode))savedRange=sel.getRangeAt(0).cloneRange()};
   editor.addEventListener("selectstart",()=>requestAnimationFrame(captureRange));
   editor.addEventListener("pointerup",captureRange);
   editor.addEventListener("focusout",captureRange);
   editor.addEventListener("keydown",()=>requestAnimationFrame(captureRange));
  const restoreRange=()=>{const sel=window.getSelection();if(sel&&sel.rangeCount&&editor.contains(sel.anchorNode)&&editor.contains(sel.focusNode))savedRange=sel.getRangeAt(0).cloneRange();editor.focus({preventScroll:true});if(savedRange){const live=window.getSelection();live.removeAllRanges();live.addRange(savedRange)}};
  editor.addEventListener("keyup",captureRange);editor.addEventListener("mouseup",captureRange);
  const sync=()=>{source.value=richTextHtml(editor.innerHTML);source.dispatchEvent(new Event("input",{bubbles:true}))};
  editor.addEventListener("input",sync);
  editor.addEventListener("paste",e=>{e.preventDefault();document.execCommand("insertText",false,e.clipboardData.getData("text/plain"))});
  const cmd=(label,command,value)=>{const button=document.createElement("button");button.type="button";button.className="rich-tool";button.textContent=label;button.title=label;button.addEventListener("mousedown",e=>e.preventDefault());button.onclick=()=>{restoreRange();document.execCommand(command,false,value??null);captureRange();sync()};toolbar.append(button)};
  cmd("G","bold");cmd("I","italic");cmd("S̲","underline");
  const linkBtn=document.createElement("button");linkBtn.type="button";linkBtn.className="rich-tool";linkBtn.textContent="🔗 Lien";linkBtn.title="Insérer un lien HTTPS sur le texte sélectionné";
  linkBtn.addEventListener("mousedown",e=>e.preventDefault());
  linkBtn.onclick=()=>{
   captureRange();
   const raw=window.prompt("Adresse URL du lien (https://…)","https://");if(raw===null)return;
   const href=safeRichUrl(raw);
   if(!href){window.alert("Lien non valide. Utilisez une adresse http:// ou https:// complète.");return;}
   const current=String(savedRange?.toString()||"");
   const text=current?"":window.prompt("Texte affiché pour ce lien",href);
   if(text===null||(!current&&!text.trim()))return;
   restoreRange();
   if(current){document.execCommand("createLink",false,href);}
   else{document.execCommand("insertHTML",false,`<a href="${esc(href)}" target="_blank" rel="noopener noreferrer">${esc(text)}</a>`);}
   editor.querySelectorAll("a").forEach(a=>{a.target="_blank";a.rel="noopener noreferrer"});
   captureRange();sync();
  };toolbar.append(linkBtn);
  cmd("Retirer lien","unlink");
  const font=document.createElement("select");font.title="Police de la sélection";
  for(const f of ["Police","Arial","Georgia","Verdana","Tahoma","Times New Roman","Courier New"]){const o=document.createElement("option");o.value=f==="Police"?"":f;o.textContent=f;font.append(o)}
  font.addEventListener("pointerdown",captureRange);font.onchange=()=>{if(font.value){restoreRange();document.execCommand("fontName",false,font.value);captureRange();sync()}font.selectedIndex=0};toolbar.append(font);
  const size=document.createElement("select");size.title="Taille de la sélection";
  for(const [v,l] of [["","Taille"],["2","Petite"],["3","Normale"],["4","Grande"],["5","Très grande"]]){const o=document.createElement("option");o.value=v;o.textContent=l;size.append(o)}
  size.addEventListener("pointerdown",captureRange);size.onchange=()=>{if(size.value){restoreRange();document.execCommand("fontSize",false,size.value);captureRange();sync()}size.selectedIndex=0};toolbar.append(size);
  outer.append(toolbar,editor);source.after(outer);source.classList.add("rich-text-source");
 }
}
function renderEditor(){renderEditorBase();bindRichTextEditors();
 // Les fiches et sous-fiches ont déjà leurs propres onglets dans renderFicheEditor.
 // enhanceInspector déplacerait leurs panneaux dans des groupes cachés et rendrait
 // « Affichage » et « Règles » inaccessibles malgré le clic sur les onglets.
 if(S.selected?.type==="fiche"){
  const ficheForm=$("#edit-form");
  if(ficheForm){
   const markDirty=()=>{ficheForm.dataset.dirty="1"};
   ficheForm.addEventListener("input",markDirty);
   ficheForm.addEventListener("change",markDirty);
  }
  return;
 }
 if(typeof enhanceInspector!=="function")return;enhanceInspector(form=>{
 const selected=S.selected;if(!selected)return;const {type,row}=selected;
 const title=form.querySelector('[name="title"]')?.value??form.querySelector('[name="fiche-singulier"]')?.value??label(row,type);
 const canvas=$("#canvas");let preview=canvas.querySelector('.designer-live-preview');if(!preview){preview=document.createElement('div');preview.className='designer-live-preview';canvas.append(preview);}
 const card=canvas.querySelector('.preview-card');if(card){const heading=card.querySelector('h2');if(heading)heading.innerHTML=richTextHtml(title);}
 const renderQuestion=q=>{const isSelected=type==='question'&&String(q.id)===String(row.id);const qt=isSelected?(form.querySelector('[name="qtype"]')?.value||questionType(q)):questionType(q);const draft={...q};if(isSelected){const tk=field(q,["Libelle","Libellé","Question","Titre"]),dk=field(q,["Aide","Description","Texte_aide"]);if(tk)draft[tk]=title;if(dk)draft[dk]=form.querySelector('[name="description"]')?.value??q[dk];}
 if(previewDisplayBlockKind(draft)||isDataTableQuestion(draft))return previewQuestionHtml(draft);
 const choices=isSelected?previewDraftLabels(form.querySelector('#choice-list'),'[data-choice-id],[data-new-choice]','[data-choice-order]'):null;
 const columns=isSelected?previewDraftLabels(form.querySelector('#matrix-input-column-list'),'[data-matrix-column-label]','[data-matrix-column-order]'):null;
 const lines=isSelected?previewDraftLabels(form.querySelector('#matrix-line-list'),'[data-matrix-line-label]','[data-matrix-line-order]'):null;
 return questionPreview({renderRich:richTextHtml,title:isSelected?title:label(q,'question'),type:qt,description:first(draft,["Aide","Description","Texte_aide"],''),choices:columns??choices??(matrixColumns(q).length?matrixColumns(q):choicesFor(q)).map(c=>first(c,["Libelle","Libellé","Titre","Valeur","Nom"],'')),lines:lines??matrixLines(q).map(q=>label(q,'question'))});};
 if(type==='question'&&isDataTableQuestion(row)){return;}
 if(type==='question')preview.innerHTML=renderQuestion(row);
 else if(type==='fiche')preview.innerHTML=ficheQuestions(row).map(renderQuestion).join('');
 else{const c=current();const secs=type==='page'?c.sections.filter(sec=>ref(sec.Page_Code,S.data.PAGES,'Page_Code')===codeOf(row.Page_Code)):[row];preview.innerHTML=secs.map(sec=>`<section class="design-section">${type==='page'?`<h2>${escapeDisplayText(label(sec,'section'))}</h2>`:''}${c.questions.filter(q=>!isMatrixLine(q)&&ref(q.Section_Code,S.data.SECTIONS,'Section_Code')===codeOf(sec.Section_Code)).map(renderQuestion).join('')||'<p class="hint">Ajoutez une question dans cette section.</p>'}</section>`).join('');}
 });enhanceChoiceLists();}
if(typeof initDesignerUI==="function")initDesignerUI({addFiche:()=>{if(confirmDraftDiscard())add('fiche')},addSubfiche:()=>{if(S.selected?.type!=='fiche'||isSubFiche(S.selected.row)){status('Sélectionnez une fiche parente pour ajouter une sous-fiche.',true,true);return}if(confirmDraftDiscard())addSubFiche(S.selected.row)}});

