/**
 * Visibilité complémentaire d'une réponse texte préremplie en lecture seule.
 * Ce prédicat ne modifie ni les données ni les conditions de visibilité Grist.
 */
import {codeOf,isTrue} from "./grist-common.js";

export const HIDE_EMPTY_READONLY_COLUMN = "Masquer_si_vide_lecture_seule";

/** Types pris en charge : champs Texte / Texte court / Texte long. */
export function isPlainTextQuestionType(raw) {
  const value=typeof raw==="object"&&raw!==null
    ? (raw.Type_question ?? raw.Type_reponse ?? raw.Type ?? raw.Format ?? "") : raw;
  return /^(texte(?:\s+(?:court|long))?|text|long text)$/i.test(String(value??"").trim());
}

/** Une réponse à 0 ou false n'est pas vide ; espaces insécables compris. */
export function hasTextValue(value) {
  if(value===null||value===undefined)return false;
  if(typeof value==="string")return value.replace(/\u00a0/g," ").trim().length>0;
  if(Array.isArray(value))return value.some(hasTextValue);
  return String(value).trim().length>0;
}

export function shouldHideEmptyReadOnlyText(question,answers={}) {
  if(!question || !isTrue(question[HIDE_EMPTY_READONLY_COLUMN]) || !isTrue(question.Lecture_seule) || !isPlainTextQuestionType(question))return false;
  const code=codeOf(question.Question_Code);
  return !hasTextValue(answers?.[code]);
}
