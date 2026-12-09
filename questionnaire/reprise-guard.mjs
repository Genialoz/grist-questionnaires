/**
 * Protection locale du premier enregistrement d'une campagne LIEN_UNIQUE.
 * Les ACL Grist restent seules responsables de l'accès au contenu.
 * Ne jamais utiliser un jeton de reprise inconnu comme une autorisation de création.
 */
const KEY="gristionnaire.pendingUniqueResume";
const MAX_AGE_MS=7*24*60*60*1000;
const tokenOk=value=>typeof value==="string" && /^[A-Za-z0-9_-]{24,128}$/.test(value);

export const unavailableResumeMessage="La réponse associée à ce lien de reprise n'est pas accessible dans cette session Grist. Pour éviter un doublon, aucune nouvelle réponse n'a été créée. Ouvrez le même lien en navigation privée, déconnecté de Grist. Si le problème persiste, contactez le responsable de l'enquête sans communiquer votre jeton à un tiers.";
export const unreadableCreationMessage="L'enregistrement a été envoyé à Grist, mais la réponse n'est pas relisible dans cette session. Ne recommencez pas la saisie : une réponse peut déjà avoir été créée. Conservez votre lien personnel et rouvrez-le en navigation privée, déconnecté de Grist. Si le problème persiste, contactez le responsable de l'enquête.";

export function getIssuedResume(storage,now=Date.now()){
  if(!storage)return null;
  try{
    const obj=JSON.parse(storage.getItem(KEY)||"null");
    if(!obj||obj.v!==1||!tokenOk(obj.token)||!String(obj.access||"")||!["prepared","attempted"].includes(obj.status))return null;
    if(!Number.isFinite(obj.ts)||obj.ts>now||now-obj.ts>MAX_AGE_MS)return null;
    return {token:obj.token,access:obj.access,status:obj.status,ts:obj.ts};
  }catch{return null;}
}
export function issueResume(storage,token,access,now=Date.now()){
  if(!storage||!tokenOk(token)||!String(access||"").trim())return false;
  try{storage.setItem(KEY,JSON.stringify({v:1,token,access,status:"prepared",ts:now}));return true;}catch{return false;}
}
export function canCreateFromUniqueLink({issued,access,resume}){
  return Boolean(issued && issued.status==="prepared" && issued.access===String(access??"") && issued.token===String(resume??""));
}
export function claimResumeCreation(storage,access,resume,now=Date.now()){
  const issued=getIssuedResume(storage,now);
  if(!canCreateFromUniqueLink({issued,access,resume}))return false;
  try{storage.setItem(KEY,JSON.stringify({v:1,token:issued.token,access:issued.access,status:"attempted",ts:issued.ts}));return true;}catch{return false;}
}
export function clearIssuedResume(storage){try{storage?.removeItem(KEY)}catch{}}
