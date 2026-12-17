/**
 * URL autorisée pour un lien saisi dans un titre ou une description.
 * Les liens sont des URL absolues http(s), sans credentials ni caractères
 * de contrôle ; ils sont affichés après échappement dans les attributs HTML.
 */
export function safeRichUrl(value){
  const input=String(value??"");
  if(/[\u0000-\u001f\u007f]/.test(input))return null;
  const raw=input.trim();
  if(!raw||/[\u0000-\u0020\u007f<>"'\\]/.test(raw))return null;
  try{
    const parsed=new URL(raw);
    if(!["http:","https:"].includes(parsed.protocol)||!parsed.hostname||parsed.username||parsed.password)return null;
    return parsed.href;
  }catch{return null;}
}
