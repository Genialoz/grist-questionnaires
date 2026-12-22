import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {decodeLegacyApostrophes, escapeDisplayText} from '../concepteur/apostrophes-affichage.mjs';

const app=readFileSync(new URL('../concepteur/app.js',import.meta.url),'utf8');

test('décodage ciblé: apostrophe des libellés de sous-fiches',()=>{
 for(const source of ['l&#39;indicateur','l&#039;indicateur','l&#x27;indicateur','l&apos;indicateur','l&amp;#39;indicateur','l&amp;amp;#39;indicateur']){
  assert.equal(decodeLegacyApostrophes('Libellé de '+source),"Libellé de l'indicateur");
 }
});
test('une apostrophe déjà normale reste inchangée',()=>{
 assert.equal(decodeLegacyApostrophes("L'indicateur"),"L'indicateur");
});
test('l’échappement HTML demeure effectif après décodage',()=>{
 const html=escapeDisplayText('Libellé de l&amp;#39;indicateur <img src=x onerror=alert(1)> &amp;');
 assert.equal(html,'Libellé de l&#39;indicateur &lt;img src=x onerror=alert(1)&gt; &amp;amp;');
 assert.ok(!html.includes('<img'));
 assert.equal(decodeLegacyApostrophes('&lt;script&gt;'), '&lt;script&gt;');
 assert.equal(decodeLegacyApostrophes('&amp;'), '&amp;');
});
test('le Concepteur applique le décodage avant le rendu du texte enrichi',()=>{
 assert.match(app,/function richTextHtml\(value, allowLinks=true\)\{\s*const raw=decodeLegacyApostrophes\(value\);/);
});
test('les libellés des sous-fiches et choix sont traités dans les aperçus et listes',()=>{
 assert.match(app,/\$\{escapeDisplayText\(label\(row,"fiche"\)\)\}/);
 assert.match(app,/\$\{escapeDisplayText\(label\(f,"fiche"\)\)\}/);
 assert.match(app,/\$\{escapeDisplayText\(l\)\}<\/option>/);
});
test('les valeurs des champs du formulaire sont affichées correctement',()=>{
 assert.match(app,/function input\(name,title,value,type="text"\).*?escapeDisplayText\(value\?\?""\)/);
});
