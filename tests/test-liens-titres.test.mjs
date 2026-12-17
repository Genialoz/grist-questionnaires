import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {safeRichUrl} from '../shared/rich-links.mjs';

// Une URL de sortie ne doit jamais pouvoir devenir un lien exécutable non autorisé.
test('les liens HTTP et HTTPS absolus sont autorisés et normalisés',()=>{
 assert.equal(safeRichUrl(' https://example.org/a?x=1&y=2 '),'https://example.org/a?x=1&y=2');
 assert.equal(safeRichUrl('http://service-public.fr/'),'http://service-public.fr/');
});
test('les protocoles dangereux et locaux sont rejetés',()=>{
 for(const val of ['javascript:alert(1)','data:text/html;base64,QQ==','file:///etc/passwd','vbscript:msgbox(1)','mailto:nom@example.org','ftp://example.org','//example.org/a','/page','www.example.org']) assert.equal(safeRichUrl(val),null,val);
});
test('les valeurs avec contrôle, espace, injection attribut et credentials sont rejetées',()=>{
 for(const val of ['https://example.org/hello world','https://example.org/\n','https://example.org/" onclick="alert(1)','https://example.org/<x>','https://evil@legit.org','https://user:pass@example.org']) assert.equal(safeRichUrl(val),null,val);
});
test('pas de lien si URL vide ou mal formée',()=>{
 for(const val of [null,undefined,'',' ','https://','javascript:']) assert.equal(safeRichUrl(val),null);
});
test('Concepteur et questionnaire filtrent les URL et imposent les protections de navigation',()=>{
 for(const rel of ['concepteur/app.js','questionnaire/app.js']){
  const js=fs.readFileSync(new URL('../'+rel,import.meta.url),'utf8');
  assert.match(js,/safeRichUrl\(node\.getAttribute\("href"\)\)/);
  assert.match(js,/target="_blank" rel="noopener noreferrer"/);
  assert.match(js,/"P","A"\]/);
 }
});
test('code TYPE_FICHE affiché sans action Grist',()=>{
 const js=fs.readFileSync(new URL('../concepteur/app.js',import.meta.url),'utf8');
 assert.match(js,/Code technique \$\{sub\?/);
 assert.match(js,/TYPE_FICHE du modèle de préremplissage/);
 assert.match(js,/copy-fiche-technical-code/);
 assert.match(js,/codeInput\?\.select\(\)/);
});
test('barre de liens connectée aux champs généraux et aux titres et descriptions',()=>{
 const js=fs.readFileSync(new URL('../concepteur/app.js',import.meta.url),'utf8');
 assert.match(js,/display-title","introduction","footer/);
 assert.match(js,/linkBtn\.textContent="🔗 Lien"/);
 assert.match(js,/document\.execCommand\("createLink"/);
 assert.match(js,/cmd\("Retirer lien","unlink"\)/);
 assert.match(js,/source\.value=richTextHtml\(editor\.innerHTML\)/);
});
test('lien conservé dans les surfaces répondant et dans les exports',()=>{
 const q=fs.readFileSync(new URL('../questionnaire/app.js',import.meta.url),'utf8');
 const d=fs.readFileSync(new URL('../concepteur/app.js',import.meta.url),'utf8');
 assert.match(q,/<h1>\$\{richTextHtml\(title\)\}<\/h1>/);
 assert.match(q,/<div class="intro">\$\{richTextHtml\(intro\)\}<\/div>/);
 assert.match(q,/<footer class="questionnaire-footer">\$\{richTextHtml\(footer\)\}<\/footer>/);
 assert.match(d,/function wordText\(v=""\)\{return richTextHtml\(v\)\}/);
});
