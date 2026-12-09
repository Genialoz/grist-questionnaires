import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
const modules = ['dashboard','simulation','bibliotheques','referentiels','preremplissage','navigation','portail-structures','dashboard-share'];
for(const moduleName of modules){
  test(`${moduleName}: apparence claire declaree sans changement fonctionnel`,()=>{
    const html=readFileSync(new URL(`../${moduleName}/index.html`,import.meta.url),'utf8');
    assert.match(html, /<meta name="color-scheme" content="light">/);
    assert.match(html, /href="\.\.\/shared\/theme-clair\.css\?v=20261209-422"/);
    assert.equal((html.match(/theme-clair\.css/g)||[]).length,1);
  });
}
test('la palette commune exclut les cases a cocher et respecte les styles metier',()=>{
 const css=readFileSync(new URL('../shared/theme-clair.css',import.meta.url),'utf8');
 assert.match(css, /color-scheme:\s*only light/);
 assert.match(css, /:where\(input:not\(\[type="checkbox"\]\):not\(\[type="radio"\]\), select, textarea\)/);
 assert.doesNotMatch(css,/!important/);
});
