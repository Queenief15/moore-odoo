// Essais du moteur (src/core.js) sur un reporting fictif : node tests/test_core.mjs
// Aucune donnée réelle de client : tests/exemple_reporting.csv est inventé.
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import vm from 'node:vm';
import assert from 'node:assert/strict';

const ici = p => fileURLToPath(new URL(p, import.meta.url));
const ctx = { TextDecoder, Date, Math, JSON, Number, String, Object, Array, Set, RegExp, Error, isNaN };
ctx.globalThis = ctx;
vm.runInNewContext(readFileSync(ici('../src/core.js'), 'utf8'), ctx);
const S = ctx.SlimpayCore;

const brut = readFileSync(ici('exemple_reporting.csv'));
const texte = S.decode(brut);
// les tableaux créés dans le contexte vm n'ont pas le même prototype : comparer leur JSON
const js = x => JSON.parse(JSON.stringify(x));
let n = 0;
const essai = (nom, f) => { f(); n++; console.log('OK  ' + nom); };

essai('lecture du reporting', () => {
  const d = S.parse(texte, {});
  assert.equal(d.tx.length, 9);
  assert.equal(d.merchant, 'exemplesrl');
  assert.equal(d.societe, 'EXEMPLE SRL');
  assert.equal(d.summary.ancien.value, 50000);
  assert.equal(d.summary.nouveau.value, 50158);
});

essai('contrôles tous au vert', () => {
  const d = S.parse(texte, {});
  const pasOk = S.controls(d).filter(c => c.status !== 'ok');
  assert.deepEqual(js(pasOk.map(c => c.label)), []);
});

essai('découpage mensuel et soldes', () => {
  const d = S.parse(texte, {});
  const M = S.months(d).filter(m => m.lines.length);
  assert.deepEqual(js(M.map(m => m.ym)), ['2026-09', '2026-10']);
  assert.deepEqual(js(M.map(m => [m.opening, m.closing])), [[50000, 58104], [58104, 50158]]);
});

essai('libellés et partenaires', () => {
  const d = S.parse(texte, {});
  const par = Object.fromEntries(d.tx.map(t => [t.ligne, t]));
  assert.ok(par['1'].label.startsWith('SLIMPAY ENCAISSEMENT SDD | Debiteur Test Un'));
  assert.ok(par['2'].label.startsWith('SLIMPAY VIREMENT VERS BANQUE'));
  assert.ok(par['3'].label.startsWith('SLIMPAY FRAIS SDD'));
  assert.ok(par['4'].label.startsWith('SLIMPAY FRAIS SCT'));
  assert.equal(par['1'].partner, 'Debiteur Test Un');
  assert.equal(par['2'].partner, '');
  assert.equal(par['3'].partner, '');
});

essai('correspondance débiteur → partenaire Odoo', () => {
  const d = S.parse(texte, { 'debiteur test UN': 'CLIENT UN SRL' });
  const par = Object.fromEntries(d.tx.map(t => [t.ligne, t]));
  assert.equal(par['1'].partner, 'CLIENT UN SRL');
  assert.equal(par['6'].partner, 'CLIENT UN SRL');
  assert.equal(par['5'].partner, 'Debiteur Test Deux');
  assert.ok(par['1'].label.startsWith('SLIMPAY ENCAISSEMENT SDD | CLIENT UN SRL | Debiteur Test Un'));
  S.remap(d, {});
  assert.equal(par['1'].partner, 'Debiteur Test Un');
});

essai('CAMT.053 : relevés, soldes et écritures', () => {
  const d = S.parse(texte, {});
  const xml = S.camt(d, S.months(d), { acctId: 'Slimpay-Exemple Srl', now: new Date('2026-11-02T10:00:00Z') });
  assert.ok(xml.includes('urn:iso:std:iso:20022:tech:xsd:camt.053.001.02'));
  assert.equal((xml.match(/<Stmt>/g) || []).length, 2);
  assert.equal((xml.match(/<Ntry>/g) || []).length, 9);
  assert.ok(xml.includes('<Othr><Id>Slimpay-Exemple Srl</Id>'), 'identifiant du compte');
  for (const t of d.tx) assert.ok(xml.includes('<NtryRef>' + t.txId + '</NtryRef>'), 'référence ' + t.txId);
  const soldes = [...xml.matchAll(/<Cd>(OPBD|CLBD)<\/Cd><\/CdOrPrtry><\/Tp><Amt Ccy="EUR">([\d.]+)<\/Amt>/g)].map(m => m[1] + ' ' + m[2]);
  assert.deepEqual(soldes, ['OPBD 500.00', 'CLBD 581.04', 'OPBD 581.04', 'CLBD 501.58']);
  assert.equal(xml, S.camt(d, S.months(d), { acctId: 'Slimpay-Exemple Srl', now: new Date('2026-11-02T10:00:00Z') }), 'résultat stable');
});

essai('CSV de secours', () => {
  const d = S.parse(texte, {});
  const lignes = S.csv(S.months(d)).trim().split('\r\n');
  assert.equal(lignes.length, 10);
  assert.ok(lignes[0].startsWith('Date;Libellé;Partenaire;Montant'));
});

essai('reporting qui ne réconcilie pas : erreur bloquante', () => {
  const faux = texte.replace('"Nouveau solde";;;"2026-10-31";;"501.58"', '"Nouveau solde";;;"2026-10-31";;"501.59"');
  const C = S.controls(S.parse(faux, {}));
  assert.ok(C.some(c => c.status === 'err' && c.label.startsWith('Ancien solde')));
});

essai('fichier qui n\'est pas un reporting Slimpay', () => {
  assert.throws(() => S.parse('a;b;c\n1;2;3\n', {}), /reporting Slimpay/);
});

console.log('\n' + n + ' essais réussis');
