/* ==== SlimpayCore — lecture du reporting Slimpay, contrôles, export CAMT.053 / CSV ==== */
(function (root) {
  'use strict';

  // Codes opération connus du reporting Slimpay (constatés sur les relevés)
  const KNOWN = {
    'SDD':     { cat: 'enc',   tag: 'SLIMPAY ENCAISSEMENT SDD',     txt: 'Encaissement prélèvement SEPA' },
    'SCT':     { cat: 'vir',   tag: 'SLIMPAY VIREMENT VERS BANQUE', txt: 'Virement Slimpay vers la banque' },
    'FEE-SDD': { cat: 'frais', tag: 'SLIMPAY FRAIS SDD',            txt: 'Frais de prélèvement' },
    'FEE-SCT': { cat: 'frais', tag: 'SLIMPAY FRAIS SCT',            txt: 'Frais de virement' }
  };
  const CATS = { enc: 'Encaissements (SDD)', vir: 'Virements vers banque (SCT)', frais: 'Frais Slimpay', autre: 'Autres opérations' };

  // ---------- utilitaires ----------
  function decode(buf) {
    const bytes = new Uint8Array(buf);
    try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes).replace(/^﻿/, ''); }
    catch (e) { return new TextDecoder('windows-1252').decode(bytes); }
  }
  function norm(s) {
    return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
  }
  function parseCsv(text) {
    const first = text.split(/\r?\n/, 1)[0] || '';
    const delim = (first.split(';').length >= first.split(',').length) ? ';' : ',';
    const rows = []; let row = []; let cell = ''; let q = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (q) {
        if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; }
        else cell += c;
      } else if (c === '"') q = true;
      else if (c === delim) { row.push(cell); cell = ''; }
      else if (c === '\n' || c === '\r') {
        if (c === '\r' && text[i + 1] === '\n') i++;
        row.push(cell); rows.push(row); row = []; cell = '';
      } else cell += c;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows;
  }
  // montant -> centimes (entier), null si vide
  function cents(s) {
    let t = String(s == null ? '' : s).replace(/[\s ]/g, '');
    if (t === '') return null;
    const lc = t.lastIndexOf(','), ld = t.lastIndexOf('.');
    if (lc > -1 && ld > -1) { t = lc > ld ? t.replace(/\./g, '').replace(',', '.') : t.replace(/,/g, ''); }
    else if (lc > -1) t = t.replace(',', '.');
    if (!/^-?\d+(\.\d+)?$/.test(t)) return NaN;
    return Math.round(Number(t) * 100);
  }
  function fmt(c, sep) { // centimes -> "1234.56" (sep '.') ou "1.234,56" (sep ',')
    if (c == null || isNaN(c)) return '';
    const neg = c < 0; const a = Math.abs(c);
    const ent = String(Math.floor(a / 100)); const dec = String(a % 100).padStart(2, '0');
    if (sep === ',') return (neg ? '-' : '') + ent.replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + dec;
    return (neg ? '-' : '') + ent + '.' + dec;
  }
  function isoDate(s) {
    const t = String(s || '').trim();
    let m = t.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return m[1] + '-' + m[2] + '-' + m[3];
    m = t.match(/^(\d{2})[\/.](\d{2})[\/.](\d{4})/); if (m) return m[3] + '-' + m[2] + '-' + m[1];
    return '';
  }
  function addDays(iso, n) {
    const d = new Date(iso + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10);
  }
  function monthEnd(ym) { const [y, m] = ym.split('-').map(Number); return new Date(Date.UTC(y, m, 0)).toISOString().slice(0, 10); }
  function nextYm(ym) { let [y, m] = ym.split('-').map(Number); m++; if (m > 12) { m = 1; y++; } return y + '-' + String(m).padStart(2, '0'); }
  function clean(s) { const t = String(s == null ? '' : s).trim(); return /^n\/?a$/i.test(t) ? '' : t; }
  function xml(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function cut(s, n) { s = String(s); return s.length > n ? s.slice(0, n) : s; }

  // ---------- lecture du reporting ----------
  const SUMMARY = {
    'ancien solde': 'ancien', 'total': 'total', 'nouveau solde': 'nouveau',
    'virements/remboursements en cours': 'encoursVir', 'frais en cours': 'encoursFrais',
    'pied de compte': 'pied', 'fonds disponibles': 'dispo'
  };

  function parse(text, map) {
    const rows = parseCsv(text);
    const hIdx = rows.findIndex(r => r.some(c => norm(c) === 'transactionid') && r.some(c => norm(c) === 'codeop'));
    if (hIdx < 0) throw new Error("Ce fichier ne ressemble pas à un reporting Slimpay (colonnes TransactionID / CodeOP introuvables).");
    const col = {}; rows[hIdx].forEach((c, i) => { const k = norm(c); if (k && !(k in col)) col[k] = i; });
    const need = ['ligne', 'dateexecution', 'transactionid', 'referenceclient', 'nomdebiteur', 'codeop', 'datevaleur', 'creditvaleur', 'debitvaleur', 'libelle'];
    const miss = need.filter(k => !(k in col));
    if (miss.length) throw new Error('Colonnes manquantes dans le reporting : ' + miss.join(', '));
    const g = (r, k) => (k in col && r[col[k]] != null) ? String(r[col[k]]).trim() : '';

    const out = { meta: {}, tx: [], summary: {}, unknownRows: [] };
    for (let i = hIdx + 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r.some(c => String(c).trim() !== '')) continue;
      const txId = g(r, 'transactionid'), code = g(r, 'codeop').toUpperCase();
      const lab = norm(g(r, 'nomdebiteur'));
      if (txId && code) {
        const credit = cents(g(r, 'creditvaleur')), debit = cents(g(r, 'debitvaleur'));
        out.tx.push({
          row: i + 1, ligne: g(r, 'ligne'), dateExec: isoDate(g(r, 'dateexecution')), dateVal: isoDate(g(r, 'datevaleur')),
          txId, refClient: g(r, 'referenceclient'), nom: g(r, 'nomdebiteur'), code,
          montant: cents(g(r, 'montant')), credit, debit,
          libelle: clean(g(r, 'libelle')), refFacture: clean(g(r, 'referencefacture')), origTx: clean(g(r, 'originaltransactionid')),
          amount: (credit || 0) - (debit || 0)
        });
      } else if (/^\d+$/.test(String(r[0] || '').trim()) && !txId) {
        out.meta = { count: Number(String(r[0]).trim()), dateRapport: isoDate(r[1]), societe: String(r[3] || '').trim() };
      } else if (lab in SUMMARY) {
        const c = cents(g(r, 'creditvaleur')), d = cents(g(r, 'debitvaleur'));
        out.summary[SUMMARY[lab]] = { date: isoDate(g(r, 'datevaleur')), credit: c, debit: d, montant: cents(g(r, 'montant')), value: (c != null ? c : d) };
      } else {
        out.unknownRows.push(i + 1);
      }
    }
    const fees = out.tx.filter(t => /^FEE/.test(t.code) && t.refClient);
    out.merchant = (fees[0] || out.tx.find(t => t.code === 'SCT') || {}).refClient || 'slimpay';
    out.societe = out.meta.societe || ((out.tx.find(t => t.code === 'SCT') || {}).nom) || '';
    out.partnerMap = normMap(map);
    out.tx.forEach(t => enrich(t, out));
    return out;
  }

  function normMap(map) { const m = {}; Object.keys(map || {}).forEach(k => { if (String(map[k] || '').trim()) m[norm(k)] = String(map[k]).trim(); }); return m; }
  function remap(d, map) { d.partnerMap = normMap(map); d.tx.forEach(t => enrich(t, d)); }
  // débiteurs (tiers) présents dans le fichier
  function debtors(d) {
    const res = {}; d.tx.filter(t => (t.cat === 'enc' || t.cat === 'autre') && t.nom && t.nom !== d.societe).forEach(t => {
      const k = norm(t.nom); const r = res[k] || (res[k] = { nom: t.nom, refs: new Set(), n: 0, sum: 0 }); r.n++; r.sum += t.amount; if (t.refClient) r.refs.add(t.refClient); });
    return Object.values(res).map(r => ({ nom: r.nom, refs: [...r.refs], n: r.n, sum: r.sum }));
  }
  function enrich(t, d) {
    const k = KNOWN[t.code];
    t.known = !!k;
    t.cat = k ? k.cat : (/^FEE/.test(t.code) ? 'frais' : 'autre');
    const tag = k ? k.tag : (t.cat === 'frais' ? 'SLIMPAY FRAIS ' + t.code.replace(/^FEE-?/, '') : 'SLIMPAY ' + t.code);
    const tiers = (t.cat === 'enc' || t.cat === 'autre') && t.nom && t.nom !== d.societe;
    // correspondance débiteur Slimpay -> partenaire Odoo (saisie dans l'outil, mémorisée par marchand)
    t.mapped = tiers ? ((d.partnerMap || {})[norm(t.nom)] || '').trim() : '';
    const parts = [tag];
    if (t.mapped) parts.push(t.mapped);
    if (tiers) parts.push(t.nom);
    if (t.libelle) parts.push(t.libelle);
    if (t.cat === 'enc' || t.cat === 'autre') { if (t.refClient && t.refClient !== d.merchant) parts.push(t.refClient); }
    if (t.refFacture && t.refFacture !== t.libelle) parts.push(t.refFacture);
    t.label = cut(parts.join(' | '), 140);
    t.partner = tiers ? (t.mapped || t.nom) : '';
    t.info = cut(['Slimpay ' + t.code, t.libelle, t.refClient && ('réf. client ' + t.refClient), t.refFacture && ('réf. facture ' + t.refFacture),
      t.origTx && ('transaction d\'origine ' + t.origTx), 'ligne ' + t.ligne, 'date valeur ' + t.dateVal].filter(Boolean).join(' | '), 500);
  }

  // ---------- contrôles ----------
  function controls(d) {
    const C = []; const add = (status, label, detail) => C.push({ status, label, detail: detail || '' });
    const s = d.summary; const sumC = d.tx.reduce((a, t) => a + (t.credit || 0), 0); const sumD = d.tx.reduce((a, t) => a + (t.debit || 0), 0);
    if (d.meta.count != null) add(d.meta.count === d.tx.length ? 'ok' : 'err', 'Nombre de lignes', d.tx.length + ' lues / ' + d.meta.count + ' annoncées par Slimpay');
    else add('warn', 'Nombre de lignes', d.tx.length + ' lues (pas de compteur en en-tête)');
    if (s.total) {
      add(s.total.credit === sumC ? 'ok' : 'err', 'Total des crédits', fmt(sumC, ',') + ' € / ligne TOTAL ' + fmt(s.total.credit, ',') + ' €');
      add(s.total.debit === sumD ? 'ok' : 'err', 'Total des débits', fmt(sumD, ',') + ' € / ligne TOTAL ' + fmt(s.total.debit, ',') + ' €');
    } else add('err', 'Ligne TOTAL', 'absente du fichier');
    if (s.ancien && s.nouveau) {
      const calc = s.ancien.value + sumC - sumD;
      add(calc === s.nouveau.value ? 'ok' : 'err', 'Ancien solde + crédits − débits = nouveau solde',
        fmt(s.ancien.value, ',') + ' + ' + fmt(sumC, ',') + ' − ' + fmt(sumD, ',') + ' = ' + fmt(calc, ',') + ' € / Slimpay ' + fmt(s.nouveau.value, ',') + ' €');
    } else add('err', 'Soldes', 'ancien ou nouveau solde absent du fichier');
    const seen = {}, dup = [];
    d.tx.forEach(t => { if (seen[t.txId]) dup.push(t.txId); seen[t.txId] = 1; });
    add(dup.length ? 'err' : 'ok', 'Identifiants de transaction uniques', dup.length ? 'doublons : ' + dup.join(', ') : d.tx.length + ' identifiants distincts');
    const bad = d.tx.filter(t => isNaN(t.credit) || isNaN(t.debit) || (!!t.credit === !!t.debit) || !t.dateExec);
    add(bad.length ? 'err' : 'ok', 'Une date et un seul montant (crédit ou débit) par ligne', bad.length ? 'lignes ' + bad.map(t => t.ligne).join(', ') : 'conforme');
    const long = d.tx.filter(t => t.txId.length > 35);
    if (long.length) add('warn', 'Identifiants > 35 caractères', 'tronqués dans le CAMT : lignes ' + long.map(t => t.ligne).join(', '));
    const mm = d.tx.filter(t => t.code === 'SDD' && t.montant != null && t.montant !== t.credit);
    if (mm.length) add('warn', 'Montant SDD ≠ crédit valeur', 'lignes ' + mm.map(t => t.ligne).join(', '));
    const unk = [...new Set(d.tx.filter(t => !t.known).map(t => t.code))];
    add(unk.length ? 'warn' : 'ok', 'Codes opération reconnus', unk.length
      ? 'code(s) non standard : ' + unk.join(', ') + ' — repris dans le relevé, à traiter manuellement dans Odoo'
      : [...new Set(d.tx.map(t => t.code))].join(', '));
    if (s.ancien && s.nouveau) {
      const out = d.tx.filter(t => !(t.dateExec > s.ancien.date && t.dateExec <= s.nouveau.date));
      add(out.length ? 'warn' : 'ok', 'Dates dans la période du reporting', out.length ? 'hors période : lignes ' + out.map(t => t.ligne).join(', ') : s.ancien.date + ' → ' + s.nouveau.date);
    }
    if (d.unknownRows.length) add('warn', 'Lignes non reconnues', 'lignes du fichier ' + d.unknownRows.join(', ') + ' ignorées');
    const ev = (s.encoursVir && s.encoursVir.value) || 0, ef = (s.encoursFrais && s.encoursFrais.value) || 0;
    add(ev || ef ? 'warn' : 'ok', 'Opérations en cours', (ev || ef)
      ? 'virements/remboursements ' + fmt(ev, ',') + ' € et frais ' + fmt(ef, ',') + ' € en cours : non repris, ils viendront dans un relevé suivant'
      : 'aucune');
    return C;
  }

  // ---------- découpage mensuel ----------
  function months(d) {
    const s = d.summary;
    const txs = d.tx.slice().sort((a, b) => a.dateExec < b.dateExec ? -1 : a.dateExec > b.dateExec ? 1 : (Number(a.ligne) - Number(b.ligne)));
    const dates = txs.map(t => t.dateExec).filter(Boolean);
    const pStart = s.ancien && s.ancien.date ? addDays(s.ancien.date, 1) : (dates[0] || '');
    const pEnd = s.nouveau && s.nouveau.date ? s.nouveau.date : (dates[dates.length - 1] || '');
    if (!pStart || !pEnd) return [];
    let bal = s.ancien ? s.ancien.value : 0; const res = [];
    for (let ym = pStart.slice(0, 7); ym <= pEnd.slice(0, 7); ym = nextYm(ym)) {
      const lines = txs.filter(t => t.dateExec.slice(0, 7) === ym);
      const from = (ym + '-01' < pStart) ? pStart : ym + '-01';
      const to = monthEnd(ym) > pEnd ? pEnd : monthEnd(ym);
      const tot = { enc: 0, vir: 0, frais: 0, autre: 0 }; lines.forEach(t => { tot[t.cat] += t.amount; });
      const net = lines.reduce((a, t) => a + t.amount, 0);
      res.push({ ym, from, to, lines, opening: bal, closing: bal + net, net, tot,
        credits: lines.reduce((a, t) => a + (t.credit || 0), 0), debits: lines.reduce((a, t) => a + (t.debit || 0), 0) });
      bal += net;
    }
    return res;
  }

  // ---------- CAMT.053.001.02 ----------
  function bal(code, amount, date, ccy) {
    return '<Bal><Tp><CdOrPrtry><Cd>' + code + '</Cd></CdOrPrtry></Tp><Amt Ccy="' + ccy + '">' + fmt(Math.abs(amount)) + '</Amt><CdtDbtInd>'
      + (amount < 0 ? 'DBIT' : 'CRDT') + '</CdtDbtInd><Dt><Dt>' + date + '</Dt></Dt></Bal>';
  }
  function camt(d, monthList, opt) {
    const ccy = opt.ccy || 'EUR'; const now = opt.now || new Date();
    const pad = n => String(n).padStart(2, '0');
    const stamp = now.getFullYear() + '-' + pad(now.getMonth() + 1) + '-' + pad(now.getDate()) + 'T' + pad(now.getHours()) + ':' + pad(now.getMinutes()) + ':' + pad(now.getSeconds());
    const acct = cut(opt.acctId, 34);
    const L = [];
    L.push('<?xml version="1.0" encoding="UTF-8"?>');
    L.push('<Document xmlns="urn:iso:std:iso:20022:tech:xsd:camt.053.001.02" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">');
    L.push('<BkToCstmrStmt>');
    L.push('<GrpHdr><MsgId>' + xml(cut(acct + '-' + stamp.replace(/\D/g, ''), 35)) + '</MsgId><CreDtTm>' + stamp + '</CreDtTm>'
      + '<AddtlInf>' + xml(cut('Converti depuis le reporting Slimpay du ' + (d.meta.dateRapport || '') + ' - ' + (d.societe || ''), 500)) + '</AddtlInf></GrpHdr>');
    monthList.filter(m => m.lines.length).forEach(m => {
      L.push('<Stmt>');
      L.push('<Id>' + xml(cut(acct, 27) + '-' + m.ym) + '</Id><CreDtTm>' + stamp + '</CreDtTm>');
      L.push('<FrToDt><FrDtTm>' + m.from + 'T00:00:00</FrDtTm><ToDtTm>' + m.to + 'T23:59:59</ToDtTm></FrToDt>');
      L.push('<Acct><Id><Othr><Id>' + xml(acct) + '</Id></Othr></Id><Ccy>' + ccy + '</Ccy><Nm>' + xml(cut('Slimpay ' + (d.societe || d.merchant), 70))
        + '</Nm><Svcr><FinInstnId><Nm>SLIMPAY</Nm></FinInstnId></Svcr></Acct>');
      L.push(bal('OPBD', m.opening, addDays(m.from, -1), ccy));
      L.push(bal('CLBD', m.closing, m.to, ccy));
      const cr = m.lines.filter(t => t.amount > 0), db = m.lines.filter(t => t.amount < 0);
      L.push('<TxsSummry><TtlNtries><NbOfNtries>' + m.lines.length + '</NbOfNtries><Sum>' + fmt(m.credits + m.debits) + '</Sum><TtlNetNtryAmt>'
        + fmt(Math.abs(m.net)) + '</TtlNetNtryAmt><CdtDbtInd>' + (m.net < 0 ? 'DBIT' : 'CRDT') + '</CdtDbtInd></TtlNtries>'
        + '<TtlCdtNtries><NbOfNtries>' + cr.length + '</NbOfNtries><Sum>' + fmt(m.credits) + '</Sum></TtlCdtNtries>'
        + '<TtlDbtNtries><NbOfNtries>' + db.length + '</NbOfNtries><Sum>' + fmt(m.debits) + '</Sum></TtlDbtNtries></TxsSummry>');
      m.lines.forEach(t => {
        const ref = xml(cut(t.txId, 35)); const crdt = t.amount > 0;
        let party = '';
        if (t.partner) party = '<RltdPties>' + (crdt ? '<Dbtr><Nm>' + xml(cut(t.partner, 140)) + '</Nm></Dbtr>' : '<Cdtr><Nm>' + xml(cut(t.partner, 140)) + '</Nm></Cdtr>') + '</RltdPties>';
        const e2e = (t.cat === 'enc' && (t.refFacture || t.libelle)) ? (t.refFacture || t.libelle) : t.txId;
        L.push('<Ntry><NtryRef>' + ref + '</NtryRef><Amt Ccy="' + ccy + '">' + fmt(Math.abs(t.amount)) + '</Amt><CdtDbtInd>' + (crdt ? 'CRDT' : 'DBIT')
          + '</CdtDbtInd><Sts>BOOK</Sts><BookgDt><Dt>' + t.dateExec + '</Dt></BookgDt><ValDt><Dt>' + (t.dateVal || t.dateExec) + '</Dt></ValDt>'
          + '<AcctSvcrRef>' + ref + '</AcctSvcrRef><BkTxCd><Prtry><Cd>' + xml(cut(t.code, 35)) + '</Cd><Issr>SLIMPAY</Issr></Prtry></BkTxCd>'
          + '<NtryDtls><TxDtls><Refs><AcctSvcrRef>' + ref + '</AcctSvcrRef><EndToEndId>' + xml(cut(e2e, 35)) + '</EndToEndId></Refs>'
          + '<AmtDtls><TxAmt><Amt Ccy="' + ccy + '">' + fmt(Math.abs(t.amount)) + '</Amt></TxAmt></AmtDtls>'
          + party + '<RmtInf><Ustrd>' + xml(t.label) + '</Ustrd></RmtInf><AddtlTxInf>' + xml(t.info) + '</AddtlTxInf></TxDtls></NtryDtls>'
          + '<AddtlNtryInf>' + xml(t.label) + '</AddtlNtryInf></Ntry>');
      });
      L.push('</Stmt>');
    });
    L.push('</BkToCstmrStmt>');
    L.push('</Document>');
    return L.join('\n') + '\n';
  }

  // ---------- CSV de secours (import CSV Odoo, colonnes à mapper) ----------
  function csv(monthList) {
    const q = v => { const s = String(v == null ? '' : v); return /[;"\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
    const L = ['Date;Libellé;Partenaire;Montant;Référence;Date valeur;Code Slimpay'];
    monthList.forEach(m => m.lines.forEach(t => L.push([t.dateExec, t.label, t.partner, fmt(t.amount), t.txId, t.dateVal, t.code].map(q).join(';'))));
    return L.join('\r\n') + '\r\n';
  }

  root.SlimpayCore = { decode, parse, remap, debtors, norm, controls, months, camt, csv, fmt, cents, KNOWN, CATS };
})(typeof window !== 'undefined' ? window : globalThis);
