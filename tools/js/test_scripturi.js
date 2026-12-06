// Testele scripturilor JavaScript din VBA (BrowserLogica.bas), generate de LibreOffice in dosarul dat
// (tools/test_scripturi_js.py le genereaza si porneste acest fisier):
//   1. sintaxa fiecarui script (asa cum il trimite robotul prin WebDriver execute/async);
//   2. scripturile fetch, cu un fetch simulat (raspunsuri ServiceNow inventate, fara retea);
//   3. Propose Solution pe o pagina ServiceNow simulata cu jsdom: butoane in shadow DOM, fereastra
//      (now-modal, role=dialog), un Submit "capcana" in afara ferestrei, alt tichet deschis etc.;
//   4. diagnosticul de aprobare (v3.75, doar citire): API-ul si pagina cu Initiate Approval, fara Request Approval;
//   5. aprobarea (v3.78): starea din API si fereastra Initiate Approval din Configurable Workspace (shadow DOM, pagini);
//   6. Mark as Awaiting Info (v4.10; v4.09 Request Info), comanda PT blocata: butonul, fereastra optionala, textul
//      obligatoriu, alt tichet.
// O data: cd tools/js && npm ci
'use strict';
const fs = require('fs');
const path = require('path');

let JSDOM;
try {
  ({ JSDOM } = require('jsdom'));
} catch (e) {
  console.log('ESUAT jsdom lipseste: ruleaza o data  cd tools/js && npm ci');
  process.exit(1);
}

const dir = process.argv[2];
let rau = 0;
function verifica(nume, ok, info) {
  console.log((ok ? 'OK    ' : 'ESUAT ') + nume + (ok ? '' : '  -> ' + info));
  if (!ok) rau++;
}
function citeste(nume) {
  return fs.readFileSync(path.join(dir, nume), 'utf8').trim();
}

// ---------------------------------------------------------------- 1. sintaxa
const fisiere = fs.readdirSync(dir).filter((f) => f.endsWith('.js')).sort();
verifica('scripturi generate din VBA', fisiere.length >= 8, 'doar ' + fisiere.length);
for (const f of fisiere) {
  try {
    new Function(citeste(f));
    verifica('sintaxa ' + f, true);
  } catch (e) {
    verifica('sintaxa ' + f, false, e.message);
  }
}

// Ruleaza scriptul ca WebDriver execute/async: ultimul argument e callback-ul. Ceas simulat (fiecare
// Date.now() = +1 s) si setTimeout imediat, ca asteptarile de 20-30 s sa treaca in milisecunde.
function ruleaza(js, w) {
  return new Promise((gata) => {
    let t = 0;
    w.Date.now = () => (t += 1000);
    w.setTimeout = (f) => setImmediate(f);
    const limita = setTimeout(() => gata('TIMEOUT (scriptul nu a chemat callback-ul)'), 5000);
    let chemat = 0;
    const f = w.eval('(function(){' + js + '\n})');
    f((r) => {
      chemat++;
      if (chemat === 1) {
        clearTimeout(limita);
        setImmediate(() => gata(chemat > 1 ? 'CALLBACK DE ' + chemat + ' ORI' : String(r)));
      }
    });
  });
}

// ---------------------------------------------------------------- 2. fetch simulat
function fereastraFetch(raspunsuri) {
  const w = new JSDOM('<!doctype html><body></body>', { runScripts: 'outside-only', url: 'https://snow.example/now/cwf/agent/home' }).window;
  w.g_ck = 'token-test';
  w.cereri = [];
  w.fetch = (url, opt) => {
    w.cereri.push({ url, opt: opt || {} });
    const r = raspunsuri(url, opt || {});
    return Promise.resolve({
      ok: r.status >= 200 && r.status < 300,
      status: r.status,
      statusText: r.status === 200 ? 'OK' : 'Unauthorized',
      headers: { get: (h) => (r.headers || { 'X-Total-Count': '7' })[h] ?? null },
      json: () => Promise.resolve(r.json),
      arrayBuffer: () => Promise.resolve(new Uint8Array([80, 75, 3, 4]).buffer),
    });
  };
  return w;
}
const val = (v, d) => ({ value: v, display_value: d === undefined ? v : d });

async function testeFetch() {
  let w = fereastraFetch(() => ({ status: 200, json: { result: [
    { sys_id: val('a'.repeat(32)), number: val('AFC0000001'), u_primary_attachment: val('b'.repeat(32), 'Template.xlsx'),
      opened_at: val('2026-11-18 08:00:00'), short_description: val('Titlu\tcu tab'), state: val('10', 'Open'),
      internal_user: val('u9', 'Utilizator Intern'), resolved_at: val('') },
    { sys_id: val('c'.repeat(32)), number: val('AFC0000002'), opened_at: val('2026-11-18 09:00:00'), state: val('10', 'Open') },
  ] } }));
  let r = (await ruleaza(citeste('ScriptPrimulTichet.js'), w)).split('\t');
  verifica('PrimulTichet: OK, sys_id, numar, atasament, 7 tichete, tab-ul din titlu scos, Internal User, nerezolvat',
    r[0] === 'OK' && r[1] === 'a'.repeat(32) && r[2] === 'AFC0000001' && r[3] === 'b'.repeat(32) && r[4] === 'Template.xlsx' &&
    r[6] === 'Titlu cu tab' && r[7] === '7' && r[8].includes('AFC0000002') && r[9] === '' && r[10] === 'Utilizator Intern' &&
    r[11] === '' && r.length === 12, JSON.stringify(r));
  verifica('PrimulTichet (v3.78): cere internal_user si resolved_at',
    new URL(w.cereri[0].url, w.location.href).searchParams.get('sysparm_fields').endsWith(',state,internal_user,resolved_at'), w.cereri[0].url);
  // v3.78: primul tichet a fost rezolvat si redeschis (resolved_at completat): il sare si il spune
  w = fereastraFetch(() => ({ status: 200, json: { result: [
    { sys_id: val('a'.repeat(32)), number: val('AFC0000001'), state: val('10', 'Open'), resolved_at: val('2026-11-19 11:50:57') },
    { sys_id: val('c'.repeat(32)), number: val('AFC0000002'), state: val('10', 'Open'), resolved_at: val('') },
  ] } }));
  r = (await ruleaza(citeste('ScriptPrimulTichet.js'), w)).split('\t');
  verifica('PrimulTichet (v3.78): sare tichetul redeschis, il ia pe urmatorul si il numeste pe cel sarit',
    r[0] === 'OK' && r[2] === 'AFC0000002' && r[9] === '' && r[11] === 'AFC0000001' && r.length === 12, JSON.stringify(r));
  w = fereastraFetch(() => ({ status: 200, json: { result: [
    { sys_id: val('a'.repeat(32)), number: val('AFC0000001'), state: val('10', 'Open'), resolved_at: val('2026-11-19 11:50:57') },
  ] } }));
  r = (await ruleaza(citeste('ScriptPrimulTichet.js'), w)).split('\t');
  verifica('PrimulTichet (v3.78): doar tichete redeschise -> il da pe primul, cu resolved_at (robotul il sare)',
    r[0] === 'OK' && r[2] === 'AFC0000001' && r[9] === '2026-11-19 11:50:57' && r[11] === 'AFC0000001', JSON.stringify(r));
  w = fereastraFetch(() => ({ status: 200, json: { result: [
    { sys_id: val('a'.repeat(32)), number: val('AFC0000001'), u_primary_attachment: val('b'.repeat(32), 'Template.xlsx'),
      opened_at: val('2026-11-18 08:00:00'), short_description: val('Titlu'), state: val('10', 'Open') } ] } }));
  r = (await ruleaza(citeste('ScriptPrimulTichet.js'), w)).split('\t');
  verifica('PrimulTichet: trimite X-UserToken', w.cereri[0].opt.headers['X-UserToken'] === 'token-test', JSON.stringify(w.cereri[0].opt));

  w = fereastraFetch(() => ({ status: 200, json: { result: [] } }));
  r = await ruleaza(citeste('ScriptPrimulTichet.js'), w);
  verifica('PrimulTichet: niciun tichet -> NIMIC', r.startsWith('NIMIC'), r);

  w = fereastraFetch(() => ({ status: 401, json: {} }));
  r = await ruleaza(citeste('ScriptPrimulTichet.js'), w);
  verifica('PrimulTichet: 401 -> EROARE<TAB>401', r.startsWith('EROARE\t401'), r);

  const pagina = citeste('ScriptPaginaTicheteOpen.js');
  w = fereastraFetch(() => ({ status: 200, headers: { Link: '<https://snow.example/page>; rel="next"' },
    json: { result: [{ number: 'AFC0000201' }, { number: 'AFC0000202' }] } }));
  r = await ruleaza(pagina, w);
  verifica('Lista Open: numerele raman in ordine, Link next continua o pagina partiala',
    r === 'OK\tURM\tAFC0000201, AFC0000202', r);
  const query = new URL(w.cereri[0].url, w.location.href).searchParams;
  verifica('Lista Open: doar ale mele, active, Open, sortare stabila si offset',
    query.get('sysparm_query') === 'active=true^assigned_to=javascript:gs.getUserID()^state=10^ORDERBYopened_at^ORDERBYsys_id' &&
    query.get('sysparm_fields') === 'number' && query.get('sysparm_limit') === '200' && query.get('sysparm_offset') === '200',
    w.cereri[0].url);
  verifica('Lista Open: trimite X-UserToken', w.cereri[0].opt.headers['X-UserToken'] === 'token-test', w.cereri[0].opt);

  w = fereastraFetch(() => ({ status: 200, headers: { 'X-Total-Count': '401' }, json: { result: [] } }));
  r = await ruleaza(pagina, w);
  verifica('Lista Open: pagina fara randuri vizibile, dar mai exista o pagina', r === 'OK\tURM\t', r);
  w = fereastraFetch(() => ({ status: 200, headers: {}, json: { result: [] } }));
  r = await ruleaza(pagina, w);
  verifica('Lista Open: pagina goala fara alte pagini', r === 'OK\tGATA\t', r);
  w = fereastraFetch(() => ({ status: 401, json: {} }));
  r = await ruleaza(pagina, w);
  verifica('Lista Open: 401 devine eroare de incarcare', r.startsWith('EROARE\t401'), r);

  w = fereastraFetch(() => ({ status: 200, json: { result: {
    service_offering: val('x', 'Credit Note Creation'), invoice_numbers: val(''), u_credit_note_numbers: val(''), state: val('10') } } }));
  r = (await ruleaza(citeste('ScriptCampuriTichet.js'), w)).split('\t');
  verifica('CampuriTichet: service offering + doar campurile credit/invoice',
    r[0] === 'OK' && r[1] === 'Credit Note Creation' && r[2] === 'invoice_numbers,u_credit_note_numbers', JSON.stringify(r));

  w = fereastraFetch(() => ({ status: 200, json: { result: { state: '6' } } }));
  r = await ruleaza(citeste('ScriptActualizeaza.js'), w);
  const c = w.cereri[0];
  let corpOk = false;
  try { corpOk = JSON.parse(c.opt.body).state === '6'; } catch (e) { /* corp invalid */ }
  verifica('Actualizeaza: PATCH, corp JSON valid, intoarce state', r === 'OK\t6' && c.opt.method === 'PATCH' && corpOk, r + ' ' + c.opt.body);

  w = fereastraFetch(() => ({ status: 200, json: { result: { state: '6' } } }));
  r = await ruleaza(citeste('ScriptStareTichet.js'), w);
  verifica('StareTichet: OK<TAB>6', r === 'OK\t6', r);

  // v3.79: numerele deja completate pe tichet (Sales Order / Invoice / Credit Note Numbers)
  w = fereastraFetch(() => ({ status: 200, json: { result: {
    invoice_numbers: val(''), sales_order_numbers: val('4500000001\n4500000002', '4500000001\n4500000002'),
    u_credit_note_numbers: val(''), invoice_number_required: val('true'), number: val('AFC0000001'),
    state: val('10', 'Open') } } }));
  r = await ruleaza(citeste('ScriptNumereTichet.js'), w);
  verifica('NumereTichet: doar campurile cu numere completate, fara tab/rand nou', r === 'OK\tsales_order_numbers=4500000001 4500000002', r);
  w = fereastraFetch(() => ({ status: 200, json: { result: { invoice_numbers: val(''), credit_note_numbers: val('') } } }));
  r = await ruleaza(citeste('ScriptNumereTichet.js'), w);
  verifica('NumereTichet: niciun numar -> OK<TAB>(gol)', r === 'OK\t', r);
  w = fereastraFetch(() => ({ status: 403, json: {} }));
  r = await ruleaza(citeste('ScriptNumereTichet.js'), w);
  verifica('NumereTichet: 403 -> EROARE', r.startsWith('EROARE\t403'), r);

  // v3.85: Intercompany_EP1 - Description-ul (text sau HTML) si campurile de atasament ale formularelor
  w = fereastraFetch(() => ({ status: 200, json: { result: {
    u_primary_attachment: val('a'.repeat(32), 'Form A.xlsx'), u_secondary_attachment: val('b'.repeat(32), 'Form|B=x.xlsx'),
    u_tertiary_attachment: val('', ''), attachment_count: val('3'), number: val('AFC0000001'),
    description: val('•\tPO8700000154 SLA TEST 2026\r\n• PO8700000155 SLA TEST 2026\r\n\r\nCustomer number: 36000001') } } }));
  r = (await ruleaza(citeste('ScriptDescriereAtasamente.js'), w)).split('\t');
  verifica('DescriereAtasamente: campurile cu sys_id (fara | = in nume), description cu \\n, fara TAB',
    r.length === 3 && r[0] === 'OK' &&
    r[1] === 'u_primary_attachment=' + 'a'.repeat(32) + '=Form A.xlsx|u_secondary_attachment=' + 'b'.repeat(32) + '=Form B x.xlsx' &&
    r[2] === '• PO8700000154 SLA TEST 2026\n• PO8700000155 SLA TEST 2026\n\nCustomer number: 36000001', JSON.stringify(r));
  w = fereastraFetch(() => ({ status: 200, json: { result: {
    description: val('<p>PO8700000154 SLA A&amp;B</p><ul><li>PO8700000155 SLA C</li></ul>Customer number:<br>36000001') } } }));
  r = (await ruleaza(citeste('ScriptDescriereAtasamente.js'), w)).split('\t');
  verifica('DescriereAtasamente: HTML -> text pe randuri, fara atasamente',
    r[0] === 'OK' && r[1] === '' && r[2] === 'PO8700000154 SLA A&B\n- PO8700000155 SLA C\nCustomer number:\n36000001', JSON.stringify(r));
  w = fereastraFetch(() => ({ status: 404, json: {} }));
  r = await ruleaza(citeste('ScriptDescriereAtasamente.js'), w);
  verifica('DescriereAtasamente: 404 -> EROARE', r.startsWith('EROARE\t404'), r);

  // v3.79 (N3): valoarea campului numerelor, ca inchiderea reluata sa nu repete comentariul
  w = fereastraFetch(() => ({ status: 200, json: { result: { invoice_numbers: '300529457\n300529458' } } }));
  r = await ruleaza(citeste('ScriptValoareCamp.js'), w);
  verifica('ValoareCamp: OK<TAB>valoarea, cerere doar pentru acel camp',
    r === 'OK\t300529457\n300529458' && /sysparm_fields=invoice_numbers/.test(w.cereri[0].url), r + ' ' + w.cereri[0].url);
  w = fereastraFetch(() => ({ status: 200, json: { result: {} } }));
  r = await ruleaza(citeste('ScriptValoareCamp.js'), w);
  verifica('ValoareCamp: camp lipsa -> OK<TAB>(gol)', r === 'OK\t', r);

  w = fereastraFetch(() => ({ status: 200, json: { result: [] } }));
  r = await ruleaza(citeste('ScriptTichetDupaNumar.js'), w);
  verifica('TichetDupaNumar: tichet inexistent -> NIMIC', r === 'NIMIC', r);
  w = fereastraFetch(() => ({ status: 200, json: { result: [{ sys_id: 'd'.repeat(32) }] } }));
  r = await ruleaza(citeste('ScriptTichetDupaNumar.js'), w);
  verifica('TichetDupaNumar: gasit -> OK<TAB>sys_id', r === 'OK\t' + 'd'.repeat(32), r);

  w = fereastraFetch(() => ({ status: 200, json: { result: [
    { sys_id: val('e'.repeat(32)), number: val('AFC0000001'), u_primary_attachment: val('f'.repeat(32), 'Formular.xlsx'),
      state: val('10', 'Open'), short_description: val('Titlu\tcu tab'), assigned_to: val('u1', 'Coleg Test'),
      internal_user: val('u9', 'Utilizator Intern'), resolved_at: val('2026-11-19 11:50:57', '19.11.2026 11:50:57') },
  ] } }));
  r = (await ruleaza(citeste('ScriptTichetDupaNumarComplet.js'), w)).split('\t');
  verifica('TichetDupaNumarComplet: OK, sys_id, numar, atasament, stare, titlu fara tab, proprietar, resolved_at, Internal User',
    r[0] === 'OK' && r[1] === 'e'.repeat(32) && r[2] === 'AFC0000001' && r[3] === 'f'.repeat(32) && r[4] === 'Formular.xlsx' &&
    r[5] === '10' && r[6] === 'Open' && r[7] === 'Titlu cu tab' && r[8] === 'Coleg Test' && r[9] === '2026-11-19 11:50:57' &&
    r[10] === 'Utilizator Intern' && r.length === 11, JSON.stringify(r));
  verifica('TichetDupaNumarComplet: trimite X-UserToken', w.cereri[0].opt.headers['X-UserToken'] === 'token-test', JSON.stringify(w.cereri[0].opt));
  w = fereastraFetch(() => ({ status: 200, json: { result: [] } }));
  r = await ruleaza(citeste('ScriptTichetDupaNumarComplet.js'), w);
  verifica('TichetDupaNumarComplet: inexistent -> NIMIC', r === 'NIMIC', r);
  w = fereastraFetch(() => ({ status: 401, json: {} }));
  r = await ruleaza(citeste('ScriptTichetDupaNumarComplet.js'), w);
  verifica('TichetDupaNumarComplet: 401 -> EROARE<TAB>401', r.startsWith('EROARE\t401'), r);
  w = fereastraFetch(() => ({ status: 200, json: { result: [] } }));
  r = await ruleaza(citeste('ScriptTichetDupaNumarComplet_open.js'), w);
  verifica('Tichet din lista Open: reverifica proprietarul si starea',
    r === 'NIMIC' && new URL(w.cereri[0].url, w.location.href).searchParams.get('sysparm_query') ===
      'number=AFC0003822^active=true^assigned_to=javascript:gs.getUserID()^state=10', w.cereri[0].url);

  w = fereastraFetch(() => ({ status: 200, json: { result: [
    { sys_id: 'e'.repeat(32), file_name: 'Form\tA|B.xlsx' }, { sys_id: 'f'.repeat(32), file_name: 'PO.pdf' } ] } }));
  r = (await ruleaza(citeste('ScriptListaAtasamente.js'), w)).split('\t');
  verifica('ListaAtasamente: OK, 2, sys_id|nume, tab si | din nume scoase',
    r[0] === 'OK' && r[1] === '2' && r[2] === 'e'.repeat(32) + '|Form A B.xlsx' && r[3] === 'f'.repeat(32) + '|PO.pdf' && r.length === 4, JSON.stringify(r));
  w = fereastraFetch(() => ({ status: 200, json: { result: [] } }));
  r = await ruleaza(citeste('ScriptListaAtasamente.js'), w);
  verifica('ListaAtasamente: niciun atasament -> OK<TAB>0', r === 'OK\t0', r);
  w = fereastraFetch(() => ({ status: 401, json: {} }));
  r = await ruleaza(citeste('ScriptListaAtasamente.js'), w);
  verifica('ListaAtasamente: 401 -> EROARE<TAB>401', r.startsWith('EROARE\t401'), r);

  w = fereastraFetch(() => ({ status: 201, json: { result: { sys_id: 'a'.repeat(32) } } }));
  r = await ruleaza(citeste('ScriptAtaseazaFisier.js'), w);
  const ca = w.cereri[0];
  const octeti = ca && ca.opt.body ? Array.from(ca.opt.body).join(',') : '';
  verifica('AtaseazaFisier: POST cu octetii PDF, numele si tabelul in adresa -> OK<TAB>sys_id',
    r === 'OK\t' + 'a'.repeat(32) && ca.opt.method === 'POST' && octeti === '37,80,68,70,45,49,46,52,10' &&
    ca.opt.headers['Content-Type'] === 'application/pdf' && ca.opt.headers['X-UserToken'] === 'token-test' &&
    ca.url === '/api/now/attachment/file?table_name=x_demo_case&table_sys_id=0123456789abcdef0123456789abcdef&file_name=1800000001_AFC0000001.pdf',
    r + ' ' + (ca && ca.url) + ' ' + octeti);
  w = fereastraFetch(() => ({ status: 401, json: {} }));
  r = await ruleaza(citeste('ScriptAtaseazaFisier.js'), w);
  verifica('AtaseazaFisier: 401 -> EROARE<TAB>401', r.startsWith('EROARE\t401'), r);

  w = fereastraFetch(() => ({ status: 200, json: { result: { state: '18' } } }));
  r = await ruleaza(citeste('ScriptAwaitingInfo.js'), w);
  const cw = w.cereri[0];
  let corpAw = {};
  try { corpAw = JSON.parse(cw.opt.body); } catch (e) { /* corp invalid */ }
  verifica('AwaitingInfo: PATCH state 18 + comentariul -> OK<TAB>18',
    r === 'OK\t18' && cw.opt.method === 'PATCH' && corpAw.state === '18' && corpAw.comments === 'Amount not approved yet. Waiting for approval',
    r + ' ' + cw.opt.body);
  w = fereastraFetch(() => ({ status: 200, json: { result: { state: '10' } } }));
  r = await ruleaza(citeste('ScriptAwaitingInfo.js'), w);
  verifica('AwaitingInfo: API-ul ignora starea -> OK<TAB>10 (robotul vede ca nu s-a mutat)', r === 'OK\t10', r);

  w = fereastraFetch((url) => ({ status: 200, json: { result: { file_name: 'Formular.xlsx' } } }));
  r = (await ruleaza(citeste('ScriptDescarcaAtasament.js'), w)).split('\t');
  verifica('DescarcaAtasament: nume + base64 al continutului', r[0] === 'OK' && r[1] === 'Formular.xlsx' && r[2] === 'UEsDBA==', JSON.stringify(r));
}

// ---------------------------------------------------------------- 3. pagina Propose Solution
// Vizibil = niciun stramos (si prin shadow host) cu atributul hidden (jsdom nu calculeaza layout).
function pagina({ numar = 'AFC0003822', note = '300529457', cuSubmit = true, cuCancel = true, proposeAscuns = false, altTichetAscuns = false } = {}) {
  const w = new JSDOM('<!doctype html><body></body>', { runScripts: 'outside-only' }).window;
  const d = w.document;
  w.Element.prototype.getClientRects = function () {
    let e = this;
    while (e) {
      if (e.hasAttribute && e.hasAttribute('hidden')) return [];
      e = e.parentNode || e.host;
    }
    return [{}];
  };
  const stare = { propose: 0, submit: 0, cancel: 0, submitAfara: 0, note: null };
  function buton(radacina, text, laClick) {
    const host = d.createElement('now-button');
    radacina.appendChild(host);
    const b = d.createElement('button');
    b.textContent = text;
    b.addEventListener('click', laClick);
    host.attachShadow({ mode: 'open' }).appendChild(b);
    return host;
  }
  if (altTichetAscuns) {                         // un tab vechi, ascuns, cu alt tichet si propriul buton
    const vechi = d.createElement('div');
    vechi.setAttribute('hidden', '');
    d.body.appendChild(vechi);
    const inp = d.createElement('input');
    inp.value = 'AFC0000999';
    vechi.appendChild(inp);
    buton(vechi, 'Propose Solution', () => { stare.proposeAscuns = (stare.proposeAscuns || 0) + 1; });
  }
  const formular = d.createElement('sn-form');
  d.body.appendChild(formular);
  const inp = d.createElement('input');
  inp.value = numar;
  formular.attachShadow({ mode: 'open' }).appendChild(inp);
  buton(d.body, 'Submit', () => stare.submitAfara++);   // capcana: Submit in afara ferestrei
  const p = buton(d.body, 'Propose Solution', () => {
    stare.propose++;
    const modal = d.createElement('now-modal');
    d.body.appendChild(modal);
    const dialog = d.createElement('div');
    dialog.setAttribute('role', 'dialog');
    modal.attachShadow({ mode: 'open' }).appendChild(dialog);
    const ta = d.createElement('textarea');
    ta.value = note;
    ta.addEventListener('input', () => { stare.note = ta.value; });
    dialog.appendChild(ta);
    if (cuCancel) buton(dialog, 'Cancel', () => { stare.cancel++; modal.remove(); });
    if (cuSubmit) buton(dialog, 'Submit', () => { stare.submit++; stare.note = ta.value; modal.remove(); });
  });
  if (proposeAscuns) p.setAttribute('hidden', '');
  return { w, stare };
}

async function testePropose() {
  const js = citeste('ScriptProposeSolution.js');
  const proba = citeste('ScriptProposeSolution_proba.js');
  let { w, stare } = pagina();
  let r = await ruleaza(js, w);
  verifica('Propose: tichetul corect -> Propose Solution, apoi Submit in fereastra',
    r.startsWith('OK') && stare.propose === 1 && stare.submit === 1 && stare.submitAfara === 0 && stare.note === '300529457', r + ' ' + JSON.stringify(stare));

  ({ w, stare } = pagina({ note: '' }));
  r = await ruleaza(js, w);
  verifica('Propose: Resolution notes gol -> completat cu facturile (una pe rand), apoi Submit',
    r.startsWith('OK') && stare.submit === 1 && stare.note === '300529457\n300529458', r + ' ' + JSON.stringify(stare));

  ({ w, stare } = pagina({ numar: 'AFC0999999' }));
  r = await ruleaza(js, w);
  verifica('Propose: pagina arata alt tichet -> NUGASIT, nu apasa nimic',
    r.startsWith('NUGASIT') && r.includes('AFC0003822') && stare.propose === 0 && stare.submit === 0, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = pagina({ altTichetAscuns: true }));
  r = await ruleaza(js, w);
  verifica('Propose: un tab ascuns cu alt tichet nu e atins',
    r.startsWith('OK') && !stare.proposeAscuns && stare.propose === 1 && stare.submit === 1, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = pagina({ proposeAscuns: true }));
  r = await ruleaza(js, w);
  verifica('Propose: butonul Propose Solution ascuns -> NUGASIT', r.startsWith('NUGASIT') && stare.propose === 0, r);

  ({ w, stare } = pagina({ cuSubmit: false }));
  r = await ruleaza(js, w);
  verifica('Propose: fereastra fara Submit -> NUGASIT, niciun Submit (nici capcana)',
    r.startsWith('NUGASIT') && stare.submit === 0 && stare.submitAfara === 0, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = pagina());
  r = await ruleaza(proba, w);
  verifica('Proba: deschide fereastra, apasa Cancel, NICIODATA Submit',
    r.startsWith('OK') && r.includes('proba') && stare.cancel === 1 && stare.submit === 0 && stare.submitAfara === 0, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = pagina({ cuCancel: false }));
  r = await ruleaza(proba, w);
  verifica('Proba: fara Cancel -> NUGASIT, tot fara Submit',
    r.startsWith('NUGASIT') && r.includes('Cancel') && stare.submit === 0, r + ' ' + JSON.stringify(stare));
}

// ---------------------------------------------------------------- 4. diagnostic aprobare (v3.75, doar citire)
async function testeDiagAprobareDate() {
  const js = citeste('ScriptDiagAprobareDate.js');
  const S = '0123456789abcdef0123456789abcdef';
  let w = fereastraFetch((url) => {
    if (url.startsWith('/api/now/table/x_demo_case/')) return { status: 200, json: { result: {
      number: val('AFC0003822'), short_description: val('Titlu'), u_internal_user: val('d'.repeat(32), 'Utilizator Test'),
      approval: val('not requested', 'Not Yet Requested'), state: val('10', 'Open') } } };
    if (url.includes('sysapproval_approver')) return { status: 200, json: { result: [
      { state: val('requested', 'Requested'), approver: val('e'.repeat(32), 'Aprobator Test'), sys_created_on: val('2026-11-30 10:00:00') }] } };
    return { status: 403, json: {} };
  });
  let r = (await ruleaza(js, w)).split('\t');
  verifica('DiagAprobare date: campurile de utilizator / aprobare (valoarea afisata), aprobarile, jurnalul refuzat -> EROARE 403',
    r.length === 4 && r[0] === 'OK' && r[1].includes('u_internal_user=Utilizator Test') && r[1].includes('approval=Not Yet Requested') &&
    r[1].includes('state=Open') && !r[1].includes('short_description') && !r[1].includes('number=') &&
    r[2] === 'Requested | Aprobator Test | 2026-11-30 10:00:00' && r[3] === 'EROARE 403', JSON.stringify(r));
  verifica('DiagAprobare date: doar citire (GET), cu X-UserToken, tichetul cu display_value=all',
    w.cereri.length === 3 && w.cereri.every((c) => !c.opt.method || c.opt.method === 'GET') && w.cereri.every((c) => !c.opt.body) &&
    w.cereri.every((c) => c.opt.headers && c.opt.headers['X-UserToken'] === 'token-test') &&
    w.cereri[0].url === '/api/now/table/x_demo_case/' + S + '?sysparm_display_value=all',
    JSON.stringify(w.cereri.map((c) => [c.url, c.opt.method])));
  const q = (i) => new URL(w.cereri[i].url, w.location.href).searchParams.get('sysparm_query');
  verifica('DiagAprobare date: aprobarile dupa sysapproval sau document_id; jurnalul tichetului, cele mai noi intai',
    q(1) === 'sysapproval=' + S + '^ORdocument_id=' + S + '^ORDERBYsys_created_on' &&
    q(2) === 'element_id=' + S + '^ORDERBYDESCsys_created_on', q(1) + ' / ' + q(2));

  w = fereastraFetch((url) => {
    if (url.includes('sys_journal_field')) return { status: 200, json: { result: [
      { element: val('comments'), value: val('Approval requested\nfrom Aprobator Test'), sys_created_on: val('2026-11-30 10:00:01') },
      { element: val('work_notes'), value: val('Alt text'), sys_created_on: val('2026-11-30 09:00:00') }] } };
    if (url.includes('sysapproval_approver')) return { status: 200, json: { result: [] } };
    return { status: 401, json: {} };
  });
  r = (await ruleaza(js, w)).split('\t');
  verifica('DiagAprobare date: tichetul refuzat -> EROARE 401, fara aprobari -> "-", din jurnal doar intrarile cu "approv"',
    r.length === 4 && r[0] === 'OK' && r[1] === 'EROARE 401' && r[2] === '-' &&
    r[3] === '2026-11-30 10:00:01 | comments | Approval requested from Aprobator Test', JSON.stringify(r));
}

// Pagina tichetului cu Initiate Approval: fereastra (now-modal, role=dialog) are Approver, comentariul, documentele
// (casute) si butoanele Request Approval / Cancel. Un "Request Approval" capcana sta si in afara ferestrei.
function paginaAprobare({ numar = 'AFC0003822', cuInitiate = true, cuCancel = true } = {}) {
  const w = new JSDOM('<!doctype html><body></body>', { runScripts: 'outside-only' }).window;
  const d = w.document;
  w.Element.prototype.getClientRects = function () {
    let e = this;
    while (e) {
      if (e.hasAttribute && e.hasAttribute('hidden')) return [];
      e = e.parentNode || e.host;
    }
    return [{}];
  };
  const stare = { initiate: 0, request: 0, requestAfara: 0, cancel: 0 };
  function buton(radacina, text, laClick) {
    const host = d.createElement('now-button');
    radacina.appendChild(host);
    const b = d.createElement('button');
    b.textContent = text;
    b.addEventListener('click', laClick);
    host.attachShadow({ mode: 'open' }).appendChild(b);
    return host;
  }
  const formular = d.createElement('sn-form');
  d.body.appendChild(formular);
  const inp = d.createElement('input');
  inp.value = numar;
  formular.attachShadow({ mode: 'open' }).appendChild(inp);
  const act = d.createElement('div');
  act.innerHTML = '<span>Approval: Not Yet Requested</span><span>Alt rand din Activity</span>';
  d.body.appendChild(act);
  buton(d.body, 'Request Approval', () => stare.requestAfara++);   // capcana in afara ferestrei
  if (cuInitiate) {
    buton(d.body, 'Initiate Approval', () => {
      stare.initiate++;
      const modal = d.createElement('now-modal');
      d.body.appendChild(modal);
      const dialog = d.createElement('div');
      dialog.setAttribute('role', 'dialog');
      modal.attachShadow({ mode: 'open' }).appendChild(dialog);
      dialog.innerHTML = '<h2>Initiate Approval</h2><label>Approver</label>' +
        '<input name="approver" placeholder="Search"><textarea aria-label="Comments"></textarea>' +
        '<label><input type="checkbox" name="doc1" checked>Formular.xlsx</label>' +
        '<label><input type="checkbox" name="doc2">Checklist.pdf</label>';
      buton(dialog, 'Request Approval', () => { stare.request++; modal.remove(); });
      if (cuCancel) buton(dialog, 'Cancel', () => { stare.cancel++; modal.remove(); });
    });
  }
  return { w, stare };
}

async function testeDiagAprobarePagina() {
  const js = citeste('ScriptDiagAprobarePagina.js');
  const fer = citeste('ScriptDiagAprobarePagina_fereastra.js');
  let { w, stare } = paginaAprobare();
  let r = (await ruleaza(js, w)).split('\t');
  verifica('DiagAprobare pagina: tichetul, butoanele, Activity cu "approv"; fara fereastra nu apasa nimic',
    r.length === 5 && r[0] === 'OK' && r[1] === 'pagina arata AFC0003822' && r[2].includes('Initiate Approval') &&
    r[3] === 'Approval: Not Yet Requested' && r[4] === '-' && stare.initiate === 0 && stare.request === 0 && stare.requestAfara === 0,
    JSON.stringify(r) + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaAprobare());
  r = (await ruleaza(fer, w)).split('\t');
  verifica('DiagAprobare fereastra: Initiate Approval, descrie campurile si casutele, inchide cu Cancel, NICIODATA Request Approval',
    r.length === 5 && r[0] === 'OK' && stare.initiate === 1 && stare.cancel === 1 && stare.request === 0 && stare.requestAfara === 0 &&
    r[4].includes('Approver') && r[4].includes('input:text:approver:Search') && r[4].includes('textarea:textarea::Comments') &&
    r[4].includes('casute: 2 (bifate 1)') && r[4].includes('butoane: Request Approval / Cancel') && r[4].includes('inchisa cu Cancel/Close'),
    JSON.stringify(r) + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaAprobare({ cuCancel: false }));
  r = (await ruleaza(fer, w)).split('\t');
  verifica('DiagAprobare fereastra: fara Cancel / Close -> spune sa o inchizi de mana, tot fara Request Approval',
    r[0] === 'OK' && r[4].includes('NU am gasit Cancel/Close') && stare.request === 0 && stare.requestAfara === 0,
    JSON.stringify(r) + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaAprobare({ numar: 'AFC0999999' }));
  r = (await ruleaza(fer, w)).split('\t');
  verifica('DiagAprobare fereastra: pagina arata alt tichet -> nu deschide fereastra',
    r[0] === 'OK' && r[1] === 'pagina NU arata AFC0003822' && r[4].includes('nu am deschis fereastra') && stare.initiate === 0 &&
    stare.request === 0, JSON.stringify(r) + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaAprobare({ cuInitiate: false }));
  r = (await ruleaza(fer, w)).split('\t');
  verifica('DiagAprobare fereastra: fara butonul Initiate Approval -> spune asta, nu apasa nimic',
    r[0] === 'OK' && r[4] === 'butonul Initiate Approval nu e pe pagina' && stare.requestAfara === 0,
    JSON.stringify(r) + ' ' + JSON.stringify(stare));
}

// ---------------------------------------------------------------- 5. aprobarea ServiceNow (v3.78)
async function testeAprobareStare() {
  const js = citeste('ScriptAprobareStare.js');
  const S = '0123456789abcdef0123456789abcdef';
  const raspuns = (tichet, randuri) => (url) => {
    if (url.startsWith('/api/now/table/x_demo_case/')) return tichet;
    if (url.includes('sysapproval_approver')) return randuri;
    return { status: 404, json: {} };
  };
  let w = fereastraFetch(raspuns({ status: 200, json: { result: { approval: 'approved', state: '10' } } },
    { status: 200, json: { result: [{ state: 'approved' }] } }));
  let r = await ruleaza(js, w);
  verifica('AprobareStare: aprobat -> approval, randurile citite, starile lor, state', r === 'OK\tapproved\tOK\tapproved\t10', r);
  verifica('AprobareStare: doar citire (GET) cu X-UserToken; aprobarile dupa sysapproval sau document_id',
    w.cereri.length === 2 && w.cereri.every((c) => !c.opt.method && !c.opt.body && c.opt.headers['X-UserToken'] === 'token-test') &&
    w.cereri[0].url === '/api/now/table/x_demo_case/' + S + '?sysparm_fields=approval,state' &&
    new URL(w.cereri[1].url, w.location.href).searchParams.get('sysparm_query') === 'sysapproval=' + S + '^ORdocument_id=' + S,
    JSON.stringify(w.cereri.map((c) => c.url)));
  w = fereastraFetch(raspuns({ status: 200, json: { result: { approval: 'not requested', state: '10' } } },
    { status: 200, json: { result: [] } }));
  r = await ruleaza(js, w);
  verifica('AprobareStare: netrimis -> not requested, fara randuri', r === 'OK\tnot requested\tOK\t\t10', r);
  w = fereastraFetch(raspuns({ status: 200, json: { result: { approval: 'requested', state: '18' } } }, { status: 403, json: {} }));
  r = await ruleaza(js, w);
  verifica('AprobareStare: aprobarile refuzate (ACL) -> EROARE 403 in locul lor, restul merge', r === 'OK\trequested\tEROARE 403\t\t18', r);
  w = fereastraFetch(raspuns({ status: 401, json: {} }, { status: 200, json: { result: [] } }));
  r = await ruleaza(js, w);
  verifica('AprobareStare: tichetul refuzat -> EROARE<TAB>401', r.startsWith('EROARE\t401'), r);
}

// Pagina CSM/FSM Configurable Workspace (proba din 30.11.2026): fereastra Initiate Approval e now-uxf-bare-modal (fara
// role=dialog) in sn-canvas-modal-hoist, cu continutul in shadow DOM; in ea stau ferestre now-modal ASCUNSE cu
// Cancel / Discard Changes / Close dialog (capcane). Approvers = now-typeahead (optiunile apar dupa tastare, cu
// "User ID: ..."; prima e o capcana TST1ABCD), Comments = textarea, fisierele = grila cu 5 pe pagina, nebifate.
function paginaWorkspace({ numar = 'AFC0003822', fisiere = 6, cuInitiate = true, optiuni = null, aprobare = '',
                           bifePastrate = true, faraPastila = false } = {}) {
  const w = new JSDOM('<!doctype html><body></body>', { runScripts: 'outside-only' }).window;
  const d = w.document;
  w.Element.prototype.getClientRects = function () {
    let e = this;
    while (e) {
      if (e.hasAttribute && e.hasAttribute('hidden')) return [];
      if (!e.parentNode && !e.host && e !== d) return [];          // scos din pagina
      e = e.parentNode || e.host;
    }
    return [{}];
  };
  const stare = { initiate: 0, request: 0, requestAfara: 0, inchis: 0, capcane: 0, tastat: '', bifate: new Set(), pagina: 1 };
  function butonNow(radacina, text, laClick, aria) {
    const host = d.createElement('now-button');
    radacina.appendChild(host);
    const b = d.createElement('button');
    b.textContent = text;
    if (aria) b.setAttribute('aria-label', aria);
    b.addEventListener('click', laClick);
    host.attachShadow({ mode: 'open' }).appendChild(b);
    return b;
  }
  const formular = d.createElement('sn-form');
  d.body.appendChild(formular);
  const inp = d.createElement('input');
  inp.value = numar;
  formular.attachShadow({ mode: 'open' }).appendChild(inp);
  if (aprobare) {
    const h = d.createElement('div');
    h.innerHTML = '<span>Approval</span><span>' + aprobare + '</span>';
    d.body.appendChild(h);
  }
  butonNow(d.body, 'Request Approval', () => stare.requestAfara++);      // capcana in afara ferestrei
  const ids = Array.from({ length: fisiere }, (_, i) => (i + 1).toString(16).padStart(32, '0'));
  if (cuInitiate) butonNow(d.body, 'Initiate Approval', deschide);
  function deschide() {
    stare.initiate++;
    const hoist = d.createElement('sn-canvas-modal-hoist');
    d.body.appendChild(hoist);
    const modal = d.createElement('now-uxf-bare-modal');
    hoist.appendChild(modal);
    const root = modal.attachShadow({ mode: 'open' });
    const ascuns = d.createElement('now-modal');
    ascuns.setAttribute('hidden', '');
    root.appendChild(ascuns);
    const ar = ascuns.attachShadow({ mode: 'open' });
    butonNow(ar, 'Cancel', () => stare.capcane++);
    butonNow(ar, 'Discard Changes', () => stare.capcane++);
    butonNow(ar, '', () => stare.capcane++, 'Close dialog');
    const x = d.createElement('button');
    x.setAttribute('aria-label', 'Close dialog');
    x.addEventListener('click', () => { stare.inchis++; hoist.remove(); });
    root.appendChild(x);
    const ta = d.createElement('now-typeahead-multi');
    ta.id = 'item-typeahead_multi_1';
    root.appendChild(ta);
    const tr = ta.attachShadow({ mode: 'open' });
    const pastile = d.createElement('ul');
    tr.appendChild(pastile);
    const caseta = d.createElement('input');
    caseta.className = 'now-typeahead-native-input';
    caseta.setAttribute('role', 'combobox');
    tr.appendChild(caseta);
    const lista = d.createElement('div');
    tr.appendChild(lista);
    let req = null;
    caseta.addEventListener('input', () => {
      stare.tastat = caseta.value;
      w.setTimeout(() => {
        lista.innerHTML = '';
        (optiuni || [['f'.repeat(32), 'Aprobator CapcanaUser ID: TST1ABCD - E-mail: capcana@example.com'],
                     ['a'.repeat(32), 'Aprobator TestUser ID: TST1ABC - E-mail: aprobator@example.com']]).forEach(([id, text]) => {
          const o = d.createElement('div');
          o.setAttribute('role', 'option');
          o.id = id;
          o.textContent = text;
          o.addEventListener('click', () => {
            if (!faraPastila) {
              const li = d.createElement('li');
              li.className = 'now-typeahead-pill';
              li.setAttribute('role', 'option');
              li.id = id;
              li.textContent = text.split('User ID')[0];
              pastile.appendChild(li);
            }
            stare.ales = id;
            lista.innerHTML = '';
            req.disabled = false;
          });
          lista.appendChild(o);
        });
      });
    });
    const tx = d.createElement('now-textarea');
    tx.id = 'item-textarea_1';
    root.appendChild(tx);
    const zona = d.createElement('textarea');
    zona.className = 'now-textarea-field';
    tx.attachShadow({ mode: 'open' }).appendChild(zona);
    stare.zona = zona;
    const grila = d.createElement('now-record-list-connected');
    root.appendChild(grila);
    const gr = grila.attachShadow({ mode: 'open' });
    const corp = d.createElement('div');
    gr.appendChild(corp);
    const nPag = Math.max(1, Math.ceil(fisiere / 5));
    function deseneaza() {
      corp.innerHTML = '';
      ids.slice((stare.pagina - 1) * 5, stare.pagina * 5).forEach((sid, i) => {
        const c = d.createElement('input');
        c.type = 'checkbox';
        c.className = 'sn-grid-checkbox-native';
        c.id = sid + '_row_checkbox';
        c.setAttribute('aria-label', 'Select record ' + ((stare.pagina - 1) * 5 + i + 1));
        c.checked = bifePastrate && stare.bifate.has(sid);
        c.addEventListener('click', () => { if (c.checked) stare.bifate.add(sid); else stare.bifate.delete(sid); });
        corp.appendChild(c);
      });
      for (let n = 1; n <= nPag; n++) {
        const a = d.createElement('a');
        a.className = 'sn-pagination-btn' + (n === stare.pagina ? ' is-selected' : '');
        a.setAttribute('role', 'button');
        a.setAttribute('aria-label', n + ' - Page ' + n);
        a.addEventListener('click', () => { stare.pagina = n; w.setTimeout(deseneaza); });
        corp.appendChild(a);
      }
      const urm = d.createElement('button');
      urm.setAttribute('aria-label', 'Next page');
      if (stare.pagina >= nPag) urm.className = 'is-disabled';
      urm.addEventListener('click', () => { if (stare.pagina < nPag) { stare.pagina++; w.setTimeout(deseneaza); } });
      corp.appendChild(urm);
    }
    deseneaza();
    req = butonNow(root, 'Request Approval', () => { stare.request++; stare.trimisCu = zona.value; hoist.remove(); });
    req.disabled = true;
  }
  return { w, stare, ids };
}

async function testeAprobarePagina() {
  const preg = citeste('ScriptAprobarePregateste.js');
  const trimite = citeste('ScriptAprobareTrimite.js');
  const inchide = citeste('ScriptAprobareInchide.js');
  const C = 'Amount not approved yet. Waiting for approval';            // comentariul de test din VALORI
  let { w, stare, ids } = paginaWorkspace();
  let r = (await ruleaza(preg, w)).split('\t');
  verifica('Aprobare pregatita: aprobatorul exact (nu TST1ABCD), pastila lui, comentariul, toate 6 fisierele pe 2 pagini',
    r.length === 5 && r[0] === 'GATA' && r[1].includes('User ID: TST1ABC -') && r[2] === 'a'.repeat(32) && r[3] === '6' &&
    r[4] === '2' && stare.tastat === 'TST1ABC' && stare.ales === 'a'.repeat(32) && stare.zona.value === C &&
    ids.every((i) => stare.bifate.has(i)), JSON.stringify(r) + ' ' + JSON.stringify([...stare.bifate]));
  verifica('Aprobare pregatita: NICIODATA Request Approval, fereastra ramane deschisa, capcanele ascunse neatinse',
    stare.initiate === 1 && stare.request === 0 && stare.requestAfara === 0 && stare.inchis === 0 && stare.capcane === 0,
    JSON.stringify(stare));
  r = await ruleaza(trimite, w);
  verifica('Aprobare trimisa: Request Approval din fereastra (nu capcana de afara), cu comentariul, fereastra inchisa',
    r === 'OK\ttrimis' && stare.request === 1 && stare.requestAfara === 0 && stare.trimisCu === C && stare.capcane === 0,
    r + ' ' + JSON.stringify(stare));
  r = await ruleaza(trimite, w);
  verifica('Aprobare trimisa: fara fereastra -> NUGASIT, nu mai apasa nimic', r.startsWith('NUGASIT') && stare.request === 1, r);

  ({ w, stare, ids } = paginaWorkspace());
  await ruleaza(preg, w);
  r = await ruleaza(inchide, w);
  verifica('Aprobare inchisa: X (Close dialog) vizibil, fara Request Approval, fara capcanele ascunse',
    r === 'OK\tinchisa' && stare.inchis === 1 && stare.request === 0 && stare.requestAfara === 0 && stare.capcane === 0,
    r + ' ' + JSON.stringify(stare));
  r = await ruleaza(inchide, w);
  verifica('Aprobare inchisa: nicio fereastra -> OK, nu apasa nimic', r === 'OK\tnicio fereastra' && stare.inchis === 1, r);

  ({ w, stare, ids } = paginaWorkspace({ fisiere: 1 }));
  r = (await ruleaza(preg, w)).split('\t');
  verifica('Aprobare pregatita: un singur fisier, o pagina', r[0] === 'GATA' && r[3] === '1' && r[4] === '1' && stare.request === 0,
    JSON.stringify(r));

  ({ w, stare } = paginaWorkspace({ fisiere: 11 }));
  r = (await ruleaza(preg, w)).split('\t');
  verifica('Aprobare pregatita: 11 fisiere pe 3 pagini, toate bifate', r[0] === 'GATA' && r[3] === '11' && r[4] === '3' &&
    stare.bifate.size === 11 && stare.request === 0, JSON.stringify(r));

  ({ w, stare } = paginaWorkspace({ bifePastrate: false }));
  r = (await ruleaza(preg, w)).split('\t');
  verifica('Aprobare pregatita: bifele se pierd la schimbarea paginii -> NUGASIT (nebifat), fara Request Approval',
    r[0] === 'NUGASIT' && r[1].includes('nebifat') && r[2] === 'DA' && stare.request === 0, JSON.stringify(r));

  ({ w, stare } = paginaWorkspace({ optiuni: [['f'.repeat(32), 'Aprobator CapcanaUser ID: TST1ABCD - E-mail: capcana@example.com']] }));
  r = (await ruleaza(preg, w)).split('\t');
  verifica('Aprobare pregatita: doar un user asemanator (TST1ABCD) -> NUGASIT aprobatorul, nu il alege',
    r[0] === 'NUGASIT' && r[1] === 'aprobatorul TST1ABC in lista Approvers' && r[2] === 'DA' && !stare.ales && stare.request === 0,
    JSON.stringify(r));

  ({ w, stare } = paginaWorkspace({ faraPastila: true }));
  r = (await ruleaza(preg, w)).split('\t');
  verifica('Aprobare pregatita: aprobatorul ales nu apare ca pastila -> NUGASIT', r[0] === 'NUGASIT' && r[1].includes('nu apare') &&
    stare.request === 0, JSON.stringify(r));

  ({ w, stare } = paginaWorkspace({ numar: 'AFC0999999' }));
  r = (await ruleaza(preg, w)).split('\t');
  verifica('Aprobare pregatita: pagina arata alt tichet -> NUGASIT, fara Initiate Approval',
    r[0] === 'NUGASIT' && r[1] === 'pagina nu arata tichetul AFC0003822' && r[2] === 'NU' && stare.initiate === 0, JSON.stringify(r));

  ({ w, stare } = paginaWorkspace({ aprobare: 'Approved' }));
  r = (await ruleaza(preg, w)).split('\t');
  verifica('Aprobare pregatita: pagina arata deja Approval (Approved) -> DEJA, fara Initiate Approval',
    r[0] === 'DEJA' && stare.initiate === 0, JSON.stringify(r));

  ({ w, stare } = paginaWorkspace({ aprobare: 'Not Yet Requested' }));
  r = (await ruleaza(preg, w)).split('\t');
  verifica('Aprobare pregatita: Approval = Not Yet Requested nu opreste', r[0] === 'GATA' && stare.initiate === 1, JSON.stringify(r));

  ({ w, stare } = paginaWorkspace({ cuInitiate: false }));
  r = (await ruleaza(preg, w)).split('\t');
  verifica('Aprobare pregatita: fara butonul Initiate Approval -> NUGASIT', r[0] === 'NUGASIT' && r[1] === 'butonul Initiate Approval' &&
    stare.requestAfara === 0, JSON.stringify(r));
}

// ---------------------------------------------------------------- 6. SENTRY MODE (v3.80, doar citire)
const doarGet = (w) => w.cereri.every((c) => !c.opt.method || c.opt.method === 'GET');

async function testeSentry() {
  const EU = '9'.repeat(32), COLEG = '8'.repeat(32);
  const tichet = (i, stare, alocat, rezolvat) => ({ number: 'AFC' + String(1000000 + i), sys_id: (i % 10).toString().repeat(32),
    state: stare, assigned_to: alocat, opened_at: '2026-11-18 08:00:' + String(i % 60).padStart(2, '0'),
    sys_updated_on: '2026-11-19 08:00:00', resolved_at: rezolvat || '' });
  const sentry = citeste('ScriptTicheteSentry.js');
  const pagini = (n200) => (url) => {
    if (url.includes('/sys_user')) return { status: 200, json: { result: [{ sys_id: EU }] } };
    const o = Number(new URL(url, 'https://snow.example').searchParams.get('sysparm_offset'));
    if (n200 === 'mereu' || o === 0) {
      return { status: 200, json: { result: Array.from({ length: 200 }, (_, i) => tichet(o + i, '10', EU)) } };
    }
    return { status: 200, json: { result: [tichet(900, '1', ''), tichet(901, '10', COLEG),
      Object.assign(tichet(902, '10', EU, '2026-11-10 10:00:00'), { opened_at: 'cu\ttab|si bara' })] } };
  };
  let w = fereastraFetch(pagini('o data'));
  let r = (await ruleaza(sentry, w)).split('\t');
  verifica('Sentry tichete: utilizatorul, apoi 2 pagini (0, 200); 203 randuri, nu mai sunt',
    r[0] === 'OK' && r[1] === '203' && r[2] === 'NU' && r.length === 206 && w.cereri.length === 3 &&
    w.cereri[0].url.includes('/sys_user'), JSON.stringify(r.slice(0, 4)) + ' cereri ' + w.cereri.length);
  verifica('Sentry tichete: alocarea EU / nimeni / ALTUL si resolved_at in rand',
    r[3] === 'AFC1000000|' + '0'.repeat(32) + '|10|EU||2026-11-18 08:00:00|2026-11-19 08:00:00' &&
    r[203] === 'AFC1000900|' + '0'.repeat(32) + '|1|||2026-11-18 08:00:00|2026-11-19 08:00:00' &&
    r[204].split('|')[3] === 'ALTUL' && r[205].split('|')[4] === '2026-11-10 10:00:00', JSON.stringify(r.slice(203)));
  verifica('Sentry tichete: TAB si | din valori scoase (randul ramane cu 7 campuri)',
    r[205].split('|').length === 7 && r[205].split('|')[5] === 'cu tab si bara', r[205]);
  const q = new URL(w.cereri[1].url, 'https://snow.example').searchParams;
  verifica('Sentry tichete: filtrul listei intact (cu \' si "), sortat dupa deschidere, campurile si fara linkuri',
    q.get('sysparm_query') === 'stateIN1,10,18^short_descriptionLIKEa\'b"c^ORDERBYopened_at^ORDERBYsys_id' &&
    q.get('sysparm_fields') === 'number,sys_id,state,assigned_to,opened_at,sys_updated_on,resolved_at' &&
    q.get('sysparm_exclude_reference_link') === 'true' && q.get('sysparm_limit') === '200' &&
    new URL(w.cereri[2].url, 'https://snow.example').searchParams.get('sysparm_offset') === '200', w.cereri[1].url);
  verifica('Sentry tichete: doar GET, cu X-UserToken', doarGet(w) && w.cereri.every((c) => c.opt.headers['X-UserToken'] === 'token-test'),
    JSON.stringify(w.cereri.map((c) => c.opt)));

  w = fereastraFetch(pagini('mereu'));
  r = (await ruleaza(sentry, w)).split('\t');
  verifica('Sentry tichete: cel mult 5 pagini (1000 de tichete), apoi "mai sunt" = DA',
    r[0] === 'OK' && r[1] === '1000' && r[2] === 'DA' && w.cereri.length === 6, r.slice(0, 3).join(' ') + ' cereri ' + w.cereri.length);

  w = fereastraFetch(() => ({ status: 401, json: {} }));
  r = await ruleaza(sentry, w);
  verifica('Sentry tichete: utilizatorul refuzat (401) -> EROARE<TAB>401', r.startsWith('EROARE\t401') && w.cereri.length === 1, r);

  w = fereastraFetch(() => ({ status: 200, json: { result: [] } }));
  r = await ruleaza(sentry, w);
  verifica('Sentry tichete: utilizator necunoscut -> EROARE, fara cererea tichetelor', r.startsWith('EROARE\t0') &&
    r.includes('utilizatorul curent') && w.cereri.length === 1, r);

  w = fereastraFetch((url) => (url.includes('/sys_user') ? { status: 200, json: { result: [{ sys_id: EU }] } }
    : { status: 200, json: { result: [Object.assign(tichet(1, '10', EU), { number: "AFC1'); alert(1" })] } }));
  r = await ruleaza(sentry, w);
  verifica('Sentry tichete: un numar de tichet ciudat -> EROARE (nu intra in rezultat)', r.startsWith('EROARE\t0') && r.includes('Tichet invalid'), r);

  w = fereastraFetch((url) => (url.includes('/sys_user') ? { status: 200, json: { result: [{ sys_id: EU }] } }
    : { status: 200, json: { result: [] } }));
  r = await ruleaza(sentry, w);
  verifica('Sentry tichete: lista goala -> OK<TAB>0<TAB>NU', r === 'OK\t0\tNU', r);

  const def = citeste('ScriptDefinitieLista.js');
  w = fereastraFetch((url) => (url.includes('/sys_ux_list/') ? { status: 404, json: {} }
    : { status: 200, json: { result: { sys_id: '3'.repeat(32), table: 'x_demo_case', condition: 'stateIN1,10\tx', title: 'Lista mea' } } }));
  r = (await ruleaza(def, w)).split('\t');
  verifica('Sentry definitia listei: sys_ux_list 404, apoi sys_ux_my_list cu tabelul, filtrul (TAB scos) si titlul',
    r[0] === 'OK' && r[1] === 'sys_ux_my_list' && r[2] === 'x_demo_case' && r[3] === 'stateIN1,10 x' && r[4] === 'Lista mea' &&
    r[5] === 'sys_ux_list 404; sys_ux_my_list 200' && r[6] === 'sys_id,table,condition,title' &&
    w.cereri[0].url.includes('/api/now/table/sys_ux_list/' + '3'.repeat(32)) && doarGet(w), JSON.stringify(r));
  w = fereastraFetch((url) => (url.includes('/sys_ux_list/') ? { status: 200, json: { result: { sys_id: 'x', name: 'fara filtru' } } }
    : { status: 403, json: {} }));
  r = (await ruleaza(def, w)).split('\t');
  verifica('Sentry definitia listei: rand fara condition/table si 403 -> NUGASIT cu cheile, pentru Log',
    r[0] === 'NUGASIT' && r[1] === 'sys_ux_list 200 fara condition/table (chei: sys_id,name); sys_ux_my_list 403' && doarGet(w), JSON.stringify(r));
}

// ---------------------------------------------------------------- 7. Assign to me (v3.81, SENTRY MODE)
function paginaAssign({ numar = 'AFC0003822', cuButon = true, butonAscuns = false, altTichetAscuns = false } = {}) {
  const w = new JSDOM('<!doctype html><body></body>', { runScripts: 'outside-only' }).window;
  const d = w.document;
  w.Element.prototype.getClientRects = function () {
    let e = this;
    while (e) {
      if (e.hasAttribute && e.hasAttribute('hidden')) return [];
      e = e.parentNode || e.host;
    }
    return [{}];
  };
  const stare = { assign: 0, assignAscuns: 0 };
  function buton(radacina, text, laClick) {
    const host = d.createElement('now-button');
    radacina.appendChild(host);
    const b = d.createElement('button');
    b.textContent = text;
    b.addEventListener('click', laClick);
    host.attachShadow({ mode: 'open' }).appendChild(b);
    return host;
  }
  if (altTichetAscuns) {                         // un tab ascuns, cu alt tichet si propriul Assign to me
    const vechi = d.createElement('div');
    vechi.setAttribute('hidden', '');
    d.body.appendChild(vechi);
    const span = d.createElement('span');
    span.textContent = 'AFC0000999';
    vechi.appendChild(span);
    buton(vechi, 'Assign to me', () => { stare.assignAscuns++; });
  }
  const tab = d.createElement('div');            // eticheta tabului cu numarul tichetului (ca in Workspace)
  tab.textContent = numar;
  d.body.appendChild(tab);
  if (cuButon) {
    const h = buton(d.body, 'Assign to me', () => { stare.assign++; });
    if (butonAscuns) h.setAttribute('hidden', '');
  }
  buton(d.body, 'Save', () => {});
  return { w, stare };
}

async function testeAssign() {
  const js = citeste('ScriptAssignToMe.js');
  let { w, stare } = paginaAssign();
  let r = await ruleaza(js, w);
  verifica('Assign: tichetul corect -> Assign to me apasat o data', r.startsWith('OK') && stare.assign === 1, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaAssign({ numar: 'AFC0999999' }));
  r = await ruleaza(js, w);
  verifica('Assign: pagina arata alt tichet -> NUGASIT, nu apasa nimic',
    r.startsWith('NUGASIT') && r.includes('AFC0003822') && stare.assign === 0, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaAssign({ altTichetAscuns: true }));
  r = await ruleaza(js, w);
  verifica('Assign: butonul din tabul ascuns (alt tichet) nu e atins',
    r.startsWith('OK') && stare.assign === 1 && stare.assignAscuns === 0, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaAssign({ cuButon: false }));
  r = await ruleaza(js, w);
  verifica('Assign: fara buton (de ex. tichet deja alocat) -> NUGASIT dupa 30 s, nimic apasat',
    r.startsWith('NUGASIT') && r.includes('butonul Assign to me') && stare.assign === 0, r);

  ({ w, stare } = paginaAssign({ butonAscuns: true }));
  r = await ruleaza(js, w);
  verifica('Assign: buton ascuns -> NUGASIT', r.startsWith('NUGASIT') && stare.assign === 0, r);
  verifica('Assign: scriptul nu face nicio cerere fetch (doar butonul din pagina)', !js.includes('fetch('), 'fetch in script');
}

// ---------------------------------------------------------------- 8. taburile vechi din Workspace (v3.82)
function paginaTaburi({ taburi = ['AFC0000001', 'AFC0000002', 'AFC0000003'], cuConfirmare = '', blocat = '', ascuns = '',
  dialogDeschis = false } = {}) {
  const w = new JSDOM('<!doctype html><body></body>', { runScripts: 'outside-only' }).window;
  const d = w.document;
  w.Element.prototype.getClientRects = function () {
    let e = this;
    while (e) {
      if (e.hasAttribute && e.hasAttribute('hidden')) return [];
      if (!e.isConnected && e.nodeType === 1 && !e.host) return [];
      e = e.parentNode || e.host;
    }
    return [{}];
  };
  const stare = { inchise: [], cancel: 0, discard: 0, ascunsApasat: 0 };
  const bara = d.createElement('now-tabs');
  d.body.appendChild(bara);
  const umbra = bara.attachShadow({ mode: 'open' });
  const acasa = d.createElement('div');
  acasa.textContent = 'Home';
  umbra.appendChild(acasa);
  function dialog() {
    const modal = d.createElement('now-modal');
    d.body.appendChild(modal);
    const dl = d.createElement('div');
    dl.setAttribute('role', 'dialog');
    modal.attachShadow({ mode: 'open' }).appendChild(dl);
    for (const [t, f] of [['Discard', () => stare.discard++], ['Cancel', () => { stare.cancel++; modal.remove(); }]]) {
      const b = d.createElement('button');
      b.textContent = t;
      b.addEventListener('click', f);
      dl.appendChild(b);
    }
  }
  for (const n of taburi) {
    const tab = d.createElement('div');
    if (n === ascuns) tab.setAttribute('hidden', '');
    tab.textContent = n;
    const host = d.createElement('now-button-iconic');
    const b = d.createElement('button');
    b.setAttribute('aria-label', 'Close Tab ' + n);
    b.addEventListener('click', () => {
      if (n === ascuns) { stare.ascunsApasat++; return; }
      if (n === blocat) return;                              // tabul nu se inchide
      if (n === cuConfirmare) { dialog(); return; }
      stare.inchise.push(n);
      tab.remove();
    });
    host.attachShadow({ mode: 'open' }).appendChild(b);
    tab.appendChild(host);
    umbra.appendChild(tab);
  }
  if (dialogDeschis) dialog();
  return { w, stare };
}

async function testeTaburi() {
  const js = citeste('ScriptInchideTaburi.js');
  let { w, stare } = paginaTaburi();
  let r = (await ruleaza(js, w)).split('\t');
  verifica('Taburi: le inchide pe toate, in ordine; Home ramane',
    r[0] === 'OK' && r[1] === '3' && r[2] === 'AFC0000001, AFC0000002, AFC0000003' && r[3] === '' &&
    stare.inchise.join() === 'AFC0000001,AFC0000002,AFC0000003', JSON.stringify(r) + JSON.stringify(stare));

  ({ w, stare } = paginaTaburi({ cuConfirmare: 'AFC0000002' }));
  r = (await ruleaza(js, w)).split('\t');
  verifica('Taburi: tabul care cere confirmare -> doar Cancel (niciodata Discard), ramane deschis, ma opresc',
    r[0] === 'OK' && r[1] === '1' && r[2] === 'AFC0000001' && r[3] === 'AFC0000002' && stare.cancel === 1 && stare.discard === 0 &&
    stare.inchise.join() === 'AFC0000001', JSON.stringify(r) + JSON.stringify(stare));

  ({ w, stare } = paginaTaburi({ blocat: 'AFC0000001' }));
  r = (await ruleaza(js, w)).split('\t');
  verifica('Taburi: un tab care nu se inchide e lasat, celelalte se inchid',
    r[0] === 'OK' && r[1] === '2' && r[2] === 'AFC0000002, AFC0000003' && r[3].startsWith('AFC0000001') &&
    stare.inchise.join() === 'AFC0000002,AFC0000003', JSON.stringify(r) + JSON.stringify(stare));

  ({ w, stare } = paginaTaburi({ ascuns: 'AFC0000002' }));
  r = (await ruleaza(js, w)).split('\t');
  verifica('Taburi: butonul unui tab ascuns nu e apasat', r[0] === 'OK' && stare.ascunsApasat === 0 && r[1] === '2',
    JSON.stringify(r) + JSON.stringify(stare));

  ({ w, stare } = paginaTaburi({ dialogDeschis: true }));
  r = (await ruleaza(js, w)).split('\t');
  verifica('Taburi: o fereastra deja deschisa -> nu inchid nimic si nu apas nimic in ea',
    r[0] === 'OK' && r[1] === '0' && stare.inchise.length === 0 && stare.cancel === 0 && stare.discard === 0,
    JSON.stringify(r) + JSON.stringify(stare));

  ({ w, stare } = paginaTaburi({ taburi: [] }));
  r = (await ruleaza(js, w)).split('\t');
  verifica('Taburi: niciun tab -> OK 0', r[0] === 'OK' && r[1] === '0', JSON.stringify(r));
  verifica('Taburi: scriptul nu face nicio cerere catre server', !js.includes('fetch('), 'fetch in script');
}

// ---------------------------------------------------------------- v4.10: Mark as Awaiting Info (comanda PT blocata)
// Pagina tichetului cu butonul Mark as Awaiting Info si, alaturi, Request Info (din v4.10 nu se apasa). fereastra: '' = fara fereastra (State se schimba direct),
// 'optional' = fereastra cu text optional si Submit, 'obligatoriu' = Submit inactiv pana se scrie textul (required),
// 'validare' = Submit activ, dar fereastra ramane deschisa cat textul e gol, 'faraButon' = doar Cancel.
function paginaRequestInfo({ numar = 'AFC0003822', fereastra = '', eticheta = 'Mark as Awaiting Info', cuButon = true,
                             altTichetAscuns = false, dialogDeschis = false, invelis = false } = {}) {
  const w = new JSDOM('<!doctype html><body></body>', { runScripts: 'outside-only' }).window;
  const d = w.document;
  w.Element.prototype.getClientRects = function () {
    let e = this;
    while (e) {
      if (e.hasAttribute && e.hasAttribute('hidden')) return [];
      e = e.parentNode || e.host;
    }
    return [{}];
  };
  const stare = { request: 0, ascuns: 0, submit: 0, cancel: 0, text: null, inchisa: false, requestInfo: 0 };
  function buton(radacina, text, laClick) {
    const host = d.createElement('now-button');
    radacina.appendChild(host);
    const b = d.createElement('button');
    b.textContent = text;
    b.addEventListener('click', laClick);
    host.attachShadow({ mode: 'open' }).appendChild(b);
    return b;
  }
  if (altTichetAscuns) {
    const vechi = d.createElement('div');
    vechi.setAttribute('hidden', '');
    d.body.appendChild(vechi);
    const span = d.createElement('span');
    span.textContent = 'AFC0000999';
    vechi.appendChild(span);
    buton(vechi, 'Mark as Awaiting Info', () => { stare.ascuns++; });
  }
  // invelis: un element *MODAL* vizibil care tine toata pagina (nu e o fereastra: contine butonul paginii)
  const corp = invelis ? d.body.appendChild(d.createElement('sn-modal-host')) : d.body;
  const tab = d.createElement('div');
  tab.textContent = numar;
  corp.appendChild(tab);
  function deschide() {
    const modal = d.createElement('now-modal');
    d.body.appendChild(modal);
    const dialog = d.createElement('div');
    dialog.setAttribute('role', 'dialog');
    modal.attachShadow({ mode: 'open' }).appendChild(dialog);
    const ta = d.createElement('textarea');
    if (fereastra === 'obligatoriu') ta.required = true;
    dialog.appendChild(ta);
    buton(dialog, 'Cancel', () => { stare.cancel++; modal.remove(); });
    if (fereastra === 'faraButon') return modal;
    const s = buton(dialog, 'Submit', () => {
      stare.submit++;
      stare.text = ta.value;
      if (fereastra === 'validare' && !ta.value.trim()) return;      // ramane deschisa: textul e obligatoriu
      stare.inchisa = true;
      modal.remove();
    });
    if (fereastra === 'obligatoriu') {
      s.disabled = true;
      ta.addEventListener('input', () => { s.disabled = !ta.value.trim(); });
    }
    return modal;
  }
  if (dialogDeschis) deschide();
  buton(corp, 'Request Info', () => { stare.requestInfo++; });   // v4.10: butonul vechi ramane neatins
  if (cuButon) {
    buton(corp, eticheta, () => {
      stare.request++;
      if (fereastra) deschide();
    });
  }
  buton(corp, 'Submit', () => { stare.submitAfara = (stare.submitAfara || 0) + 1; });   // capcana in afara ferestrei
  return { w, stare };
}

async function testeMarkAwaitingInfo() {
  const js = citeste('ScriptMarkAwaitingInfo.js');
  const C = 'Amount not approved yet. Waiting for approval';   // valoarea de test a comentariului (VALORI)
  let { w, stare } = paginaRequestInfo();
  let r = await ruleaza(js, w);
  verifica('AwaitingInfo: fara fereastra -> un singur clic pe Mark as Awaiting Info, OK; Request Info neatins',
    r.startsWith('OK') && r.includes('fara fereastra') && stare.request === 1 && stare.requestInfo === 0 && !stare.submitAfara,
    r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaRequestInfo({ eticheta: 'Mark as awaiting info' }));
  r = await ruleaza(js, w);
  verifica('AwaitingInfo: eticheta cu litere mici merge', r.startsWith('OK') && stare.request === 1, r);

  ({ w, stare } = paginaRequestInfo({ fereastra: 'optional' }));
  r = await ruleaza(js, w);
  verifica('AwaitingInfo: fereastra cu text optional -> Submit, textul ramane gol (comentariul e deja pe tichet)',
    r.startsWith('OK') && stare.submit === 1 && stare.text === '' && stare.cancel === 0 && !stare.submitAfara, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaRequestInfo({ fereastra: 'obligatoriu' }));
  r = await ruleaza(js, w);
  verifica('AwaitingInfo: text obligatoriu (Submit inactiv) -> comentariul in fereastra, apoi Submit',
    r.startsWith('OK') && r.includes('cu comentariul') && stare.submit === 1 && stare.text === C && stare.inchisa, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaRequestInfo({ fereastra: 'validare' }));
  r = await ruleaza(js, w);
  verifica('AwaitingInfo: fereastra ramasa deschisa dupa Submit -> comentariul, apoi inca un Submit',
    r.startsWith('OK') && stare.submit === 2 && stare.text === C && stare.inchisa && stare.cancel === 0, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaRequestInfo({ fereastra: 'faraButon' }));
  r = await ruleaza(js, w);
  verifica('AwaitingInfo: fereastra fara buton de confirmare -> NUGASIT, niciodata Cancel sau Submit-ul capcana',
    r.startsWith('NUGASIT') && stare.cancel === 0 && !stare.submitAfara, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaRequestInfo({ numar: 'AFC0999999' }));
  r = await ruleaza(js, w);
  verifica('AwaitingInfo: pagina arata alt tichet -> NUGASIT, nu apasa nimic',
    r.startsWith('NUGASIT') && r.includes('AFC0003822') && stare.request === 0, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaRequestInfo({ altTichetAscuns: true }));
  r = await ruleaza(js, w);
  verifica('AwaitingInfo: butonul unui tab ascuns, cu alt tichet, nu e atins',
    r.startsWith('OK') && stare.ascuns === 0 && stare.request === 1, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaRequestInfo({ invelis: true }));
  r = await ruleaza(js, w);
  verifica('AwaitingInfo: un *MODAL* care tine toata pagina nu e luat drept fereastra (nici Submit-ul capcana)',
    r.startsWith('OK') && r.includes('fara fereastra') && stare.request === 1 && !stare.submitAfara, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaRequestInfo({ invelis: true, fereastra: 'obligatoriu' }));
  r = await ruleaza(js, w);
  verifica('AwaitingInfo: in pagina invelita, fereastra adevarata tot e gasita',
    r.startsWith('OK') && stare.submit === 1 && stare.text === C && !stare.submitAfara, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaRequestInfo({ cuButon: false }));
  r = await ruleaza(js, w);
  verifica('AwaitingInfo: fara buton -> NUGASIT butonul Mark as Awaiting Info, Request Info neatins',
    r.startsWith('NUGASIT') && r.includes('Mark as Awaiting Info') && stare.requestInfo === 0, r + ' ' + JSON.stringify(stare));

  ({ w, stare } = paginaRequestInfo({ dialogDeschis: true, fereastra: 'optional' }));
  r = await ruleaza(js, w);
  verifica('AwaitingInfo: o fereastra deja deschisa -> NUGASIT, nu apasa nimic',
    r.startsWith('NUGASIT') && stare.request === 0 && stare.submit === 0 && stare.cancel === 0, r + ' ' + JSON.stringify(stare));
  verifica('AwaitingInfo: scriptul nu face cereri catre server', !js.includes('fetch('), 'fetch in script');

  w = fereastraFetch(() => ({ status: 200, json: { result: { number: val('AFC0000001'), sales_order_numbers: val(''),
    u_sales_order_reason: val('x'), invoice_numbers: val(''), state: val('10') } } }));
  r = (await ruleaza(citeste('ScriptCampuriSalesOrder.js'), w)).split('\t');
  verifica('CampuriSalesOrder: doar campurile cu sales_order, doar citire',
    r[0] === 'OK' && r[1] === 'sales_order_numbers,u_sales_order_reason' && r.length === 2 &&
    (!w.cereri[0].opt.method || w.cereri[0].opt.method === 'GET'), JSON.stringify(r));
  w = fereastraFetch(() => ({ status: 401, json: {} }));
  r = await ruleaza(citeste('ScriptCampuriSalesOrder.js'), w);
  verifica('CampuriSalesOrder: 401 -> EROARE', r.startsWith('EROARE\t401'), r);
}

(async () => {
  try {
    await testeTaburi();
    await testeMarkAwaitingInfo();
    await testeAssign();
    await testeSentry();
    await testeFetch();
    await testePropose();
    await testeDiagAprobareDate();
    await testeDiagAprobarePagina();
    await testeAprobareStare();
    await testeAprobarePagina();
  } catch (e) {
    verifica('testele au rulat pana la capat', false, e.stack);
  }
  console.log(rau ? rau + ' TESTE AU ESUAT' : 'TOATE TESTELE AU TRECUT');
  process.exit(rau ? 1 : 0);
})();
