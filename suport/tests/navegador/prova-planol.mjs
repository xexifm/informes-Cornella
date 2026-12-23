// prova-planol.mjs - Prova el "Planol activitats" (PlanolMapa.html) en un
// Chromium de debo, amb el Leaflet de veritat.
//
//   cd suport/tests/navegador && npm install && node prova-planol.mjs
//
// El mapa el genera genera-planol-prova.ps1 amb les funcions de debo de
// PlanolDades.ps1: Cadis 19 (una precintada, una amb requeriment, un local buit,
// amb la geometria de la fixture), Hospitalet 147 (favorable, en un local
// marcat com a buit, sense geometria: un punt), un local buit sol i una activitat
// sense informes.
import { chromium } from 'playwright';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { AQUI, LEAFLET, check, eq, seccio, serveixLeaflet, resultat, comptes, PNG_1x1 } from './comu.mjs';

const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'planol-nav-'));
const gen = spawnSync('pwsh', ['-NoProfile', '-File', path.join(AQUI, 'genera-planol-prova.ps1'), '-Dir', TMP], { stdio: 'inherit' });
if (gen.status !== 0) { console.error('No s\'ha pogut generar el planol de prova.'); process.exit(2); }
if (!fs.existsSync(path.join(LEAFLET, 'leaflet.js'))) { console.error('Falta node_modules: npm install'); process.exit(2); }

const nav = await chromium.launch({ headless: true });
const errors = [];
try {
  const ctx = await nav.newContext({ acceptDownloads: true, viewport: { width: 1280, height: 800 } });
  await serveixLeaflet(ctx);
  const p = await ctx.newPage();
  p.on('pageerror', (e) => errors.push(String(e)));
  const peticions = [];
  p.on('request', (r) => peticions.push(r.url()));
  await p.goto(pathToFileURL(path.join(TMP, 'Planol.html')).href);
  await p.waitForFunction(() => typeof capes !== 'undefined' && capes.length === PARCELES.length, null, { timeout: 10000 });
  const idx = (k) => p.evaluate((k) => PARCELES.findIndex((x) => x.k === k), k);
  const iCadis = await idx('2295827DF2729E'), iHosp = await idx('4091106DF2749A'), iBuit = await idx('1111111DF1111A');
  const vista = (i) => p.evaluate((i) => { const v = capes[i].vista; return { color: v.color, acts: [...new Set(v.acts.map((e) => e.g))], revisar: v.revisar, alMapa: capes[i].alMapa }; }, i);

  seccio('Arrencada');
  eq(await p.evaluate(() => typeof L), 'object', 'el Leaflet carrega (amb el SRI)');
  eq(await p.evaluate(() => PARCELES.length), 4, 'quatre parcel·les');
  check((await p.textContent('#avisos')).includes('</script> amb <b>'), 'els avisos surten escapats (cap etiqueta s\'interpreta)');
  // Els avisos i l'explicacio, dins del boto (i): ni franja groga ni text sota els filtres.
  eq(await p.isVisible('#info'), false, 'la informació i els avisos no ocupen pantalla en obrir el plànol');
  eq(await p.evaluate(() => [document.getElementById('bt-info').className, document.querySelector('#bt-info .n').textContent]),
     ['amb-avisos', String(await p.evaluate(() => document.querySelectorAll('#avisos p').length))], 'el botó (i) surt groc i diu quants avisos hi ha');
  await p.click('#bt-info');
  eq(await p.isVisible('#avisos'), true, 'clicant el botó (i) es veuen els avisos');
  check((await p.textContent('#info')).includes('Vora discontínua'), 'i l\'explicació de com es llegeix el plànol');
  await p.click('#info .tanca');
  eq(await p.isVisible('#info'), false, 'i es tanca');
  eq(await p.evaluate(() => [...document.querySelectorAll('#side .nota')].filter((e) => !e.hidden).map((e) => e.id)), ['llegenda-revisar'],
     'sota els filtres només hi ha la llegenda que aplica (hi ha una parcel·la amb vora discontínua)');
  check((await p.textContent('#bt-csv')).includes('parcel·les'), 'el recompte de parcel·les va al botó de baixar la llista');
  eq(await p.evaluate((i) => capes[i].forma instanceof L.Polygon, iCadis), true, 'Cadis 19: un polígon (té geometria)');
  eq(await p.evaluate((i) => capes[i].forma instanceof L.CircleMarker, iHosp), true, 'Hospitalet 147: un punt (sense geometria)');
  eq(await p.evaluate(() => [document.getElementById('f-turisme').value, CLASSIFS]), ['no', ['II', 'III', 'L18 Cert', '']],
     'per defecte, sense allotjaments turístics; una casella per cada classificació (i la buida, al final)');

  seccio('Colors: mana el pitjor');
  eq(await vista(iCadis), { color: 'vermell', acts: ['1447', '1403'], revisar: false, alMapa: true }, 'Cadis 19: vermell (1447 precintada) amb 1403 en groc');
  eq((await vista(iHosp)).color, 'verd', 'Hospitalet 147: verd (favorable)');
  eq((await vista(iHosp)).revisar, true, 'i marcada per revisar: activitat en un local marcat com a buit');
  eq(await p.evaluate((i) => capes[i].forma.options.dashArray, iHosp), '5,4', 'amb la vora discontínua');
  eq((await vista(iBuit)).alMapa, false, 'el local buit sol: no es pinta per defecte');
  eq(await p.evaluate(() => ['vermell', 'groc', 'blau', 'verd', 'buits'].map((k) => document.getElementById('n-' + k).textContent)),
     ['1', '1', '1', '1', '2'], 'recomptes: una de cada color i dos locals buits');

  seccio('Filtres');
  await p.uncheck('#f-vermell');
  eq((await vista(iCadis)).color, 'groc', 'sense les precintades, Cadis 19 passa a groc (1403)');
  await p.uncheck('#f-groc');
  eq((await vista(iCadis)).alMapa, false, 'i sense requeriments, ja no es pinta');
  await p.check('#f-vermell'); await p.check('#f-groc');
  await p.check('#f-buits');
  eq(await vista(iBuit), { color: 'gris', acts: [], revisar: false, alMapa: true }, 'locals buits: el sol es pinta en gris');
  eq(await p.evaluate((i) => capes[i].forma.options.fillColor, iBuit), '#b0b0b0', 'gris de debò');
  await p.uncheck('#f-buits');
  await p.selectOption('#f-revisar', 'mb');
  eq([(await vista(iCadis)).alMapa, (await vista(iHosp)).alMapa], [false, true], 'per revisar «local marcat com a buit»: només Hospitalet');
  await p.selectOption('#f-revisar', '');

  seccio('Allotjaments turístics (CCAE 552/5520)');
  const actsHosp = async () => (await vista(iHosp)).acts;
  eq(await actsHosp(), ['9'], 'per defecte, l\'hotel (30) no surt');
  check((await p.textContent('#f-turisme')).includes('Només allotjaments turístics (1)'), 'el desplegable diu quants n\'hi ha');
  await p.selectOption('#f-turisme', 'nomes');
  eq(await actsHosp(), ['30'], '«Només allotjaments turístics»: només l\'hotel');
  eq((await vista(iCadis)).alMapa, false, 'i la resta de parcel·les, fora');
  await p.selectOption('#f-turisme', 'tot');
  eq(await actsHosp(), ['9', '30'], '«Totes»: les dues');
  await p.selectOption('#f-turisme', 'no');

  seccio('Classificació (annex)');
  const iII = await p.evaluate(() => CLASSIFS.indexOf('II'));
  await p.uncheck('#fc-' + iII);
  eq((await vista(iCadis)).acts, ['1447'], 'sense l\'annex II, el 1403 (II) desapareix');
  eq(await p.textContent('#nc-' + iII), '1', 'i la casella diu quantes n\'hi ha');
  await p.check('#fc-' + iII);

  seccio('Per revisar: coordenada fora de la parcel·la');
  await p.selectOption('#f-revisar', 'ne');
  eq((await vista(iCadis)).acts, ['1403'], 'coordenada fora: el 1403 (la seva UTM cau lluny de la parcel·la)');
  check((await p.textContent('#ajuda-revisar')).includes('vermell'), 'amb l\'explicació a sota');
  check((await p.textContent('#f-revisar')).includes('Coordenada UTM fora de la parcel·la o sense (ID en vermell) (1)'), 'i el recompte al desplegable');
  await p.selectOption('#f-revisar', '');

  seccio('Etiquetes: a la coordenada UTM i segons el zoom');
  const etiqueta = (i) => p.evaluate((i) => {
    const t = capes[i].etiqs.filter((e) => e.alMapa).map((e) => (e.def.v ? 'V:' : '') + e.tt.getElement().textContent.trim());
    return t.length ? t.join(' | ') : null;
  }, i);
  await p.evaluate((i) => map.setView(PARCELES[i].c, 15, { animate: false }), iCadis);
  eq(await etiqueta(iCadis), null, 'zoom 15: cap etiqueta');
  await p.evaluate((i) => map.setView(PARCELES[i].c, 16.5, { animate: false }), iCadis);
  eq(await etiqueta(iCadis), '1447 | V:1403', 'zoom 16,5: el 1447 a la seva coordenada i el 1403 (fora de la parcel·la) en vermell');
  // El 1447, a la seva coordenada UTM (a prop de la façana de baix), DINS de la
  // parcel·la, emmarcat amb el color del seu estat (vermell: precintada).
  const ent = await p.evaluate((i) => {
    const e = capes[i].etiqs.filter((x) => !x.def.v)[0];
    const ll = e.tt.getLatLng();
    const dins = capes[i].forma.getBounds().contains(ll) && ll.lat > PARCELES[i].c[0] - 0.001;
    return { dir: e.def.d, xip: e.tt.getElement().querySelector('.xip').className, dins: dins, sotaCentre: ll.lat < PARCELES[i].c[0] };
  }, iCadis);
  eq(ent, { dir: 't', xip: 'xip xip-vermell', dins: true, sotaCentre: true }, 'a l\'entrada (a baix), dins la parcel·la, creixent cap a dins, amb el marc del seu color');
  eq(await p.evaluate((i) => capes[i].etiqs.filter((x) => x.def.v)[0].tt.getElement().querySelector('.xip').className, iCadis),
     'xip xip-err', 'la no trobada: el text en vermell');
  // La LÍNIA DE PUNTS de l'etiqueta (UTM de l'Excel d'activitats) al punt de la
  // parcel·la al Cadastre.
  const lin = await p.evaluate((i) => {
    const e = capes[i].etiqs.filter((x) => !x.def.v)[0];
    return e.linia ? { alMapa: map.hasLayer(e.linia), dash: e.linia.options.dashArray, color: e.linia.options.color,
                       punts: e.linia.getLatLngs().map((q) => [q.lat, q.lng]), c: e.def.c, r: e.def.r } : null;
  }, iCadis);
  check(lin !== null && lin.alMapa && lin.dash === '1,4', 'una línia de punts surt de l\'etiqueta del 1447');
  eq(lin && lin.punts, lin && [lin.c, lin.r], '...i va fins al punt de la parcel·la al Cadastre');
  eq(await p.evaluate((i) => capes[i].etiqs.filter((x) => x.def.v)[0].linia, iCadis), null, 'la vermella del centre no en porta');
  await p.evaluate((i) => map.setView(PARCELES[i].c, 18.5, { animate: false }), iCadis);
  eq(await etiqueta(iCadis), '1447 | V:1403', 'zoom 18,5: només els ID (el local/planta/porta tapava les naus: és a la fitxa)');
  eq(await p.evaluate(() => document.querySelectorAll('.leaflet-tooltip.ent .sub').length), 0, 'cap text de local damunt del plànol');
  // Dotze ID a la mateixa porta (Sant Ferran): de quatre en quatre, no una columna.
  eq(await p.evaluate(() => {
    const vis = {}; const g = [];
    for (let i = 1; i <= 12; i++) { g.push(String(i)); vis[String(i)] = { e: 'blau' }; }
    const d = document.createElement('div'); d.innerHTML = textEntrada({ g: g, v: 0 }, vis, 18.5, null);
    return [d.querySelectorAll('.xip').length, d.querySelectorAll('br').length, textEntrada({ g: g, v: 0 }, vis, 16.5, null).includes('+8')];
  }), [12, 2, true], '12 ID a la mateixa porta: tres files de quatre de prop, i 4 + «+8» a mig zoom');
  await p.uncheck('#f-etiq');
  eq(await etiqueta(iCadis), null, 'i es poden amagar');
  eq(await p.evaluate((i) => map.hasLayer(capes[i].etiqs.filter((x) => !x.def.v)[0].linia), iCadis), false, 'i la línia s\'amaga amb l\'etiqueta');
  await p.check('#f-etiq');

  seccio('El plànol del Cadastre (MapaFons.js, el mateix que Coordenades)');
  eq(await p.evaluate(() => [document.getElementById('f-cadastre').checked, map.hasLayer(FONS.cadastre)]), [false, false], 'apagat per defecte');
  await p.check('#f-cadastre');
  eq(await p.evaluate(() => [map.hasLayer(FONS.cadastre), document.querySelector('.leaflet-control-layers-overlays input').checked]), [true, true],
     'la casella del lateral encén la capa comuna, i el selector ho diu');
  await p.uncheck('#f-cadastre');
  eq(await p.evaluate(() => map.hasLayer(FONS.cadastre)), false, 'i l\'apaga');

  seccio('La fitxa');
  await p.evaluate((i) => obrePopup(i), iCadis);
  const fitxa = await p.textContent('.leaflet-popup-content');
  check(fitxa.includes('1447') && fitxa.includes('EL RACO') && fitxa.includes('PRECINTADA'), 'hi ha la precintada, amb el nom');
  check(fitxa.includes('(Cadastre)'), 'i diu que la planta/porta surt del Cadastre');
  // Fitxa de la PARCEL.LA: a cada fila, el titular i a sota l'activitat.
  check(fitxa.includes('BAR EL RACO SL') && fitxa.includes('BAR'), 'a la fitxa de la parcel·la, cada fila diu el titular i l\'activitat');
  // Fitxa d'UNA activitat: el color i l'ID amb el titular a dalt; a sota
  // l'activitat i l'estat; el CONTACTE amb els telefons per trucar.
  const fActT = await p.evaluate(() => {
    const d = document.createElement('div'); d.innerHTML = htmlFitxaActivitat('1447');
    const cap = d.querySelector('.cap');
    return { h3: d.querySelector('h3').textContent, sw: !!(cap && cap.firstElementChild.classList.contains('sw')),
             sub: d.querySelector('.sub').textContent, blocs: [...d.querySelectorAll('.bloc .tit')].map((t) => t.textContent),
             ct: [...d.querySelectorAll('.ct')].map((c) => c.textContent),
             tels: [...d.querySelectorAll('a.tel')].map((a) => [a.getAttribute('href'), a.textContent.trim()]) };
  });
  eq(fActT.h3, 'ID 1447 · BAR (Classif: III)', 'fitxa d\'una activitat: a dalt, el color davant de l\'ID, l\'ACTIVITAT i la classificació (el titular és al contacte)');
  check(fActT.sw, '...amb el quadre del color al davant');
  check(fActT.sub.startsWith('PRECINTADA') && !fActT.sub.includes('EL RACO SL') && !fActT.sub.startsWith('BAR'), 'a sota, l\'estat');
  eq(fActT.blocs, ['Contacte', 'Establiment'], 'i dos blocs: el contacte i l\'establiment');
  const fEst = await p.evaluate(() => { const d = document.createElement('div'); d.innerHTML = htmlFitxaActivitat('1403'); return [...d.querySelectorAll('.bloc')][1].textContent; });
  check(fEst.includes('Adreça (BBDD): C CADIS 21') && fEst.includes('Adreça (Cadastre): no trobada (Local 5)'), 'l\'establiment: l\'adreça de la BBDD i la del Cadastre (aquí no hi ha el portal) amb el local entre parèntesis');
  const fEst2 = await p.evaluate(() => { const d = document.createElement('div'); d.innerHTML = htmlFitxaActivitat('1447'); return [...d.querySelectorAll('.bloc')][1].textContent; });
  check(fEst2.includes('Adreça (Cadastre), 2 establiments:') && fEst2.includes('CL CADIS 19 (Esc. 1 - Pl. 2 - Pt. 16)') && fEst2.includes('(Local 7)'), 'amb dos establiments, un per línia: l\'adreça del Cadastre i el seu local');
  check(fActT.ct.length === 2 && fActT.ct[0].includes('Raó social') && fActT.ct[0].includes('BAR EL RACO SL') && fActT.ct[1].includes('Representant legal') && fActT.ct[1].includes('PERE PROVA PROVA'), 'el contacte: la raó social i el representant legal, amb el nom');
  eq(fActT.tels, [['tel:+34600111222', '📞 600 111 222'], ['tel:+34611222333', '📞 611 222 333'], ['tel:+34934445566', '📞 934 445 566']], 'cada telèfon és un botó per trucar (tel:, amb el +34)');
  eq(await p.evaluate(() => [...document.querySelectorAll('.leaflet-popup-content a.tel')].map((a) => a.title)), ['Trucar (Raó social)', 'Trucar (Representant legal)', 'Trucar (Representant legal)'],
     'a la fitxa de la parcel·la, cada telèfon diu de qui és');
  check(await p.evaluate(() => map.getContainer().classList.contains('amb-fitxa')), 'amb una fitxa oberta, el mapa ho sap (al mòbil hi amaga el zoom i les capes, que la tapaven)');
  const fSense = await p.evaluate(() => { const d = document.createElement('div'); d.innerHTML = htmlFitxaActivitat('9'); return d.querySelector('.bloc').textContent; });
  check(fSense.includes('ACME INVERSIONS SL') && !fSense.includes('Representant'), 'sense representant ni telèfon, només la raó social');
  check(fitxa.includes('Requeriment') && fitxa.includes('2 informes'), 'la de requeriment, amb el nombre d\'informes');
  check(fitxa.includes('1 local buit'), 'i el local buit (el duplicat del GIA no hi compta)');
  eq(await p.evaluate(() => [...document.querySelectorAll('.leaflet-popup-content td.gia')].map((t) => t.textContent)), ['1447', '1403'],
     'una fila per ACTIVITAT: el 1447, amb dos establiments, surt un sol cop');
  check(fitxa.includes('2 establiments:') && fitxa.includes('Local 7'), '...amb els seus dos establiments');
  check(fitxa.includes('també com a BUIT (establiment 8)'), 'i l\'avís del local buit duplicat al GIA');
  check((await p.innerHTML('.leaflet-popup-content')).includes('rc1=2295827&amp;rc2=DF2729E'), 'amb l\'enllaç a la fitxa del Cadastre');
  check(fitxa.includes('Esc. 1 - Pl. 2 - Pt. 16') && fitxa.includes('Local 5'), 'el local/planta/porta, a la fitxa (ja no al plànol)');
  check(fitxa.includes('Adreça (BBDD): C CADIS 21'), 'l\'adreça de la base d\'activitats (BBDD), amb el seu nom');
  check(fitxa.includes('Adreça (Cadastre): CL CADIS 19'), 'i la del Cadastre (el portal amb el seu número), diferenciada');
  check(fitxa.includes('la coordenada UTM cau fora de la parcel·la'), 'la que va en vermell diu per què');
  check(!fitxa.includes('situa'), 'res de situar a mà: mana la coordenada de l\'Excel');
  check(fitxa.includes('Adreces al Cadastre: CL CADIS 19'), 'i les de la parcel·la al Cadastre, a dalt');

  seccio('Clic a un ID: la fitxa d\'aquella activitat');
  await p.evaluate(() => map.closePopup());
  check(await p.evaluate(() => !map.getContainer().classList.contains('amb-fitxa')), 'i en tancar-la, els botons del mapa tornen');
  await p.evaluate((i) => map.setView(PARCELES[i].c, 18.5, { animate: false }), iCadis);
  eq(await p.evaluate((i) => capes[i].etiqs.filter((x) => !x.def.v)[0].tt.options.direction, iCadis), 'center',
     'l\'etiqueta, centrada al seu punt (on acaba la línia de punts)');
  await p.locator('.leaflet-tooltip.ent .xip[data-g="1447"]').click();
  const fAct = await p.locator('.leaflet-popup-content').last().textContent();
  check(fAct.includes('ID 1447') && fAct.includes('2 establiments:') && !fAct.includes('1403'), 'només el 1447, amb els seus establiments (cap altra activitat)');
  check(fAct.includes('Totes les activitats de 2295827DF2729E'), 'i un enllaç a tota la parcel·la');
  await p.locator('.leaflet-popup-content a', { hasText: 'Totes les activitats' }).last().click();
  await p.waitForFunction(() => { const c = [...document.querySelectorAll('.leaflet-popup-content')].pop(); return c && c.textContent.includes('1403'); }, null, { timeout: 3000 });
  check(true, 'que obre la fitxa de la parcel·la, amb totes');
  await p.evaluate(() => map.closePopup());
  await p.selectOption('#f-revisar', 'bd');
  eq((await vista(iCadis)).acts, ['1447'], 'per revisar «local buit duplicat al GIA»: el 1447');
  await p.selectOption('#f-revisar', '');

  seccio('Cercador');
  await p.fill('#cerca', '144');
  eq(await p.locator('#resultats div').count(), 1, 'per ID GIA (començament): 1447');
  await p.locator('#resultats div').first().click();
  check((await p.textContent('.leaflet-popup-content')).includes('EL RACO'), 'i en clicar-hi, s\'obre la fitxa');
  await p.fill('#cerca', 'hospitalet');
  eq(await p.locator('#resultats div').count(), 2, 'per adreça (també l\'hotel, que el filtre amaga)');
  await p.uncheck('#f-verd');
  await p.fill('#cerca', 'acme');
  check((await p.textContent('#resultats')).includes('amagada pel filtre'), 'troba també el que el filtre amaga, i ho diu');
  await p.check('#f-verd');

  seccio('Buscar una adreça i clavar-hi la xinxeta');
  const adreces = () => p.evaluate(() => [...document.querySelectorAll('#adreces div')].filter((d) => !d.hidden).map((d) => d.textContent.trim()));
  const xinx = () => p.evaluate(() => xinxetes.map((x) => [x.getLatLng().lat, x.getLatLng().lng, x.getElement().querySelector('.text').textContent]));
  const portal = (via, num) => p.evaluate(([v, n]) => numerosDe(PORTALS.find((c) => c.v === v)).find((x) => x.num === n).c, [via, num]);
  const demanades = [];
  let resposta = null;
  await ctx.route(/eines\.icgc\.cat/, (route) => {
    demanades.push(new URL(route.request().url()).searchParams.get('text'));
    if (!resposta) { route.abort(); return; }
    route.fulfill({ status: 200, contentType: 'application/json', headers: { 'Access-Control-Allow-Origin': '*' }, body: JSON.stringify(resposta) });
  });
  for (const q of ['Cadis 19', 'C/ Cádiz, 19'.replace('Cádiz', 'Càdis'), 'carrer de cadis 19 local 2, 08940 Cornellà de Llobregat', 'cadis, núm. 19']) {
    await p.fill('#cerca', q);
    eq(await adreces(), ['📍 CL CADIS 19'], '«' + q + '» troba el portal');
  }
  await p.press('#cerca', 'Enter');
  let x = await xinx();
  eq(x.map((v) => v.slice(0, 2)), [await portal('CL CADIS', '19')], 'Intro clava la xinxeta a la coordenada exacta del portal');
  check(x[0][2].startsWith('CL CADIS 19') && !x[0][2].includes('APROXIMAT'), 'amb l\'adreça a sobre');
  check(await p.evaluate(() => map.getZoom() >= ZOOM_LLISTA && map.getBounds().contains(xinxetes[0].getLatLng())), 'i el mapa s\'hi acosta, amb els ID de la zona');
  // La PUNTA del dibuix és el punt (no el centre ni la cantonada).
  const punta = await p.evaluate(() => { const r = xinxetes[0].getElement().querySelector('svg').getBoundingClientRect(), m = map.getContainer().getBoundingClientRect(), c = map.latLngToContainerPoint(xinxetes[0].getLatLng()); return [Math.abs(r.left + r.width / 2 - m.left - c.x), Math.abs(r.bottom - m.top - c.y)]; });
  check(punta[0] <= 1.5 && punta[1] <= 1.5, 'la punta de la xinxeta cau al punt (' + punta + ')');
  if (process.env.CAPTURA) { await p.screenshot({ path: process.env.CAPTURA }); }
  await p.fill('#cerca', 'doctor ferran 46');
  eq(await adreces(), ['📍 CL DR FERRAN 46'], '«doctor» i «DR» són el mateix');
  await p.fill('#cerca', 'onze de setembre 5');
  await p.locator('#adreces div').first().click();
  eq((await xinx()).length, 1, 'una de nova treu l\'anterior');
  await p.locator('.xinxeta button').click();
  eq(await xinx(), [], 'i amb la × es treu');
  await p.fill('#cerca', 'cadis');
  eq(await adreces(), ['📍 CL CADIS · tot el carrer'], 'només el carrer: el carrer sencer');
  await p.press('#cerca', 'Enter');
  eq(await xinx(), [], '...sense clavar res a cap número');
  await p.fill('#cerca', '1447');
  eq(await adreces(), [], 'un ID GIA no es busca com a adreça');
  await p.press('#cerca', 'Enter');
  check((await p.textContent('.leaflet-popup-content')).includes('EL RACO'), 'i Intro obre la seva fitxa');
  // El número que no hi és: el més proper de la mateixa banda, i ho diu.
  await p.fill('#cerca', 'cadis 23');
  eq((await adreces()).map((t) => t.split(' · ')[0]), ['🔍 Buscar cadis 23 a l\'ICGC', '📍 CL CADIS 19'], 'el 23 no hi és: l\'ICGC, o el 19 (senar) i no el 24');
  eq(demanades, [], 'fins aquí, res a Internet: només si l\'usuari ho demana');
  await p.locator('#adreces div').nth(1).click();
  check((await xinx())[0][2].includes('APROXIMAT'), 'i la xinxeta diu que és aproximada');
  await p.fill('#cerca', 'cadis 23');
  await p.press('#cerca', 'Enter');
  await p.waitForFunction(() => /No s'ha pogut/.test(document.getElementById('avis-adreces').textContent), null, { timeout: 5000 });
  check(true, 'l\'ICGC no respon: ho diu');
  eq(demanades, ['cadis 23, Cornellà de Llobregat'], 'i només hi va l\'adreça');
  // La forma de les respostes és la del servei de debò (mirada el desembre de 2026).
  const fet = (lon, lat, portal, via, municipi = 'Cornellà de Llobregat') => ({ type: 'Feature', geometry: { type: 'Point', coordinates: [lon, lat] },
    properties: { layer: 'address', portal: portal, nom_via: via, municipi: municipi, etiqueta: 'Carrer de ' + via + ' ' + portal + ', ' + municipi } });
  const base = await portal('CL CADIS', '19');
  const lonXinx = async () => Math.round(((await xinx())[0][1] - base[1]) * 1e6);
  const espera = (re) => p.waitForFunction((r) => new RegExp(r).test((document.querySelector('.xinxeta .text') || {}).textContent || ''), re, { timeout: 5000 });
  resposta = { features: [fet(base[1] + 0.009, base[0], '23', 'Cadis', 'l\'Hospitalet de Llobregat'), fet(base[1] + 0.001, base[0], '23', 'les Flors'),
                          fet(base[1] + 0.003, base[0], '23 B', 'Cadis'), fet(base[1] + 0.004, base[0], '21', 'Cadis'), fet(base[1] + 0.002, base[0], '23', 'Cadis <b>x</b>')] };
  await p.press('#cerca', 'Enter');
  await espera('segons l\'ICGC');
  eq([await lonXinx(), (await xinx())[0][2].includes('<b>x</b> 23')], [2000, true], 'de l\'ICGC, el 23 del carrer Cadis de Cornellà: ni l\'Hospitalet, ni un altre carrer, ni el 23 B (i el text, escapat)');
  resposta = { features: [fet(base[1] + 0.005, base[0], '9', 'Cadis'), fet(base[1] + 0.004, base[0], '21', 'Cadis')] };
  await p.press('#cerca', 'Enter');
  await espera('no té el número 23');
  eq(await lonXinx(), 4000, 'si no té el 23, el més proper, i diu que és aproximat');
  await p.evaluate(() => treuXinxetes());
  resposta = { features: [fet(base[1] + 0.001, base[0], '23', 'les Flors')] };
  await p.press('#cerca', 'Enter');
  await p.waitForFunction(() => /Vols dir/.test(document.getElementById('avis-adreces').textContent), null, { timeout: 5000 });
  eq(await xinx(), [], 'un altre carrer: no el clava sol');
  await p.locator('#adreces div', { hasText: 'les Flors 23' }).click();
  eq((await xinx()).length, 1, '...el proposa, i es clava si l\'usuari el tria');
  await p.evaluate(() => treuXinxetes());
  resposta = { features: [fet(base[1], base[0], '23', 'Cadis', 'l\'Hospitalet de Llobregat')] };
  await p.press('#cerca', 'Enter');
  await p.waitForFunction(() => /tampoc troba/.test(document.getElementById('avis-adreces').textContent), null, { timeout: 5000 });
  eq(await xinx(), [], 'i si només és d\'un altre municipi, no la clava');
  await p.evaluate(() => treuXinxetes());
  await p.fill('#cerca', '');
  eq(await adreces(), [], 'buit: cap proposta');

  seccio('Baixar el CSV');
  const [baixada] = await Promise.all([p.waitForEvent('download'), p.click('text=Baixar la llista')]);
  const csv = fs.readFileSync(await baixada.path(), 'utf8');
  check(csv.charCodeAt(0) === 0xfeff, 'amb BOM (l\'Excel l\'obre amb els accents bé)');
  const linies = csv.replace(/^﻿/, '').trim().split('\r\n');
  eq(linies.length, 5, 'capçalera + les quatre activitats que es veuen');
  check(linies[0].startsWith('ID GIA;Titular;Activitat'), 'separat per ;');

  seccio('El fons del mapa (MapaFons.js)');
  // OpenStreetMap rebutja les pagines obertes des del disc ("Access blocked"):
  // cap peticio hi ha d'anar.
  eq(peticions.filter((u) => /openstreetmap\.org/.test(u)).length, 0, 'cap rajola es demana a OpenStreetMap');
  check(peticions.some((u) => /geoserveis\.icgc\.cat/.test(u)), 'el primer fons es el de l\'ICGC');
  // Aqui no respon cap fons (totes les rajoles s'avorten): es diu, i el mapa
  // segueix funcionant.
  await p.waitForFunction(() => document.querySelector('.fons-avis') && /Cap fons/.test(document.querySelector('.fons-avis').textContent), null, { timeout: 15000 });
  check(true, 'si cap fons no respon, ho diu (i les dades hi són igual)');

  // Si l'ICGC no respon i Esri si, passa SOL a Esri.
  const ctx2 = await nav.newContext({ viewport: { width: 1280, height: 800 } });
  await serveixLeaflet(ctx2);
  const serveix = (route) => route.fulfill({ body: PNG_1x1, contentType: 'image/png' });
  await ctx2.route(/arcgisonline\.com/, serveix);
  const p2 = await ctx2.newPage();
  p2.on('pageerror', (e) => errors.push(String(e)));
  await p2.goto(pathToFileURL(path.join(TMP, 'Planol.html')).href);
  await p2.waitForFunction(() => typeof FONS !== 'undefined' && FONS.actiu() === 'Mapa (Esri)', null, { timeout: 15000 });
  check((await p2.textContent('.fons-avis')).includes('ara es veu «Mapa (Esri)»'), 'l\'ICGC no respon: passa sol a Esri, i ho diu');
  eq(await p2.evaluate(() => FONS_MAPA.map((f) => f.nom)), ['Mapa (ICGC)', 'Ortofoto (ICGC)', 'Mapa (Esri)'],
     'CARTO ja no hi és (demana clau: pinta «API KEY REQUIRED» i el recanvi no ho veu)');
  // Ara l'ICGC respon: l'usuari tria l'ortofoto amb el selector.
  await ctx2.route(/geoserveis\.icgc\.cat/, serveix);
  const iCadis2 = await p2.evaluate(() => PARCELES.findIndex((x) => x.k === '2295827DF2729E'));
  const vora = () => p2.evaluate((i) => [capes[i].forma.options.color, capes[i].forma.options.weight], iCadis2);
  const voraMapa = await vora();
  await p2.hover('.leaflet-control-layers');
  await p2.locator('.leaflet-control-layers label', { hasText: 'Ortofoto (ICGC)' }).click();
  eq(await p2.evaluate(() => FONS.actiu()), 'Ortofoto (ICGC)', 'el selector canvia el fons');
  eq(await vora(), ['#ffffff', 2.5], 'sobre l\'ortofoto, la vora de les parcel·les és blanca i més gruixuda (es distingeix de la foto)');
  check(voraMapa[0] !== '#ffffff', 'i sobre el mapa, la de sempre');
  await p2.reload();
  await p2.waitForFunction(() => typeof FONS !== 'undefined', null, { timeout: 10000 });
  eq(await p2.evaluate(() => FONS.actiu()), 'Ortofoto (ICGC)', 'en tornar a obrir el mapa, es recorda');
  eq(await vora(), ['#ffffff', 2.5], 'i ja surt amb la vora blanca');
  // Si el que ha triat l'usuari deixa de respondre, tampoc es queda sense fons.
  await ctx2.unroute(/geoserveis\.icgc\.cat/);
  await p2.reload();
  await p2.waitForFunction(() => typeof FONS !== 'undefined' && FONS.actiu() === 'Mapa (Esri)', null, { timeout: 15000 });
  check(true, 'el fons triat no respon: en torna a posar un que sí');
  eq((await vora())[0] !== '#ffffff', true, 'i la vora torna a ser la de sempre');
  await ctx2.close();

  seccio('Errors de JavaScript');
  eq(errors, [], 'cap error de JavaScript');
} catch (e) {
  comptes.fail++;
  console.log('  FAIL la prova ha petat: ' + (e && e.stack || e));
} finally {
  await nav.close();
  fs.rmSync(TMP, { recursive: true, force: true });
}
process.exit(resultat('PLANOL'));
