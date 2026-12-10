// ISGAB Board webb (Claude 2026-12-02, Love). Läser anlöpsjournalerna direkt ur SharePoint via Microsoft Graph.
// Vyer: ?vy=hm (Slite, ersätter TV HM), ?vy=nk (Storugns, ersätter TV NK) och ?vy=board (flikar, ersätter ISGAB Board).
'use strict';

const KLIENT = 'dec3f529-4a4e-4208-91be-5c9ff7d64e65';            // Entra-appen "ISGAB Board webb"
const TENANT = '9f5d2c79-0039-4c9a-885c-2ec1d0c4a701';
const SCOPES = ['Sites.ReadWrite.All', 'Files.ReadWrite.All'];
const SAJT = 'gotlandshipping.sharepoint.com:/sites/IslandShippingGotlandAB';
const G = 'https://graph.microsoft.com/v1.0';
const MAPP_FORHAND = 'Board-forhandsbild';
const MAPP_ARKIV = 'Board-arkiv';
const LISTA_ETA = 'Board ETA';
const LOKAL = /^(localhost|127\.0\.0\.1)$/.test(location.hostname);   // lokal server (Windows) med Dropbox-arkiv
const INTERVALL = 10000;      // journalmapparna var 10:e s
const INTERVALL_ETA = 10000;   // ETA-listan och förhandsbilderna var 10:e s

const VYER = {
  hm: {
    titel: 'Slite',
    topp: { namn: 'Oceankajen', mapp: 'Board', rader: 2, kol: 10 },
    botten: [
      { namn: 'Cementkajen', mapp: 'Board-Cementkajen', n: 7 },
      { namn: 'Läktring', mapp: 'Board-Laktring', n: 3 },
      { namn: 'Väntar BL', mapp: 'Board-VantarBL', n: 1 },
    ],
    upp: [['Oceankajen', 'Board'], ['Cementkajen', 'Board-Cementkajen'], ['Läktring', 'Board-Laktring']],
    flytt: { 'Board': ['Läktring', 'Board-Laktring'], 'Board-Cementkajen': ['Väntar BL', 'Board-VantarBL'] },
  },
  nk: {
    titel: 'Storugns',
    topp: { namn: 'Storugns', mapp: 'Board-Storugns', rader: 2, kol: 10 },
    botten: [{ namn: 'Andra Hamnar', mapp: 'Board-AndraHamnar', n: 10 }],
    upp: [['Storugns', 'Board-Storugns'], ['Andra Hamnar', 'Board-AndraHamnar']],
    flytt: {},
  },
  // ISGAB Board (kontoret): flikar som i Power Apps-appen, 5 kolumner × 2 rader
  board: {
    titel: 'ISGAB Board', flikvy: true, kol: 5,
    flikar: [
      { namn: 'Oceankajen', rader: [[{ mapp: 'Board', n: 5 }], [{ mapp: 'Board', n: 5, fran: 5 }]], upp: [['Oceankajen', 'Board']] },
      { namn: 'Cementkajen + Läktring',
        rader: [[{ namn: 'Cementkajen', mapp: 'Board-Cementkajen', n: 5 }],
                [{ namn: 'Cementkajen', mapp: 'Board-Cementkajen', n: 1, fran: 5 }, { namn: 'Läktring', mapp: 'Board-Laktring', n: 3 },
                 { namn: 'Väntar BL', mapp: 'Board-VantarBL', n: 1 }]],
        upp: [['Cementkajen', 'Board-Cementkajen'], ['Läktring', 'Board-Laktring']] },
      { namn: 'Storugns', rader: [[{ mapp: 'Board-Storugns', n: 5 }], [{ mapp: 'Board-Storugns', n: 5, fran: 5 }]], upp: [['Storugns', 'Board-Storugns']] },
      { namn: 'Andra Hamnar', rader: [[{ mapp: 'Board-AndraHamnar', n: 5 }], [{ mapp: 'Board-AndraHamnar', n: 5, fran: 5 }]], upp: [['Andra Hamnar', 'Board-AndraHamnar']] },
      { namn: 'Överblick', overblick: true, upp: [] },
    ],
    flytt: { 'Board': ['Läktring', 'Board-Laktring'], 'Board-Cementkajen': ['Väntar BL', 'Board-VantarBL'] },
  },
};
const NAMN = { 'Board': 'Oceankajen', 'Board-Cementkajen': 'Cementkajen', 'Board-Laktring': 'Läktring', 'Board-VantarBL': 'Väntar BL',
  'Board-Storugns': 'Storugns', 'Board-AndraHamnar': 'Andra Hamnar' };

// ---------- Tillstånd ----------
const qs = new URLSearchParams(location.search);
if (qs.get('vy')) try { localStorage.setItem('boardVy', qs.get('vy')); } catch (e) {}
let vyNamn = qs.get('vy') || (() => { try { return localStorage.getItem('boardVy'); } catch (e) { return null; } })() || 'hm';
if (!VYER[vyNamn]) vyNamn = 'hm';
const VY = VYER[vyNamn];
const MAPPAR = VY.flikvy ? Object.keys(NAMN) : [VY.topp.mapp, ...VY.botten.map(b => b.mapp)];
let flik = VY.flikvy ? (VY.flikar.find(f => f.namn === lasLage0('boardFlik')) || VY.flikar[0]) : null;
function lasLage0(n) { try { return localStorage.getItem(n); } catch (e) { return null; } }
if (VY.flikvy) document.body.classList.add('flikvy');
const uppVal = () => VY.flikvy ? flik.upp : VY.upp;

let msalApp, konto;
let sajtId, driveId, etaListId;
const mappId = {};               // mappnamn -> driveItem-id
const filer = {};                // mappnamn -> [driveItem]
let eta = new Map();             // listItemId (text) -> ETAText
let forhand = new Map();         // listItemId -> {id, name}
const bildCache = new Map();     // nyckel -> {url, tid}
let fragaSvar = null;            // väntande dubblettfråga; stängs dialogen med Esc/klick utanför räknas det som Avbryt
let fort = null;                // mappnamn i fortsättningsvyn, annars null
let visad = null;                // journal i stora vyn
let senasteSig = '';
let upptagen = false;
const kortData = new Map();      // driveItem-id -> journal som visas på ett kort

// ---------- Hjälp ----------
const $ = id => document.getElementById(id);
function status(text, typ = '', ms = 4000) {
  const s = $('status'); s.textContent = text; s.className = typ; s.style.display = text ? 'block' : 'none';
  clearTimeout(status.t); if (text && ms) status.t = setTimeout(() => { s.style.display = 'none'; }, ms);
}
function sparaLage(nyckel, v) { try { localStorage.setItem(nyckel, v); } catch (e) {} }
function lasLage(nyckel) { try { return localStorage.getItem(nyckel); } catch (e) { return null; } }

// ---------- Inloggning ----------
async function startaMsal() {
  msalApp = new msal.PublicClientApplication({
    // Omdirigering till sidans egen mapp: http://localhost:8767/ lokalt, https://<konto>.github.io/<repo>/ på webben
    auth: { clientId: KLIENT, authority: 'https://login.microsoftonline.com/' + TENANT, redirectUri: location.origin + location.pathname.replace(/[^/]*$/, '') },
    cache: { cacheLocation: 'localStorage' },
  });
  const svar = await msalApp.handleRedirectPromise();
  if (svar && svar.account) { konto = svar.account; sparaLage('boardKonto', konto.username); }
  // Välj det konto man senast loggade in med (det kan finnas flera i webbläsaren, t.ex. isgab@ och det egna)
  const alla = msalApp.getAllAccounts(), valt = lasLage('boardKonto');
  if (!konto) konto = alla.find(a => a.username === valt) || alla[0];
  if (!konto) { await msalApp.loginRedirect({ scopes: SCOPES }); return false; }
  msalApp.setActiveAccount(konto);
  return true;
}
async function token() {
  try {
    return (await msalApp.acquireTokenSilent({ scopes: SCOPES, account: konto })).accessToken;
  } catch (e) {
    await msalApp.acquireTokenRedirect({ scopes: SCOPES, account: konto });
    throw e;
  }
}
async function graf(sokvag, opt = {}) {
  const t = await token();
  const url = sokvag.startsWith('http') ? sokvag : G + sokvag;
  const h = Object.assign({ Authorization: 'Bearer ' + t }, opt.headers || {});
  const r = await fetch(url, Object.assign({}, opt, { headers: h }));
  if (opt.raw) return r;
  if (r.status === 204) return null;
  const j = await r.json().catch(() => null);
  if (!r.ok) throw new Error((j && j.error && j.error.message) || ('HTTP ' + r.status));
  return j;
}
async function grafAlla(sokvag) {
  let ut = [], nasta = sokvag;
  while (nasta) { const j = await graf(nasta); ut = ut.concat(j.value || []); nasta = j['@odata.nextLink']; }
  return ut;
}

// ---------- Hämtning ----------
const fel = {};
async function forbered() {
  const sajt = await graf('/sites/' + SAJT + '?$select=id');
  sajtId = sajt.id;
  driveId = (await graf('/sites/' + sajtId + '/drive?$select=id')).id;
  for (const m of [...MAPPAR, MAPP_FORHAND, MAPP_ARKIV]) {
    try { mappId[m] = (await graf('/drives/' + driveId + '/root:/' + encodeURIComponent(m) + '?$select=id')).id; }
    catch (e) { console.warn('Mapp saknas', m, e); fel[m] = e.message; }
  }
  const listor = await graf('/sites/' + sajtId + "/lists?$select=id,displayName&$filter=displayName eq '" + LISTA_ETA + "'");
  etaListId = listor.value[0] && listor.value[0].id;
  const saknas = MAPPAR.filter(m => !mappId[m]);
  if (saknas.length) throw new Error('hittar inte mapparna ' + saknas.join(', ') + ' (' + fel[saknas[0]] + ') – inloggad som ' + (konto && konto.username));
}
const SEL = '$select=id,name,lastModifiedDateTime,webUrl,file,sharepointIds&$top=999';
async function hamtaMappar() {
  await Promise.all(MAPPAR.map(async m => {
    if (!mappId[m]) { filer[m] = []; return; }
    const lista = await grafAlla('/drives/' + driveId + '/items/' + mappId[m] + '/children?' + SEL);
    filer[m] = lista.filter(f => f.file && /\.(docx|xlsx)$/i.test(f.name));
  }));
}
async function hamtaEta() {
  if (etaListId) {
    const rader = await grafAlla('/sites/' + sajtId + '/lists/' + etaListId + '/items?$expand=fields($select=Title,ETAText)&$top=999');
    const ny = new Map();
    for (const r of rader) { const f = r.fields || {}; if (f.Title) ny.set(String(f.Title), f.ETAText || ''); }
    eta = ny;
  }
  if (mappId[MAPP_FORHAND]) {
    const lista = await grafAlla('/drives/' + driveId + '/items/' + mappId[MAPP_FORHAND] + '/children?$select=id,name,createdDateTime,lastModifiedDateTime&$top=999');
    const ny = new Map();
    for (const f of lista) {
      const m = /^(\d+)-(\d{14})\.xlsx$/i.exec(f.name); if (!m) continue;
      // Bara färdiga kopior (Love 2026-12-08: förhandsbilden visade SANT/FALSKT/####). Flödets kopia skapas först och
      // ändras sedan av Office-skriptet; är den inte ändrad efter att den skapades har skriptet inte körts (än) –
      // då visas föregående kopia. Sidans egna kopior får sitt riktiga namn först när de är klara (gorForhand).
      if (new Date(f.lastModifiedDateTime) - new Date(f.createdDateTime) < 1500) continue;
      const g = ny.get(m[1]); if (!g || g.name < f.name) ny.set(m[1], f);
    }
    forhand = ny;
  }
}

// ---------- ETA (samma regler som Power Apps-apparna) ----------
function etaPos(text) {
  const t = String(text || '').toUpperCase().split('BL-NR')[0];
  let a = /(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t), b = /\b(\d{2})(\d{2})(\d{2})(\D|$)/.exec(t), c = /(\d{1,2})\/(\d{1,2})/.exec(t);
  let dag = null;
  if (a) dag = [+a[1], +a[2], +a[3]];
  else if (b) dag = [2000 + +b[1], +b[2], +b[3]];
  else if (c) dag = [new Date().getFullYear(), +c[2], +c[1]];
  else {
    // ÅÅMM utan dag (t.ex. "2401" = januari 2024): räknas som början av månaden
    const d = /^\s*(\d{2})(\d{2})(\D|$)/.exec(t);
    if (d && +d[2] >= 1 && +d[2] <= 12) return ((2000 + +d[1]) * 10000 + +d[2] * 100) * 100;
  }
  if (!dag || !dag[1] || !dag[2]) return 9999999900;
  const k = /(\d{1,2})[:.](\d{2})/.exec(t), k2 = /\s(\d{2})(\d{2})(\s|$)/.exec(t);
  let tim;
  if (k) tim = +k[1] + +k[2] / 60;
  else if (k2) tim = +k2[1] + +k2[2] / 60;
  else if (t.includes('EAM')) tim = 4.01;
  else if (t.includes('LAM')) tim = 11.01;
  else if (t.includes('EPM')) tim = 17.01;
  else if (t.includes('LPM')) tim = 23.01;
  else if (t.includes('NOON')) tim = 12.01;
  else if (t.includes('AM')) tim = 11.99;
  else if (t.includes('PM')) tim = 23.99;
  else tim = 12.03;
  return (dag[0] * 10000 + dag[1] * 100 + dag[2]) * 100 + tim;
}
function sorterad(mapp) {
  return (filer[mapp] || []).map(f => {
    const id = String((f.sharepointIds && f.sharepointIds.listItemId) || '');
    return Object.assign(f, { spId: id, pos: etaPos(eta.get(id)), xlsx: /\.xlsx$/i.test(f.name) });
  }).sort(jamfor);
}
function jamfor(x, y) { return x.pos - y.pos || (y.lastModifiedDateTime > x.lastModifiedDateTime ? 1 : -1); }

// ---------- Förhandsbilder ----------
function bildkalla(f) {
  if (f.xlsx) {
    const p = forhand.get(f.spId); if (p) return { id: p.id, nyckel: p.name };
    // Förhandskopian (med ☒/☐) görs inom ett par minuter efter uppladdning. SharePoints egen bild av journalen
    // visar kryssrutorna som "##", så kortet visar i stället "Förhandsbild skapas …" (Love 2026-12-10).
    // Finns ingen kopia efter 5 minuter (t.ex. om den misslyckades) visas SharePoints bild ändå.
    if (Date.now() - new Date(f.lastModifiedDateTime).getTime() < 5 * 60000) return null;
    return { id: f.id, nyckel: f.id + '|' + f.lastModifiedDateTime + '|orig' };
  }
  return { id: f.id, nyckel: f.id + '|' + f.lastModifiedDateTime };
}
async function bildUrl(f, storlek) {
  const k = bildkalla(f); if (!k) return null;
  const nyckel = k.nyckel + '|' + storlek;
  const c = bildCache.get(nyckel);
  const farsk = Date.now() - new Date(f.lastModifiedDateTime).getTime() < 10 * 60000;
  if (c && Date.now() - c.tid < (farsk ? 15000 : 40 * 60000)) return c.url;
  try {
    const j = await graf('/drives/' + driveId + '/items/' + k.id + '/thumbnails?select=' + storlek);
    const url = j.value && j.value[0] && j.value[0][storlek] && j.value[0][storlek].url;
    if (url) { bildCache.set(nyckel, { url, tid: Date.now() }); return url; }
  } catch (e) { console.warn('Ingen bild', f.name, e.message); }
  return c ? c.url : null;
}

// ---------- Ritning ----------
const KORG = '<svg viewBox="0 0 24 24"><path d="M9 3h6l1 2h4v2H4V5h4l1-2zm-3 6h12l-1 12H7L6 9zm4 2v8h2v-8h-2zm4 0v8h2v-8h-2z"/></svg>';
function nyttKort(f) {
  const plats = document.createElement('div'); plats.className = 'plats';
  if (!f) return plats;
  const kort = document.createElement('div');
  kort.className = 'kort' + (f.xlsx ? ' xlsx' : '');
  kort.dataset.id = f.id;
  kortData.set(f.id, f);
  kort.innerHTML = '<div class="bild"><div class="saknas">' + f.name.replace(/\.(docx|xlsx)$/i, '') +
    (f.xlsx && !forhand.get(f.spId) ? '<br><small>Förhandsbild skapas …</small>' : '') + '</div></div>';
  const korg = document.createElement('button'); korg.className = 'korg'; korg.title = 'Ta bort'; korg.innerHTML = KORG;
  korg.addEventListener('click', ev => { ev.stopPropagation(); taBortDialog(f); });
  kort.addEventListener('click', () => visaStor(f));
  kort.appendChild(korg);
  plats.appendChild(kort);
  bildUrl(f, 'c700x990').then(async url => {
    if (!url) return;
    const b = await beskuren(url);   // vita kanter bort även på korten (Love 2026-12-10)
    const bild = kort.querySelector('.bild');
    const img = new Image(); img.alt = f.name; img.decoding = 'async'; img.dataset.kalla = url;
    img.onload = () => { bild.innerHTML = ''; bild.appendChild(img); };
    img.src = b.src;
  });
  return plats;
}
function band(namn, mapp, overskott, smaltBand) {
  const b = document.createElement('div'); b.className = 'band'; b.textContent = namn;
  if (overskott > 0) {
    const smal = smaltBand;   // bandet över en enda kolumn: knappen fyller bandet i stället för att täcka texten
    if (smal) { b.textContent = ''; b.classList.add('hel'); }
    const k = document.createElement('button'); k.className = 'fort';
    k.textContent = smal ? namn + ' +' + overskott : 'Fortsättning (' + overskott + ')';
    k.addEventListener('click', () => { fort = mapp; rita(true); });
    b.appendChild(k);
  }
  return b;
}
function rita(tvinga) {
  if (fort && sorterad(fort).length <= gransFor(fort)) fort = null;   // tom fortsättningsvy -> tillbaka
  const sig = JSON.stringify([fort, flik && flik.namn, MAPPAR.map(m => sorterad(m).map(f => f.id + f.lastModifiedDateTime + f.pos)), [...forhand.values()].map(p => p.name).sort().join()]);
  if (!tvinga && sig === senasteSig) return;
  senasteSig = sig;
  const tavla = $('tavla'); tavla.innerHTML = ''; kortData.clear();
  $('rubrik').textContent = fort ? 'Fortsättning ' + namnFor(fort) : (VY.flikvy ? flik.namn : VY.titel);
  $('rubrik').classList.toggle('fort', !!fort);
  // Lång rubrik (t.ex. "Cementkajen + Läktring") krymps så att den inte krockar med knapparna
  $('rubrik').style.fontSize = VY.flikvy ? 'min(' + (fort ? 4.5 : 5.5) + 'vh, ' + (50 / $('rubrik').textContent.length).toFixed(2) + 'vw)' : '';
  const hoger = $('hogerknappar'); hoger.innerHTML = '';
  if (VY.flikvy) ritaFlikknappar();
  $('uppladdning').classList.toggle('dold', !!VY.flikvy && (!!fort || !uppVal().length));

  if (fort) {
    const t = gransFor(fort), lista = sorterad(fort).slice(t);
    const tillbaka = document.createElement('button'); tillbaka.className = 'ruta'; tillbaka.textContent = 'Tillbaka';
    tillbaka.addEventListener('click', () => { fort = null; rita(true); });
    hoger.appendChild(tillbaka);
    const s = document.createElement('div'); s.className = 'sektion'; s.style.flex = '1';
    s.appendChild(band(namnFor(fort), fort, 0));
    const kol = VY.flikvy ? VY.kol : 10, rader = Math.max(2, Math.ceil(lista.length / kol));
    const g = document.createElement('div'); g.className = 'rutnat';
    g.style.flex = '1'; g.style.gridTemplateColumns = 'repeat(' + kol + ', 1fr)'; g.style.gridTemplateRows = 'repeat(' + rader + ', 1fr)';
    for (let i = 0; i < kol * rader; i++) g.appendChild(nyttKort(lista[i]));
    s.appendChild(g); tavla.appendChild(s);
    return;
  }
  if (VY.flikvy) { ritaFlik(tavla, hoger); return; }

  // Övre delen
  const tp = VY.topp, platserTopp = tp.rader * tp.kol, listaTopp = sorterad(tp.mapp);
  const s1 = document.createElement('div'); s1.className = 'sektion'; s1.style.flex = String(tp.rader);
  s1.appendChild(band(tp.namn, tp.mapp, listaTopp.length - platserTopp));
  const g1 = document.createElement('div'); g1.className = 'rutnat'; g1.style.flex = '1';
  g1.style.gridTemplateColumns = 'repeat(' + tp.kol + ', 1fr)'; g1.style.gridTemplateRows = 'repeat(' + tp.rader + ', 1fr)';
  for (let i = 0; i < platserTopp; i++) g1.appendChild(nyttKort(listaTopp[i]));
  s1.appendChild(g1); tavla.appendChild(s1);

  // Nedre raden: band över respektive kolumner
  const total = VY.botten.reduce((s, b) => s + b.n, 0);
  const g2 = document.createElement('div'); g2.className = 'rutnat'; g2.style.flex = '1';
  g2.style.gridTemplateColumns = 'repeat(' + total + ', 1fr)'; g2.style.gridTemplateRows = '3.3vh 1fr';
  let kol = 1;
  for (const b of VY.botten) {
    const lista = sorterad(b.mapp);
    const bd = band(b.namn, b.mapp, lista.length - b.n, b.n === 1);bd.style.gridColumn = kol + ' / span ' + b.n; bd.style.gridRow = '1';
    g2.appendChild(bd);
    for (let i = 0; i < b.n; i++) { const p = nyttKort(lista[i]); p.style.gridColumn = String(kol + i); p.style.gridRow = '2'; g2.appendChild(p); }
    kol += b.n;
  }
  tavla.appendChild(g2);
}
// ---------- ISGAB Board: flikar ----------
function flikKnapp(fl) {
  const b = document.createElement('button'); b.className = 'ruta flik' + (fl === flik ? ' vald' : ''); b.textContent = fl.namn;
  b.addEventListener('click', () => { flik = fl; fort = null; sparaLage('boardFlik', fl.namn); rita(true); });
  return b;
}
function ritaFlikknappar() {
  const f = $('flikar'); f.innerHTML = '';
  for (const fl of VY.flikar) if (!fl.overblick) f.appendChild(flikKnapp(fl));
}
function ritaFlik(tavla, hoger) {
  const kol = VY.kol;
  const ny = (rader) => {
    const g = document.createElement('div'); g.className = 'rutnat'; g.style.flex = '1';
    g.style.gridTemplateColumns = 'repeat(' + kol + ', 1fr)'; g.style.gridTemplateRows = rader; return g;
  };
  if (flik.overblick) {
    // De 10 första i ETA-ordning från alla delar
    const alla = MAPPAR.flatMap(m => sorterad(m)).sort(jamfor);
    const g = ny('repeat(2, 1fr)');
    for (let i = 0; i < kol * 2; i++) g.appendChild(nyttKort(alla[i]));
    tavla.appendChild(g);
  } else {
    const harBand = flik.rader.some(r => r.some(s => s.namn));
    for (const rad of flik.rader) {
      const g = ny(harBand ? '3.3vh 1fr' : '1fr');
      let k = 1;
      for (const s of rad) {
        const lista = sorterad(s.mapp), fran = s.fran || 0;
        if (s.namn) {
          const forsta = Math.min(...flik.rader.flat().filter(x => x.mapp === s.mapp).map(x => x.fran || 0));
          const bd = band(s.namn, s.mapp, fran === forsta ? lista.length - gransFor(s.mapp) : 0, s.n === 1);
          bd.style.gridColumn = k + ' / span ' + s.n; bd.style.gridRow = '1'; g.appendChild(bd);
        }
        for (let i = 0; i < s.n; i++) {
          const p = nyttKort(lista[fran + i]); p.style.gridColumn = String(k + i); p.style.gridRow = harBand ? '2' : '1'; g.appendChild(p);
        }
        k += s.n;
      }
      tavla.appendChild(g);
    }
    // Flik med en enda del (inga band): fortsättningsknappen i rubrikraden
    if (!harBand) {
      const m = flik.rader[0][0].mapp, over = sorterad(m).length - gransFor(m);
      if (over > 0) {
        const b = document.createElement('button'); b.className = 'ruta'; b.textContent = 'Fortsättning (' + over + ')';
        b.addEventListener('click', () => { fort = m; rita(true); });
        hoger.appendChild(b);
      }
    }
  }
  hoger.appendChild(flikKnapp(VY.flikar.find(f => f.overblick)));
}
function namnFor(mapp) { return NAMN[mapp] || mapp; }
function gransFor(mapp) {
  if (VY.flikvy) return flik.overblick ? 0 : (flik.rader || []).flat().filter(s => s.mapp === mapp).reduce((t, s) => t + s.n, 0);
  if (mapp === VY.topp.mapp) return VY.topp.rader * VY.topp.kol; const b = VY.botten.find(x => x.mapp === mapp); return b ? b.n : 0;
}
function hittaMapp(f) { return MAPPAR.find(m => (filer[m] || []).some(x => x.id === f.id)); }

// ---------- Stora vyn ----------
// Stora vyn fyller rutan (Love 2026-12-10): SharePoints bild är fyrkantig med journalen i mitten och vita kanter
// runt om. Sidan läser bilden (svc.ms tillåter CORS), letar upp journalens kanter och beskär bort det vita.
// Hela journalen syns alltid; rutan får journalens egen form. Går det inte visas bilden som förut.
const beskurenCache = new Map();
async function beskuren(url) {
  if (beskurenCache.has(url)) return beskurenCache.get(url);
  let ut = { src: url, form: null };
  try {
    const bm = await createImageBitmap(await (await fetch(url)).blob());
    const W = bm.width, H = bm.height;
    const c = document.createElement('canvas'); c.width = W; c.height = H;
    const g = c.getContext('2d', { willReadFrequently: true }); g.drawImage(bm, 0, 0);
    const d = g.getImageData(0, 0, W, H).data;
    let x0 = W, y0 = H, x1 = -1, y1 = -1;
    for (let y = 0; y < H; y += 2) for (let x = 0; x < W; x += 2) {
      const i = (y * W + x) * 4;
      if (d[i] < 200 || d[i + 1] < 200 || d[i + 2] < 200) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
    }
    if (x1 > x0 && y1 > y0) {
      const m = Math.round(W * 0.015);   // lite vit marginal kvar runt journalen
      x0 = Math.max(0, x0 - m); y0 = Math.max(0, y0 - m); x1 = Math.min(W - 1, x1 + m); y1 = Math.min(H - 1, y1 + m);
      const w = x1 - x0 + 1, h = y1 - y0 + 1;
      const k = document.createElement('canvas'); k.width = w; k.height = h;
      k.getContext('2d').drawImage(c, x0, y0, w, h, 0, 0, w, h);
      const blob = await new Promise(r => k.toBlob(r, 'image/png'));
      if (blob) ut = { src: URL.createObjectURL(blob), form: w / h };
    }
  } catch (e) { console.warn('Kunde inte beskära bilden', e.message); }
  if (beskurenCache.size > 150) { /* korten + stora vyn; äldsta tas bort */ const [k0, v0] = beskurenCache.entries().next().value; if (v0.src.startsWith('blob:')) URL.revokeObjectURL(v0.src); beskurenCache.delete(k0); }
  beskurenCache.set(url, ut);
  return ut;
}
async function visaStor(f) {
  visad = f;
  const ruta = document.querySelector('.storbild'); ruta.classList.toggle('xlsx', f.xlsx);
  const img = $('storbildImg'); img.removeAttribute('src'); ruta.style.aspectRatio = '';
  $('storvy').classList.remove('dold');
  const visa = async url => { const b = await beskuren(url); if (visad !== f) return; img.src = b.src; ruta.style.aspectRatio = b.form ? String(b.form) : ''; };
  const liten = await bildUrl(f, 'c700x990'); if (liten && visad === f) await visa(liten);
  const stor = await bildUrl(f, 'c1600x2260'); if (stor && visad === f) await visa(stor);
  // Ingen bild än (förhandskopian görs) – säg det i stället för en tom vit ruta
  let tom = document.getElementById('storTom');
  if (!liten && !stor && visad === f) {
    if (!tom) { tom = document.createElement('div'); tom.id = 'storTom'; tom.className = 'saknas'; ruta.appendChild(tom); }
    tom.textContent = f.name.replace(/\.(docx|xlsx)$/i, '') + ' – förhandsbild skapas …'; img.style.display = 'none';
  } else { if (tom) tom.remove(); img.style.display = ''; }
}
$('btnStang').addEventListener('click', () => { visad = null; $('storvy').classList.add('dold'); });
$('btnRedigera').addEventListener('click', () => { if (visad) window.open(visad.webUrl, '_blank'); });

// ---------- Dialog ----------
function dialog(text, knappar) {
  $('dialogText').textContent = text;
  const k = $('dialogKnappar'); k.innerHTML = '';
  for (const [etikett, klass, fn] of knappar) {
    const b = document.createElement('button'); b.textContent = etikett; b.className = klass;
    b.addEventListener('click', async () => {
      if (b.disabled) return;
      [...k.querySelectorAll('button')].forEach(x => x.disabled = true);
      try { await fn(); } finally { [...k.querySelectorAll('button')].forEach(x => x.disabled = false); }
    });
    k.appendChild(b);
  }
  $('dialog').classList.remove('dold');
}
function stangDialog() {
  $('dialog').classList.add('dold');
  if (typeof fragaSvar === 'function') { const s = fragaSvar; fragaSvar = null; s(false); }   // dubblettfrågan stängd = Avbryt
}
$('dialog').addEventListener('click', ev => { if (ev.target.id === 'dialog') stangDialog(); });
document.addEventListener('keydown', ev => {
  if (ev.key !== 'Escape') return;
  if (!$('dialog').classList.contains('dold')) stangDialog();
  else if (!$('storvy').classList.contains('dold')) { visad = null; $('storvy').classList.add('dold'); }
  else if (fort) { fort = null; rita(true); }
});

function taBortDialog(f) {
  const namn = f.name.replace(/\.(docx|xlsx)$/i, '');
  const mapp = hittaMapp(f);
  const knappar = [
    ['Ta bort', 'fara', async () => dialog('Är du säker på att du vill ta bort ' + namn + '?\nDen arkiveras inte.', [
      ['Ja, ta bort', 'fara', () => taBort(f)], ['Avbryt', 'sekundar', stangDialog]])],
    ['Ta bort och arkivera', 'primar', () => arkivera(f)],
  ];
  const fl = VY.flytt[mapp];
  if (fl) knappar.push(['Flytta till ' + fl[0], 'primar', () => flytta(f, fl[1], fl[0])]);
  knappar.push(['Avbryt', 'sekundar', stangDialog]);
  dialog('Ta bort anlöpsjournalen\n' + namn + '?', knappar);
}
async function taBort(f) {
  try {
    await graf('/drives/' + driveId + '/items/' + f.id, { method: 'DELETE' });
    status(f.name + ' är borttagen (ligger i SharePoints papperskorg).', 'ok');
  } catch (e) { status('Borttagningen misslyckades: ' + e.message, 'fel', 8000); }
  stangDialog(); await uppdatera(true);
}
function datumKod() { const d = new Date(); return String(d.getFullYear()).slice(2) + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0'); }
async function arkivera(f) {
  const arkivnamn = datumKod() + ' ' + f.name;
  status('Arkiverar ' + f.name + ' …', '', 0);
  try {
    // 1. Kopia i SharePoint Board-arkiv
    const r = await graf('/drives/' + driveId + '/items/' + f.id + '/copy?@microsoft.graph.conflictBehavior=rename', {
      method: 'POST', raw: true, headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ parentReference: { driveId, id: mappId[MAPP_ARKIV] }, name: arkivnamn }),
    });
    if (r.status !== 202) throw new Error('kopieringen startade inte (HTTP ' + r.status + ')');
    const bevakning = r.headers.get('Location');
    for (let i = 0; i < 60; i++) {
      await new Promise(res => setTimeout(res, 1000));
      const s = await (await fetch(bevakning)).json();
      if (s.status === 'completed') break;
      if (s.status === 'failed') throw new Error('kopieringen misslyckades');
      if (i === 59) throw new Error('kopieringen tog för lång tid');
    }
    // 2. Kopia i Dropbox (via den lokala servern). På webbadressen (t.ex. TV:arna med Android) finns ingen lokal server:
    //    då blir det bara kopian i SharePoint Board-arkiv.
    if (!LOKAL) { await graf('/drives/' + driveId + '/items/' + f.id, { method: 'DELETE' }); status('Arkiverad som ' + arkivnamn + ' (Board-arkiv)', 'ok'); stangDialog(); await uppdatera(true); return; }
    const innehall = await graf('/drives/' + driveId + '/items/' + f.id + '/content', { raw: true });
    if (!innehall.ok) throw new Error('kunde inte läsa filen');
    const data = await innehall.blob();
    const d = await fetch('/api/arkiv?namn=' + encodeURIComponent(arkivnamn), { method: 'POST', body: data });
    const dj = await d.json().catch(() => ({}));
    if (!d.ok || !dj.ok) throw new Error('Dropbox-kopian misslyckades' + (dj.fel ? ': ' + dj.fel : ''));
    // 3. Ta bort originalet först när båda kopiorna finns
    await graf('/drives/' + driveId + '/items/' + f.id, { method: 'DELETE' });
    status('Arkiverad som ' + arkivnamn, 'ok');
  } catch (e) {
    status('Arkiveringen misslyckades – anlöpsjournalen är kvar på Board. ' + e.message, 'fel', 10000);
  }
  stangDialog(); await uppdatera(true);
}
async function flytta(f, malMapp, malNamn) {
  try {
    await graf('/drives/' + driveId + '/items/' + f.id + '?@microsoft.graph.conflictBehavior=rename', {
      method: 'PATCH', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ parentReference: { id: mappId[malMapp] } }),
    });
    status(f.name + ' är flyttad till ' + malNamn + '.', 'ok');
  } catch (e) { status('Flytten misslyckades: ' + e.message, 'fel', 8000); }
  stangDialog(); await uppdatera(true);
}

// ---------- Uppladdning ----------
let uppMapp = null;
function uppladdningsDialog(filerAttLadda) {
  const val = uppVal();
  if (!val.length) return;
  if (val.length === 1) {   // bara en möjlig plats (t.ex. fliken Oceankajen): ingen fråga
    const [namn, mapp] = val[0];
    if (filerAttLadda) laddaUpp(filerAttLadda, mapp, namn); else { uppMapp = [mapp, namn]; $('filval').click(); }
    return;
  }
  const knappar = val.map(([namn, mapp]) => [namn, 'primar', async () => {
    if (filerAttLadda) { stangDialog(); await laddaUpp(filerAttLadda, mapp, namn); }
    else { uppMapp = [mapp, namn]; stangDialog(); $('filval').click(); }
  }]);
  knappar.push(['Avbryt', 'sekundar', stangDialog]);
  dialog('Var ska anlöpsjournalen ligga?', knappar);
}
// ---------- Dubblettkontroll före uppladdning (Love 2026-12-07) ----------
// Läser fartygsnamn (rubriken på rad 1 / första stycket, annars filnamnet) och ETA (texten mellan "ETA:" och
// "AVG TILL", samma regel som flödet "Board läs ETA") ur filen i webbläsaren och jämför med journalerna på Board.
async function zipFil(blob, namn) {
  const buf = new Uint8Array(await blob.arrayBuffer()), dv = new DataView(buf.buffer);
  let e = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 66000); i--) if (dv.getUint32(i, true) === 0x06054b50) { e = i; break; }
  if (e < 0) return null;
  let p = dv.getUint32(e + 16, true); const antal = dv.getUint16(e + 10, true), dek = new TextDecoder();
  for (let k = 0; k < antal; k++) {
    const metod = dv.getUint16(p + 10, true), storlek = dv.getUint32(p + 20, true);
    const nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lok = dv.getUint32(p + 42, true);
    const fnamn = dek.decode(buf.subarray(p + 46, p + 46 + nl));
    if (fnamn === namn) {
      const start = lok + 30 + dv.getUint16(lok + 26, true) + dv.getUint16(lok + 28, true);
      const data = buf.subarray(start, start + storlek);
      if (metod === 0) return dek.decode(data);
      const s = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      return await new Response(s).text();
    }
    p += 46 + nl + xl + cl;
  }
  return null;
}
function xmlText(s) { return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&'); }
async function lasJournal(fil) {
  let rubrik = '', alltText = '';
  try {
    if (/\.docx$/i.test(fil.name)) {
      const x = await zipFil(fil, 'word/document.xml') || '';
      const tx = s => xmlText([...s.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map(m => m[1]).join(''));
      alltText = tx(x);
      rubrik = ([...x.matchAll(/<w:p[\s>][\s\S]*?<\/w:p>/g)].map(m => tx(m[0]).trim()).find(t => t) || '');
    } else {
      const ss = [...((await zipFil(fil, 'xl/sharedStrings.xml')) || '').matchAll(/<si>([\s\S]*?)<\/si>/g)]
        .map(m => xmlText([...m[1].matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map(t => t[1]).join('')));
      const ark = (await zipFil(fil, 'xl/worksheets/sheet1.xml')) || '';
      const celler = [];
      for (const m of ark.matchAll(/<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const v = /<v>([^<]*)<\/v>/.exec(m[4] || '');
        let t = '';
        if (/t="s"/.test(m[3]) && v) t = ss[+v[1]] || '';
        else if (/t="b"/.test(m[3])) t = '';
        else if (v) t = xmlText(v[1]);
        else t = xmlText([...(m[4] || '').matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map(x => x[1]).join(''));
        if (t !== '') celler.push([+m[2], t]);
      }
      alltText = celler.map(c => c[1]).join(' ');
      rubrik = ((celler.find(c => c[0] === 1 && c[1].trim()) || [])[1] || '').trim();
    }
  } catch (e) { console.warn('Kunde inte läsa', fil.name, e); }
  const m = /ETA:([\s\S]*?)AVG TILL/i.exec(alltText);
  return { rubrik, eta: m ? m[1].trim() : '' };
}
function fartygNyckel(s) {
  return String(s || '').replace(/\.(docx|xlsx)$/i, '').replace(/\s*\(\d+\)\s*$/, '').replace(/^\s*(m\/?v|m\/?t)\s+/i, '')
    .toLowerCase().replace(/[^a-z0-9åäöæøü]/g, '');
}
function etaDag(text) { const p = etaPos(text); return p >= 9999999900 ? null : Math.floor(p / 100); }
async function hittaDubbletter(fil) {
  const info = await lasJournal(fil);
  const rubrik = /anl[öo]psjournal/i.test(info.rubrik) ? '' : info.rubrik;   // gamla journaler har "ANLÖPSJOURNAL" som rubrik
  const namn = new Set([fartygNyckel(fil.name), fartygNyckel(rubrik)].filter(Boolean));
  const dag = etaDag(info.eta);
  if (dag === null) return { info, traffar: [] };   // utan läsbar ETA går det inte att jämföra
  const traffar = [];
  for (const m of MAPPAR) {
    if (m === MAPP_ARKIV || m === MAPP_FORHAND) continue;
    for (const f of (filer[m] || [])) {
      const id = String((f.sharepointIds && f.sharepointIds.listItemId) || '');
      if (namn.has(fartygNyckel(f.name)) && etaDag(eta.get(id)) === dag) traffar.push([f, m]);
    }
  }
  return { info, traffar };
}
function fragaDubblett(fil, info, traffar) {
  return new Promise(svar => {
    const lista = traffar.map(([f, m]) => '• ' + f.name.replace(/\.(docx|xlsx)$/i, '') + ' i ' + namnFor(m) + ' (ETA ' + (eta.get(String(f.sharepointIds.listItemId)) || '?') + ')').join('\n');
    dialog('Det finns redan en anlöpsjournal med samma fartyg och ETA:\n' + lista +
      '\n\nVill du verkligen ladda upp ' + fil.name + ' (ETA ' + info.eta + ')?', [
      ['Ja, ladda upp ändå', 'primar', () => { fragaSvar = null; stangDialog(); svar(true); }],
      ['Avbryt', 'sekundar', () => { fragaSvar = null; stangDialog(); svar(false); }],
    ]);
    fragaSvar = svar;
  });
}

async function laddaUpp(lista, mapp, namn) {
  for (const fil of lista) {
    if (!/\.(docx|xlsx)$/i.test(fil.name)) { status('Bara .docx och .xlsx kan laddas upp (' + fil.name + ').', 'fel', 8000); continue; }
    if (fil.size > 4 * 1024 * 1024) { status(fil.name + ' är större än 4 MB.', 'fel', 8000); continue; }
    try {
      const { info, traffar } = await hittaDubbletter(fil);
      if (traffar.length && !(await fragaDubblett(fil, info, traffar))) { status(fil.name + ' laddades inte upp.', '', 4000); continue; }
    } catch (e) { console.warn('Dubblettkontrollen misslyckades', e); }
    status('Laddar upp ' + fil.name + ' …', '', 0);
    try {
      await graf('/drives/' + driveId + '/items/' + mappId[mapp] + ':/' + encodeURIComponent(fil.name) + ':/content?@microsoft.graph.conflictBehavior=rename', {
        method: 'PUT', body: fil, headers: { 'Content-Type': 'application/octet-stream' },
      });
      status(fil.name + ' är uppladdad till ' + namn + '.', 'ok');
    } catch (e) { status('Uppladdningen misslyckades: ' + e.message, 'fel', 8000); }
  }
  await uppdatera(true);
}
$('uppladdning').addEventListener('click', () => uppladdningsDialog(null));
$('filval').addEventListener('change', async ev => {
  const lista = [...ev.target.files]; ev.target.value = '';
  if (lista.length && uppMapp) await laddaUpp(lista, uppMapp[0], uppMapp[1]);
});
const uz = $('uppladdning');
uz.addEventListener('dragover', ev => { ev.preventDefault(); uz.classList.add('drag'); });
uz.addEventListener('dragleave', () => uz.classList.remove('drag'));
uz.addEventListener('drop', ev => { ev.preventDefault(); uz.classList.remove('drag'); const l = [...ev.dataTransfer.files]; if (l.length) uppladdningsDialog(l); });

// ---------- Mörkt läge och Släck ----------
function sattMork(p) { document.body.classList.toggle('mork', p); $('btnMork').textContent = p ? 'Ljust läge' : 'Mörkt läge'; sparaLage('boardMork', p ? '1' : '0'); }
$('btnMork').addEventListener('click', () => sattMork(!document.body.classList.contains('mork')));
$('btnSlack').addEventListener('click', () => $('slackt').classList.remove('dold'));
$('btnTand').addEventListener('click', () => $('slackt').classList.add('dold'));
sattMork(lasLage('boardMork') === '1');

let friskar = false;
async function friskaBilder() {
  if (friskar) return; friskar = true;
  try { await friskaBilder2(); } finally { friskar = false; }
}
async function friskaBilder2() {
  for (const kort of document.querySelectorAll('.kort')) {
    const f = kortData.get(kort.dataset.id); if (!f) continue;
    if (Date.now() - new Date(f.lastModifiedDateTime).getTime() > 10 * 60000) continue;
    const url = await bildUrl(f, 'c700x990'); if (!url) continue;
    const img = kort.querySelector('img');
    if (img && img.dataset.kalla === url) continue;
    const bes = await beskuren(url);
    const ny = new Image(); ny.alt = f.name; ny.dataset.kalla = url;
    ny.onload = () => { const b = kort.querySelector('.bild'); b.innerHTML = ''; b.appendChild(ny); };
    ny.src = bes.src;
  }
}

// ---------- Egen förhandskopia med ☒/☐ direkt (Love 2026-12-03) ----------
// Förut gjordes kopian bara av flödet "Board läs ETA", som upptäcker ändringen först efter några minuter.
// Nu gör sidan själv samma sak som Office-skriptet BoardForhandsbild, via Graphs Excel-API, så fort en
// Excel-journal har legat still i 20 s. Kopians namn <ID>-<ändringstid>.xlsx är samma på alla skärmar,
// och kopieringen görs med conflictBehavior=fail, så bara en skärm hinner göra den.
const sov = ms => new Promise(r => setTimeout(r, ms));
const forhandPagar = new Set();
let forhandKor = false;
function tidKod(iso) { return String(iso).replace(/[-:TZ]/g, '').slice(0, 14); }
function forhandTid(p) { const m = /-(\d{14})\.xlsx$/i.exec(p.name); return m ? m[1] : ''; }
async function grafIgen(sokvag, opt) {
  // Excel-API:t svarar ibland 404/423/503 de första sekunderna efter en kopiering
  for (let i = 0; ; i++) {
    try { return await graf(sokvag, opt); } catch (e) { if (i >= 5) throw e; await sov(2000); }
  }
}
async function fixaKopia(id) {
  const w = '/drives/' + driveId + '/items/' + id + '/workbook';
  const blad = (await grafIgen(w + '/worksheets?$select=name&$top=1')).value[0].name;
  const ws = w + "/worksheets('" + encodeURIComponent(blad.replace(/'/g, "''")) + "')";
  const ur = await grafIgen(ws + '/usedRange?$select=address,values,rowIndex,columnIndex');
  const v = ur.values || [];
  // 1) Kryssrutor (SANT/FALSKT) -> ☒/☐ (null = cellen lämnas orörd)
  let andrat = false;
  const ny = v.map(rad => rad.map(c => { if (typeof c === 'boolean') { andrat = true; return c ? '☒' : '☐'; } return null; }));
  const adress = String(ur.address).split('!').pop();
  if (andrat) await grafIgen(ws + "/range(address='" + adress + "')", {
    method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ values: ny }) });
  // 2) Rubriken (första texten på rad 1) så stor som får plats, högst 96 pt – som skriptet
  if (ur.rowIndex === 0 && v.length) {
    const r0 = v[0], a = r0.findIndex(x => String(x).trim() !== '');
    if (a >= 0) {
      let b = r0.findIndex((x, k) => k > a && String(x).trim() !== ''); if (b < 0) b = r0.length;
      let bredd = 0;
      for (let k = a; k < b; k++) bredd += (await grafIgen(ws + '/cell(row=0,column=' + (ur.columnIndex + k) + ')/format?$select=columnWidth')).columnWidth || 0;
      const t = String(r0[a]).trim(); let e = 0;
      for (const ch of t) e += ch === ' ' ? 0.28 : (ch !== ch.toLowerCase() ? 0.74 : 0.58);
      const z = Math.min(96, Math.floor(bredd * 0.96 / Math.max(1, e)));
      const cell = ws + '/cell(row=0,column=' + (ur.columnIndex + a) + ')';
      const font = await grafIgen(cell + '/format/font?$select=size');
      if (z > (font.size || 0)) {
        await grafIgen(cell + '/format/font', { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ size: z }) });
        await grafIgen(cell + '/format', { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ rowHeight: Math.max(52, Math.ceil(z * 1.2)) }) });
      }
    }
  }
}
async function gorForhand(f) {
  const tk = tidKod(f.lastModifiedDateTime);
  const p = forhand.get(f.spId);
  if (p && forhandTid(p) >= tk) return;                 // det finns redan en kopia av den här versionen
  const namn = f.spId + '-' + tk + '.xlsx';
  if (forhandPagar.has(namn)) return;
  forhandPagar.add(namn);
  // Kopieras först under ett tillfälligt namn ("_" först – räknas inte som förhandskopia) och får sitt riktiga
  // namn först när ☒/☐ och rubriken är klara, så att ingen skärm hämtar en bild av den orörda kopian.
  const r = await graf('/drives/' + driveId + '/items/' + f.id + '/copy?@microsoft.graph.conflictBehavior=fail', {
    method: 'POST', raw: true, headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ parentReference: { driveId, id: mappId[MAPP_FORHAND] }, name: '_' + namn }),
  });
  if (r.status !== 202) return;                         // 409 = en annan skärm hann före
  const bevakning = r.headers.get('Location');
  let nyId = null;
  for (let i = 0; i < 40 && !nyId; i++) {
    await sov(1000);
    const s = await (await fetch(bevakning)).json().catch(() => ({}));
    if (s.status === 'completed') nyId = s.resourceId;
    else if (s.status === 'failed') return;
  }
  if (!nyId) return;
  await fixaKopia(nyId);
  await sov(2000);   // så att ändringstiden säkert ligger efter skapandet
  await grafIgen('/drives/' + driveId + '/items/' + nyId + '?@microsoft.graph.conflictBehavior=fail', {
    method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name: namn }) });
  await hamtaEta(); rita(true);
}
async function kollaForhand() {
  if (forhandKor || !mappId[MAPP_FORHAND]) return;
  forhandKor = true;
  try {
    const nu = Date.now();
    for (const m of MAPPAR) for (const f of sorterad(m)) {
      if (!f.xlsx || !f.spId) continue;
      const alder = nu - new Date(f.lastModifiedDateTime).getTime();
      if (alder < 20000 || alder > 30 * 60000) continue;   // vänta tills den legat still, bara nyligen ändrade
      const p = forhand.get(f.spId);
      if (p && forhandTid(p) >= tidKod(f.lastModifiedDateTime)) continue;
      try { await gorForhand(f); } catch (e) { console.warn('Förhandskopia', f.name, e.message); }
    }
  } finally { forhandKor = false; }
}

// ---------- Loop ----------
let senastEta = 0;
async function uppdatera(tvinga) {
  if (upptagen && !tvinga) return;
  upptagen = true;
  try {
    const jobb = [hamtaMappar()];
    if (tvinga || Date.now() - senastEta > INTERVALL_ETA) { jobb.push(hamtaEta()); senastEta = Date.now(); }
    await Promise.all(jobb);
    rita(tvinga);
    if (!qs.get('demo')) kollaForhand();   // körs i bakgrunden, väntas inte in
  } catch (e) {
    console.error(e); status('Kunde inte hämta journalerna: ' + e.message, 'fel', 8000);
  } finally { upptagen = false; }
}
// ---------- Testläge (?demo=1): påhittade journaler, ingen inloggning, inget sparas ----------
function startaDemo() {
  const namn = ['Lady Dawn', 'Grosse Freiheit', 'Arklow Vanguard', 'Amis Champion', 'Capricorn Confidence', 'Arklow Venture',
    'Lady Helene', 'Baltic Crystal', 'Cemsol', 'Bornholm', 'Greenland', 'Cement Supplier', 'Johanna Helena', 'Cyprus Cement',
    'Cartagena', 'Heike Lehmann', 'Westborg', 'Ulvik', 'Iceland', 'Lady Hester', 'Shetland', 'Oderborg', 'Stoc Marcia'];
  let n = 0;
  const gor = (antal, xl) => Array.from({ length: antal }, (_, i) => {
    const nm = namn[n++ % namn.length] + (xl && i % 2 ? '.xlsx' : '.docx');
    return { id: 'd' + n, name: nm, lastModifiedDateTime: new Date(Date.now() - n * 3600000).toISOString(), webUrl: '#',
      file: {}, sharepointIds: { listItemId: String(n) } };
  });
  const antal = vyNamn === 'nk' ? [22, 6] : vyNamn === 'board' ? [12, 8, 4, 2, 9, 3] : [23, 8, 3, 1];
  MAPPAR.forEach((m, i) => { filer[m] = gor(antal[i] || 2, true); });
  for (let i = 1; i <= 40; i++) eta.set(String(i), '2612' + String(1 + (i * 7) % 28).padStart(2, '0') + ' ' + (i % 3 ? 'AM' : '14:00'));
  bildUrl = async f => 'data:image/svg+xml,' + encodeURIComponent(
    '<svg xmlns="http://www.w3.org/2000/svg" width="700" height="990"><rect width="700" height="990" fill="#fff"/>' +
    '<text x="350" y="90" font-size="56" font-family="Arial" font-weight="bold" text-anchor="middle">' + f.name.replace(/\.\w+$/, '') + '</text>' +
    Array.from({ length: 30 }, (_, i) => '<rect x="60" y="' + (160 + i * 26) + '" width="' + (200 + (i * 53) % 380) + '" height="10" fill="#bbb"/>').join('') + '</svg>');
  taBort = arkivera = flytta = async () => { status('Testläge – inget ändras.', '', 3000); stangDialog(); };
  laddaUpp = async () => status('Testläge – inget laddas upp.', '', 3000);
  rita(true);
}

(async () => {
  $('rubrik').textContent = VY.titel;
  if (qs.get('demo')) { startaDemo(); return; }
  try {
    if (!(await startaMsal())) return;
    status('Hämtar anlöpsjournaler …', '', 0);
    await forbered();
    await uppdatera(true);
    status('');
    setInterval(() => uppdatera(false), INTERVALL);
    // SharePoint gör en ny förhandsbild upp till ett par minuter efter sparning – hämta om bilden för nyss ändrade journaler
    setInterval(friskaBilder, 10000);
    // Bildadresserna från SharePoint slutar gälla efter en tid – rita om med nya en gång i halvtimmen
    setInterval(() => { bildCache.clear(); rita(true); }, 30 * 60000);
  } catch (e) {
    // T.ex. TV-datorn startade innan nätverket var uppe: försök igen om en minut
    console.error(e); status('Fel vid start: ' + e.message + ' – försöker igen om en minut.', 'fel', 0);
    const t = setTimeout(() => location.reload(), 60000);
    if (msalApp) {   // fel konto i webbläsaren: låt användaren välja ett annat
      const b = document.createElement('button'); b.className = 'ruta'; b.textContent = 'Byt konto';
      b.addEventListener('click', () => { clearTimeout(t); msalApp.loginRedirect({ scopes: SCOPES, prompt: 'select_account' }); });
      $('hogerknappar').appendChild(b);
    }
  }
})();
