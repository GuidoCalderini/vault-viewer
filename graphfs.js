/* GraphFS — imitation, sur OneDrive (Microsoft Graph), de la petite partie de l'API
   « File System Access » dont la page du vault se sert :
     dossier : name, kind, entries(), values(), keys(), getDirectoryHandle(n,{create}), getFileHandle(n,{create})
     fichier : name, kind, getFile() → File (text(), lastModified, type), createWritable() → write(), close()
   L'inventaire vient de /delta (un par dossier de premier niveau), gardé dans IndexedDB : au lancement
   suivant, seuls les changements sont téléchargés. Le contenu des fichiers est mis en cache par eTag.
   Écriture : PUT avec If-Match, sauf les chemins interdits. Si seul le téléphone a changé le fichier,
   sa version est gardée. Si le fichier a aussi changé ailleurs (412) : fusion ligne par ligne ; là où
   les deux ont touché les mêmes lignes, l'ordinateur gagne si les deux changements ont moins de 5 jours
   d'écart, sinon le plus récent gagne ; la version perdante est gardée dans « Conflits (téléphone)/ ».
   Exception (2026-12-30, décision de Guido) : la lecture (surlignages, positions, minutes) se réunit, rien ne perd — lectFusion.
   Sans réseau, connexion expirée ou mode hors ligne : file d'attente (IndexedDB), envoyée dès que
   possible avec la même règle. Hors ligne, tout est lu dans le cache (inventaire + contenu). */
(function () {
  "use strict";
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const SEL = "id,name,parentReference,file,folder,deleted,eTag,size,lastModifiedDateTime,fileSystemInfo";
  const CACHE_MAX = 80 * 1024 * 1024;  // on ne garde pas en cache les fichiers plus gros que ça
  const GROS = 4 * 1024 * 1024;        // au-delà (livres, PDF) : seulement les GROS_N derniers ouverts
  const GROS_N = 3;
  // Livres gardés (2026-11-14) : livres « Reading », épinglés à la main et dictionnaires — jamais effacés par la règle des 3 derniers.
  const LIVRE_MAX = 400 * 1024 * 1024;      // un livre gardé peut aller jusqu'à cette taille
  const LIVRES_PLAFOND = 1024 * 1024 * 1024; // au-delà, on ne garde pas les suivants (et on le dit sur la fiche)
  const PREFETCH_MAX = 1.5 * 1024 * 1024; // gardés d'avance pour le hors ligne : textes jusqu'à cette taille
  const PREFETCH_EXT = /\.(md|txt|json|csv|tsv|canvas|base|ya?ml|css|svg)$/i;
  const JOUR = 86400000;
  // 2026-12-14 (correctif prévu à l'audit du 2026-11-09) : le contenu est gardé en ArrayBuffer (« buf »), plus en Blob.
  // Sur iOS, un Blob mis dans IndexedDB peut être refusé à l'écriture, ou devenir illisible après la fermeture de
  // l'application : rien n'était alors gardé (tout retéléchargé à chaque lancement) ou une lecture ne finissait jamais.
  // Au-delà de BUF_MAX (très gros livres), on garde encore un Blob pour ne pas doubler la mémoire.
  const BUF_MAX = 24 * 1024 * 1024;
  const REQ_MS = 25000;                 // une requête Graph sans réponse (en-têtes) après ce délai est abandonnée
  const tailleDe = (c) => (c && c.buf ? c.buf.byteLength : c && c.blob ? c.blob.size : 0);
  const aContenu = (c) => !!(c && (c.buf || c.blob));
  async function enregistrement(eTag, blob) {
    if (blob.size <= BUF_MAX) return { eTag, buf: await blob.arrayBuffer(), type: blob.type || "" };
    return { eTag, blob };
  }
  // Relit un enregistrement du cache ; null s'il est illisible (ancien Blob perdu par iOS) : on retéléchargera.
  async function relire(c) {
    if (!c) return null;
    if (c.buf) return new Blob([c.buf], { type: c.type || "" });
    if (c.blob) {
      const ok = await Promise.race([c.blob.slice(0, 1).arrayBuffer().then(() => true, () => false), new Promise((r) => setTimeout(() => r(false), 1500))]);
      return ok ? c.blob : null;
    }
    return null;
  }
  const texteDe = async (c) => (c.buf ? new TextDecoder().decode(c.buf) : c.blob.text());
  const enTexte = (eTag, texte) => ({ eTag, buf: new TextEncoder().encode(texte).buffer, type: "text/plain;charset=utf-8" });
  const DOSSIER_CONFLITS = "Conflits (téléphone)";
  const TREE_VERSION = 1;

  /* ---------- IndexedDB ---------- */
  function idbOpen() {
    return new Promise((res, rej) => {
      const r = indexedDB.open("vv-graphfs", 2);
      r.onupgradeneeded = () => { const db = r.result; for (const n of ["kv", "content", "queue"]) if (!db.objectStoreNames.contains(n)) db.createObjectStore(n); };
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    });
  }
  let dbp = null;
  function idb(store, mode, fn) {
    dbp ||= idbOpen();
    return dbp.then((db) => new Promise((res, rej) => {
      const tx = db.transaction(store, mode); const st = tx.objectStore(store);
      const r = fn(st); tx.oncomplete = () => res(r && r.result); tx.onerror = () => rej(tx.error); tx.onabort = () => rej(tx.error);
    }));
  }
  const idbGet = (store, k) => idb(store, "readonly", (s) => s.get(k));
  const idbPut = (store, k, v) => idb(store, "readwrite", (s) => s.put(v, k));
  const idbClear = (store) => idb(store, "readwrite", (s) => s.clear());
  const idbDel = (store, k) => idb(store, "readwrite", (s) => s.delete(k));
  const idbAll = (store) => idb(store, "readonly", (s) => s.getAll());
  const idbKeys = (store) => idb(store, "readonly", (s) => s.getAllKeys());

  /* ---------- utilitaires ---------- */
  const nfc = (s) => (s || "").normalize("NFC");
  const enc = (s) => encodeURIComponent(s).replace(/'/g, "%27");
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  function notFound(name) { const e = new Error(`« ${name} » introuvable`); e.name = "NotFoundError"; return e; }

  // Limiteur : au plus N requêtes à la fois.
  function limiter(n) {
    let active = 0; const q = [];
    const next = () => { if (active >= n || !q.length) return; active++; const [fn, res, rej] = q.shift(); fn().then(res, rej).finally(() => { active--; next(); }); };
    return (fn) => new Promise((res, rej) => { q.push([fn, res, rej]); next(); });
  }

  // Erreur de réseau ou connexion expirée → on garde le changement pour plus tard.
  const horsLigne = (e) => !!e && (e.horsLigne || e.reconnexion || e.name === "TypeError" || /failed to fetch|load failed|network/i.test(e.message || "") || navigator.onLine === false);

  /* ---------- fusion à trois, ligne par ligne ---------- */
  // Pour chaque ligne de a : l'indice de la ligne appariée dans b (plus longue sous-suite commune), ou -1.
  function apparier(a, b) {
    const n = a.length, m = b.length, map = new Int32Array(n).fill(-1);
    let s = 0; while (s < n && s < m && a[s] === b[s]) { map[s] = s; s++; }
    let ea = n, eb = m; while (ea > s && eb > s && a[ea - 1] === b[eb - 1]) { ea--; eb--; map[ea] = eb; }
    const N = ea - s, M = eb - s;
    if (!N || !M || N * M > 1.2e7) return map;          // milieu trop gros : traité comme un seul bloc
    const W = M + 1, L = new Uint16Array((N + 1) * W);
    for (let i = N - 1; i >= 0; i--) for (let j = M - 1; j >= 0; j--)
      L[i * W + j] = a[s + i] === b[s + j] ? L[(i + 1) * W + j + 1] + 1 : Math.max(L[(i + 1) * W + j], L[i * W + j + 1]);
    let i = 0, j = 0;
    while (i < N && j < M) {
      if (a[s + i] === b[s + j]) { map[s + i] = s + j; i++; j++; }
      else if (L[(i + 1) * W + j] >= L[i * W + j + 1]) i++; else j++;
    }
    return map;
  }
  // base = ce que le téléphone avait lu ; moi = ce que le téléphone veut écrire ; eux = OneDrive maintenant.
  // Bloc touché des deux côtés de façon différente → « eux » gagne (l'ordinateur), sauf gagnant = "moi".
  function fusion3(baseTxt, moiTxt, euxTxt, gagnant) {
    const moiGagne = gagnant === "moi";
    const o = baseTxt.split("\n"), m = moiTxt.split("\n"), t = euxTxt.split("\n");
    const mM = apparier(o, m), mT = apparier(o, t);
    const egal = (x, y) => x.length === y.length && x.every((v, q) => v === y[q]);
    let conflits = 0; const out = [];
    const choisir = (O, M, T) => {
      if (egal(M, O)) return T; if (egal(T, O)) return M; if (egal(M, T)) return M;
      // Lignes modifiées sur place des deux côtés (ex. statuts de mots voisins) : on règle ligne par ligne.
      if (O.length === M.length && O.length === T.length)
        return O.map((x, q) => (M[q] === x ? T[q] : T[q] === x || T[q] === M[q] ? M[q] : (conflits++, moiGagne ? M[q] : T[q])));
      conflits++; return moiGagne ? M : T;
    };
    let i = 0, j = 0, k = 0;
    for (let a = 0; a <= o.length; a++) {
      if (a < o.length && (mM[a] < 0 || mT[a] < 0)) continue;
      const ja = a < o.length ? mM[a] : m.length, ka = a < o.length ? mT[a] : t.length;
      if (ja < j || ka < k) continue;
      out.push(...choisir(o.slice(i, a), m.slice(j, ja), t.slice(k, ka)));
      if (a < o.length) out.push(o[a]);
      i = a + 1; j = ja + 1; k = ka + 1;
    }
    return { texte: out.join("\n"), conflits };
  }

  /* ---------- lecture : le plus d'information gagne (décision de Guido, 2026-12-30) ----------
     Surlignages, commentaires et signets (section « ## Surlignages de la liseuse ») : réunis par identifiant. Positions : par livre, la plus
     récente. Journal de lecture : les minutes et les pages des deux appareils s'additionnent.
     lectFusion(chemin, base, moi, eux, gagnant, reste) → {texte, conflits} ou null si le fichier n'est pas de la lecture.
       base : la version d'où « moi » est parti, ou null. Avec elle, ce qu'un appareil a effacé pendant que l'autre n'y touchait pas reste
       effacé ; sans elle, tout est gardé (un surlignage en trop s'efface, un surlignage perdu ne revient pas).
       reste(base, moi, eux) : fusion du reste de la note.
     MÊME CODE dans graphfs.js (chargeur) et dans la page (app/25-doublons/01-moteur.js) : changer les deux. */
  const LECT_POS = "Bibliothèque/Positions de lecture.json", LECT_JOUR = "Bibliothèque/Journal de lecture.json", LECT_TITRE = /^##\s+Surlignages de la liseuse\s*$/i;
  const LECT_JETON = "\u0002surlignages\u0002";
  const lectEgal = (x, y) => JSON.stringify(x) === JSON.stringify(y);
  function lectPositions(B, M, T){
    const b = B?.livres || {}, m = M.livres || {}, t = T.livres || {}, livres = {};
    for (const k of new Set([...Object.keys(t), ...Object.keys(m)])){
      if (B && b[k] && (!m[k] || !t[k]) && lectEgal(b[k], m[k] || t[k])) continue;   // livre retiré d'un côté, pas touché de l'autre
      livres[k] = !m[k] ? t[k] : !t[k] ? m[k] : (m[k].updated || 0) > (t[k].updated || 0) ? m[k] : t[k];
    }
    return {...M, ...T, livres};
  }
  function lectJournal(B, M, T){
    const b = B?.jours || {}, m = M.jours || {}, t = T.jours || {}, jours = {}, r1 = n => Math.round(n * 10) / 10;
    for (const d of [...new Set([...Object.keys(t), ...Object.keys(m)])].sort()){
      jours[d] = {};
      for (const l of new Set([...Object.keys(t[d] || {}), ...Object.keys(m[d] || {})])){
        const x = m[d]?.[l] || {}, y = t[d]?.[l] || {}, o = b[d]?.[l] || {}, e = jours[d][l] = {...x, ...y};
        for (const c of ["web", "min"]) if (x[c] != null || y[c] != null) e[c] = B ? r1((y[c] || 0) + Math.max(0, (x[c] || 0) - (o[c] || 0))) : Math.max(x[c] || 0, y[c] || 0);   // sans base : on ne sait pas ce qui est compté deux fois
        if (x.kindle != null || y.kindle != null) e.kindle = Math.max(x.kindle || 0, y.kindle || 0);
      }
    }
    return {...M, ...T, jours};
  }
  /* découpe une note : {L : lignes sans \r, avec un jeton à la place de la section, items, intro} */
  function lectNote(txt){
    const L = String(txt).split("\n").map(l => l.replace(/\r$/, "")), s = L.findIndex(l => LECT_TITRE.test(l)); if (s < 0) return {L, a:false, items:[], intro:[]};
    let e = L.length; for (let i = s + 1; i < L.length; i++) if (/^#{1,2}\s/.test(L[i])){ e = i; break; }
    const items = [], intro = [L[s]]; let chap = "", cur = null;
    for (const l of L.slice(s + 1, e)){
      const h = l.match(/^#{3,6}\s+(.*)$/); if (h){ chap = h[1].trim(); cur = null; continue; }
      const c = l.match(/^>\s*\[![a-z0-9-]+\].*%%vv\s+([\d.]+)\s+\S+\s+(\S+)\s*%%\s*$/i);
      if (c){ items.push(cur = {id:c[2], frac:+c[1], chap, L:[l]}); continue; }
      if (cur) cur.L.push(l); else if (l.trim()) (items.length ? items.at(-1).L : intro).push(l);
    }
    for (const it of items) while (it.L.length > 1 && !it.L.at(-1).trim()) it.L.pop();
    return {L:[...L.slice(0, s), LECT_JETON, ...L.slice(e)], a:true, items, intro};
  }
  const LECT_MOT = /^>\s*\*\*(?:Ma note|Pour Claude|Fait par Claude[^*]*?)\s*:\*\*\s*/i;
  function lectBloc(o, g, p){   // même surlignage changé des deux côtés : g = version qui gagne, p = l'autre, o = base (ou undefined)
    const corps = x => x.L.filter(l => !LECT_MOT.test(l)), mots = x => x.L.filter(l => LECT_MOT.test(l)), nu = l => l.replace(LECT_MOT, "").trim();
    const src = o && lectEgal(corps(o), corps(g)) ? p : g, notes = mots(g).slice(), vieux = new Set(o ? mots(o) : []);
    for (const l of mots(p)){
      if (vieux.has(l) || notes.some(n => nu(n).includes(nu(l)))) continue;
      const i = notes.findIndex(n => nu(l).includes(nu(n))); if (i >= 0) notes[i] = l; else notes.push(l);
    }
    return {...src, L:[...corps(src), ...notes]};
  }
  function lectSurlignages(B, M, T, gagnant){
    const ix = N => new Map((N ? N.items : []).map(i => [i.id, i])), b = ix(B), m = ix(M), t = ix(T), out = [], memes = (x, y) => lectEgal(x.L, y.L);
    for (const id of new Set([...t.keys(), ...m.keys()])){
      const x = m.get(id), y = t.get(id), o = b.get(id);
      if (!x || !y){ if (!(o && memes(o, x || y))) out.push(x || y); continue; }
      if (memes(x, y)) out.push(y); else if (o && memes(o, x)) out.push(y); else if (o && memes(o, y)) out.push(x);
      else out.push(gagnant === "moi" ? lectBloc(o, x, y) : lectBloc(o, y, x));
    }
    if (!out.length) return [];
    const L = [...(T.a ? T : M).intro, ""]; let chap = "";
    for (const i of out.sort((p, q) => p.frac - q.frac)){ if (i.chap !== chap){ chap = i.chap; if (chap) L.push("### " + chap, ""); } L.push(...i.L, ""); }
    return L;
  }
  function lectRemettre(L, bloc){   // la section à la place du jeton ; sans jeton : avant la table des matières, sinon à la fin
    let i = L.indexOf(LECT_JETON);
    if (i < 0 && bloc.length){ i = L.findIndex(l => /^#\s+Table des matières\s*$/i.test(l)); if (i < 0) i = L.length; L = [...L.slice(0, i), LECT_JETON, ...L.slice(i)]; if (i && L[i - 1].trim()){ L.splice(i, 0, ""); i++; } }
    if (i < 0) return L;
    return [...L.slice(0, i), ...bloc, ...L.slice(i + 1).filter(l => l !== LECT_JETON)];
  }
  function lectFusion(chemin, base, moi, eux, gagnant, reste){
    const p = String(chemin || "").normalize("NFC");
    if (p === LECT_POS || p === LECT_JOUR){
      const lis = s => JSON.parse(String(s).replace(/^\uFEFF/, "")); let B = null; if (base != null) try { B = lis(base); } catch {}
      const v = (p === LECT_POS ? lectPositions : lectJournal)(B, lis(moi), lis(eux)); return {texte:lectEgal(v, lis(eux)) ? eux : JSON.stringify(v, null, 1), conflits:0};
    }
    if (!/\.md$/i.test(p)) return null;
    const M = lectNote(moi), T = lectNote(eux), B = base == null ? null : lectNote(base); if (!M.a && !T.a && !p.startsWith("Bibliothèque/Livres/")) return null;
    const nl = eux.includes("\r\n") ? "\r\n" : "\n", bloc = lectSurlignages(B, M, T, gagnant), tous = [B, M, T].filter(Boolean);
    const lu = tous.map(N => (N.L.find(l => /^LastRead:\s*\S/.test(l)) || "")).sort().at(-1);   // dernière lecture : la date la plus récente, jamais un conflit
    if (lu) for (const N of tous){ const i = N.L.findIndex(l => /^LastRead:/.test(l)); if (i >= 0) N.L[i] = lu; }
    const r = reste(B && B.L.join("\n"), M.L.join("\n"), T.L.join("\n"));
    let out = lectRemettre(r.texte.split("\n"), bloc).join("\n"); if (/\n$/.test(eux)) out = out.replace(/\s*$/, "\n");
    return {texte:out.replace(/\n/g, nl), conflits:r.conflits};
  }

  class GraphFS {
    constructor({ getToken, vaultFolders, skipDirs, canWrite, log, onStatus, onConflict, ecartJours, fixes }) {
      this.getToken = getToken;
      this.vaultFolders = vaultFolders;
      this.skip = new Set(skipDirs || []);
      this.canWrite = canWrite || (() => false);
      this.log = log || (() => {});
      this.items = new Map();          // id -> {id,name,parent,dir,eTag,size,mtime,mime,kids:Set|null}
      this.deltaLinks = {};            // id dossier de 1er niveau -> deltaLink
      this.rootId = null; this.rootName = null;
      this.lastSync = 0;
      this.limit = limiter(6);
      this.stats = { requetes: 0, telecharges: 0, depuisCache: 0 };
      this.onStatus = onStatus || (() => {});      // ({attente}) : nombre de changements pas encore envoyés
      this.onConflict = onConflict || (() => {});  // ({chemin, nom, conflits}) : l'ordinateur a gagné quelque part
      this.pending = new Map();                    // id (réel ou « local:… ») -> changement en attente
      this.alias = new Map();                      // id « local:… » -> vrai id, une fois le nouveau fichier créé
      this.queueLoaded = false; this.flushing = null; this.flushTimer = null;
      this.ecart = (ecartJours == null ? 5 : ecartJours) * JOUR;  // « à peu près en même temps »
      this.offline = false;          // mode hors ligne choisi : on ne lit que le cache
      this.syncAt = 0;               // moment de la dernière synchronisation complète gardée
      this.grosChain = Promise.resolve();
      this.gardes = new Set();       // ids des fichiers gardés (livres en cours, épinglés, dictionnaires)
      this.gardesInfo = [];          // [{id, path, size, epingle, trop, manque}]
      this.gardesP = null;
      this.onLivres = null;
      this.fixes = (fixes || []).map(nfc);   // fichiers de la racine jamais effacés par la règle des gros fichiers (la page elle-même)
      this.lus = new Map();                  // id -> eTag de la version vraiment lue (cache ou téléchargement)
    }
    estFixe(id) { const it = this.items.get(id); return !!it && it.parent === this.rootId && this.fixes.includes(it.name); }
    // eTag de la version gardée dans l'appareil (null si rien de lisible).
    async eTagGarde(id) { const c = await idbGet("content", id).catch(() => null); return aContenu(c) ? c.eTag || null : null; }
    chargerGardes() {
      return this.gardesP ||= idbGet("kv", "livres").then((l) => { this.gardesInfo = l || []; this.gardes = new Set(this.gardesInfo.filter((x) => x.id && !x.trop).map((x) => x.id)); }).catch(() => {});
    }
    real(id) { let x = id; for (let n = 0; x && this.alias.has(x) && n < 5; n++) x = this.alias.get(x); return x; }

    /* ---- requêtes Graph ---- */
    async req(url, opts = {}, tries = 0) {
      const tok = await this.getToken();
      const headers = Object.assign({ Authorization: "Bearer " + tok }, opts.headers || {});
      this.stats.requetes++;
      const r = await this.limit(() => {
        const ac = new AbortController(); const t = setTimeout(() => ac.abort(), REQ_MS);
        return fetch(url.startsWith("http") ? url : GRAPH + url, Object.assign({ signal: ac.signal }, opts, { headers }))
          .catch((e) => { if (e && e.name === "AbortError") { const err = new Error("Le réseau ne répond pas (" + REQ_MS / 1000 + " s)."); err.delai = true; throw err; } throw e; })
          .finally(() => clearTimeout(t));
      });
      if ((r.status === 429 || r.status === 503 || r.status === 504) && tries < 4) {
        const wait = (parseInt(r.headers.get("Retry-After") || "0", 10) || 2 ** tries) * 1000;
        await sleep(Math.min(wait, 30000)); return this.req(url, opts, tries + 1);
      }
      return r;
    }
    async json(url, opts) {
      const r = await this.req(url, opts);
      if (!r.ok) { const e = new Error(`Graph ${r.status} : ${(await r.text()).slice(0, 200)}`); e.status = r.status; throw e; }
      return r.json();
    }

    /* ---- arbre ---- */
    put(raw, parentOverride) {
      const id = raw.id; const old = this.items.get(id);
      const parent = parentOverride !== undefined ? parentOverride : (raw.parentReference && raw.parentReference.id) || null;
      const it = {
        id, name: nfc(raw.name), parent, dir: !!raw.folder,
        eTag: raw.eTag || null, size: raw.size || 0,
        mtime: raw.lastModifiedDateTime ? Date.parse(raw.lastModifiedDateTime) : 0,
        mime: (raw.file && raw.file.mimeType) || "",
        kids: old ? old.kids : (raw.folder ? null : undefined)
      };
      if (old && old.partiel) it.partiel = true;
      if (old && old.parent !== it.parent) this.items.get(old.parent)?.kids?.delete(id);
      this.items.set(id, it);
      const p = this.items.get(it.parent); if (p && p.kids) p.kids.add(id);
      return it;
    }
    drop(id) {
      const it = this.items.get(id); if (!it) return;
      if (it.kids) for (const k of [...it.kids]) this.drop(k);
      this.items.get(it.parent)?.kids?.delete(id);
      this.items.delete(id);
    }
    child(dirId, name) {
      const d = this.items.get(dirId); if (!d || !d.kids) return null;
      const n = nfc(name), low = n.toLowerCase(); let ci = null;
      for (const k of d.kids) { const c = this.items.get(k); if (!c) continue; if (c.name === n) return c; if (!ci && c.name.toLowerCase() === low) ci = c; }
      return ci;
    }
    pathOf(id) {
      const parts = []; let it = this.items.get(id);
      while (it && it.id !== this.rootId) { parts.unshift(it.name); it = this.items.get(it.parent); }
      return parts.join("/");
    }

    // Enfants d'un dossier pas encore chargé (dossiers sautés comme Calibre Library) : à la demande.
    // Dossier « partiel » (2026-11-14) : gardé avec seulement le chemin vers les livres gardés ; hors ligne, ça suffit.
    async loadKids(dirId) {
      const d = this.items.get(dirId);
      if (!d) return;
      if (d.chargement) return d.chargement;
      if (d.kids && !d.partiel) return;
      if (d.partiel && this.offline) return;
      const ancien = d.kids;
      d.chargement = (async () => {
        const kids = new Set(); d.kids = kids;
        let url = `/me/drive/items/${dirId}/children?$select=${SEL}&$top=999`;
        try {
          while (url) {
            const j = await this.json(url);
            for (const raw of j.value) { const it = this.put(raw, dirId); if (it.dir && !this.items.get(it.id).kids) it.kids = null; }
            url = j["@odata.nextLink"];
          }
          delete d.partiel;
        } catch (e) {
          if (ancien) { for (const k of ancien) kids.add(k); d.kids = kids; if (horsLigne(e)) return; }   // pas de réseau : le chemin gardé suffit
          else d.kids = null;
          throw e;
        }
      })().finally(() => { delete d.chargement; });
      return d.chargement;
    }
    // Élément d'après son chemin dans le vault (charge les dossiers au besoin).
    async itemByPath(path) {
      let id = this.rootId;
      for (const part of nfc(path).split("/").filter(Boolean)) {
        await this.loadKids(id);
        const c = this.child(id, part); if (!c) return null;
        id = c.id;
      }
      return this.items.get(id) || null;
    }

    // Dossier de premier niveau qui contient cet élément (null pour la racine).
    topOf(id) {
      let it = this.items.get(id);
      while (it && it.parent && it.parent !== this.rootId) it = this.items.get(it.parent);
      return it && it.id !== this.rootId ? it : null;
    }
    async save() {
      await this.chargerGardes();
      // On ne garde que ce que /delta tient à jour (racine, enfants directs, dossiers non sautés) + le chemin des livres gardés.
      const parDelta = (it) => {
        if (it.id === this.rootId || it.parent === this.rootId) return true;
        const t = this.topOf(it.id); return !!t && !this.skip.has(t.name) && !t.name.startsWith(".");
      };
      // Livres gardés (2026-11-14) : le fichier et chaque dossier jusqu'à la racine, même dans Calibre Library.
      const chaine = new Set();
      for (const g of this.gardes) { let it = this.items.get(g); while (it && it.id !== this.rootId) { chaine.add(it.id); it = this.items.get(it.parent); } }
      const items = [...this.items.values()].filter((it) => parDelta(it) || chaine.has(it.id)).map(({ kids, chargement, ...rest }) => {
        const t = rest.parent === this.rootId && rest.dir && (this.skip.has(rest.name) || rest.name.startsWith("."));
        const horsDelta = t || !parDelta(rest);
        if (rest.dir && chaine.has(rest.id) && horsDelta) return Object.assign(rest, { loaded: true, partiel: true });
        delete rest.partiel;
        return Object.assign(rest, { loaded: !!kids && !t });
      });
      const syncAt = this.lastSync || this.syncAt || 0;
      await idbPut("kv", "tree", { v: TREE_VERSION, rootId: this.rootId, rootName: this.rootName, deltaLinks: this.deltaLinks, items, at: Date.now(), syncAt });
      await idbPut("kv", "syncAt", syncAt);
    }
    async restore() {
      const t = await idbGet("kv", "tree");
      if (!t || t.v !== TREE_VERSION) return false;
      this.rootId = t.rootId; this.rootName = t.rootName; this.deltaLinks = t.deltaLinks || {};
      this.syncAt = t.syncAt || t.at || 0;
      await this.chargerGardes();
      for (const it of t.items) this.items.set(it.id, Object.assign(it, { kids: it.dir ? (it.loaded ? new Set() : null) : undefined }));
      for (const it of this.items.values()) { delete it.loaded; const p = this.items.get(it.parent); if (p && p.kids) p.kids.add(it.id); }
      return true;
    }

    // Une passe /delta pour un dossier de premier niveau (complète la 1re fois, puis seulement les changements).
    async deltaFolder(folderId) {
      let url = this.deltaLinks[folderId] || `/me/drive/items/${folderId}/delta?$select=${SEL}`;
      const upd = [], del = [];
      while (url) {
        let j;
        try { j = await this.json(url); }
        catch (e) {
          if (e.status === 410 && this.deltaLinks[folderId]) { // jeton expiré : on recommence ce dossier
            delete this.deltaLinks[folderId];
            const f = this.items.get(folderId); if (f && f.kids) for (const k of [...f.kids]) this.drop(k);
            return this.deltaFolder(folderId);
          }
          throw e;
        }
        for (const raw of j.value) (raw.deleted ? del : upd).push(raw);
        url = j["@odata.nextLink"];
        if (j["@odata.deltaLink"]) this.deltaLinks[folderId] = j["@odata.deltaLink"];
      }
      // Les dossiers d'abord, pour que les fichiers trouvent leur parent.
      upd.sort((a, b) => (b.folder ? 1 : 0) - (a.folder ? 1 : 0));
      const seen = new Set();
      for (const raw of upd) {
        if (raw.id === folderId) { const f = this.items.get(folderId); if (f) { f.eTag = raw.eTag; f.mtime = Date.parse(raw.lastModifiedDateTime || 0) || f.mtime; } continue; }
        const it = this.put(raw); if (it.dir && !it.kids) it.kids = new Set(); seen.add(raw.id);
      }
      // Au cas où un dossier serait arrivé après son contenu : on refait les liens.
      for (const raw of upd) { const it = this.items.get(raw.id); const p = it && this.items.get(it.parent); if (p && p.kids) p.kids.add(it.id); }
      for (const raw of del) if (!seen.has(raw.id)) this.drop(raw.id);
      return upd.length + del.length;
    }

    // Date de la dernière synchronisation gardée dans le téléphone (0 si rien), sans tout charger.
    async peekSaved() {
      const a = await idbGet("kv", "syncAt").catch(() => null);
      if (a) return a;
      const t = await idbGet("kv", "tree").catch(() => null);
      return (t && t.v === TREE_VERSION && (t.syncAt || t.at)) || 0;
    }
    // Mode hors ligne : inventaire et contenus pris dans le téléphone seulement. null si rien n'est gardé.
    async openOffline() {
      this.offline = true;
      await this.loadQueue();
      if (!this.rootId && !(await this.restore())) return null;
      return this.syncAt || 0;
    }

    // Lancement : cache, puis racine (1 requête), puis /delta de chaque dossier de 1er niveau.
    async sync(progress) {
      progress = progress || (() => {});
      await this.loadQueue();
      if (!this.rootId && !(await this.restore())) {
        let found = null;
        for (const n of this.vaultFolders) {
          try { found = await this.json(`/me/drive/root:/${enc(n)}?$select=${SEL}`); break; } catch (e) { if (e.status !== 404) throw e; }
        }
        if (!found) throw new Error("Dossier du vault introuvable dans OneDrive : " + this.vaultFolders.join(" / "));
        this.rootId = found.id; this.rootName = nfc(found.name);
        this.put(found, null).kids = new Set();
      }
      const root = this.items.get(this.rootId);
      // Racine : liste complète à chaque fois (peu d'éléments).
      const fresh = new Set();
      let url = `/me/drive/items/${this.rootId}/children?$select=${SEL}&$top=999`;
      while (url) { const j = await this.json(url); for (const raw of j.value) { fresh.add(raw.id); this.put(raw, this.rootId); } url = j["@odata.nextLink"]; }
      for (const k of [...root.kids]) if (!fresh.has(k)) { delete this.deltaLinks[k]; this.drop(k); }
      const tops = [...root.kids].map((k) => this.items.get(k)).filter((x) => x && x.dir && !this.skip.has(x.name) && !x.name.startsWith("."));
      let done = 0, changes = 0;
      progress(`Inventaire : 0 / ${tops.length} dossiers`);
      await Promise.all(tops.map(async (t) => {
        if (!t.kids) t.kids = new Set();
        changes += await this.deltaFolder(t.id);
        progress(`Inventaire : ${++done} / ${tops.length} dossiers`);
      }));
      for (const k of Object.keys(this.deltaLinks)) if (!this.items.has(k)) delete this.deltaLinks[k];
      this.lastSync = Date.now();
      await this.save();
      if (this.pending.size) this.flushSoon(300);
      return { elements: this.items.size, changements: changes };
    }

    /* ---- contenu ---- */
    async content(it) {
      const p = this.pending.get(it.id);
      if (p) return new Blob([p.text], { type: "text/plain;charset=utf-8" });   // changement pas encore envoyé : c'est lui qu'on montre
      await this.chargerGardes();
      const garde = this.gardes.has(it.id);
      const c = await idbGet("content", it.id).catch(() => null);
      if (c && c.eTag && c.eTag === it.eTag) {
        const b = await relire(c);
        if (b) { this.stats.depuisCache++; this.lus.set(it.id, c.eTag); if (!garde && tailleDe(c) > GROS) this.garderGros(it.id); return b; }
        this.stats.cacheIllisible = (this.stats.cacheIllisible || 0) + 1;
      }
      if (this.offline) {
        // Hors ligne : une version plus ancienne vaut mieux que rien.
        const b = await relire(c);
        if (b) { this.stats.depuisCache++; this.lus.set(it.id, c.eTag); return b; }
        const e = new Error(`« ${it.name} » n'est pas gardé dans le téléphone (mode hors ligne).`); e.horsLigne = true; throw e;
      }
      const blob = await this.telecharger(it); this.stats.telecharges++; this.lus.set(it.id, it.eTag);
      if (blob.size <= (garde ? LIVRE_MAX : CACHE_MAX)) {
        try { await idbPut("content", it.id, await enregistrement(it.eTag, blob)); }
        catch (e) { this.stats.cacheRefuse = (this.stats.cacheRefuse || 0) + 1; this.stats.cacheErreur = String((e && e.message) || e); }
        if (!garde && blob.size > GROS) this.garderGros(it.id);
      }
      return blob;
    }
    // Téléchargement d'un fichier. Graph répond à /content par une redirection vers un autre serveur
    // (OneDrive) ; si ce serveur ne répond pas (« Failed to fetch »), on réessaie, puis on essaie le lien
    // direct (@microsoft.graph.downloadUrl, sans en-tête d'autorisation). Chaque tentative est gardée dans
    // this.stats.essais (visible dans « Pour Claude ») pour savoir quelle étape échoue.
    async telecharger(it) {
      const essais = this.stats.essais = this.stats.essais || [];
      const note = (s) => { essais.push(`${it.name} · ${s}`); if (essais.length > 20) essais.shift(); };
      const t0 = performance.now(), ms = () => Math.round(performance.now() - t0) + " ms";
      const lire = async (r, voie) => {
        if (!r.ok) { const e = new Error(`Lecture impossible (${r.status}, ${voie}) : ${it.name}`); e.status = r.status; throw e; }
        const b = await r.blob();
        if (it.size && b.size !== it.size) throw new Error(`Téléchargement incomplet (${b.size} sur ${it.size} octets, ${voie}) : ${it.name}`);
        note(`${voie} OK, ${b.size} octets, ${ms()}`);
        return b;
      };
      // Panne lente chez Microsoft : on insiste jusqu'à PATIENCE, en alternant /content et le lien direct,
      // avec des pauses de plus en plus longues. this.onEssai(texte) montre où on en est.
      const PATIENCE = 5 * 60000;
      let derniere = null, n = 0;
      while (true) {
        n++;
        const voie = n % 2 ? "content" : "lien direct";
        (this.onEssai || (() => {}))(`essai ${n}, ${Math.round((performance.now() - t0) / 1000)} s`);
        try {
          if (voie === "content") return await lire(await this.req(`/me/drive/items/${it.id}/content`), voie);
          const m = await this.json(`/me/drive/items/${it.id}?select=id,size,@microsoft.graph.downloadUrl`);
          const url = m["@microsoft.graph.downloadUrl"];
          if (!url) throw new Error("pas de lien direct");
          return await lire(await this.limit(() => fetch(url)), voie);
        } catch (e) {
          derniere = e; note(`${voie} essai ${n} : ${e.status || ""} ${e.message}, ${ms()}`);
          if (e.status && e.status !== 408 && e.status !== 429 && e.status < 500) throw e;   // 4xx : inutile d'insister
          if (performance.now() - t0 > PATIENCE) {
            const err = new Error(`${e.message} (${n} essais en ${Math.round((performance.now() - t0) / 1000)} s)`);
            err.status = e.status; throw err;
          }
          await sleep(Math.min(2000 * n, 15000));
        }
      }
    }
    // Gros fichiers (livres) : on ne garde que les GROS_N derniers ouverts, pour ménager la place du téléphone.
    garderGros(id) {
      this.grosChain = this.grosChain.then(async () => {
        await this.chargerGardes();
        let l = ((await idbGet("kv", "gros").catch(() => null)) || []).filter((x) => x !== id && !this.gardes.has(x) && !this.estFixe(x));
        if (!this.gardes.has(id) && !this.estFixe(id)) l.unshift(id);
        for (const vieux of l.slice(GROS_N)) await idbDel("content", vieux).catch(() => {});
        await idbPut("kv", "gros", l.slice(0, GROS_N));
      }).catch(() => {});
      return this.grosChain;
    }
    // Après une synchronisation : garder d'avance dans le téléphone tous les textes (notes, etc.)
    // pas encore à jour dans le cache, pour pouvoir travailler hors ligne. Quelques-uns à la fois.
    prefetch() {
      if (this.prefetching) return this.prefetching;
      if (this.offline) return Promise.resolve(null);
      const liste = [...this.items.values()].filter((it) => !it.dir && it.eTag && it.size <= PREFETCH_MAX
        && PREFETCH_EXT.test(it.name) && !String(it.id).startsWith("local:"));
      this.prefetching = (async () => {
        let faits = 0;
        const un = async (it) => {
          if (this.pending.has(it.id)) return;
          const c = await idbGet("content", it.id).catch(() => null);
          if (c && c.eTag === it.eTag) return;
          try { await this.content(it); faits++; } catch (e) { if (horsLigne(e)) throw e; }
        };
        for (let i = 0; i < liste.length && !this.offline; i += 4) await Promise.all(liste.slice(i, i + 4).map(un));
        return { textes: liste.length, telecharges: faits };
      })().finally(() => { this.prefetching = null; });
      return this.prefetching;
    }

    /* ---- livres gardés dans l'appareil (2026-11-14) ---- */
    // chemins = livres « Reading » + dictionnaires (envoyés par la page) ; on y ajoute les épingles de l'appareil.
    async garderLivres(chemins) {
      await this.chargerGardes();
      const ep = await this.epingles(), retires = await this.retires();
      const tous = [...new Set([...(chemins || []).map(nfc).filter((p) => !retires.includes(p)), ...ep.map(nfc)])];
      if (this.offline) return this.etatLivres();
      const info = []; let somme = 0;
      for (const path of tous) {
        const it = await this.itemByPath(path).catch(() => null);
        if (!it || it.dir) { info.push({ path, manque: true, epingle: ep.includes(path) }); continue; }
        const x = { id: it.id, path, size: it.size || 0, epingle: ep.includes(path) };
        if (somme + x.size > LIVRES_PLAFOND) x.trop = true; else somme += x.size;
        info.push(x);
      }
      const avant = this.gardes;
      this.gardesInfo = info; this.gardes = new Set(info.filter((x) => x.id && !x.trop).map((x) => x.id));
      await idbPut("kv", "livres", info).catch(() => {});
      for (const id of avant) if (!this.gardes.has(id)) this.garderGros(id);   // redevient un gros fichier ordinaire (3 derniers)
      await this.save().catch(() => {});
      this.telechargerGardes();
      return this.etatLivres();
    }
    // Wi-Fi seulement (réglage, défaut non) : on ne télécharge pas en données cellulaires ; si l'appareil ne dit rien, on télécharge.
    enCellulaire() { const c = typeof navigator !== "undefined" && navigator.connection; return !!(c && c.type === "cellular"); }
    telechargerGardes(force) {
      if (this.tg) return this.tg;
      this.tg = (async () => {
        if (!force && (await this.reglage("wifiSeulement")) && this.enCellulaire()) {
          this.attenteWifi = true;
          if (!this.ecouteWifi && navigator.connection) { this.ecouteWifi = true; navigator.connection.addEventListener("change", () => { if (this.attenteWifi && !this.enCellulaire()) this.telechargerGardes(); }); }
          return;
        }
        this.attenteWifi = false;
        for (const x of this.gardesInfo) {
          if (!x.id || x.trop || this.offline || !this.gardes.has(x.id)) continue;
          const it = this.items.get(x.id); if (!it) continue;
          const c = await idbGet("content", it.id).catch(() => null);
          if (aContenu(c) && c.eTag === it.eTag) continue;
          try { await this.content(it); } catch (e) { if (horsLigne(e)) break; this.log("livre gardé : " + (e.message || e)); }
          try { this.onLivres && this.onLivres(); } catch (e) {}
        }
      })().finally(() => { this.tg = null; });
      return this.tg;
    }
    async etatLivres() {
      await this.chargerGardes();
      const out = [];
      for (const x of this.gardesInfo) {
        let garde = false;
        if (x.id && !x.trop) { const it = this.items.get(x.id); const c = await idbGet("content", x.id).catch(() => null); garde = !!(aContenu(c) && (!it || !it.eTag || c.eTag === it.eTag || this.offline)); }
        out.push(Object.assign({}, x, { garde }));
      }
      return out;
    }
    async epingles() { return (await idbGet("kv", "epingles").catch(() => null)) || []; }
    async epingler(path, on) {
      path = nfc(path); let l = (await this.epingles()).filter((x) => x !== path);
      if (on) { l.push(path); await this.remettre(path); }
      await idbPut("kv", "epingles", l); return l;
    }
    async retires() { return (await idbGet("kv", "retires").catch(() => null)) || []; }
    async remettre(path) { path = nfc(path); const l = (await this.retires()).filter((x) => x !== path); await idbPut("kv", "retires", l); return l; }
    async reglage(k, v) {
      const r = (await idbGet("kv", "reglages").catch(() => null)) || {};
      if (v === undefined) return r[k];
      r[k] = v; await idbPut("kv", "reglages", r); return v;
    }

    /* ---- page « Cet appareil » (2026-11-14) : tout ce qui est gardé, et le supprimer ---- */
    async stockage() {
      await this.chargerGardes();
      const keys = (await idbKeys("content").catch(() => [])) || [], vals = (await idbAll("content").catch(() => [])) || [];
      const info = new Map(this.gardesInfo.filter((x) => x.id).map((x) => [x.id, x]));
      const fichiers = [], notes = { n: 0, size: 0 };
      keys.forEach((id, i) => {
        const v = vals[i]; const size = tailleDe(v);
        const it = this.items.get(id), x = info.get(id);
        const path = (x && x.path) || (it ? this.pathOf(id) : "");
        let raison = null;
        if (x && this.gardes.has(id)) raison = /^Bibliothèque\/_data\/dict\//.test(path) ? "dictionnaire" : x.epingle ? "épinglé" : "en cours";
        else if (size > GROS) raison = "récent";
        if (!raison) { notes.n++; notes.size += size; return; }
        fichiers.push({ id, path, name: it ? it.name : path.split("/").pop() || String(id), size, raison, aJour: !it || !it.eTag || v.eTag === it.eTag });
      });
      for (const x of this.gardesInfo) if (!x.id || x.trop || !keys.includes(x.id)) fichiers.push({ id: x.id || null, path: x.path, name: x.path.split("/").pop(), size: x.size || 0, raison: /^Bibliothèque\/_data\/dict\//.test(x.path) ? "dictionnaire" : x.epingle ? "épinglé" : "en cours", manque: !!x.manque, trop: !!x.trop, absent: true });
      let estimate = null, persistant = null;
      try { estimate = await navigator.storage.estimate(); } catch (e) {}
      try { persistant = await navigator.storage.persisted(); } catch (e) {}
      return { fichiers, notes, estimate, persistant, retires: await this.retires(), wifiSeulement: !!(await this.reglage("wifiSeulement")),
        enCellulaire: this.enCellulaire(), attenteWifi: !!this.attenteWifi, typeReseau: (navigator.connection && navigator.connection.type) || "" };
    }
    // Supprimer un fichier de l'appareil (jamais du vault). Un livre gardé est aussi désépinglé et mis dans « retirés »
    // (plus de téléchargement automatique, même s'il reste « Reading »), jusqu'à ce qu'on l'épingle ou le remette.
    async supprimer(id) {
      await this.chargerGardes();
      const x = this.gardesInfo.find((g) => g.id === id);
      await idbDel("content", id).catch(() => {});
      const l = ((await idbGet("kv", "gros").catch(() => null)) || []).filter((g) => g !== id); await idbPut("kv", "gros", l).catch(() => {});
      if (x) {
        await this.epingler(x.path, false);
        const r = (await this.retires()).filter((p) => p !== x.path); r.push(x.path); await idbPut("kv", "retires", r);
        this.gardesInfo = this.gardesInfo.filter((g) => g !== x); this.gardes.delete(id);
        await idbPut("kv", "livres", this.gardesInfo).catch(() => {});
        await this.save().catch(() => {});
      }
    }
    // Vider les notes et petits fichiers gardés (ils reviennent tout seuls à la prochaine synchro). Les changements en attente ne sont pas touchés.
    async viderNotes() {
      await this.chargerGardes();
      const keys = (await idbKeys("content").catch(() => [])) || [], vals = (await idbAll("content").catch(() => [])) || [];
      let n = 0;
      for (let i = 0; i < keys.length; i++) {
        const id = keys[i], size = tailleDe(vals[i]);
        if (this.gardes.has(id) || this.pending.has(id) || size > GROS) continue;
        await idbDel("content", id).catch(() => {}); n++;
      }
      return n;
    }

    /* ---- file d'attente ---- */
    async loadQueue() {
      if (this.queueLoaded) return; this.queueLoaded = true;
      try { for (const j of (await idbAll("queue")) || []) if (j && j.id) this.pending.set(j.id, j); } catch (e) {}
      this.status();
    }
    persist(job) { const { ...copie } = job; return idbPut("queue", job.id, copie).catch(() => {}); }
    status() { try { this.onStatus({ attente: this.pending.size }); } catch (e) {} }
    flushSoon(ms) { clearTimeout(this.flushTimer); this.flushTimer = setTimeout(() => this.flush().catch(() => {}), ms == null ? 1500 : ms); }
    flush() {
      if (this.flushing) return this.flushing;
      if (!this.pending.size) return Promise.resolve();
      this.flushing = (async () => {
        for (const job of [...this.pending.values()].sort((x, y) => x.at - y.at)) {
          try {
            const envoye = await this.send(job);
            if (job.text === envoye) { this.pending.delete(job.id); await idbDel("queue", job.id).catch(() => {}); }
            else await this.persist(job);                    // modifié pendant l'envoi : on renverra la suite
          } catch (e) {
            if (horsLigne(e)) break;
            job.erreur = String(e.message || e).slice(0, 200); await this.persist(job);
            this.log("file d'attente : " + job.erreur);
          }
        }
      })().finally(() => { this.flushing = null; this.status(); if (this.pending.size) this.flushSoon(30000); });
      return this.flushing;
    }
    // Un fichier créé hors ligne a reçu son vrai id.
    adopt(job, raw) {
      const ancien = job.id;
      if (ancien && ancien !== raw.id) {
        if (String(ancien).startsWith("local:")) { this.alias.set(ancien, raw.id); this.drop(ancien); }
        if (this.pending.get(ancien) === job) { this.pending.delete(ancien); idbDel("queue", ancien).catch(() => {}); this.pending.set(raw.id, job); }
      }
      job.id = raw.id; job.isNew = false;
    }
    // Version actuelle dans OneDrive (métadonnées + texte, sans le cache).
    async fresh(job) {
      const url = job.isNew ? `/me/drive/items/${job.parentId}:/${enc(job.name)}?$select=${SEL}` : `/me/drive/items/${job.id}?$select=${SEL}`;
      const raw = await this.json(url);
      const r = await this.req(`/me/drive/items/${raw.id}/content`);
      if (!r.ok) { const e = new Error(`Lecture impossible (${r.status}) : ${job.name}`); e.status = r.status; throw e; }
      return { raw, text: await r.text() };
    }
    // Envoie un changement ; renvoie le texte effectivement envoyé (pour savoir si la file est vide).
    async send(job) {
      const corps = (t) => new Blob([t], { type: "text/plain;charset=utf-8" });
      const envoye = job.text; let texte = envoye, perdus = 0, gagnant = "eux", perdant = null;
      for (let tour = 0; tour < 4; tour++) {
        let url; const headers = { "Content-Type": "text/plain; charset=utf-8" };
        if (!job.isNew) { url = `/me/drive/items/${job.id}/content`; if (job.baseETag) headers["If-Match"] = job.baseETag; }
        else url = `/me/drive/items/${job.parentId}:/${enc(job.name)}:/content?@microsoft.graph.conflictBehavior=fail`;
        const r = await this.req(url, { method: "PUT", headers, body: corps(texte) });
        if (r.status === 412 || r.status === 409) {
          // Changé des deux côtés : fusion ligne par ligne. Là où les deux ont touché les mêmes lignes :
          // l'ordinateur gagne si les deux changements ont moins de 5 jours d'écart ; sinon le plus récent gagne.
          const eux = await this.fresh(job);
          if (job.isNew || String(job.id).startsWith("local:")) this.adopt(job, eux.raw);
          const fsi = eux.raw.fileSystemInfo || {};
          const tEux = Date.parse(fsi.lastModifiedDateTime || eux.raw.lastModifiedDateTime || "") || 0;
          gagnant = (job.at || 0) - tEux > this.ecart ? "moi" : "eux";
          let f;
          try { f = lectFusion(job.path, job.baseText, texte, eux.text, gagnant, (b, m, t) => b != null ? fusion3(b, m, t, gagnant) : m === t ? { texte: t, conflits: 0 } : { texte: gagnant === "moi" ? m : t, conflits: 1 }); }
          catch (e) { this.log("fusion de lecture : " + (e.message || e)); }   // fichier illisible : la règle générale
          if (f) { /* lecture : le plus d'information gagne (2026-12-30) */ }
          else if (job.baseText == null) f = eux.text === texte ? { texte, conflits: 0 } : { texte: gagnant === "moi" ? texte : eux.text, conflits: 1 };
          else f = fusion3(job.baseText, texte, eux.text, gagnant);
          if (f.conflits) perdant = gagnant === "moi" ? { qui: "ordinateur", texte: eux.text } : { qui: "téléphone", texte };
          perdus += f.conflits;
          job.baseText = eux.text; job.baseETag = eux.raw.eTag; texte = f.texte;
          if (texte === eux.text) {                              // rien à ajouter : la version de OneDrive suffit
            this.put(eux.raw, job.parentId);
            if (eux.text.length <= CACHE_MAX) idbPut("content", eux.raw.id, enTexte(eux.raw.eTag, eux.text)).catch(() => {});
            this.save().catch(() => {});
            await this.finConflit(job, perdus, gagnant, perdant);
            return envoye;
          }
          continue;
        }
        if (!r.ok) { const e = new Error(`Écriture impossible (${r.status}) : ${(await r.text()).slice(0, 160)}`); e.status = r.status; throw e; }
        const raw = await r.json();
        if (job.isNew || String(job.id).startsWith("local:")) this.adopt(job, raw);
        this.put(raw, job.parentId);
        job.baseETag = raw.eTag; job.baseText = texte;
        if (texte.length <= CACHE_MAX) idbPut("content", raw.id, enTexte(raw.eTag, texte)).catch(() => {});
        this.save().catch(() => {});
        await this.finConflit(job, perdus, gagnant, perdant);
        return envoye;
      }
      throw new Error(`« ${job.name} » change sans arrêt ailleurs; réessaie dans un moment.`);
    }

    // Après un vrai conflit : la version perdante entière est gardée dans « Conflits (téléphone)/ », puis on prévient.
    async finConflit(job, perdus, gagnant, perdant) {
      if (!perdus) return;
      let copie = null;
      if (perdant && !String(job.path || "").startsWith(DOSSIER_CONFLITS + "/")) {
        try {
          let d = this.child(this.rootId, DOSSIER_CONFLITS);
          if (!d) d = await this.mkdir(this.rootId, DOSSIER_CONFLITS);
          const t = new Date(), p = (n) => String(n).padStart(2, "0");
          const quand = `${t.getFullYear()}-${p(t.getMonth() + 1)}-${p(t.getDate())} ${p(t.getHours())}h${p(t.getMinutes())}${p(t.getSeconds())}`;
          copie = `${quand} — ${perdant.qui} — ${job.name}`;
          const md = /\.md$/i.test(job.name);
          const entete = md ? `> [!warning] Copie de conflit — version du ${perdant.qui} qui n'a pas gagné\n> Fichier : [[${String(job.path).replace(/\.md$/i, "")}]] — gardée le ${quand}. Comparer, garder ce qu'il faut, puis supprimer cette copie.\n\n` : "";
          await this.write(d.id, copie, null, entete + perdant.texte);
        } catch (e) { copie = null; this.log("copie de conflit : " + (e.message || e)); }
      }
      try { this.onConflict({ chemin: job.path, nom: job.name, conflits: perdus, gagnant: gagnant === "moi" ? "téléphone" : "ordinateur", copie, dossier: DOSSIER_CONFLITS }); } catch (e) {}
    }

    /* ---- écriture ---- */
    async write(parentId, name, existingId, data) {
      parentId = this.real(parentId); existingId = this.real(existingId);
      const path = (this.pathOf(parentId) ? this.pathOf(parentId) + "/" : "") + nfc(name);
      if (!this.canWrite(path)) throw new Error(`Écriture désactivée sur le téléphone pour « ${path} ».`);
      const text = data instanceof Blob ? await data.text() : String(data);
      // Déjà un changement en attente pour ce fichier : on le remplace (même point de départ).
      const enAttente = existingId && this.pending.get(existingId);
      if (enAttente) {
        enAttente.text = text; enAttente.at = Date.now(); enAttente.erreur = null; await this.persist(enAttente);
        const it = this.items.get(existingId); if (it) it.mtime = Date.now();
        this.flushSoon(800); return it;
      }
      const job = { id: existingId || null, parentId, name: nfc(name), path, isNew: !existingId, text, baseETag: null, baseText: null, at: Date.now() };
      if (existingId) {
        const it = this.items.get(existingId); job.baseETag = (it && it.eTag) || null;
        const c = await idbGet("content", existingId).catch(() => null);
        if (c && c.eTag && c.eTag === job.baseETag) job.baseText = await texteDe(c);
      }
      try { await this.send(job); return this.items.get(job.id); }
      catch (e) { if (!horsLigne(e)) throw e; }
      // Pas de réseau / connexion expirée : on garde le changement dans le téléphone.
      if (!job.id) {
        job.id = "local:" + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
        this.put({ id: job.id, name: job.name, file: { mimeType: "text/markdown" }, size: text.length, lastModifiedDateTime: new Date().toISOString() }, parentId);
      }
      const it = this.items.get(job.id); if (it) it.mtime = Date.now();
      this.pending.set(job.id, job); await this.persist(job); this.status();
      this.flushSoon(15000);
      return it;
    }
    async mkdir(parentId, name) {
      parentId = this.real(parentId);
      const path = (this.pathOf(parentId) ? this.pathOf(parentId) + "/" : "") + nfc(name) + "/";
      if (!this.canWrite(path)) throw new Error(`Création de dossier désactivée sur le téléphone : « ${path} ».`);
      const raw = await this.json(`/me/drive/items/${parentId}/children`, {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ name: nfc(name), folder: {}, "@microsoft.graph.conflictBehavior": "fail" })
      });
      const it = this.put(raw, parentId); it.kids = new Set(); return it;
    }

    // Efface tout ce qui est dans le téléphone. La file d'attente n'est effacée que si on le demande.
    async signOutClear(aussiFile) {
      this.items.clear(); this.deltaLinks = {}; this.rootId = null; this.syncAt = 0; this.gardes = new Set(); this.gardesInfo = []; this.gardesP = null;
      await idbClear("kv"); await idbClear("content");
      if (aussiFile) { this.pending.clear(); await idbClear("queue"); }
    }

    get root() { return new GDir(this, this.rootId); }
  }

  /* ---------- poignées ---------- */
  class GDir {
    constructor(fs, id) { this.fs = fs; this.id = id; this.kind = "directory"; }
    get name() { return this.fs.items.get(this.id)?.name || ""; }
    async *entries() {
      await this.fs.loadKids(this.id);
      const d = this.fs.items.get(this.id);
      for (const k of [...(d?.kids || [])]) {
        const c = this.fs.items.get(k); if (!c) continue;
        yield [c.name, c.dir ? new GDir(this.fs, c.id) : new GFile(this.fs, c.id, this.id, c.name)];
      }
    }
    async *values() { for await (const [, h] of this.entries()) yield h; }
    async *keys() { for await (const [n] of this.entries()) yield n; }
    [Symbol.asyncIterator]() { return this.entries(); }
    async getDirectoryHandle(name, opts) {
      await this.fs.loadKids(this.id);
      const c = this.fs.child(this.id, name);
      if (c && c.dir) return new GDir(this.fs, c.id);
      if (c) { const e = new Error(`« ${name} » est un fichier`); e.name = "TypeMismatchError"; throw e; }
      if (opts && opts.create) return new GDir(this.fs, (await this.fs.mkdir(this.id, name)).id);
      throw notFound(name);
    }
    async getFileHandle(name, opts) {
      await this.fs.loadKids(this.id);
      const c = this.fs.child(this.id, name);
      if (c && !c.dir) return new GFile(this.fs, c.id, this.id, c.name);
      if (c) { const e = new Error(`« ${name} » est un dossier`); e.name = "TypeMismatchError"; throw e; }
      if (opts && opts.create) return new GFile(this.fs, null, this.id, nfc(name));
      throw notFound(name);
    }
    async queryPermission() { return "granted"; }
    async requestPermission() { return "granted"; }
  }

  class GFile {
    constructor(fs, id, parentId, name) { this.fs = fs; this.id = id; this.parentId = parentId; this._name = name; this.kind = "file"; }
    get name() { return (this.id && this.fs.items.get(this.fs.real(this.id))?.name) || this._name; }
    async getFile() {
      if (!this.id) return new File([""], this._name, { lastModified: Date.now() });
      this.id = this.fs.real(this.id);
      const it = this.fs.items.get(this.id); if (!it) throw notFound(this._name);
      const blob = await this.fs.content(it);
      return new File([blob], it.name, { type: it.mime || blob.type || "", lastModified: it.mtime || Date.now() });
    }
    async createWritable() {
      const parts = []; const self = this;
      return {
        async write(d) { if (d && typeof d === "object" && "type" in d && d.type === "write") d = d.data; parts.push(d); },
        async truncate() { parts.length = 0; },
        async abort() { parts.length = 0; },
        async close() {
          const blob = new Blob(parts.map((p) => (p instanceof Blob ? p : typeof p === "string" ? p : new Uint8Array(p.buffer || p))), { type: "text/plain;charset=utf-8" });
          const it = await self.fs.write(self.parentId, self.name, self.id, blob);
          if (it) self.id = it.id;
        }
      };
    }
  }

  window.GraphFS = GraphFS;
  window.GraphFS.lectFusion = lectFusion;
  window.GraphFS.fusion3 = fusion3;   // exposé pour les tests
})();
