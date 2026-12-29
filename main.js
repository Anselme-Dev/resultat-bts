const http = require('http');
const fs = require('fs');
const path = require('path');

// Si le module manque, l'app démarre quand même et /api/etat le signale.
let ExcelJS = null;
try {
  ExcelJS = require('exceljs');
} catch (e) {
  console.error('Module exceljs absent, lancez "npm install" :', e.message.split('\n')[0]);
}

const PORT = process.env.PORT || 3000;
const DOSSIER = process.env.DOSSIER_RESULTATS || path.join(__dirname, 'resultats');
// Seuls ces fichiers sont servis ; le dossier des résultats n'est jamais accessible.
const FICHIERS_PUBLICS = new Map();
for (const [adresse, fichier, type] of [
  ['/', 'index.html', 'text/html; charset=utf-8'],
  ['/logo.png', 'logo.png', 'image/png'],
]) {
  try {
    FICHIERS_PUBLICS.set(adresse, [type, fs.readFileSync(path.join(__dirname, 'public', fichier))]);
  } catch (e) {
    console.error(`public/${fichier} illisible :`, e.message);
  }
}
const CREDITS_REQUIS = 60;

// Matricules inconnus autorisés par adresse et par période. La limite est large,
// car tous les étudiants d'un même wifi partagent souvent la même adresse.
const PERIODE = 15 * 60 * 1000;
const ESSAIS_PAR_ADRESSE = 100;

const simplifier = (t) =>
  String(t).normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toLowerCase();
// Ignore espaces, tirets et casse ; la lettre O tapée dans la partie numérique devient 0.
const normaliserMatricule = (t) =>
  String(t).toUpperCase().replace(/[^A-Z0-9]/g, '')
    .replace(/^(\d{2}[A-Z]{3})([\dO]+)$/, (_, debut, fin) => debut + fin.replace(/O/g, '0'));

// "38 / 60" -> 38 ; 60 -> 60 ; vide -> null
function lireCredits(texte) {
  const m = String(texte).match(/\d+(?:[.,]\d+)?/);
  return m ? Number(m[0].replace(',', '.')) : null;
}

// Un étudiant sans crédits ni décision (aucune note) est en échec.
function determinerStatut(credits, decision) {
  const d = simplifier(decision);
  if (/echec|echou|ajourne|refuse|\bnon\b/.test(d)) return 'echec';
  if (credits !== null) return credits >= CREDITS_REQUIS ? 'valide' : 'echec';
  return /admis|valide/.test(d) ? 'valide' : 'echec';
}

async function lireFichier(chemin, resultats) {
  const classeur = new ExcelJS.Workbook();
  await classeur.xlsx.readFile(chemin);
  const nom = path.basename(chemin);
  let trouve = false;

  for (const feuille of classeur.worksheets) {
    let col = null;
    let specialite = '';
    feuille.eachRow((ligne) => {
      if (!col) {
        const c = {};
        ligne.eachCell((cellule, i) => {
          const titre = simplifier(cellule.text);
          const m = cellule.text.match(/Spécialité\s*:\s*([^|]+)/i);
          if (m) specialite = m[1].trim();
          if (titre === 'matricule') c.matricule = i;
          else if (titre.startsWith('nom')) c.nom = i;
          else if (titre === 'moyenne') c.moyenne = i;
          else if (titre.startsWith('credit')) c.credits = i;
          else if (titre === 'decision') c.decision = i;
        });
        if (c.matricule && (c.credits || c.decision)) {
          col = c;
          trouve = true;
        }
        return;
      }
      const matricule = normaliserMatricule(ligne.getCell(col.matricule).text);
      if (!/^(?=.*\d)[A-Z0-9]{5,20}$/.test(matricule)) return; // pied de page, légende
      const credits = col.credits ? lireCredits(ligne.getCell(col.credits).text) : null;
      const decision = col.decision ? ligne.getCell(col.decision).text : '';
      const statut = determinerStatut(credits, decision);
      if (resultats.has(matricule) && resultats.get(matricule).statut !== statut) {
        console.warn(`${nom} : ${matricule} a des résultats différents selon les fichiers ; le plus récent est retenu`);
      }
      resultats.set(matricule, {
        matricule,
        nom: col.nom ? ligne.getCell(col.nom).text.trim() : '',
        specialite,
        moyenne: col.moyenne ? ligne.getCell(col.moyenne).text.trim() : '',
        credits: credits === null && statut === 'valide' ? '' : `${credits ?? 0} / ${CREDITS_REQUIS}`,
        statut,
      });
    });
  }
  if (!trouve) console.warn(`${nom} : colonnes "Matricule" et "Crédits validés"/"Décision" introuvables, fichier ignoré`);
}

let resultats = null;
let chargement = null;
const cache = new Map(); // nom du fichier -> { version, lus, reessai }

// Relit seulement les fichiers Excel ajoutés ou modifiés.
async function actualiser() {
  if (!ExcelJS) return;
  const fichiers = fs.readdirSync(DOSSIER)
    .filter((f) => /\.xlsx$/i.test(f) && !f.startsWith('~$'))
    .map((f) => {
      const { mtimeMs, size } = fs.statSync(path.join(DOSSIER, f));
      return { f, date: mtimeMs, version: `${mtimeMs}-${size}` };
    })
    .sort((a, b) => a.date - b.date);

  let change = resultats === null;
  for (const f of cache.keys()) {
    if (!fichiers.some((x) => x.f === f)) { cache.delete(f); change = true; }
  }
  for (const { f, version } of fichiers) {
    const ancien = cache.get(f);
    if (ancien?.version === version && Date.now() < ancien.reessai) continue;
    try {
      const lus = new Map();
      await lireFichier(path.join(DOSSIER, f), lus);
      cache.set(f, { version, lus, reessai: Infinity });
      change = true;
    } catch (e) {
      // Fichier en cours de copie ou abîmé : on garde sa dernière version lisible.
      console.error(`${f} : lecture impossible (${e.message.split('\n')[0]})`);
      cache.set(f, { version, lus: ancien?.lus ?? new Map(), reessai: Date.now() + 10000 });
    }
  }
  if (!change) return;

  const tous = new Map();
  for (const { f } of fichiers) {
    for (const [matricule, r] of cache.get(f).lus) {
      if (tous.has(matricule) && JSON.stringify(tous.get(matricule)) !== JSON.stringify(r)) {
        console.warn(`${f} : ${matricule} a des résultats différents selon les fichiers ; le plus récent est retenu`);
      }
      tous.set(matricule, r);
    }
  }
  resultats = tous;
  console.log(`${tous.size} résultats chargés depuis ${fichiers.length} fichier(s)`);
}

function charger() {
  if (!chargement) {
    chargement = actualiser()
      .catch((e) => console.error('Lecture des résultats impossible :', e.message))
      .finally(() => { chargement = null; });
  }
  return chargement;
}

const echecs = new Map(); // adresse -> { nombre, fin }
const nombreEchecs = (cle) => {
  const e = echecs.get(cle);
  return e && e.fin > Date.now() ? e.nombre : 0;
};
function noterEchec(cle) {
  const nombre = nombreEchecs(cle);
  echecs.set(cle, { nombre: nombre + 1, fin: nombre ? echecs.get(cle).fin : Date.now() + PERIODE });
}
setInterval(() => {
  for (const [cle, e] of echecs) if (e.fin <= Date.now()) echecs.delete(cle);
}, 60000).unref();

// Derrière un proxy (Render, cPanel), l'adresse du visiteur est dans un en-tête.
// Renvoie null si elle est inconnue, pour ne pas bloquer tout le monde ensemble.
function adresse(req) {
  const directe = req.socket.remoteAddress;
  const locale = !directe || /^(::1|(::ffff:)?127\.)/.test(directe);
  if (!process.env.RENDER && !locale) return directe;
  return req.headers['x-forwarded-for']?.split(',')[0].trim() || req.headers['x-real-ip'] || null;
}

async function lireCorps(req) {
  let corps = '';
  for await (const morceau of req) {
    corps += morceau;
    if (corps.length > 2000) throw new Error('Requête trop longue');
  }
  return JSON.parse(corps);
}

function envoyerJson(res, code, corps) {
  res.writeHead(code, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(JSON.stringify(corps));
}

async function chercherResultat(req, res) {
  let matricule;
  try {
    const corps = await lireCorps(req);
    matricule = normaliserMatricule(corps.matricule ?? '').slice(0, 30);
  } catch {
    return envoyerJson(res, 400, { erreur: 'Requête invalide' });
  }
  if (!matricule) return envoyerJson(res, 400, { erreur: 'Matricule manquant' });

  await charger();
  if (!resultats?.size) return envoyerJson(res, 503, { erreur: 'Résultats indisponibles' });

  const cle = adresse(req);
  if (cle && nombreEchecs(cle) >= ESSAIS_PAR_ADRESSE) {
    return envoyerJson(res, 429, { erreur: "Trop d'essais" });
  }
  const resultat = resultats.get(matricule);
  if (!resultat) {
    if (cle) noterEchec(cle);
    return envoyerJson(res, 404, { erreur: 'Matricule introuvable' });
  }
  envoyerJson(res, 200, resultat);
}

// Diagnostic d'installation, sans aucune donnée d'étudiant.
async function envoyerEtat(res) {
  await charger();
  let fichiersExcel = 0;
  try {
    fichiersExcel = fs.readdirSync(DOSSIER).filter((f) => /\.xlsx$/i.test(f)).length;
  } catch { /* dossier absent : 0 */ }
  envoyerJson(res, 200, {
    node: process.version,
    exceljs: Boolean(ExcelJS),
    pagesPubliques: FICHIERS_PUBLICS.size,
    fichiersExcel,
    etudiants: resultats ? resultats.size : 0,
  });
}

const serveur = http.createServer((req, res) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('Referrer-Policy', 'no-referrer');
  res.setHeader('X-Robots-Tag', 'noindex');
  res.setHeader('Content-Security-Policy',
    "default-src 'self'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; frame-ancestors 'none'");

  // L'app peut être installée à la racine ou dans un sous-dossier (/resultat-bts/).
  let chemin = req.url.split('?')[0];
  if (/^\/[\w-]+$/.test(chemin) && req.method === 'GET') {
    res.writeHead(302, { Location: chemin + '/' });
    return res.end();
  }
  chemin = chemin.replace(/^\/[\w-]+(?=\/(logo\.png|api\/resultat|api\/etat)?$)/, '');
  if (chemin === '/api/resultat' && req.method === 'POST') {
    return chercherResultat(req, res).catch((e) => {
      console.error(e);
      if (!res.headersSent) envoyerJson(res, 500, { erreur: 'Erreur interne' });
    });
  }
  if (chemin === '/api/etat' && req.method === 'GET') {
    return envoyerEtat(res).catch((e) => {
      console.error(e);
      if (!res.headersSent) envoyerJson(res, 500, { erreur: 'Erreur interne' });
    });
  }
  const fichier = FICHIERS_PUBLICS.get(chemin);
  if (fichier && (req.method === 'GET' || req.method === 'HEAD')) {
    res.writeHead(200, { 'Content-Type': fichier[0] });
    return res.end(req.method === 'HEAD' ? undefined : fichier[1]);
  }
  envoyerJson(res, 404, { erreur: 'Page introuvable' });
});

charger().then(() => {
  serveur.listen(PORT, () => console.log(`Application disponible sur http://localhost:${PORT}`));
});
