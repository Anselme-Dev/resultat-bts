<?php
// Résultats du BTS blanc : lit les fichiers Excel (.xlsx) sans aucune dépendance.
// POST {"matricule": "..."} : résultat de l'étudiant.  GET : diagnostic d'installation.

@ini_set('display_errors', '0');

// En cas d'erreur PHP fatale, renvoie sa cause au lieu d'une page 500 vide.
register_shutdown_function(function () {
    $e = error_get_last();
    if (!$e || !in_array($e['type'], [E_ERROR, E_PARSE, E_CORE_ERROR, E_COMPILE_ERROR], true)) return;
    if (!headers_sent()) {
        http_response_code(500);
        header('Content-Type: application/json; charset=utf-8');
    }
    $message = strtok(str_replace(dirname(__DIR__), '', $e['message']), "\n");
    echo json_encode(['erreur' => 'PHP ' . PHP_VERSION . ', ligne ' . $e['line'] . ' : ' . $message]);
});

const CREDITS_REQUIS = 60;
// Matricules inconnus autorisés par adresse. Limite large : tous les étudiants
// d'un même wifi partagent souvent la même adresse.
const ESSAIS_PAR_ADRESSE = 100;
const PERIODE = 900;

// Sur le serveur : /home/COMPTE/resultat-bts/resultats, hors de public_html.
// En local : le dossier "resultats" à côté de "public".
function dossierResultats()
{
    foreach ([__DIR__ . '/../../resultat-bts/resultats', __DIR__ . '/../resultats'] as $d) {
        if (@is_dir($d)) return $d;
    }
    return null;
}

function repondre($code, $corps)
{
    http_response_code($code);
    header('Content-Type: application/json; charset=utf-8');
    header('Cache-Control: no-store');
    header('X-Robots-Tag: noindex');
    echo json_encode($corps, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES);
    exit;
}

function simplifier($t)
{
    return strtolower(trim(strtr($t, [
        'é' => 'e', 'è' => 'e', 'ê' => 'e', 'É' => 'e', 'È' => 'e', 'Ê' => 'e',
        'à' => 'a', 'À' => 'a', 'ç' => 'c', 'Ç' => 'c',
    ])));
}

// Ignore espaces, tirets et casse ; la lettre O tapée dans la partie numérique devient 0.
function normaliserMatricule($t)
{
    $t = preg_replace('/[^A-Z0-9]/', '', strtoupper($t));
    if (preg_match('/^(\d{2}[A-Z]{3})([\dO]+)$/', $t, $m)) {
        return $m[1] . str_replace('O', '0', $m[2]);
    }
    return $t;
}

// Un .xlsx est une archive zip : renvoie [nom => contenu] de ses fichiers XML utiles.
function lireArchive($chemin)
{
    $z = @file_get_contents($chemin);
    $fin = $z === false ? false : strrpos($z, "PK\x05\x06");
    if ($fin === false || strlen($z) < $fin + 22) throw new Exception('archive illisible');
    $e = unpack('vnombre/Vtaille/Vdebut', substr($z, $fin + 10, 10));
    $p = $e['debut'];
    $fichiers = [];
    for ($i = 0; $i < $e['nombre']; $i++) {
        if (substr($z, $p, 4) !== "PK\x01\x02") throw new Exception('archive abîmée');
        $h = unpack('vmethode/x8/Vcomp/Vreel/vnom/vextra/vcomment/x8/Vlocal', substr($z, $p + 10, 36));
        $nom = substr($z, $p + 46, $h['nom']);
        $p += 46 + $h['nom'] + $h['extra'] + $h['comment'];
        if (!preg_match('#^xl/(sharedStrings|worksheets/[^/]+)\.xml$#', $nom)) continue;
        $l = unpack('vnom/vextra', substr($z, $h['local'] + 26, 4));
        $brut = substr($z, $h['local'] + 30 + $l['nom'] + $l['extra'], $h['comp']);
        $texte = $h['methode'] === 0 ? $brut : @gzinflate($brut);
        if ($texte === false) throw new Exception('contenu abîmé');
        $fichiers[$nom] = $texte;
    }
    return $fichiers;
}

function chargerXml($texte)
{
    $xml = @simplexml_load_string($texte);
    if ($xml === false) throw new Exception('XML illisible');
    return $xml;
}

// Texte simple <t> ou texte mis en forme <r><t>.
function texteDe($noeud)
{
    $s = (string) $noeud->t;
    foreach ($noeud->r as $r) $s .= (string) $r->t;
    return $s;
}

// Renvoie les feuilles : liste de lignes, chaque ligne étant [colonne => texte].
function lireFeuilles($chemin)
{
    $fichiers = lireArchive($chemin);
    $textes = [];
    if (isset($fichiers['xl/sharedStrings.xml'])) {
        foreach (chargerXml($fichiers['xl/sharedStrings.xml'])->si as $si) $textes[] = texteDe($si);
    }
    $feuilles = [];
    foreach ($fichiers as $nom => $texte) {
        if (strpos($nom, 'xl/worksheets/') !== 0) continue;
        $lignes = [];
        foreach (chargerXml($texte)->sheetData->row as $row) {
            $ligne = [];
            $n = 0;
            foreach ($row->c as $c) {
                $col = preg_replace('/\d+/', '', (string) $c['r']);
                if ($col === '') $col = 'n' . $n;
                $n++;
                $type = (string) $c['t'];
                if ($type === 's') {
                    $v = isset($textes[(int) $c->v]) ? $textes[(int) $c->v] : '';
                } elseif ($type === 'inlineStr') {
                    $v = texteDe($c->is);
                } else {
                    $v = (string) $c->v;
                }
                $ligne[$col] = trim($v);
            }
            $lignes[] = $ligne;
        }
        $feuilles[] = $lignes;
    }
    return $feuilles;
}

// Un étudiant sans crédits ni décision (aucune note) est en échec.
function determinerStatut($credits, $decision)
{
    $d = simplifier($decision);
    if (preg_match('/echec|echou|ajourne|refuse|\bnon\b/', $d)) return 'echec';
    if ($credits !== null) return $credits >= CREDITS_REQUIS ? 'valide' : 'echec';
    return preg_match('/admis|valide/', $d) ? 'valide' : 'echec';
}

function lireFichier($chemin, &$resultats)
{
    foreach (lireFeuilles($chemin) as $lignes) {
        $col = null;
        $specialite = '';
        foreach ($lignes as $ligne) {
            if ($col === null) {
                $c = [];
                foreach ($ligne as $i => $texte) {
                    if (preg_match('/Spécialité\s*:\s*([^|]+)/ui', $texte, $m)) $specialite = trim($m[1]);
                    $titre = simplifier($texte);
                    if ($titre === 'matricule') $c['matricule'] = $i;
                    elseif (strpos($titre, 'nom') === 0) $c['nom'] = $i;
                    elseif ($titre === 'moyenne') $c['moyenne'] = $i;
                    elseif (strpos($titre, 'credit') === 0) $c['credits'] = $i;
                    elseif ($titre === 'decision') $c['decision'] = $i;
                }
                if (isset($c['matricule']) && (isset($c['credits']) || isset($c['decision']))) $col = $c;
                continue;
            }
            $lire = function ($champ) use ($col, $ligne) {
                return isset($col[$champ], $ligne[$col[$champ]]) ? $ligne[$col[$champ]] : '';
            };
            $matricule = normaliserMatricule($lire('matricule'));
            if (!preg_match('/^(?=.*\d)[A-Z0-9]{5,20}$/', $matricule)) continue; // pied de page
            // "38 / 60" -> 38
            $credits = preg_match('/\d+(?:[.,]\d+)?/', $lire('credits'), $m)
                ? (float) str_replace(',', '.', $m[0]) : null;
            $statut = determinerStatut($credits, $lire('decision'));
            $resultats[$matricule] = [
                'matricule' => $matricule,
                'nom' => $lire('nom'),
                'specialite' => $specialite,
                'moyenne' => str_replace(',', '.', $lire('moyenne')),
                'credits' => $credits === null && $statut === 'valide'
                    ? '' : ($credits === null ? 0 : $credits) . ' / ' . CREDITS_REQUIS,
                'statut' => $statut,
            ];
        }
    }
}

// Si un matricule est dans plusieurs fichiers, le fichier le plus récent est retenu.
function chargerResultats()
{
    $etat = ['resultats' => [], 'fichiers' => 0, 'illisibles' => 0];
    $dossier = dossierResultats();
    if ($dossier === null) return $etat;
    $dates = [];
    foreach (scandir($dossier) ?: [] as $f) {
        if (preg_match('/\.xlsx$/i', $f) && strpos($f, '~$') !== 0) $dates[$f] = (int) @filemtime("$dossier/$f");
    }
    asort($dates);
    foreach (array_keys($dates) as $f) {
        $etat['fichiers']++;
        try {
            lireFichier("$dossier/$f", $etat['resultats']);
        } catch (Throwable $e) {
            $etat['illisibles']++;
            error_log("resultat-bts, $f : " . $e->getMessage());
        }
    }
    return $etat;
}

function fichierEssais()
{
    $ip = isset($_SERVER['HTTP_CF_CONNECTING_IP']) ? $_SERVER['HTTP_CF_CONNECTING_IP'] : $_SERVER['REMOTE_ADDR'];
    return sys_get_temp_dir() . '/resultat_bts_' . md5($ip);
}

function lireEssais()
{
    $e = explode(' ', (string) @file_get_contents(fichierEssais()));
    return count($e) === 2 && (int) $e[1] > time() ? [(int) $e[0], (int) $e[1]] : [0, time() + PERIODE];
}

foreach (['gzinflate', 'simplexml_load_string', 'json_encode'] as $f) {
    if (!function_exists($f)) {
        repondre(503, ['erreur' => "Fonction PHP manquante : $f"]);
    }
}

if ($_SERVER['REQUEST_METHOD'] !== 'POST') {
    $etat = chargerResultats();
    repondre(200, [
        'php' => PHP_VERSION,
        'dossierTrouve' => dossierResultats() !== null,
        'fichiersExcel' => $etat['fichiers'],
        'fichiersIllisibles' => $etat['illisibles'],
        'etudiants' => count($etat['resultats']),
    ]);
}

$corps = json_decode((string) file_get_contents('php://input', false, null, 0, 2000), true);
$saisie = is_array($corps) && isset($corps['matricule']) ? $corps['matricule'] : '';
$matricule = is_string($saisie) ? substr(normaliserMatricule($saisie), 0, 30) : '';
if ($matricule === '') repondre(400, ['erreur' => 'Matricule manquant']);

$essais = lireEssais();
if ($essais[0] >= ESSAIS_PAR_ADRESSE) repondre(429, ['erreur' => "Trop d'essais"]);

$etat = chargerResultats();
if (isset($etat['resultats'][$matricule])) repondre(200, $etat['resultats'][$matricule]);
if (!$etat['resultats'] || $etat['illisibles']) repondre(503, ['erreur' => 'Résultats indisponibles']);

@file_put_contents(fichierEssais(), ($essais[0] + 1) . ' ' . $essais[1], LOCK_EX);
repondre(404, ['erreur' => 'Matricule introuvable']);
