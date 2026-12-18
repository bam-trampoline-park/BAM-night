/**
 * BAM – Application de compétition (notation trampoline)
 * =============================================================
 * INSTALLATION (une seule fois, ~10 min)
 * 1. Crée un Google Sheets vide, par ex. « BAM Compétitions ».
 * 2. Menu Extensions > Apps Script.
 *    - Remplace tout le contenu de Code.gs par ce fichier.
 *    - Clique sur « + » > HTML, nomme le fichier Index (sans .html) et colle Index.html.
 *    - Supprime les anciens fichiers Juge et Resultats s'ils existent.
 * 3. En haut, choisis la fonction « installer » puis « Exécuter », et accepte
 *    les autorisations. Les onglets sont créés.
 *    (Si tu avais installé une version précédente : supprime d'abord les onglets
 *     Épreuves, Athlètes, Notes et Paramètres, puis relance « installer ».)
 * 4. Dans l'onglet Paramètres, CHANGE les codes d'accès (juges / inscriptions / speaker).
 * 5. Déployer > Nouveau déploiement > Application Web
 *      Exécuter en tant que : moi   ·   Qui a accès : Tout le monde
 *    Copie l'URL.
 *      - Application (juges, inscriptions, speaker) : l'URL telle quelle.
 *      - Page publique pour le site BAM : URL + ?page=resultats
 *    Après une modification du code : Déployer > Gérer les déploiements >
 *    crayon > Nouvelle version (l'URL ne change pas).
 *
 * ONGLETS
 *  Paramètres : critères, note max, figures proposées, codes d'accès.
 *  Épreuves   : une ligne par épreuve (événement, date, épreuve, phase, type).
 *               Type « Notation » = figures + critères · « Chrono » = speed run (plus rapide gagne).
 *  Athlètes   : les inscrits de chaque épreuve, leurs 5 figures annoncées et
 *               les anecdotes notées par les juges pour le speaker (une par ligne).
 *  Notes      : une ligne par juge et par athlète (figures validées + notes).
 *               Un juge qui modifie sa note remplace sa ligne.
 *  Classement : recalculé à chaque note, par catégorie et par sexe.
 *
 * ORDRE DE PASSAGE
 *  Ordre alphabétique (nom de famille) pour les inscrits avant la première note.
 *  Les inscrits ajoutés après le début de l'épreuve passent en fin de liste,
 *  dans leur ordre d'inscription.
 */

const CRITERES_DEFAUT = ['Esthétisme', 'Fluidité', 'Difficulté', 'Amplitude', 'Diversité'];
const NOTE_MAX_DEFAUT = 10;
const NB_FIGURES = 5;
const FIGURES_DEFAUT = ['Backflip', 'Frontflip', 'Barani', 'Full', 'Double back', 'Prépa double back',
  'Kaboom', 'Pullover', 'Cork', 'Rudy', 'Double full', 'Triple back'];
const PHASES = ['Qualification', 'Finale', 'Unique'];
// Catégories par défaut (modifiables dans l'onglet Paramètres, colonnes Catégorie / Âge min / Âge max)
const CATEGORIES_DEFAUT = [['U8', 0, 7], ['U10', 8, 9], ['U12', 10, 11], ['U14', 12, 13], ['U16', 14, 15], ['U18', 16, 17], ['Adultes', 18, 99]];
const TYPES = ['Notation', 'Chrono'];   // Notation = figures + critères · Chrono = speed run

const COL_FIG = (() => { const c = []; for (let k = 1; k <= NB_FIGURES; k++) c.push('Figure ' + k); return c; })();
const H_EPREUVES = ['ID', 'Événement', 'Date', 'Épreuve', 'Phase', 'Type', 'Nb juges', 'Début', 'Créée le', 'Lien', 'Nb finalistes'];
const SEXES = ['Fille', 'Garçon'];
const H_ATHLETES = ['ID', 'Épreuve ID', 'Nom', 'Prénom', 'Âge', 'Sexe', 'Catégorie'].concat(COL_FIG, ['Statut', 'Ajouté le', 'Anecdotes']);

/* =============================================================
 * Web app
 * ============================================================= */

function doGet(e) {
  const t = HtmlService.createTemplateFromFile('Index');
  t.mode = (e && e.parameter && e.parameter.page === 'resultats') ? 'public' : 'app';
  return t.evaluate()
    .setTitle('BAM – Compétition')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* =============================================================
 * Outils feuilles
 * ============================================================= */

// Mémoire le temps d'un seul appel : chaque onglet n'est lu qu'une fois (gros gain de vitesse).
// Elle est vidée après chaque écriture.
let MEMO_ = {};
function invalider_() { MEMO_ = {}; }

function ss_() { return MEMO_._ss || (MEMO_._ss = SpreadsheetApp.getActiveSpreadsheet()); }
function feuille_(nom) {
  const k = '_f' + nom;
  return MEMO_[k] || (MEMO_[k] = ss_().getSheetByName(nom) || ss_().insertSheet(nom));
}

function entete_(nom, h) {
  const sh = feuille_(nom);
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
  return sh;
}

function texte_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v).trim();
}

// Lit un onglet en tableau d'objets {entête: valeur texte}, avec _ligne = n° de ligne
function lire_(nom) {
  if (MEMO_['_l' + nom]) return MEMO_['_l' + nom].map(o => Object.assign({}, o));
  const v = feuille_(nom).getDataRange().getValues();
  const h = (v.shift() || []).map(String);
  const res = v.map((r, i) => {
    const o = { _ligne: i + 2 };
    h.forEach((k, j) => { if (k) o[k] = texte_(r[j]); });
    return o;
  }).filter(o => o.ID || o['Juge']);
  MEMO_['_l' + nom] = res;
  return res.map(o => Object.assign({}, o));
}

// Ajoute à la fin de la ligne d'entête les colonnes qui manquent (mise à jour d'une ancienne version)
function colonnes_(nom, h) {
  const sh = feuille_(nom);
  const n = sh.getLastColumn();
  const ex = n ? sh.getRange(1, 1, 1, n).getValues()[0].map(String) : [];
  const manque = h.filter(x => ex.indexOf(x) < 0);
  if (manque.length) { sh.getRange(1, ex.length + 1, 1, manque.length).setValues([manque]).setFontWeight('bold'); invalider_(); }
  return sh;
}

// Ajoute une ligne en plaçant chaque valeur sous la bonne entête
function ajouterLigne_(nom, obj) {
  const sh = feuille_(nom);
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  sh.appendRow(h.map(k => (k in obj ? obj[k] : '')));
  invalider_();
}

function ecrireCellule_(nom, ligne, entete, valeur) {
  const sh = feuille_(nom);
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  sh.getRange(ligne, h.indexOf(entete) + 1).setValue(valeur);
  invalider_();
}

function id_(prefixe) { return prefixe + '-' + Utilities.getUuid().slice(0, 8); }
function norm_(s) { return String(s || '').trim().toLowerCase().replace(/\s+/g, ' '); }

function avecVerrou_(f) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  invalider_();
  try { return f(); } finally { invalider_(); lock.releaseLock(); }
}

/* =============================================================
 * Installation & paramètres
 * ============================================================= */

function installer() {
  const p = feuille_('Paramètres');
  if (p.getLastRow() === 0) {
    p.getRange(1, 1, 1, 6).setValues([['Critères', 'Note max', 'Figures proposées', 'Code juges', 'Code inscriptions', 'Code speaker']])
      .setFontWeight('bold');
    CRITERES_DEFAUT.forEach((c, i) => p.getRange(i + 2, 1).setValue(c));
    p.getRange(2, 2).setValue(NOTE_MAX_DEFAUT);
    FIGURES_DEFAUT.forEach((f, i) => p.getRange(i + 2, 3).setValue(f));
    p.getRange(2, 4, 1, 3).setNumberFormat('@').setValues([['1111', '2222', '3333']]);
  }
  colonnes_('Paramètres', ['Catégorie', 'Âge min', 'Âge max']);
  const hp = p.getRange(1, 1, 1, p.getLastColumn()).getValues()[0].map(String), ic = hp.indexOf('Catégorie') + 1;
  if (!String(p.getRange(2, ic).getValue()).trim()) p.getRange(2, ic, CATEGORIES_DEFAUT.length, 3).setValues(CATEGORIES_DEFAUT);
  invalider_();
  entete_('Épreuves', H_EPREUVES).getRange('C:C').setNumberFormat('@');
  colonnes_('Épreuves', H_EPREUVES);
  entete_('Athlètes', H_ATHLETES);
  const crit = params_().criteres;
  entete_('Notes', ['Horodatage', 'Épreuve ID', 'Athlète ID', 'Nom', 'Prénom', 'Catégorie', 'Juge', 'Date']
    .concat(COL_FIG, crit, ['Temps (s)', 'Total'])).getRange('H:H').setNumberFormat('@');
  feuille_('Classement');
  ecrireClassement_();
}

function params_() {
  if (MEMO_._params) return JSON.parse(JSON.stringify(MEMO_._params));
  const tout = feuille_('Paramètres').getDataRange().getValues();
  const hp = (tout[0] || []).map(String), v = tout.slice(1);
  const iC = hp.indexOf('Catégorie'), iMin = hp.indexOf('Âge min'), iMax = hp.indexOf('Âge max');
  let categories = iC < 0 ? [] : v.filter(r => texte_(r[iC])).map(r => ({ nom: texte_(r[iC]), min: Number(r[iMin]), max: Number(r[iMax]) }));
  if (!categories.length) categories = CATEGORIES_DEFAUT.map(c => ({ nom: c[0], min: c[1], max: c[2] }));
  return (MEMO_._params = {
    categories: categories,
    criteres: v.map(r => texte_(r[0])).filter(x => x),
    max: Number(v[0] && v[0][1]) || NOTE_MAX_DEFAUT,
    figures: v.map(r => texte_(r[2])).filter(x => x),
    codes: { juge: texte_(v[0] && v[0][3]), inscriptions: texte_(v[0] && v[0][4]), speaker: texte_(v[0] && v[0][5]) },
    nbFigures: NB_FIGURES,
    sexes: SEXES,
    phases: PHASES,
    types: TYPES,
  }) && JSON.parse(JSON.stringify(MEMO_._params));
}

function paramsPublics_() { const p = params_(); delete p.codes; return p; }

function verifier_(role, code) {
  const attendu = params_().codes[role];
  if (!attendu || String(code || '').trim() !== attendu) throw new Error('Code d\'accès incorrect.');
}

/** Connexion depuis l'accueil : role = 'juge', 'inscriptions' ou 'speaker' */
function connexion(role, code) {
  verifier_(role, code);
  return paramsPublics_();
}

/* =============================================================
 * Lecture des données
 * ============================================================= */

function epreuveBrute_(id) {
  const e = lire_('Épreuves').find(x => x.ID === id);
  if (!e) throw new Error('Épreuve introuvable.');
  return e;
}

// Catégorie correspondant à un âge, d'après l'onglet Paramètres
function categorieDe_(age) {
  const n = Number(age);
  if (age === '' || isNaN(n)) return '';
  const c = params_().categories.find(x => n >= x.min && n <= x.max);
  return c ? c.nom : '';
}

function pubAthlete_(a) {
  return { id: a.ID, nom: a.Nom, prenom: a['Prénom'], age: a['Âge'], sexe: a.Sexe || '', categorie: a['Catégorie'] || 'Sans catégorie',
           figures: COL_FIG.map(c => a[c] || ''), absent: a.Statut === 'Absent', ajout: Number(a['Ajouté le']) || 0,
           anecdotes: String(a.Anecdotes || '').split('\n').filter(x => x.trim()) };
}

const cmpNom_ = (a, b) =>
  a.nom.localeCompare(b.nom, 'fr', { sensitivity: 'base' }) || a.prenom.localeCompare(b.prenom, 'fr', { sensitivity: 'base' });

// Ordre de passage : alphabétique, puis les inscrits tardifs à la suite
function ordonner_(liste, debut) {
  const avant = liste.filter(a => !debut || a.ajout <= debut).sort(cmpNom_);
  const apres = liste.filter(a => debut && a.ajout > debut).sort((a, b) => a.ajout - b.ajout);
  apres.forEach(a => { a.tardif = true; });
  return avant.concat(apres);
}

// Lignes de notes d'une épreuve
function notes_(epreuveId) {
  return lire_('Notes').filter(n => n['Épreuve ID'] === epreuveId);
}

// Tout ce qu'il faut savoir sur une épreuve en une lecture
function contexte_(epreuveId) {
  const e = epreuveBrute_(epreuveId);
  const nbJuges = Number(e['Nb juges']) || 3;
  const debut = Number(e['Début']) || 0;
  const notes = notes_(epreuveId);
  const parAth = {};
  notes.forEach(n => {
    const a = n['Athlète ID'], j = norm_(n.Juge);
    parAth[a] = parAth[a] || {};
    if (!(j in parAth[a])) parAth[a][j] = n;
  });
  const athletes = ordonner_(lire_('Athlètes').filter(a => a['Épreuve ID'] === epreuveId).map(pubAthlete_), debut);
  athletes.forEach(a => {
    a.nbNotes = Object.keys(parAth[a.id] || {}).length;
    a.complet = !a.absent && a.nbNotes >= nbJuges;
  });
  const presents = athletes.filter(a => !a.absent);
  const derniere = notes.length ? notes[notes.length - 1]['Athlète ID'] : null;   // dernière note ajoutée
  const statut = !notes.length ? 'À venir'
    : presents.length && presents.every(a => a.complet) ? 'Terminée' : 'En cours';
  const finale = e.Phase === 'Qualification' ? lire_('Épreuves').find(x => x['Lien'] === e.ID) : null;
  return {
    brut: e, notesParAth: parAth, athletes: athletes, derniere: derniere,
    epreuve: { id: e.ID, evenement: e['Événement'], date: e.Date, epreuve: e['Épreuve'], phase: e.Phase,
               type: e.Type === 'Chrono' ? 'Chrono' : 'Notation',
               nbJuges: nbJuges, statut: statut, debut: debut,
               qualifId: e['Lien'] || null, finaleId: finale ? finale.ID : null, nbFinalistes: Number(e['Nb finalistes']) || 0 },
  };
}

function listeEpreuves() {
  return lire_('Épreuves').map(e => {
    const c = contexte_(e.ID);
    return Object.assign(c.epreuve, { nbInscrits: c.athletes.length });
  }).sort((a, b) => (b.date || '').localeCompare(a.date || '') || a.evenement.localeCompare(b.evenement, 'fr') ||
    a.epreuve.localeCompare(b.epreuve, 'fr') || PHASES.indexOf(a.phase) - PHASES.indexOf(b.phase));
}

/* =============================================================
 * Espace inscriptions (toujours ouvert)
 * ============================================================= */

function creerEpreuve(code, d) {
  verifier_('inscriptions', code);
  const ev = texte_(d.evenement), ep = texte_(d.epreuve), date = texte_(d.date);
  const nbJ = Math.round(Number(d.nbJuges));
  if (!ev || !ep || !date) throw new Error('Événement, épreuve et date sont obligatoires.');
  const type = TYPES.indexOf(d.type) >= 0 ? d.type : 'Notation';
  if (!(nbJ >= 1 && nbJ <= 10)) throw new Error('Nombre de juges entre 1 et 10.');
  const avecFinale = d.format !== 'unique';
  const nbF = Math.round(Number(d.nbFinalistes));
  if (avecFinale && !(nbF >= 1 && nbF <= 100)) throw new Error('Nombre de finalistes invalide.');
  const id = id_('E');
  avecVerrou_(() => {
    colonnes_('Épreuves', H_EPREUVES);
    const base = { 'Événement': ev, 'Date': date, 'Épreuve': ep, 'Type': type, 'Nb juges': nbJ, 'Créée le': new Date() };
    ajouterLigne_('Épreuves', Object.assign({}, base, { ID: id, Phase: avecFinale ? 'Qualification' : 'Unique',
                                                       'Nb finalistes': avecFinale ? nbF : '' }));
    if (avecFinale) ajouterLigne_('Épreuves', Object.assign({}, base, { ID: id_('E'), Phase: 'Finale', 'Lien': id }));
  });
  return id;
}

function detailEpreuve(code, id) {
  verifier_('inscriptions', code);
  const c = contexte_(id);
  return {
    epreuve: c.epreuve,
    athletes: c.athletes,
    nbClasses: classement_(id).categories.reduce((s, x) => s + x.classement.length, 0),
    params: paramsPublics_(),
    finale: c.epreuve.finaleId ? (f => ({ id: f.epreuve.id, statut: f.epreuve.statut, nbInscrits: f.athletes.length }))(contexte_(c.epreuve.finaleId)) : null,
    qualif: c.epreuve.qualifId ? (q => ({ id: q.epreuve.id, statut: q.epreuve.statut, nbFinalistes: q.epreuve.nbFinalistes }))(contexte_(c.epreuve.qualifId)) : null,
  };
}

function enregistrerAthlete(code, epreuveId, a) {
  verifier_('inscriptions', code);
  const nom = texte_(a.nom), prenom = texte_(a.prenom);
  if (!nom || !prenom) throw new Error('Nom et prénom sont obligatoires.');
  if (SEXES.indexOf(a.sexe) < 0) throw new Error('Indique fille ou garçon.');
  const figs = COL_FIG.map((c, k) => texte_(a.figures && a.figures[k]).slice(0, 60));
  const anecdote = texte_(a.anecdote).replace(/\s+/g, ' ').slice(0, 300);
  const ligneAnecdote = anecdote ? 'Inscription : ' + anecdote : '';
  avecVerrou_(() => {
    epreuveBrute_(epreuveId);
    const cat = texte_(a.categorie) || categorieDe_(texte_(a.age)) || 'Sans catégorie';
    const infos = [nom.toUpperCase(), prenom, texte_(a.age), a.sexe, cat].concat(figs);
    const sh = feuille_('Athlètes');
    if (a.id) {
      const ex = lire_('Athlètes').find(x => x.ID === a.id && x['Épreuve ID'] === epreuveId);
      if (!ex) throw new Error('Athlète introuvable.');
      sh.getRange(ex._ligne, 3, 1, infos.length).setValues([infos]);
      if (ligneAnecdote) ecrireCellule_('Athlètes', ex._ligne, 'Anecdotes', (ex.Anecdotes ? ex.Anecdotes + '\n' : '') + ligneAnecdote);
    } else {
      sh.appendRow([id_('A'), epreuveId].concat(infos, ['', Date.now(), ligneAnecdote]));
    }
  });
  return detailEpreuve(code, epreuveId);
}

function supprimerAthlete(code, epreuveId, athleteId) {
  verifier_('inscriptions', code);
  avecVerrou_(() => {
    if (contexte_(epreuveId).notesParAth[athleteId]) {
      throw new Error('Cet athlète a déjà des notes : impossible de le supprimer (marque-le absent).');
    }
    const ex = lire_('Athlètes').find(x => x.ID === athleteId && x['Épreuve ID'] === epreuveId);
    if (ex) feuille_('Athlètes').deleteRow(ex._ligne);
  });
  return detailEpreuve(code, epreuveId);
}

/** Report des finalistes : les N premiers de chaque catégorie (filles / garçons séparés) de la qualif
 *  sont inscrits dans la finale liée, avec leurs figures et anecdotes. Remplace la liste tant que la
 *  finale n'a pas commencé. Appelé tout seul à la fin des qualifs, ou à la main depuis les inscriptions. */
function reporterFinalistes(code, qualifId) {
  verifier_('inscriptions', code);
  const n = avecVerrou_(() => reporter_(qualifId));
  ecrireClassement_();
  return Object.assign(detailEpreuve(code, qualifId), { reportes: n });
}

function reporter_(qualifId) {
  const c = contexte_(qualifId), q = c.epreuve;
  if (!q.finaleId) throw new Error('Cette épreuve n\'a pas de finale.');
  const f = contexte_(q.finaleId);
  if (Object.keys(f.notesParAth).length) throw new Error('La finale a déjà commencé : la liste ne peut plus être remplacée.');
  const parId = {};
  c.athletes.forEach(a => { parId[a.id] = a; });
  const retenus = [];
  classement_(qualifId).categories.forEach(cat => cat.classement.forEach(x => { if (x.rang <= q.nbFinalistes) retenus.push(parId[x.id]); }));
  if (!retenus.length) throw new Error('Aucun résultat en qualification pour le moment.');
  const sh = feuille_('Athlètes');
  lire_('Athlètes').filter(a => a['Épreuve ID'] === q.finaleId).map(a => a._ligne)
    .sort((x, y) => y - x).forEach(l => sh.deleteRow(l));
  const t = Date.now();
  retenus.forEach(a => sh.appendRow([id_('A'), q.finaleId, a.nom, a.prenom, a.age, a.sexe, a.categorie]
    .concat(a.figures, ['', t, a.anecdotes.join('\n')])));
  invalider_();
  return retenus.length;
}

// Après chaque note : si la qualif est terminée et la finale encore vide, on reporte tout seul
function reportAuto_(epreuveId) {
  const c = contexte_(epreuveId);
  if (c.epreuve.phase !== 'Qualification' || !c.epreuve.finaleId || c.epreuve.statut !== 'Terminée') return;
  if (contexte_(c.epreuve.finaleId).athletes.length) return;
  try { reporter_(epreuveId); } catch (e) {}
}

/* =============================================================
 * Athlète « en piste » : celui que les juges regardent en ce moment
 * ============================================================= */

function cleVue_(epreuveId) { return 'vue|' + epreuveId; }

function noterVue_(epreuveId, juge, athleteId) {
  if (!athleteId) return;
  const cache = CacheService.getScriptCache();
  const m = JSON.parse(cache.get(cleVue_(epreuveId)) || '{}');
  m[norm_(juge)] = { id: athleteId, t: Date.now() };
  cache.put(cleVue_(epreuveId), JSON.stringify(m), 600);
}

function enPiste_(c) {
  const m = JSON.parse(CacheService.getScriptCache().get(cleVue_(c.epreuve.id)) || '{}');
  const ids = c.athletes.filter(a => !a.absent && !a.complet).map(a => a.id);   // pas encore noté par tout le jury
  const actifs = Object.values(m).filter(v => Date.now() - v.t < 30000);
  if (actifs.length) {
    // l'athlète regardé par le plus de juges ; à égalité, le plus récent
    const score = {};
    actifs.forEach(v => { if (ids.indexOf(v.id) >= 0) { score[v.id] = score[v.id] || { n: 0, t: 0 }; score[v.id].n++; score[v.id].t = Math.max(score[v.id].t, v.t); } });
    const best = Object.keys(score).sort((a, b) => score[b].n - score[a].n || score[b].t - score[a].t)[0];
    if (best) return best;
  }
  // sinon : le suivant après la dernière note donnée
  const libre = a => !a.absent && !a.complet;
  const i = c.athletes.findIndex(a => a.id === c.derniere);
  const suiv = c.athletes.slice(i + 1).find(libre) || c.athletes.find(libre);
  return suiv ? suiv.id : null;
}

/* =============================================================
 * Espace juge
 * ============================================================= */

function etatJuge(code, epreuveId, juge, vueId) {
  verifier_('juge', code);
  const c = contexte_(epreuveId);
  const p = paramsPublics_();
  const moi = norm_(juge);
  if (vueId) noterVue_(epreuveId, juge, vueId);
  return {
    epreuve: c.epreuve,
    params: p,
    athletes: c.athletes.map(a => {
      const n = (c.notesParAth[a.id] || {})[moi];
      return Object.assign({}, a, {
        maNote: n ? { figures: COL_FIG.map(f => n[f] || ''), valeurs: p.criteres.map(k => Number(n[k])), total: Number(n.Total),
                      temps: Number(n['Temps (s)']) } : null,
      });
    }),
  };
}

function marquerAbsent(code, epreuveId, athleteId, juge, absent) {
  verifier_('juge', code);
  avecVerrou_(() => {
    const c = contexte_(epreuveId);
    if (absent && c.notesParAth[athleteId]) throw new Error('Cet athlète a déjà été noté.');
    const ex = lire_('Athlètes').find(x => x.ID === athleteId && x['Épreuve ID'] === epreuveId);
    if (!ex) throw new Error('Athlète introuvable.');
    ecrireCellule_('Athlètes', ex._ligne, 'Statut', absent ? 'Absent' : '');
    reportAuto_(epreuveId);
  });
  ecrireClassement_();
  return etatJuge(code, epreuveId, juge);
}

/** Enregistre ou remplace la note de ce juge pour cet athlète */
function envoyerNote(code, epreuveId, athleteId, juge, dateJuge, figures, valeurs) {
  verifier_('juge', code);
  if (!texte_(juge)) throw new Error('Nom du juge manquant.');
  avecVerrou_(() => {
    const c = contexte_(epreuveId);
    const a = c.athletes.find(x => x.id === athleteId);
    if (!a) throw new Error('Athlète introuvable.');
    if (a.absent) throw new Error('Cet athlète est marqué absent.');
    const p = params_();
    let suite;
    if (c.epreuve.type === 'Chrono') {
      const t = Math.round(Number(valeurs && valeurs[0]) * 100) / 100;   // temps en secondes, au centième
      if (!(t > 0 && t < 3600)) throw new Error('Temps invalide.');
      suite = COL_FIG.map(() => '').concat(p.criteres.map(() => ''), [t, t]);
    } else {
      const nums = p.criteres.map((cr, k) => {
        const v = valeurs[k];
        if (v === '' || v === null || v === undefined || isNaN(Number(v)) || Number(v) < 0 || Number(v) > p.max) {
          throw new Error('Note invalide pour « ' + cr + ' ».');
        }
        return Number(v);
      });
      const figs = COL_FIG.map((f, k) => texte_(figures && figures[k]).slice(0, 60));
      suite = figs.concat(nums, ['', nums.reduce((s, x) => s + x, 0)]);
    }
    const ligne = [new Date(), epreuveId, a.id, a.nom, a.prenom, a.categorie, texte_(juge), texte_(dateJuge)].concat(suite);
    const existante = (c.notesParAth[a.id] || {})[norm_(juge)];
    const sh = feuille_('Notes');
    if (existante) sh.getRange(existante._ligne, 1, 1, ligne.length).setValues([ligne]);
    else sh.appendRow(ligne);
    if (!c.epreuve.debut) ecrireCellule_('Épreuves', c.brut._ligne, 'Début', Date.now());
    invalider_();
    reportAuto_(epreuveId);
    SpreadsheetApp.flush();
    ecrireClassement_();
  });
  return etatJuge(code, epreuveId, juge, athleteId);
}

/** Anecdote libre sur un athlète, pour le speaker (temps morts, remise des résultats) */
function ajouterAnecdote(code, epreuveId, athleteId, juge, texte) {
  verifier_('juge', code);
  const t = texte_(texte).replace(/\s+/g, ' ').slice(0, 300);
  if (!t) throw new Error('Anecdote vide.');
  avecVerrou_(() => {
    const ex = lire_('Athlètes').find(x => x.ID === athleteId && x['Épreuve ID'] === epreuveId);
    if (!ex) throw new Error('Athlète introuvable.');
    const auteur = texte_(juge).split(' ')[0];
    ecrireCellule_('Athlètes', ex._ligne, 'Anecdotes', (ex.Anecdotes ? ex.Anecdotes + '\n' : '') + auteur + ' : ' + t);
  });
  return etatJuge(code, epreuveId, juge);
}

/* =============================================================
 * Espace speaker
 * ============================================================= */

function speaker(code, epreuveId) {
  verifier_('speaker', code);
  const c = contexte_(epreuveId);
  return { epreuve: c.epreuve, athletes: c.athletes, enPiste: enPiste_(c) };
}

/* =============================================================
 * Classements & page publique
 * ============================================================= */

function classement_(epreuveId) {
  const c = contexte_(epreuveId);
  const cats = {}, ordreCats = [];
  c.athletes.filter(a => a.complet).forEach(a => {
    const totaux = Object.values(c.notesParAth[a.id]).map(n => Number(n.Total));
    const moy = Math.round(totaux.reduce((s, x) => s + x, 0) / totaux.length * 100) / 100;
    const groupe = a.categorie + (a.sexe ? ' · ' + (a.sexe === 'Fille' ? 'Filles' : 'Garçons') : '');
    if (!cats[groupe]) { cats[groupe] = []; ordreCats.push(groupe); }
    cats[groupe].push({ id: a.id, nom: a.nom, prenom: a.prenom, note: moy });
  });
  return {
    epreuve: c.epreuve,
    categories: ordreCats.sort((x, y) => x.localeCompare(y, 'fr')).map(cat => {
      const chrono = c.epreuve.type === 'Chrono';   // speed run : le plus rapide gagne
      const l = cats[cat].sort((x, y) => chrono ? x.note - y.note : y.note - x.note);
      l.forEach((x, k) => { x.rang = (k > 0 && x.note === l[k - 1].note) ? l[k - 1].rang : k + 1; });
      return { nom: cat, classement: l };
    }),
  };
}

/** Page publique : uniquement rang, nom, prénom, note finale */
function resultats() {
  const cache = CacheService.getScriptCache();
  const enCache = cache.get('resultats');
  if (enCache) return JSON.parse(enCache);
  const r = calculerResultats_();
  try { cache.put('resultats', JSON.stringify(r), 10); } catch (e) {}
  return r;
}

function calculerResultats_() {
  const p = params_();
  return {
    max: p.max * p.criteres.length,
    maj: new Date().toISOString(),
    epreuves: listeEpreuves()
      .filter(e => e.statut !== 'À venir')
      .map(e => {
        const r = classement_(e.id);
        r.categories.forEach(c => c.classement.forEach(x => { delete x.id; }));
        return { evenement: e.evenement, date: e.date, epreuve: e.epreuve, phase: e.phase, type: e.type,
                 statut: e.statut, categories: r.categories };
      }),
  };
}

function ecrireClassement_() {
  invalider_();
  CacheService.getScriptCache().remove('resultats');
  const lignes = [['Événement', 'Date', 'Épreuve', 'Phase', 'Catégorie', 'Rang', 'Nom', 'Prénom', 'Note / temps']];
  listeEpreuves().forEach(e => {
    classement_(e.id).categories.forEach(c => c.classement.forEach(x =>
      lignes.push([e.evenement, e.date, e.epreuve, e.phase, c.nom, x.rang, x.nom, x.prenom, e.type === 'Chrono' ? String(x.note).replace('.', ',') + ' s' : x.note])));
  });
  const sh = feuille_('Classement');
  sh.clearContents();
  sh.getRange(1, 1, lignes.length, lignes[0].length).setValues(lignes);
  sh.getRange(1, 1, 1, lignes[0].length).setFontWeight('bold');
}
