/**
 * modele-mail.ts · Ce que dit l'écran d'un mail (refonte du 12/12/2026, maquette validée par Charles :
 * .claude/apercus/outlook/complement-v1.html).
 *
 * Une question, une phrase, ce qu'ARGO a préparé en lignes courtes, UNE action jaune. Ce fichier décide
 * seulement ; il ne lit rien, n'écrit rien et ne touche pas à la page (testé par
 * scripts/regressions/complement-ecran-mail.mjs). L'ordre des décisions :
 *   nouvel expéditeur > déjà répondu, à ranger > dossier préparé par ARGO > suite d'un projet > action du
 *   mail > réponse prête > réponse attendue > projet reconnu > archiver.
 * Le libellé libre écrit par l'IA n'est jamais affiché : chaque bouton dit ce qu'il fait vraiment.
 */
import type { ActionFaite, ActionProposee } from '../api/inbox-actions.types';
import type { ActionSuite, DossierVolet, SuiteVolet } from '../api/dossier';
import type { StatutProjetDuMail } from '../api/vue-mail';
import { boutonSansCarte, CARTES_DE_L_ACTION, type BoutonAction } from '../components/action-mail';

export type Ton = 'ok' | 'alerte' | 'neutre';
export interface Ligne { ton: Ton; titre: string; detail?: string; geste?: Action }

export type Action =
  | { quoi: 'filtrer' }
  | { quoi: 'ranger-repondu' }
  | { quoi: 'creer' }
  | { quoi: 'assistant' }
  | { quoi: 'lier'; projetId: string }
  | { quoi: 'suite'; index: number }
  | { quoi: 'metier'; type: string }
  | { quoi: 'choix' }
  | { quoi: 'rdv' }
  | { quoi: 'geste'; bouton: BoutonAction }
  | { quoi: 'reponse' }
  | { quoi: 'preparer' }
  | { quoi: 'relance' }
  | { quoi: 'resume' }
  | { quoi: 'archiver' }
  | { quoi: 'suivant' };

export interface Principale { libelle: string; action: Action; note?: string }

export interface EtatDuMail {
  pile: string;
  categorie: string;
  resume?: string;
  urgence?: number;
  besoinReponse?: boolean;
  langue?: string;
  engagements?: Array<{ sens: 'fait' | 'recu'; texte: string; echeance?: string }>;
  actionProbable?: { type: string };
  marqueTraiteLe?: string;
  brouillonDepose?: boolean;
}

export interface EntreeMail {
  etat: EtatDuMail | null;
  /** undefined : lecture en cours. */
  dossier: DossierVolet | SuiteVolet | null | undefined;
  /** undefined : lecture en cours. */
  cartes: ActionProposee[] | undefined;
  faites: ActionFaite[];
  projet: { id: string; libelle: string; statut: StatutProjetDuMail } | null;
  /** Mail déjà répondu, encore dans la boîte : dossier proposé. */
  aRanger?: string;
  reponse: boolean;
  /** Mail écrit par la personne elle-même. */
  envoye: boolean;
  interne: boolean;
  pieces: boolean;
  mobile: boolean;
  nbFil?: number;
}

export interface EcranDuMail {
  titre: string;
  phrase: string;
  lignes: Ligne[];
  principale: Principale | null;
  /** Rien de décidé tant que le dossier et les actions ne sont pas lus. */
  attente: boolean;
  /** Mail sans intérêt : ni projet, ni réponse. */
  bruit: boolean;
  /** Autres actions possibles sur ce mail, hors de l'action jaune. */
  autres: number;
}

const TITRES: Record<string, string> = {
  client_demande: 'Demande d\'un client',
  client_validation: 'Accord du client',
  client_mecontent: 'Client mécontent',
  devis_fournisseur: 'Offre fournisseur',
  confirmation_fournisseur: 'Confirmation fournisseur',
  facture: 'Facture fournisseur',
  facture_fournisseur: 'Facture fournisseur',
  rdv: 'Rendez-vous',
  candidature: 'Candidature',
  hotesse_staff: 'Event Staff',
  prospection_entrante: 'Démarchage',
  reponse_prospect: 'Réponse d\'un prospect',
  partenaire: 'Partenaire',
  administratif: 'Administratif',
  interne: 'Message interne',
  newsletter: 'Rien à faire',
  notification_systeme: 'Rien à faire',
  presse: 'Presse',
};

/** Titre d'un mail d'après son sujet (écran du mail et « Ma journée »). */
export function titreDuMail(categorie: string | undefined, besoinReponse = false): string {
  return TITRES[String(categorie || '')] || (besoinReponse ? 'Réponse attendue' : 'Pour information');
}

export function estBruit(e: Pick<EtatDuMail, 'pile' | 'categorie'> | null): boolean {
  return !!e && (e.pile === 'bruit' || /^(newsletter|notification_systeme|expediteur_refuse)$/.test(e.categorie));
}

const euros = (n: number) => `${Math.round(n).toLocaleString('fr-FR').replace(/[  ]/g, ' ')} €`;
const pluriel = (n: number, un: string, plusieurs = `${un}s`) => `${n} ${n > 1 ? plusieurs : un}`;
const majuscule = (s: string) => (s ? s.charAt(0).toUpperCase() + s.slice(1) : s);
const phrase = (s: string | undefined) => String(s || '').replace(/\s+/g, ' ').trim();
const enumerer = (xs: string[]) => (xs.length < 2 ? xs.join('') : `${xs.slice(0, -1).join(', ')} et ${xs[xs.length - 1]}`);

const RAISONS: Record<DossierVolet['raisons'][number], string> = {
  client: 'Client à choisir', dates: 'Dates à préciser', passe: 'Dates déjà passées', nombre: 'Nombre de personnes à préciser',
};

export function lignesDossier(d: DossierVolet): Ligne[] {
  const l: Ligne[] = [];
  if (d.client.nom) l.push({ ton: d.client.connu ? 'ok' : 'alerte', titre: d.client.nom, detail: d.client.connu ? 'Déjà client' : 'Pas encore dans ATLAS' });
  const nom = d.projet.denomination;
  if (nom) l.push({ ton: 'ok', titre: nom, detail: d.projet.mode === 'rattacher' ? 'Projet déjà ouvert' : 'Projet prêt à créer' });
  if (d.equipe) {
    const { libres, manque, noms } = d.equipe;
    if (libres) l.push({ ton: 'ok', titre: `${pluriel(libres, 'hôtesse')} libre${libres > 1 ? 's' : ''}`, ...(noms.length ? { detail: `${enumerer(noms)} proposée${noms.length > 1 ? 's' : ''}` } : {}) });
    if (manque) l.push({ ton: 'alerte', titre: `${pluriel(manque, 'hôtesse')} à trouver` });
  }
  if (d.estimation) {
    const x = d.estimation.lignes;
    l.push({ ton: 'ok', titre: `${euros(d.estimation.totalHT)} HT`, detail: x.length === 1 ? x[0].calcul : x.slice(0, 3).map(y => y.libelle).join(', ') });
  }
  const manques = [...new Set([...d.raisons.filter(r => r !== 'client' || !d.client.nom || d.client.connu).map(r => RAISONS[r]), ...d.manques.map(phrase)].filter(Boolean))];
  for (const m of manques.slice(0, 3)) l.push({ ton: 'alerte', titre: majuscule(m), ...(d.reponse && d.manques.map(phrase).includes(m) ? { detail: 'La réponse le demande' } : {}) });
  for (const v of d.verifier.slice(0, Math.max(0, 7 - l.length)).slice(0, 2)) l.push({ ton: 'alerte', titre: majuscule(phrase(v)) });
  return l;
}

const OUVRIR: Record<string, string> = {
  ouvrir_crea: 'la créa', ouvrir_offre: 'l\'offre', ouvrir_facture: 'la facture', ouvrir_devis: 'le devis', modifier_projet: 'le projet',
};

export function boutonSuite(a: ActionSuite): Principale {
  const action: Action = { quoi: 'suite', index: a.index };
  if (a.action === 'creer_tache') return { libelle: 'Créer la tâche', action, ...(a.titre ? { note: a.titre } : {}) };
  if (a.action === 'appeler') return { libelle: 'Appeler', action, ...(a.tel ? { note: a.tel } : {}) };
  const quoi = OUVRIR[a.action] || 'dans ATLAS';
  return a.points.length
    ? { libelle: `Copier et ouvrir ${quoi}`, action, note: a.action === 'ouvrir_crea' ? 'Les corrections sont copiées.' : 'Les points sont copiés.' }
    : { libelle: `Ouvrir ${quoi}`, action, note: 'Dans ATLAS.' };
}

/** Ce qui vient d'être fait, une fois la suite lancée. */
export function faitSuite(a: ActionSuite): string {
  if (a.action === 'creer_tache') return 'Tâche créée';
  if (a.action === 'appeler') return 'Appel lancé';
  const ouvert: Record<string, string> = { ouvrir_crea: 'créa ouverte', ouvrir_offre: 'offre ouverte', ouvrir_facture: 'facture ouverte', ouvrir_devis: 'devis ouvert', modifier_projet: 'projet ouvert' };
  const o = ouvert[a.action] || 'ATLAS ouvert';
  return a.points.length ? `${a.action === 'ouvrir_crea' ? 'Corrections copiées' : 'Points copiés'}, ${o}` : majuscule(o);
}

function lignesSuite(s: SuiteVolet, premiere: ActionSuite | null): Ligne[] {
  const l: Ligne[] = [];
  if (premiere) {
    if (premiere.points.length) for (const p of premiere.points.slice(0, 5)) l.push({ ton: 'alerte', titre: majuscule(phrase(p)) });
    else l.push({ ton: 'alerte', titre: premiere.titre, ...(premiere.pourquoi ? { detail: premiere.pourquoi } : {}) });
  }
  for (const a of s.actions) {
    if (a === premiere) continue;
    l.push(a.faite ? { ton: 'ok', titre: a.titre } : { ton: 'neutre', titre: a.titre, ...(a.pourquoi ? { detail: a.pourquoi } : {}), geste: { quoi: 'suite', index: a.index } });
  }
  for (const v of s.verifier.slice(0, 2)) l.push({ ton: 'alerte', titre: majuscule(phrase(v)) });
  return l;
}

const LIBELLES_CARTES: Record<string, string> = {
  facture: 'Importer la facture', 'facture-projet': 'Importer la facture', 'facture-hors-projet': 'Choisir le dossier et imprimer',
  'devis-fournisseur': 'Déposer l\'offre', rdv: 'Proposer ces créneaux',
};

const donnees = (a: ActionProposee) => (a.donnees || {}) as Record<string, any>;
const liste = (x: unknown): any[] => (Array.isArray(x) ? x : []);

/** Vrai si la personne doit d'abord choisir (projet, demande de devis, pièce, dossier) : jamais deviné. */
export function choixRequis(a: ActionProposee): boolean {
  const d = donnees(a);
  if (a.type === 'facture-hors-projet') return true;
  if (liste(d.piecesChoix).length > 1) return true;
  if (a.type === 'devis-fournisseur' && !d.devisId) return true;
  if (d.projetId) return false;
  return liste(d.candidats).length > 1 || /projet à choisir|aucun projet identifié|projet existant possible/i.test((a.avertissements || []).join(' '));
}

function lignesCarte(a: ActionProposee, e: EntreeMail): Ligne[] {
  const d = donnees(a);
  const l: Ligne[] = [];
  if (a.type === 'facture' || a.type === 'facture-projet') {
    if (d.pieceJointe) l.push({ ton: 'ok', titre: String(d.pieceJointe), detail: 'Jamais importée' });
    const nom = e.projet && (!d.projetId || e.projet.id === d.projetId) ? e.projet.libelle : liste(d.candidats).find(c => c?.id === d.projetId)?.libelle;
    if (nom && a.type === 'facture-projet') l.push({ ton: 'ok', titre: String(nom), detail: e.projet?.statut === 'lie' ? 'Projet déjà lié' : 'Projet reconnu' });
    else if (a.type === 'facture') l.push({ ton: 'alerte', titre: 'Aucun projet', detail: 'Choisis-le, ou importe sans', geste: { quoi: 'choix' } });
  } else if (a.type !== 'rdv' && phrase(a.apercu)) l.push({ ton: 'ok', titre: phrase(a.apercu) });
  for (const w of (a.avertissements || []).slice(0, 3)) l.push({ ton: 'alerte', titre: phrase(w) });
  return l;
}

function boutonCarte(a: ActionProposee): Principale {
  if (a.type === 'rdv') return { libelle: LIBELLES_CARTES.rdv, action: { quoi: 'rdv' }, note: 'Libres dans ton agenda. Réponse à relire.' };
  const libelle = LIBELLES_CARTES[a.type] || a.libelle;
  if (choixRequis(a)) return { libelle, action: { quoi: 'choix' } };
  const note = a.type === 'facture-projet' || a.type === 'devis-fournisseur' ? 'Le mail sera rangé dans le dossier du projet.' : undefined;
  return { libelle, action: { quoi: 'metier', type: a.type }, ...(note ? { note } : {}) };
}

/** Action du mail : la carte du type lu par l'agent, sinon la première. */
export function carteDuMail(cartes: ActionProposee[], type: string): ActionProposee | null {
  const voulues = CARTES_DE_L_ACTION[type] || [];
  return cartes.find(c => voulues.includes(String(c.type))) || cartes[0] || null;
}

export function composerEcran(e: EntreeMail): EcranDuMail {
  const s = e.etat;
  const bruit = estBruit(s);
  const type = String(s?.actionProbable?.type || '');
  const lignes: Ligne[] = [];
  const cartes = e.cartes || [];
  const carte = carteDuMail(cartes, type);
  const faites = e.faites.filter(f => !f.annuleLe);
  let titre = titreDuMail(s?.categorie, s?.besoinReponse);
  let resume = phrase(s?.resume);
  let principale: Principale | null = null;
  let utilisee: ActionProposee | null = null;
  const rendre = (attente = false): EcranDuMail => ({
    titre, phrase: resume, lignes: lignes.slice(0, 9), principale, attente, bruit,
    autres: e.mobile ? 0 : cartes.filter(c => c !== utilisee).length,
  });

  if (s?.pile === 'a_filtrer') {
    titre = 'Nouvel expéditeur';
    principale = { libelle: 'Accepter', action: { quoi: 'filtrer' }, note: 'Une fois pour toutes.' };
    return rendre();
  }

  if (e.envoye) {
    titre = 'Mail envoyé';
    principale = { libelle: 'Demander une relance', action: { quoi: 'relance' }, note: 'Si personne ne répond.' };
    return rendre();
  }

  if (e.aRanger) {
    titre = 'Déjà répondu';
    lignes.push({ ton: 'ok', titre: e.aRanger, detail: 'Dossier proposé' });
    principale = { libelle: 'Ranger ce mail', action: { quoi: 'ranger-repondu' }, note: 'Annulable.' };
    return rendre();
  }

  const d = e.dossier;
  if (d?.type === 'demande' && !e.mobile) {
    titre = d.titre || titre;
    resume = phrase(d.resume) || resume;
    lignes.push(...lignesDossier(d));
    if (!d.creation) {
      if (d.projet.mode === 'rattacher' && d.projet.projetId) {
        if (e.projet?.statut !== 'lie') principale = { libelle: 'Lier au projet', action: { quoi: 'lier', projetId: d.projet.projetId }, note: 'Le mail sera rangé dans son dossier.' };
      } else if (d.raisons.length) principale = { libelle: 'Compléter le projet', action: { quoi: 'assistant' }, note: 'Déjà prérempli.' };
      else principale = { libelle: d.equipe || d.besoin.nb ? 'Créer le projet et l\'équipe' : 'Créer le projet', action: { quoi: 'creer' }, note: 'Rien n\'est envoyé ni réservé.' };
    }
    utilisee = cartes.find(c => c.type === 'demande-client') || null;
    if (principale) return rendre();
    if (e.reponse) principale = { libelle: 'Lire la réponse prête', action: { quoi: 'reponse' } };
    else principale = { libelle: 'Mail suivant', action: { quoi: 'suivant' } };
    return rendre();
  }

  if (d?.type === 'suite') {
    titre = d.titre || titre;
    resume = phrase(d.resume) || resume;
    // Accord du client : la carte passe le projet en Confirmé sur place, c'est mieux que d'ouvrir ATLAS.
    const surPlace = carte && /^(accord-client|changement-projet)$/.test(carte.type) && !choixRequis(carte) ? carte : null;
    const premiere = surPlace ? null : d.actions.find(a => !a.faite) || null;
    lignes.push(...(surPlace ? lignesCarte(surPlace, e) : []), ...lignesSuite(d, premiere));
    if (surPlace) { utilisee = surPlace; principale = boutonCarte(surPlace); } else if (premiere) principale = boutonSuite(premiere);
    if (principale) return rendre();
  }

  const vientDeFinir = faites.some(f => (CARTES_DE_L_ACTION[type] || []).includes(String(f.type)));
  if (carte && !vientDeFinir) {
    utilisee = carte;
    if (!d) lignes.push(...lignesCarte(carte, e));
    principale = boutonCarte(carte);
    if (carte.type === 'rdv') titre = TITRES.rdv;
  }

  for (const x of (s?.engagements || []).slice(0, 2)) {
    lignes.push({ ton: 'neutre', titre: majuscule(phrase(x.texte)), detail: `${x.sens === 'fait' ? 'Promis par toi' : 'Promis à toi'}${x.echeance ? `, pour le ${jour(x.echeance)}` : ''}` });
  }
  if ((e.nbFil || 0) > 1) lignes.push({ ton: 'neutre', titre: 'Fil résumé', detail: `${e.nbFil} mails`, geste: { quoi: 'resume' } });
  if (s?.brouillonDepose && !e.reponse) lignes.push({ ton: 'neutre', titre: 'Brouillon prêt', detail: 'Dans ton dossier Brouillons' });
  if (principale) return rendre();

  // Rien n'est décidé tant que les deux lectures ne sont pas revenues.
  if (e.dossier === undefined || e.cartes === undefined) return rendre(true);

  if (!vientDeFinir && !bruit && type && type !== 'aucune') {
    const b = boutonSansCarte(type, { mobile: e.mobile, aProjet: !!e.projet });
    const possible = b && !(b.geste.quoi === 'section' && b.geste.section === 'pieces' && !e.pieces);
    if (b && possible) {
      principale = b.geste.quoi === 'section' && b.geste.section === 'rdv'
        ? { libelle: LIBELLES_CARTES.rdv, action: { quoi: 'rdv' }, note: 'Libres dans ton agenda. Réponse à relire.' }
        : { libelle: b.libelle.replace(/^Ouvrir dans ATLAS : .*/, 'Ouvrir dans ATLAS'), action: { quoi: 'geste', bouton: b } };
      return rendre();
    }
  }
  if (e.reponse) principale = { libelle: 'Lire la réponse prête', action: { quoi: 'reponse' }, note: 'Rien ne part sans toi.' };
  else if (vientDeFinir) principale = { libelle: 'Mail suivant', action: { quoi: 'suivant' } };
  else if (s?.besoinReponse && !bruit && !e.mobile) principale = { libelle: 'Préparer la réponse', action: { quoi: 'preparer' }, note: 'ARGO écrit, tu relis.' };
  else if (e.projet?.statut === 'propose' && !bruit) principale = { libelle: 'Lier et classer', action: { quoi: 'lier', projetId: e.projet.id }, note: e.projet.libelle };
  else principale = { libelle: 'Archiver', action: { quoi: 'archiver' }, note: 'Annulable 30 jours.' };
  return rendre();
}

/** « 12 mars » : une date seule reste telle quelle, un horodatage passe à l'heure du Luxembourg. */
export function jour(iso: string): string {
  const seul = /^\d{4}-\d{2}-\d{2}$/.test(iso);
  const t = new Date(seul ? `${iso}T12:00:00Z` : iso);
  return Number.isNaN(t.getTime()) ? iso : t.toLocaleDateString('fr-FR', { timeZone: seul ? 'UTC' : 'Europe/Luxembourg', day: 'numeric', month: 'long' });
}
