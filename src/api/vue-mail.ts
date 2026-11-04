/**
 * vue-mail.ts · « Vue du mail » en un appel (GET /api/plugin/agent/vue, lot 1 « vitesse », 09/10/2026)
 * et dernières vues gardées sur le poste.
 *
 * Le volet faisait une quinzaine d'appels à chaque mail ouvert. Le worker rend maintenant en une
 * réponse : état de l'agent, sécurité (verdict déjà calculé), projet du mail, correspondant et mail
 * répondu à ranger. Ce qui n'était pas prêt à temps est listé dans `aCharger` : le volet le demande
 * alors par sa route habituelle.
 *
 * Dernières vues (30 mails, 3 jours) : affichées tout de suite à la réouverture d'un mail, avant même
 * la connexion, puis remplacées par la réponse fraîche. Rien de plus que ce que le volet affiche.
 *
 * Une seule vérité pour le projet d'un mail (04/11/2026) : `lireVueMail` et `lireProjetDuMail` sont LA
 * lecture de Ce mail, Classer, Lier, Projet et de l'onglet Créer : une promesse par mail, oubliée à la
 * moindre écriture (`atlas:mail-modifie`, émis par api/worker.ts). « Lié » veut dire statut `lie`, rien
 * d'autre.
 */
import { workerRequest } from './worker';
import type { ReponseSecurite } from './securite';
import type { TraiteARanger } from './tableau';
import type { VuePrete } from './projet-mail';

export type StatutProjetDuMail = 'lie' | 'retenu' | 'propose';

/** Projet du mail tel que le résout le worker (routes-vue.ts › projetDuMail). */
export interface ProjetDuMailVue {
  id: string;
  libelle: string;
  source?: 'lie' | 'appris' | 'agent';
  /** Absent : worker pas encore à jour, déduit de `source` (statutDuProjet). */
  statut?: StatutProjetDuMail;
  numero?: number;
  origine?: 'agent' | 'prepare' | 'sujet';
}

/** Statut d'un projet, y compris rendu par un worker pas encore à jour. */
export function statutDuProjet(p: Pick<ProjetDuMailVue, 'statut' | 'source'>): StatutProjetDuMail {
  if (p.statut === 'lie' || p.statut === 'retenu' || p.statut === 'propose') return p.statut;
  return p.source === 'lie' ? 'lie' : p.source === 'agent' ? 'propose' : 'retenu';
}

export interface FicheCorrespondant {
  email: string;
  nom: string;
  societe: string;
  categorie: string;
  fonction: string;
  connu: boolean;
  interne: boolean;
  projetsEnCours: Array<{ id: string; libelle: string }>;
  ton: string;
  langue: string;
  /** Tu ou vous, même calcul que la rédaction. `null` : pas prêt à temps ; absent : worker pas encore à jour. */
  registre?: { tu: boolean; source: string } | null;
}

export interface VueMail {
  etat: { status: number; data: any };
  securite: ReponseSecurite | null;
  projet: ProjetDuMailVue | null;
  correspondant: FicheCorrespondant | null;
  traite: TraiteARanger | null;
  /** Vue préparée par l'agent à l'arrivée du mail (lot 2, 10/10/2026) : carte « Prêt ». */
  pret?: VuePrete | null;
  /** Dossier Outlook du projet déjà connu (plus d'appel séparé). */
  dossier?: { existant: { id: string; chemin: string } | null; propose: string | null } | null;
  /** Lot 5 (10/10/2026) : réponse prête de l'agent (une seule relecture), réponses courtes, résumé du long fil. */
  reponse?: ReponsePrete | null;
  reponsesCourtes?: string[];
  resumeFil?: { lignes: string[]; nbMails: number; misAJour: string } | null;
  aCharger: string[];
  ms?: number;
}

export interface ReponsePrete {
  texte: string;
  resumeIntention: string;
  motif?: string;
  alertes?: Array<{ code: string; message: string; gravite: 'bloquant' | 'avertissement' }>;
  depose: boolean;
}

export interface ParamsVueMail { messageId: string; conversationId?: string; from?: string; nom?: string; sujet?: string; mailbox?: string }

export async function fetchVueMail(p: ParamsVueMail): Promise<VueMail> {
  const q = new URLSearchParams({ messageId: p.messageId });
  if (p.conversationId) q.set('conversationId', p.conversationId);
  if (p.from) q.set('from', p.from);
  if (p.nom) q.set('nom', p.nom.slice(0, 200));
  if (p.sujet) q.set('sujet', p.sujet.slice(0, 500));
  if (p.mailbox) q.set('mailbox', p.mailbox);
  const r = await workerRequest<any>('GET', `agent/vue?${q.toString()}`, undefined, { retry: true, timeoutMs: 30_000 });
  return {
    etat: r?.etat && typeof r.etat === 'object' ? r.etat : { status: 404, data: { status: 'pending' } },
    securite: r?.securite || null,
    projet: r?.projet || null,
    correspondant: r?.correspondant || null,
    traite: r?.traite || null,
    pret: r?.pret && typeof r.pret === 'object' ? r.pret : null,
    dossier: r?.dossier && typeof r.dossier === 'object' ? r.dossier : null,
    reponse: r?.reponse && typeof r.reponse.texte === 'string' ? r.reponse : null,
    reponsesCourtes: Array.isArray(r?.reponsesCourtes) ? r.reponsesCourtes.map(String).slice(0, 3) : [],
    resumeFil: r?.resumeFil && Array.isArray(r.resumeFil.lignes) ? r.resumeFil : null,
    aCharger: Array.isArray(r?.aCharger) ? r.aCharger.map(String) : [],
    ...(typeof r?.ms === 'number' ? { ms: r.ms } : {}),
  };
}

// ── Lecture unique ──

const DUREE_LECTURE_MS = 30_000;
const lectures = new Map<string, { at: number; v: Promise<VueMail> }>();

/** Paramètres de la vue pour le mail ouvert dans Outlook ; null sans mail. */
export function paramsMailCourant(): ParamsVueMail | null {
  try {
    const item = Office.context.mailbox?.item as any;
    const messageId = String(item?.internetMessageId || '');
    if (!messageId) return null;
    return {
      messageId, conversationId: String(item.conversationId || ''),
      from: String(item.from?.emailAddress || ''), nom: String(item.from?.displayName || ''),
      sujet: typeof item.subject === 'string' ? item.subject : '',
    };
  } catch { return null; }
}

/** Résolution du projet trop lente pour la vue : le même résolveur, sans limite de temps. */
async function completerProjet(p: ParamsVueMail, v: VueMail): Promise<VueMail> {
  if (!v.aCharger.includes('projet')) return v;
  const q = new URLSearchParams({ messageId: p.messageId, complet: '1' });
  if (p.conversationId) q.set('conversationId', p.conversationId);
  if (p.mailbox) q.set('mailbox', p.mailbox);
  if (p.sujet) q.set('sujet', p.sujet.slice(0, 500));
  const r = await workerRequest<{ projet?: ProjetDuMailVue | null }>('GET', `agent/parite/reclasser?${q.toString()}`, undefined, { retry: true, timeoutMs: 60_000 });
  const projet = r?.projet || null;
  const statut = projet ? statutDuProjet(projet) : undefined;
  return {
    ...v,
    projet,
    aCharger: v.aCharger.filter(x => x !== 'projet'),
    ...(v.pret ? { pret: { ...v.pret, lie: statut === 'lie', statut, ...(!projet ? { projet: null } : v.pret.projet?.id !== projet.id ? { projet: { id: projet.id, libelle: projet.libelle, source: statut || 'propose', confiance: 'moyenne' as const, raison: '' }, dossier: null } : {}) } } : {}),
  };
}

/** LA lecture de la vue d'un mail : une promesse par mail, relue après toute écriture ou au bout de 30 s. */
export function lireVueMail(p: ParamsVueMail): Promise<VueMail> {
  const e = lectures.get(p.messageId);
  if (e && Date.now() - e.at < DUREE_LECTURE_MS) return e.v;
  const v = fetchVueMail(p).then(x => completerProjet(p, x).catch(() => x));
  const entree = { at: Date.now(), v };
  lectures.set(p.messageId, entree);
  // Une lecture en échec n'est pas gardée.
  v.catch(() => { if (lectures.get(p.messageId) === entree) lectures.delete(p.messageId); });
  return v;
}

/** Le projet du mail, par la lecture unique. */
export async function lireProjetDuMail(p: ParamsVueMail): Promise<ProjetDuMailVue | null> {
  return (await lireVueMail(p)).projet;
}

/**
 * Boîte du mail ouvert telle que le worker l'a retrouvée (good@ pour un mail de la boîte partagée) ; à défaut,
 * celle de la personne. Toutes les écritures d'un onglet visent cette boîte, jamais une boîte supposée.
 */
export async function boiteDuMail(p: ParamsVueMail | null): Promise<string> {
  const moi = (() => { try { return String(Office.context.mailbox?.userProfile?.emailAddress || ''); } catch { return ''; } })();
  if (!p) return moi;
  try { const v = await lireVueMail(p); return String(v.etat?.data?.mailbox || moi); } catch { return moi; }
}

/** Oublie tout ce qui a été lu, en mémoire et sur le poste. */
export function oublierVues(): void {
  lectures.clear();
  try { localStorage.removeItem(CLE); } catch { /* stockage indisponible */ }
}

if (typeof window !== 'undefined') window.addEventListener('atlas:mail-modifie', oublierVues);

/** Fiche du correspondant seule (quand la vue n'a pas pu la préparer à temps). */
export async function fetchCorrespondant(email: string, nom = ''): Promise<FicheCorrespondant | null> {
  const r = await workerRequest<{ fiche?: FicheCorrespondant | null }>('POST', 'atlas/correspondant', { email, nom }, { retry: true, timeoutMs: 30_000 });
  return r?.fiche || null;
}

// ── Dernières vues gardées sur le poste ──

const CLE = 'atlas_addin_vues';
const MAX = 30;
const DUREE_MS = 3 * 86_400_000;

type Stock = Record<string, { at: number; v: VueMail }>;

function lire(): Stock {
  try { const x = JSON.parse(localStorage.getItem(CLE) || '{}'); return x && typeof x === 'object' ? x : {}; } catch { return {}; }
}

export function vueMemorisee(messageId: string): VueMail | null {
  if (!messageId) return null;
  const e = lire()[messageId];
  return e && Date.now() - e.at < DUREE_MS ? e.v : null;
}

export function memoriserVue(messageId: string, v: VueMail): void {
  if (!messageId || v.etat?.status !== 200) return; // seulement une vue complète (état de l'agent présent)
  try {
    const s = lire();
    s[messageId] = { at: Date.now(), v: { ...v, aCharger: [] } };
    const cles = Object.keys(s).sort((a, b) => s[b].at - s[a].at);
    for (const k of cles.slice(MAX)) delete s[k];
    for (const k of Object.keys(s)) if (Date.now() - s[k].at >= DUREE_MS) delete s[k];
    localStorage.setItem(CLE, JSON.stringify(s));
  } catch { /* stockage plein ou indisponible : sans mémoire */ }
}
