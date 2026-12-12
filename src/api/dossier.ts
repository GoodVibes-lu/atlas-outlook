/**
 * dossier.ts · Le dossier préparé par ARGO pour un mail, et les actions en lot (12/12/2026).
 *
 * Routes du worker (worker/inbox-agent/routes-dossier.ts) : lecture sans aucun appel IA, création du
 * projet et de son équipe en un clic, suivi, annulation. Types recopiés ici : le complément n'importe
 * rien hors de son dossier. Un worker pas encore à jour répond 404 : `dossier` vaut alors `null` et
 * l'écran garde les actions déjà connues.
 */
import { workerRequest } from './worker';
import { AtlasError } from './net';

export interface CreationDossier {
  projetId: string;
  numero?: string | number;
  libelle: string;
  creeLe: string;
  equipe: 'sans' | 'en-cours' | 'fait' | 'echec';
  equipeDetail?: string;
  jours?: number;
  places?: number;
  mailLie: boolean;
  mailDetail?: string;
}

export interface DossierVolet {
  type: 'demande';
  titre: string;
  resume: string;
  client: { nom?: string; connu: boolean; id?: string; contactEmail?: string };
  projet: { mode: 'creer' | 'rattacher'; projetId?: string; denomination: string };
  jours: string[];
  lieu?: string;
  besoin: { nb: number | null; langues: string[]; horaire?: string };
  equipe: { libres: number; manque: number; noms: string[] } | null;
  estimation: { totalHT: number; lignes: Array<{ libelle: string; calcul: string; total: number }> } | null;
  manques: string[];
  verifier: string[];
  reponse: string | null;
  langue?: string;
  registre?: string;
  raisons: Array<'client' | 'dates' | 'passe' | 'nombre'>;
  creation: CreationDossier | null;
}

export interface ActionSuite {
  index: number;
  action: 'ouvrir_crea' | 'ouvrir_offre' | 'ouvrir_facture' | 'ouvrir_devis' | 'modifier_projet' | 'appeler' | 'creer_tache';
  titre: string;
  pourquoi: string;
  etat?: string;
  points: string[];
  echeance?: string;
  /** Écran d'ATLAS : chemin « /(admin)/… ». */
  lien?: string;
  tel?: string;
  faite?: boolean;
}

export interface SuiteVolet {
  type: 'suite';
  titre: string;
  resume: string;
  projet: { id: string; libelle: string } | null;
  actions: ActionSuite[];
  verifier: string[];
  reponse: string | null;
  langue?: string;
}

const qs = (messageId: string, mailbox?: string) =>
  `messageId=${encodeURIComponent(messageId)}${mailbox ? `&mailbox=${encodeURIComponent(mailbox)}` : ''}`;

/** Dossier du mail ; null : aucun dossier, ou worker pas encore à jour. */
export async function lireDossier(messageId: string, mailbox?: string): Promise<DossierVolet | SuiteVolet | null> {
  try {
    const r = await workerRequest<{ dossier?: DossierVolet | SuiteVolet | null }>('GET', `agent/dossier-argo/lire?${qs(messageId, mailbox)}`, undefined, { retry: true, timeoutMs: 30_000 });
    return r?.dossier || null;
  } catch (e) {
    if (e instanceof AtlasError && e.status === 404) return null;
    throw e;
  }
}

export const suivreCreation = (messageId: string, mailbox?: string) =>
  workerRequest<{ creation: CreationDossier | null }>('GET', `agent/dossier-argo/suivi?${qs(messageId, mailbox)}`, undefined, { retry: true, timeoutMs: 20_000 });

export const creerDepuisDossier = (messageId: string, mailbox?: string) =>
  workerRequest<{ ok: boolean; deja?: boolean; creation: CreationDossier }>('POST', 'agent/dossier-argo/creer', { messageId, ...(mailbox ? { mailbox } : {}) }, { timeoutMs: 90_000 });

export const annulerCreation = (messageId: string, mailbox?: string) =>
  workerRequest<{ ok: boolean }>('POST', 'agent/dossier-argo/annuler', { messageId, ...(mailbox ? { mailbox } : {}) }, { timeoutMs: 90_000 });

export const creerTacheSuite = (messageId: string, index: number, mailbox?: string) =>
  workerRequest<{ ok: boolean }>('POST', 'agent/dossier-argo/tache', { messageId, index, ...(mailbox ? { mailbox } : {}) }, { timeoutMs: 45_000 });

// ── Plusieurs mails choisis dans Outlook ──

export interface MailChoisi { graphId: string; messageId: string }

/** Outlook ne donne que l'identifiant de chaque mail choisi : le worker retrouve la clé de l'agent. */
export const identifierMails = (graphIds: string[], mailbox?: string) =>
  workerRequest<{ mails: MailChoisi[]; introuvables: number | string[] }>('POST', 'agent/dossier-argo/identifier', { graphIds, ...(mailbox ? { mailbox } : {}) }, { timeoutMs: 60_000 });

export interface ResultatLot { faits: number; echecs: number; actionIds?: string[]; lus?: Array<{ messageId: string; graphId: string }> }

export const actionLot = (p: { action: 'archiver' | 'marquer-lu' | 'classer'; mails: MailChoisi[]; traite?: boolean; dossierId?: string; mailbox?: string }) =>
  workerRequest<ResultatLot>('POST', 'agent/assistant/groupe', {
    action: p.action,
    messageIds: p.mails.map(m => m.messageId),
    graphIds: Object.fromEntries(p.mails.map(m => [m.messageId, m.graphId])),
    ...(p.traite ? { traite: true } : {}),
    ...(p.dossierId ? { dossierId: p.dossierId } : {}),
    ...(p.mailbox ? { mailbox: p.mailbox } : {}),
  }, { timeoutMs: 120_000 });
