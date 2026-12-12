/**
 * actions-mail.ts · « Traité », « Plus tard », « Archiver » pour le mail ouvert, par le WORKER
 * (lot 1 « vitesse », 09/10/2026).
 *
 * Les boutons du ruban (commands.ts) et l'onglet « Tri » (ia-panel.ts) passent par le worker, dans la
 * boîte du mail (règle rangementClicAutorise) :
 *   - Traité : fiche de tri ATLAS « Traité » (si elle existe) + mail marqué lu (agent/assistant/groupe).
 *     Le mail reste dans son dossier : c'est dit.
 *   - Plus tard : agent/plus-tard (demain 8 h, jours ouvrés) + fiche « Plus tard ». Boîte personnelle seulement.
 *   - Archiver : rangé dans « Archives » par le worker (annulable) + fiche « Archivé ».
 * Une écriture qui échoue est dite (04/11/2026) : `partiel` quand une seule des deux voies a marché ;
 * les deux en échec : une erreur, jamais de succès annoncé.
 */
import { archiveTag, getEmailTagByConversationId, getEmailTagByEmailId, markTagDone, rouvrirTag, snoozeTag, type EmailTag } from './airtable';
import { workerRequest } from './worker';
import { annulerAction, invalidateJournee, retirerPlusTard } from './agent';
import { annulerGroupe } from './seance';
import { humanError } from './net';

export interface MailCourant {
  /** internetMessageId (clé de l'agent). */
  messageId: string;
  /** Id REST (Graph) du mail, clé des fiches de tri ATLAS. */
  restId: string;
  conversationId: string;
  /** Boîte du mail quand elle n'est pas celle de la personne (good@). */
  mailbox?: string;
}

export interface ResultatAction {
  /** Phrase courte pour la personne : ce qui a été fait, et ce qui ne l'a pas été. */
  message: string;
  /** Action annulable par agent/annuler (archivage). */
  actionId?: string;
  /** Défait tout ce qui a été fait (mail remis à sa place, non lu, fiche de tri rouverte). */
  annuler?: () => Promise<void>;
  /** Une seule des deux écritures a réussi : la phrase dit laquelle. */
  partiel?: boolean;
}

/** Fiche de tri ATLAS du mail (par id REST, sinon par fil) ; null si aucune. */
export async function ficheDeTri(m: Pick<MailCourant, 'restId' | 'conversationId'>): Promise<EmailTag | null> {
  let tag = m.restId ? await getEmailTagByEmailId(m.restId).catch(() => null) : null;
  if (!tag && m.conversationId) tag = await getEmailTagByConversationId(m.conversationId).catch(() => null);
  return tag;
}

const INCONNU = 'ATLAS ne connaît pas encore ce mail : ouvre le panneau ATLAS, puis réessaie dans un instant.';

/**
 * La fiche trouvée par le fil peut être celle d'un AUTRE mail du fil : une action sur ce mail ne doit
 * pas la marquer. Fiche sans identifiant de mail : prise telle quelle.
 */
function ficheDuMail(m: Pick<MailCourant, 'restId'>, fiche: EmailTag | null): EmailTag | null {
  return fiche && (!fiche.emailId || !m.restId || fiche.emailId === m.restId) ? fiche : null;
}

type ReponseGroupe = { faits?: number; echecs?: number; actionIds?: string[]; lus?: Array<{ messageId: string; graphId: string }>; dossier?: { chemin: string } };

/** Écriture par le worker : le résultat, ou le motif de l'échec. */
async function groupe(action: 'archiver' | 'marquer-lu', m: MailCourant, o: { traite?: boolean } = {}): Promise<{ ok: ReponseGroupe | null; motif: string }> {
  if (!m.messageId) return { ok: null, motif: INCONNU };
  try {
    const r = await workerRequest<ReponseGroupe>('POST', 'agent/assistant/groupe', { action, messageIds: [m.messageId], ...(m.mailbox ? { mailbox: m.mailbox } : {}), ...(o.traite ? { traite: true } : {}) }, { timeoutMs: 30_000 });
    if (r && r.faits === 0) return { ok: null, motif: INCONNU };
    return { ok: r, motif: '' };
  } catch (e) {
    return { ok: null, motif: humanError(e) };
  }
}

export async function marquerTraite(m: MailCourant, tag?: EmailTag | null): Promise<ResultatAction> {
  const fiche = ficheDuMail(m, tag === undefined ? await ficheDeTri(m) : tag);
  const [okFiche, lu] = await Promise.all([fiche ? markTagDone(fiche.id) : Promise.resolve(false), groupe('marquer-lu', m, { traite: true })]);
  if (!okFiche && !lu.ok) throw new Error(lu.motif || INCONNU);
  invalidateJournee();
  if (!lu.ok) return { message: 'Noté traité dans ATLAS, mais pas marqué lu dans Outlook : réessaie.', partiel: true };
  if (fiche && !okFiche) return { message: 'Marqué lu dans Outlook, mais le tri ATLAS n\'a pas suivi : réessaie.', partiel: true };
  return { message: 'Traité : marqué lu. Le mail reste dans son dossier.', annuler: () => annulerTraite({ lus: lu.ok?.lus || [], ...(fiche ? { ficheId: fiche.id } : {}), ...(m.mailbox ? { mailbox: m.mailbox } : {}) }) };
}

/** « Annuler » de Traité : mail de nouveau non lu et à traiter, fiche de tri rouverte. */
export async function annulerTraite(p: { lus: Array<{ messageId: string; graphId: string }>; ficheId?: string; mailbox?: string }): Promise<void> {
  if (p.lus.length) await annulerGroupe({ actionIds: [], lus: p.lus, ...(p.mailbox ? { mailbox: p.mailbox } : {}) });
  if (p.ficheId) await rouvrirTag(p.ficheId);
  invalidateJournee();
}

export async function reporterDemain(m: MailCourant, tag?: EmailTag | null): Promise<ResultatAction> {
  const fiche = ficheDuMail(m, tag === undefined ? await ficheDeTri(m) : tag);
  let motif = '';
  const plusTard = m.messageId
    ? workerRequest<{ jusqua?: string }>('POST', 'agent/plus-tard', { messageId: m.messageId, quand: 'demain' }, { timeoutMs: 30_000 })
      .then(() => true, (e) => { motif = humanError(e); return false; })
    : Promise.resolve(false);
  const [okFiche, okAgent] = await Promise.all([fiche ? snoozeTag(fiche.id) : Promise.resolve(false), plusTard]);
  if (!okFiche && !okAgent) throw new Error(motif || INCONNU);
  invalidateJournee();
  if (!okAgent) return { message: 'Noté dans ATLAS, mais le mail ne reviendra pas seul demain : réessaie.', partiel: true };
  return {
    message: 'Plus tard : le mail revient demain à 8 h.',
    annuler: async () => { await retirerPlusTard(m.messageId); if (fiche && okFiche) await rouvrirTag(fiche.id); invalidateJournee(); },
  };
}

export async function archiverMail(m: MailCourant, tag?: EmailTag | null): Promise<ResultatAction> {
  const fiche = ficheDuMail(m, tag === undefined ? await ficheDeTri(m) : tag);
  const [okFiche, r] = await Promise.all([fiche ? archiveTag(fiche.id) : Promise.resolve(false), groupe('archiver', m)]);
  if (!okFiche && !r.ok) throw new Error(r.motif || INCONNU);
  invalidateJournee();
  const actionId = r.ok?.actionIds?.[0];
  if (!r.ok) return { message: `Noté archivé dans ATLAS, mais le mail n'a pas bougé : ${r.motif || 'réessaie'}`, partiel: true };
  return { message: `Archivé dans ${r.ok.dossier?.chemin || 'Archives'}`, ...(actionId ? { actionId, annuler: async () => { await annulerAction(actionId); if (fiche && okFiche) await rouvrirTag(fiche.id); invalidateJournee(); } } : {}) };
}
