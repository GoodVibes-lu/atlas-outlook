/**
 * repondre.ts · Ouvre le formulaire de réponse d'Outlook préremplie, pour TOUS les chemins du complément
 * (02/11/2026, Charles : « quand je clique sur répondre tu ne fais pas répondre à tous mais juste à
 * l'expéditeur »).
 *
 * `displayReplyAllForm` et `displayReplyForm` (Mailbox 1.1, lecture de mail ; nouvel Outlook pour Mac
 * compris, jamais sur mobile) : répondre à tous dès qu'une autre personne est dans l'échange. Outlook
 * retire lui-même la personne connectée des destinataires, comme son bouton « Répondre à tous ».
 */

export interface Participant { email: string; nom: string }

const lc = (s: unknown) => String(s ?? '').trim().toLowerCase();

/** Destinataires du mail lu (À puis Cc), sans l'expéditeur ni la personne connectée, sans doublon. Pur. */
export function autresParticipants(item: any, moi: string): Participant[] {
  const soi = lc(moi);
  const expediteur = lc(item?.from?.emailAddress);
  const liste = (x: unknown) => (Array.isArray(x) ? x : []);
  const vus = new Set<string>();
  const out: Participant[] = [];
  for (const r of [...liste(item?.to), ...liste(item?.cc)]) {
    const email = lc(r?.emailAddress);
    if (!email || email === soi || email === expediteur || vus.has(email)) continue;
    vus.add(email);
    out.push({ email, nom: String(r?.displayName || '') });
  }
  return out;
}

/** Adresse de l'expéditeur du mail lu ('' en rédaction, où `from` n'est pas une valeur simple). */
export function contactDuMailLu(): string {
  try {
    const a = (Office.context?.mailbox?.item as any)?.from?.emailAddress;
    return typeof a === 'string' ? a : '';
  } catch { return ''; }
}

export function monAdresse(): string {
  try { return String(Office.context?.mailbox?.userProfile?.emailAddress || ''); } catch { return ''; }
}

/**
 * Ouvre la réponse (rien n'est envoyé). `tous` absent : à tous dès qu'une autre personne est dans
 * l'échange ; false : à l'expéditeur seul. Rend ce qui a été ouvert. Exception levée si Outlook refuse
 * (mobile, texte trop long) : à l'appelant de proposer la copie.
 */
export function ouvrirReponse(item: any, htmlBody: string, tous?: boolean): 'tous' | 'expediteur' {
  const aTous = tous !== false && autresParticipants(item, monAdresse()).length > 0 && typeof item?.displayReplyAllForm === 'function';
  if (aTous) { item.displayReplyAllForm({ htmlBody }); return 'tous'; }
  item.displayReplyForm({ htmlBody });
  return 'expediteur';
}
