/**
 * ARGO pour le complément Outlook ATLAS : analyse de mail et adaptation de ton.
 *
 * Depuis le 03/10/2026, toute génération IA passe par le worker (`/api/plugin/atlas/ai/*`) et
 * l'Agency Brain (journal des coûts, plafond, cache) : le complément ne détient plus de clé
 * Anthropic et n'appelle plus l'API en direct. Les prompts sont construits côté worker
 * (worker/portal-api/routes/plugin-atlas.ts) ; ici on n'envoie que des données structurées.
 */

import type { ArgoProfile } from '../types';
import { callAtlasWorker } from './worker';

/**
 * Suggère un chemin de dossier cohérent avec la structure existante de l'utilisateur
 * (ex. « Clients/Vossloh »). Chaîne vide si l'IA est indisponible.
 */
export async function suggestFolderPath(args: {
  existingFolders: string[]; // ex: ['Administration', 'Administration/Bureau', 'Markcom', 'Clients/Niessen', ...]
  iaCategory?: string;        // ex: 'demande_devis'
  iaCategoryLabel?: string;   // ex: '💼 Demande devis'
  senderName: string;         // ex: 'Aline Fontana'
  senderEmail: string;        // ex: 'aline.fontana@emotion.lu'
  subject: string;            // ex: 'RE: Devis Vossloh BBQ'
  summary?: string;           // ex: 'Vossloh demande un devis...'
}): Promise<string> {
  try {
    const r = await callAtlasWorker<{ path?: string }>('ai/folder-path', {
      ...args,
      existingFolders: args.existingFolders.slice(0, 150),
    });
    return String(r.path || '').slice(0, 200);
  } catch (e) {
    console.warn('[argo] suggestFolderPath failed:', e);
    return '';
  }
}

// ── Email Analysis ──

export interface EmailAnalysis {
  denomination: string;
  client?: string;
  typeEvenement?: string;
  debut?: string;
  lieu?: string;
  descriptif?: string;
}

export async function analyzeEmailForProjet(
  subject: string, fromName: string, fromEmail: string, bodyPreview: string
): Promise<EmailAnalysis> {
  try {
    const r = await callAtlasWorker<{ analysis?: Partial<EmailAnalysis> }>('ai/projet-extract', {
      subject, fromName, fromEmail, bodyPreview: (bodyPreview || '').slice(0, 500),
    });
    const a = r.analysis || {};
    return { ...a, denomination: a.denomination || subject, client: a.client || fromName };
  } catch {
    return { denomination: subject, client: fromName };
  }
}

// ── Analyze received email for response tone ──

export async function analyzeReceivedEmail(
  subject: string, body: string, senderName: string, contact?: { contactEmail: string; contactNom: string; nbAutres?: number },
): Promise<{ sentiment: string; urgence: string; tonUtilise: string; suggestions: string[] }> {
  const fallback = { sentiment: 'neutre', urgence: 'normal', tonUtilise: 'professionnel', suggestions: [] as string[] };
  try {
    const r = await callAtlasWorker<{ analysis?: typeof fallback }>('ai/tone', {
      subject, body: (body || '').slice(0, 800), senderName, ...(contact || {}),
    });
    return r.analysis || fallback;
  } catch {
    return fallback;
  }
}

// ── Email Summary ──

export async function summarizeEmail(subject: string, body: string, senderName: string): Promise<string> {
  try {
    const r = await callAtlasWorker<{ summary?: string }>('ai/summary', {
      subject, body: (body || '').slice(0, 1500), senderName,
    });
    return r.summary || '';
  } catch { return ''; }
}

// ── Quick Reply Suggestions ──

export interface QuickReplySuggestion {
  label: string;
  tone: string;
  body: string;
}

/** Pour qui on répond : le worker décide du tu / vous avec cette adresse (profil, puis mails envoyés). */
export interface CibleReponse {
  contactEmail: string;
  contactNom?: string;
  /** Autres personnes qui recevront la réponse. */
  nbAutres?: number;
  /** Registre choisi d'un clic pendant cette réponse : il prime sur la décision. */
  registreChoisi?: 'tu' | 'vous' | null;
}

export async function generateQuickReplies(
  subject: string, body: string, senderName: string, profile: ArgoProfile | null, userName: string, cible?: CibleReponse,
): Promise<QuickReplySuggestion[]> {
  try {
    const r = await callAtlasWorker<{ replies?: QuickReplySuggestion[] }>('ai/quick-replies', {
      subject, body: (body || '').slice(0, 800), senderName, profile, userName, ...cible,
    });
    return Array.isArray(r.replies) ? r.replies.slice(0, 3) : [];
  } catch { return []; }
}

// ── Free-form AI Reply ──

export async function generateFreeReply(
  subject: string, body: string, senderName: string,
  instruction: string, profile: ArgoProfile | null, userName: string, cible?: CibleReponse,
): Promise<string> {
  const r = await callAtlasWorker<{ html?: string }>('ai/free-reply', {
    subject, body: (body || '').slice(0, 1500), senderName, instruction, profile, userName, ...cible,
  });
  return String(r.html || '').trim();
}

// ── Registre tu / vous (aucun appel IA) ──

export interface RegistreContact {
  tu: boolean;
  source: 'profil' | 'interne' | 'defaut' | 'erreur';
  /** Formule d'appel (« Bonjour Aline, ») dans ce registre. */
  appel: string;
  prenomContact: string;
  /** Prénom de la personne connectée (fin d'un mail tutoyé). */
  prenom: string;
  /** Phrase affichée : ce qui a été choisi et pourquoi, copies comprises. */
  explication: string;
}

export async function fetchRegistreContact(
  contactEmail: string, contactNom: string, autres: Array<{ email: string; nom: string }> = [],
): Promise<RegistreContact | null> {
  if (!contactEmail) return null;
  try {
    return await callAtlasWorker<RegistreContact>('contacts/registre', { contactEmail, contactNom, autres, nbAutres: autres.length });
  } catch { return null; }
}

/** Le registre choisi d'un clic devient celui du profil (worker) ; jamais bloquant pour la réponse. */
export function memoriserRegistreChoisi(contactEmail: string, vers: 'tu' | 'vous'): void {
  if (!contactEmail) return;
  callAtlasWorker('contacts/registre-choisi', { contactEmail, vers }).catch(e => console.warn('[argo] registre non mémorisé :', e));
}

// ── Tone Adaptation ──

/** Appel d'un modèle : décidé par le worker ; sans réponse de sa part, « Bonjour Prénom, ». */
export function getSalutation(profile: ArgoProfile | null, registre: RegistreContact | null): string {
  if (registre?.appel) return registre.appel;
  return profile?.prenom ? `Bonjour ${profile.prenom},` : 'Bonjour,';
}

/** Formule de fin d'un modèle, sans signature (Exclaimer) ; en tutoiement, le prénom seul est ajouté par finDeMail. */
export function getClosing(profile: ArgoProfile | null, tu: boolean): string {
  switch (profile?.languePreferee) {
    case 'EN': return 'Kind regards,';
    case 'DE': return tu ? 'Viele Grüße,' : 'Mit freundlichen Grüßen,';
    case 'LU': return tu ? 'Mat beschte Gréiss,' : 'Mat frëndleche Gréiss,';
    default: return tu ? 'Bien à toi,' : 'Bien à vous,';
  }
}

export async function adaptEmailBody(
  html: string, profile: ArgoProfile | null, senderName: string, cible: CibleReponse | undefined, tu: boolean,
): Promise<string> {
  if (!profile || !html) return html;
  try {
    const r = await callAtlasWorker<{ html?: string }>('ai/adapt', { html, profile, senderName, ...cible });
    const adapted = String(r.html || '').trim();
    if (adapted && adapted.includes('<')) return adapted;
    return simpleAdapt(html, tu);
  } catch {
    return simpleAdapt(html, tu);
  }
}

function simpleAdapt(html: string, tu: boolean): string {
  if (!tu) return html;
  let adapted = html;
  adapted = adapted.replace(/Veuillez trouver/gi, 'Tu trouveras');
  adapted = adapted.replace(/Veuillez cliquer/gi, 'Clique');
  adapted = adapted.replace(/Veuillez/gi, "N'hésite pas à");
  adapted = adapted.replace(/votre espace/gi, 'ton espace');
  adapted = adapted.replace(/votre demande/gi, 'ta demande');
  adapted = adapted.replace(/votre email/gi, 'ton email');
  adapted = adapted.replace(/Vous trouverez/gi, 'Tu trouveras');
  adapted = adapted.replace(/vous trouverez/gi, 'tu trouveras');
  adapted = adapted.replace(/N'hésitez pas/gi, "N'hésite pas");
  adapted = adapted.replace(/n'hésitez pas/gi, "n'hésite pas");
  adapted = adapted.replace(/je vous répondrai/gi, 'je te répondrai');
  return adapted;
}
