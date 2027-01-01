/**
 * signature-mobile.ts · Signature GOOD VIBES sur Outlook iPhone et Android (19/12/2026).
 *
 * Complément SÉPARÉ (manifest-signature-mobile.xml) : le complément ATLAS exige Mailbox 1.12 (Smart Alerts),
 * qu'Outlook mobile n'a pas, et il n'y est donc jamais chargé. Ce complément léger ne demande que Mailbox 1.5
 * et ne fait qu'une chose : poser la signature à l'ouverture d'un message (OnNewMessageCompose : nouveau,
 * réponse, transfert ; Android et iOS 4.2352.0 et plus) et au changement d'expéditeur (OnMessageFromChanged,
 * 4.2502.0 et plus) et des destinataires (OnMessageRecipientsChanged, 4.2425.0 et plus : campagne ciblée,
 * mail interne). Même logique que sur ordinateur (utils/signature-office.ts) : cache, sinon secours, puis
 * version à jour du worker ; jamais bloquant.
 *
 * Sur ordinateur, le même manifeste déclare aussi l'événement (comme l'exemple de Microsoft) mais ce fichier
 * s'arrête aussitôt : c'est le complément ATLAS qui signe là, jamais deux fois.
 */
import { gererOnMessageFromChanged, gererOnMessageRecipientsChanged, gererOnNewMessageCompose, setChargeurSignature, type ReponseWorker } from './utils/signature-office';

const WORKER_PLUGIN = 'https://worker.vibes.lu/api/plugin/';

/** Outlook iPhone / iPad / Android ? (diagnostics.hostName, Mailbox 1.0 ; Office.context.platform en appui). */
export function surMobile(): boolean {
  const Office = (globalThis as any).Office;
  const hote = String(Office?.context?.mailbox?.diagnostics?.hostName || '');
  const plateforme = String(Office?.context?.platform || '');
  return /OutlookIOS|OutlookAndroid/i.test(hote) || /^(iOS|Android)$/i.test(plateforme);
}

// Jeton SSO Office sans aucune fenêtre ; s'il est refusé ou absent, la signature en cache ou de secours reste.
setChargeurSignature(async (requete, delaiMs) => {
  const auth = (globalThis as any).OfficeRuntime?.auth;
  if (!auth?.getAccessToken) return null;
  const jeton: string = await auth.getAccessToken({ allowSignInPrompt: false, allowConsentPrompt: false });
  const ctrl = typeof AbortController === 'function' ? new AbortController() : null;
  const t = setTimeout(() => ctrl?.abort(), delaiMs);
  try {
    const r = await fetch(WORKER_PLUGIN + requete, { headers: { Authorization: `Bearer ${jeton}` }, signal: ctrl?.signal });
    return r.ok ? (await r.json()) as ReponseWorker : null;
  } finally { clearTimeout(t); }
}, { workerMs: 12_000, budgetMs: 20_000 }); // 1,5 s ne suffisait pas : le téléphone gardait la signature de la veille (01/01/2027)

const terminerSeul = (event: any) => { try { event?.completed?.(); } catch { /* déjà terminé */ } };

export function atlasSignatureMobile(event: any): Promise<void> | void {
  if (!surMobile()) return terminerSeul(event);
  return gererOnNewMessageCompose(event);
}

export function atlasSignatureMobileExpediteur(event: any): Promise<void> | void {
  if (!surMobile()) return terminerSeul(event);
  return gererOnMessageFromChanged(event);
}

export function atlasSignatureMobileDestinataires(event: any): Promise<void> | void {
  if (!surMobile()) return terminerSeul(event);
  return gererOnMessageRecipientsChanged(event);
}

(globalThis as any).atlasSignatureMobile = atlasSignatureMobile;
(globalThis as any).atlasSignatureMobileDestinataires = atlasSignatureMobileDestinataires;
(globalThis as any).atlasSignatureMobileExpediteur = atlasSignatureMobileExpediteur;
try {
  const Office = (globalThis as any).Office;
  const associer = () => {
    Office.actions.associate('atlasSignatureMobile', atlasSignatureMobile);
    Office.actions.associate('atlasSignatureMobileExpediteur', atlasSignatureMobileExpediteur);
    Office.actions.associate('atlasSignatureMobileDestinataires', atlasSignatureMobileDestinataires);
  };
  if (Office?.actions?.associate) associer();
  else Office?.onReady?.(() => { try { associer(); } catch { /* rien à faire */ } });
} catch (e) {
  console.warn('[ATLAS signature mobile] Office.actions.associate indisponible :', e);
}
