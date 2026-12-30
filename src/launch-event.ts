/**
 * launch-event.ts — Gestionnaire Smart Alerts (`OnMessageSend`, SendMode « SoftBlock ») pour le
 * RUNTIME JAVASCRIPT SEUL d'Outlook CLASSIQUE Windows (manifest.xml : `<Override type="javascript">`).
 *
 * Ce runtime n'a ni DOM, ni fenêtre, ni MSAL : seuls Office.js et le code pur sont disponibles. Les
 * contrôles sont donc LOCAUX (pièce jointe annoncée, destinataires, registre, « Cordialement »…),
 * sur le texte rédigé seul (fil cité et signature exclus, decisionEnvoi : « Envoyer quand même »),
 * les mêmes que le bouton manuel sans les données ATLAS. Le nouvel Outlook (Mac, Windows) et le
 * web chargent commands.html (runtime navigateur) : là, commands.ts enrichit avec les fiches ATLAS.
 *
 * Construit en un seul fichier IIFE `launch-event.js` par vite.config.ts (esbuild, sans import),
 * exigence d'Outlook classique. Jamais bloquant : erreur ou budget dépassé = envoi autorisé.
 */
import { gererOnMessageSend } from './utils/send-check-office';
import { gererOnMessageFromChanged, gererOnMessageRecipientsChanged, gererOnNewMessageCompose, setChargeurSignature, type ReponseWorker } from './utils/signature-office';

// Signature GOOD VIBES (prototype phase 1, 19/12/2026) : ici pas de MSAL, jeton SSO Office sans aucune
// fenêtre (allowSignInPrompt false). Échec, délai ou jeton refusé = la signature en cache ou de secours reste.
const WORKER_PLUGIN = 'https://worker.vibes.lu/api/plugin/';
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
});

function atlasOnMessageSend(event: any): Promise<void> {
  return gererOnMessageSend(event);
}

// Enregistrement au chargement (pas d'Office.onReady : le runtime JS seul appelle le gestionnaire
// par son nom dès que le fichier est évalué).
(globalThis as any).atlasOnMessageSend = atlasOnMessageSend;
(globalThis as any).atlasOnNewMessageCompose = gererOnNewMessageCompose;
(globalThis as any).atlasOnMessageFromChanged = gererOnMessageFromChanged;
(globalThis as any).atlasOnMessageRecipientsChanged = gererOnMessageRecipientsChanged;
try {
  Office.actions.associate('atlasOnMessageSend', atlasOnMessageSend);
  Office.actions.associate('atlasOnNewMessageCompose', gererOnNewMessageCompose);
  Office.actions.associate('atlasOnMessageFromChanged', gererOnMessageFromChanged);
  Office.actions.associate('atlasOnMessageRecipientsChanged', gererOnMessageRecipientsChanged);
} catch (e) {
  console.warn('[ATLAS launch-event] Office.actions.associate indisponible :', e);
}
