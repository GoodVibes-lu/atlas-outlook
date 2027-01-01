/**
 * signature-office.ts · Pose de la signature GOOD VIBES servie par ATLAS (prototype phase 1, 19/12/2026).
 * Remplace Exclaimer. Gestionnaire des événements `OnNewMessageCompose` et `OnNewAppointmentOrganizer`
 * (manifest.xml), appelé par commands.ts (navigateur : Outlook Web, nouvel Outlook, Mac) et launch-event.ts
 * (Outlook classique Windows).
 *
 * Règle d'or (NF1, leçon du 28/11/2026) : la signature n'empêche JAMAIS d'écrire ni d'envoyer.
 *   1. Pose immédiate de la dernière signature en cache pour cette boîte et ce type de message, sinon de
 *      la signature fixe de secours (texte seul, sans image). L'employé n'attend jamais le réseau.
 *   2. Demande de la signature à jour au worker (GET /api/plugin/signature, 1,5 s au plus). Si sa version
 *      diffère, elle remplace la première et le cache est mis à jour.
 *   3. `event.completed()` dans tous les cas, au plus tard après BUDGET_MS.
 * La signature Outlook propre au poste est désactivée (disableClientSignatureAsync) pour éviter les doublons ;
 * si Outlook l'a déjà écrite dans le message (classique Windows, brouillon rouvert puis Signature du ruban),
 * elle est retirée du corps une fois la bonne posée (retirerSignatureOutlook, src/utils/signature-outlook.ts).
 * Rien n'est à saisir par l'employé (F24) : la signature vient d'ATLAS (elle reste dans le corps du message,
 * donc techniquement effaçable à la main, comme toute signature Outlook) ; seule exception, la variante d'une boîte partagée
 * (« marque » ou « marque + nom »), choisie pour un message par choisirVarianteBoite.
 */
/**
 * Le chargeur est INJECTÉ par chaque runtime : commands.ts passe workerRequest (navigateur, MSAL) ;
 * launch-event.ts (JS pur de l'Outlook classique Windows, où vit aussi le contrôle avant envoi) passe un
 * chargeur léger par OfficeRuntime.auth. Aucun import du client worker ici, pour ne jamais alourdir ni
 * casser le runtime de Smart Alerts. Sans chargeur : cache ou secours seulement.
 */
import { debutDuFil, debutDuFilTexte, estSignatureAtlas, signatureOutlook } from './signature-outlook';

export type TypeMessage = 'nouveau' | 'reponse';
export type VarianteBoite = 'marque' | 'marque+nom';

interface SignatureCache { html: string; texte?: string; version: string; ts: number }
export interface ReponseWorker { html: string; texte?: string; version: string; campagne: string | null; ttl: number }
export type ChargeurSignature = (requete: string, delaiMs: number) => Promise<ReponseWorker | null>;

let chargeur: ChargeurSignature | null = null;
/** `delais` : le téléphone attend plus longtemps (60 s permises par Outlook mobile, la signature en cache est déjà posée). */
export function setChargeurSignature(c: ChargeurSignature | null, delais?: { workerMs: number; budgetMs: number }): void {
  chargeur = c;
  if (delais) { DELAI_WORKER_MS = delais.workerMs; BUDGET_MS = delais.budgetMs; }
}

let BUDGET_MS = 4000;
/** Au-delà, une signature en cache n'est plus resservie hors ligne (personne partie, boîte retirée…) : secours. */
const AGE_MAX_CACHE_MS = 7 * 86_400_000;
let DELAI_WORKER_MS = 1500;
const PREFIXE_CACHE = 'atlas-signature:v1:';

// ── Stockage : OfficeRuntime.storage (partagé entre runtimes, seul disponible en JS pur sous Windows), sinon localStorage.

function stockage(): { get(k: string): Promise<string | null>; set(k: string, v: string): Promise<void> } {
  const rt = (globalThis as any).OfficeRuntime?.storage;
  if (rt?.getItem) return { get: (k) => rt.getItem(k), set: (k, v) => rt.setItem(k, v) };
  return {
    get: async (k) => { try { return globalThis.localStorage?.getItem(k) ?? null; } catch { return null; } },
    set: async (k, v) => { try { globalThis.localStorage?.setItem(k, v); } catch { /* stockage plein ou interdit */ } },
  };
}

export function cleCache(boite: string, type: TypeMessage, variante?: VarianteBoite): string {
  return `${PREFIXE_CACHE}${boite.trim().toLowerCase()}:${type}${variante ? `:${variante}` : ''}`;
}

async function lireCache(cle: string): Promise<SignatureCache | null> {
  try {
    const brut = await stockage().get(cle);
    const c = brut ? JSON.parse(brut) : null;
    return c && typeof c.html === 'string' && c.html ? c : null;
  } catch { return null; }
}

async function ecrireCache(cle: string, c: SignatureCache): Promise<void> {
  try { await stockage().set(cle, JSON.stringify(c)); } catch { /* jamais bloquant */ }
}

// ── Secours (même texte que signatureSecours de src/utils/signature-mail.ts : à garder alignés).

const echapper = (s: string) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

export function signatureSecours(nomAffiche: string): string {
  const A = 'font-family:Arial,Helvetica,sans-serif;';
  const nom = nomAffiche.trim() ? `<b style="color:#141414;">${echapper(nomAffiche.trim())}</b><br>` : '';
  return '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="510" style="border-collapse:collapse;width:510px;">'
    + `<tr><td style="${A}font-size:12px;line-height:18px;color:#6B6B6B;">${nom}`
    + '<b style="color:#141414;">GOOD VIBES</b> events &amp; communications<br>49, Boulevard Royal, L-2449 Luxembourg · '
    + '<a href="https://vibes.lu" style="color:#141414;text-decoration:none;">vibes.lu</a></td></tr></table>'
    // Repère du filet Exchange (REPERE_ATLAS de src/utils/signature-mail.ts : à garder alignés).
    + '<span style="display:none;mso-hide:all;font-size:0;line-height:0;max-height:0;overflow:hidden;opacity:0;color:transparent;">gvsigatlas</span>';
}

/** Version texte brut du secours (message écrit en texte brut). */
export function signatureSecoursTexte(nomAffiche: string): string {
  return `-- \n${nomAffiche.trim() ? `${nomAffiche.trim()}\n` : ''}GOOD VIBES events & communications\n49, Boulevard Royal, L-2449 Luxembourg · vibes.lu`;
}

// ── Office.js, en promesses bornées ──────────────────────────────────────────────────────────────

function appel<T>(fn: (cb: (r: any) => void) => void, delai = 1500): Promise<T | null> {
  return new Promise((ok) => {
    const t = setTimeout(() => ok(null), delai);
    try {
      fn((r: any) => { clearTimeout(t); ok(r && r.status === 'succeeded' ? (r.value as T) : null); });
    } catch { clearTimeout(t); ok(null); }
  });
}

/** Appel Office.js qui ne renvoie rien : vrai seulement s'il a réussi (borné dans le temps). */
function reussi(fn: (cb: (r: any) => void) => void, delai = 1500): Promise<boolean> {
  return new Promise((ok) => {
    const t = setTimeout(() => ok(false), delai);
    try { fn((r: any) => { clearTimeout(t); ok(!!r && r.status === 'succeeded'); }); } catch { clearTimeout(t); ok(false); }
  });
}

async function typeDuMessage(item: any): Promise<TypeMessage> {
  if (typeof item?.getComposeTypeAsync !== 'function') return 'nouveau';
  const v = await appel<{ composeType?: string }>((cb) => item.getComposeTypeAsync(cb));
  return v?.composeType === 'reply' || v?.composeType === 'forward' ? 'reponse' : 'nouveau';
}

async function boiteExpeditrice(item: any, moi: string): Promise<string> {
  if (typeof item?.from?.getAsync !== 'function') return moi;
  const v = await appel<{ emailAddress?: string }>((cb) => item.from.getAsync(cb));
  return String(v?.emailAddress || moi).trim().toLowerCase();
}

type FormatCorps = 'html' | 'texte';

/** Format du message en cours : un message en texte brut refuse une signature HTML (rien ne serait posé). */
async function formatDuCorps(item: any): Promise<FormatCorps> {
  if (typeof item?.body?.getTypeAsync !== 'function') return 'html';
  const v = await appel<string>((cb) => item.body.getTypeAsync(cb));
  return String(v || '').toLowerCase() === 'text' ? 'texte' : 'html';
}

function poser(item: any, sig: { html: string; texte?: string }, format: FormatCorps): Promise<boolean> {
  if (typeof item?.body?.setSignatureAsync !== 'function') return Promise.resolve(false);
  const Office = (globalThis as any).Office;
  const texte = format === 'texte';
  if (texte && !sig.texte) return Promise.resolve(false);
  const coercion = texte ? (Office?.CoercionType?.Text ?? 'text') : (Office?.CoercionType?.Html ?? 'html');
  return reussi((cb) => item.body.setSignatureAsync(texte ? sig.texte : sig.html, { coercionType: coercion }, cb));
}

/**
 * En-tête X-GV-Signature: atlas (Mailbox 1.8, ordinateur) : exception du filet Exchange, qui ne signe donc pas
 * une seconde fois un message déjà signé ici. Sur mobile (API absente), le repère caché de la signature suffit.
 */
function marquerEntete(item: any): Promise<boolean> {
  if (typeof item?.internetHeaders?.setAsync !== 'function') return Promise.resolve(false);
  return reussi((cb) => item.internetHeaders.setAsync({ 'X-GV-Signature': 'atlas' }, cb));
}

/** Destinataires À + Cc (adresses), triés : envoyés au worker pour le public et les lignes propres au message. */
async function destinataires(item: any): Promise<string[]> {
  const lire = async (champ: any) => (typeof champ?.getAsync === 'function'
    ? (await appel<Array<{ emailAddress?: string }>>((cb) => champ.getAsync(cb))) || [] : []);
  const [a, cc] = await Promise.all([lire(item?.to), lire(item?.cc)]);
  return [...new Set([...a, ...cc].map((r) => String(r?.emailAddress || '').trim().toLowerCase()).filter((x) => x.includes('@')))].sort().slice(0, 20);
}

async function desactiverSignatureOutlook(item: any): Promise<void> {
  if (typeof item?.disableClientSignatureAsync === 'function') await appel((cb) => item.disableClientSignatureAsync(cb));
}

/**
 * Retire la signature automatique d'Outlook restée dans le corps (Outlook classique : signet _MailAutoSig écrit
 * avant que le complément ne la coupe). Conditions, toutes requises, car body.setAsync réécrit TOUT le corps :
 *   - NOUVEAU message seulement : une réponse ou un transfert n'est jamais réécrit (ancien mail cité intouchable) ;
 *   - à l'ouverture seulement (première pose, quelques dixièmes de seconde), jamais après la réponse du worker :
 *     la personne n'a pas encore écrit, rien ne peut être perdu ;
 *   - notre signature vient d'être posée avec succès et se trouve bien dans la partie écrite.
 */
async function retirerSignatureOutlook(item: any): Promise<boolean> {
  if (typeof item?.body?.getAsync !== 'function' || typeof item?.body?.setAsync !== 'function') return false;
  const coercion = (globalThis as any).Office?.CoercionType?.Html ?? 'html';
  const html = await appel<string>((cb) => item.body.getAsync(coercion, cb));
  if (!html) return false;
  const s = signatureOutlook(html, { reponse: false });
  if (!s) return false;
  const sans = html.slice(0, s.debut) + html.slice(s.fin);
  const fil = debutDuFil(sans, { prudent: true });
  const ecrit = fil >= 0 ? sans.slice(0, fil) : sans;
  if (fil >= 0 || !estSignatureAtlas(ecrit)) return false;
  return reussi((cb) => item.body.setAsync(sans, { coercionType: coercion }, cb));
}

// ── Gestionnaire ─────────────────────────────────────────────────────────────────────────────────

/** Variante choisie pour le message en cours d'écriture depuis une boîte partagée (null = défaut de la boîte). */
let varianteChoisie: VarianteBoite | null = null;

/**
 * `actif()` devient faux dès que l'événement est terminé (budget dépassé) ou qu'un nouvel événement a pris le
 * relais (changement d'expéditeur) : plus aucune écriture dans le message après ce point.
 */
async function poserSignature(variante: VarianteBoite | null, actif: () => boolean = () => true): Promise<{ partagee: boolean } | void> {
  const Office = (globalThis as any).Office;
  const item = Office?.context?.mailbox?.item;
  if (!item) return;
  const profil = Office.context.mailbox.userProfile || {};
  const moi = String(profil.emailAddress || '').trim().toLowerCase();
  const [type, boite, format, dest] = await Promise.all([typeDuMessage(item), boiteExpeditrice(item, moi), formatDuCorps(item), destinataires(item)]);
  const partagee = !!boite && boite !== moi;
  const cle = cleCache(boite || moi, type, partagee && variante ? variante : undefined);

  // 1. Immédiat : cache récent (et dans le bon format), sinon secours.
  const lu = await lireCache(cle);
  const enCache = lu && Date.now() - (lu.ts || 0) < AGE_MAX_CACHE_MS && (format === 'html' || lu.texte) ? lu : null;
  if (!actif()) return;
  await desactiverSignatureOutlook(item);
  const nom = partagee ? '' : String(profil.displayName || '');
  if (!actif()) return;
  const posee = await poser(item, enCache || { html: signatureSecours(nom), texte: signatureSecoursTexte(nom) }, format);
  if (posee) await marquerEntete(item);
  if (posee && format === 'html' && type === 'nouveau' && actif()) await retirerSignatureOutlook(item);

  // 2. À jour, si le worker répond à temps.
  const q = new URLSearchParams({ type });
  // Toujours l'adresse d'envoi : sur un téléphone où good@ est un compte à part, userProfile EST good@ (partagee
  // faux) alors que le jeton est celui de la personne ; le worker tranche (boîte connue ou la personne elle-même).
  if (boite) { q.set('boite', boite); if (partagee && variante) q.set('variante', variante); }
  if (dest.length) q.set('dest', dest.join(','));
  if (!chargeur) return { partagee };
  try {
    const r = await chargeur(`signature?${q.toString()}`, DELAI_WORKER_MS);
    if (r?.html) {
      if (actif() && (r.version === enCache?.version || await poser(item, r, format))) posees.set(item, { version: r.version, dest: dest.join(',') });
      // Le cache garde la version sans destinataire (ouverture suivante) : celle-ci peut porter une ligne propre au message.
      if (!dest.length) await ecrireCache(cle, { html: r.html, texte: r.texte, version: r.version, ts: Date.now() });
    }
  } catch {
    // Réseau, jeton ou worker indisponible : la signature en cache (ou de secours) reste. Rien à signaler à l'employé.
  }
  return { partagee };
}

/** Dernière signature du worker posée dans chaque message ouvert (pour ne pas reposer la même). */
const posees = new WeakMap<object, { version?: string; dest: string }>();

/**
 * OnMessageRecipientsChanged (Mailbox 1.8 ; téléphone 4.2425 et plus) : un destinataire ajouté ou retiré peut changer la
 * signature (client : son projet ; fournisseur : sans bandeau ; campagne ciblée). Seulement si le worker répond,
 * jamais de secours ici : la signature déjà posée reste au moindre souci. Ne lève jamais.
 */
export async function gererOnMessageRecipientsChanged(event: any): Promise<void> {
  const moi = generation;
  let fini = false;
  const terminer = () => { if (fini) return; fini = true; try { event?.completed?.(); } catch { /* déjà terminé */ } };
  const garde = setTimeout(terminer, BUDGET_MS);
  try {
    const Office = (globalThis as any).Office;
    const item = Office?.context?.mailbox?.item;
    if (!item || !chargeur) return;
    const profil = Office.context.mailbox.userProfile || {};
    const moiAdr = String(profil.emailAddress || '').trim().toLowerCase();
    const [type, boite, format, dest] = await Promise.all([typeDuMessage(item), boiteExpeditrice(item, moiAdr), formatDuCorps(item), destinataires(item)]);
    const deja = posees.get(item);
    if (deja && deja.dest === dest.join(',')) return;
    const q = new URLSearchParams({ type });
    if (boite) { q.set('boite', boite); if (boite !== moiAdr && varianteChoisie) q.set('variante', varianteChoisie); }
    if (dest.length) q.set('dest', dest.join(','));
    const r = await chargeur(`signature?${q.toString()}`, DELAI_WORKER_MS);
    const actif = () => !fini && generation === moi;
    if (r?.html && actif()) {
      if (r.version === deja?.version || await poser(item, r, format)) posees.set(item, { version: r.version, dest: dest.join(',') });
    }
  } catch { /* la signature posée reste */ } finally { clearTimeout(garde); terminer(); }
}

/** OnNewMessageCompose / OnNewAppointmentOrganizer : ne lève jamais, termine toujours l'événement. */
let generation = 0;

export async function gererOnNewMessageCompose(event: any): Promise<void> {
  varianteChoisie = null;
  const moi = ++generation;
  let fini = false;
  const terminer = () => { if (fini) return; fini = true; try { event?.completed?.(); } catch { /* déjà terminé */ } };
  const garde = setTimeout(terminer, BUDGET_MS);
  try { await poserSignature(null, () => !fini && generation === moi); } catch { /* jamais bloquant */ } finally { clearTimeout(garde); terminer(); }
}

/**
 * OnMessageFromChanged (Mailbox 1.13) : la personne change l'expéditeur (sa propre adresse ↔ good@, hello@floww…)
 * après avoir ouvert le message. La signature suit : celle de la nouvelle adresse remplace l'ancienne.
 */
export const gererOnMessageFromChanged = gererOnNewMessageCompose;

/**
 * À l'envoi (OnMessageSend, avant les contrôles d'ATLAS) : la signature est-elle toujours dans le texte écrit ?
 * Effacée à la main, ou message ouvert sans que l'événement de pose ait tourné (brouillon rouvert) : elle est
 * remise, sans rien demander (tout le monde a la même signature, F24). Jamais bloquant : au moindre souci,
 * le message part tel quel (le filet Exchange signera alors côté serveur).
 */
export async function assurerSignatureAvantEnvoi(budgetMs = 1200): Promise<'presente' | 'remise' | 'impossible'> {
  const limite = Date.now() + budgetMs;
  const reste = () => Math.max(100, limite - Date.now());
  try {
    const Office = (globalThis as any).Office;
    const item = Office?.context?.mailbox?.item;
    if (!item?.body?.getAsync) return 'impossible';
    const format = await formatDuCorps(item);
    const coercion = format === 'texte' ? (Office?.CoercionType?.Text ?? 'text') : (Office?.CoercionType?.Html ?? 'html');
    const corps = await appel<string>((cb) => item.body.getAsync(coercion, cb), reste());
    if (corps == null) return 'impossible';
    const profil = Office.context.mailbox.userProfile || {};
    const moi = String(profil.emailAddress || '').trim().toLowerCase();
    const [type, boite] = await Promise.all([typeDuMessage(item), boiteExpeditrice(item, moi)]);
    const partagee = !!boite && boite !== moi;
    const cle = cleCache(boite || moi, type, partagee && varianteChoisie ? varianteChoisie : undefined);
    const lu = await lireCache(cle);
    const nom = partagee ? '' : String(profil.displayName || '');
    let sig: { html: string; texte?: string } | null = lu && Date.now() - (lu.ts || 0) < AGE_MAX_CACHE_MS && (format === 'html' || lu.texte) ? lu : null;
    // Pas de signature en cache (rédaction jamais signée) : la complète du worker plutôt que le secours, si elle arrive à temps.
    if (!sig && chargeur) {
      const q = new URLSearchParams({ type });
      if (boite) { q.set('boite', boite); if (partagee && varianteChoisie) q.set('variante', varianteChoisie); }
      const r = await chargeur(`signature?${q.toString()}`, Math.min(2500, reste())).catch(() => null);
      if (r?.html) { sig = r; await ecrireCache(cle, { html: r.html, texte: r.texte, version: r.version, ts: Date.now() }); }
    }
    sig ??= { html: signatureSecours(nom), texte: signatureSecoursTexte(nom) };
    if (format === 'html') {
      const fil = debutDuFil(corps, { prudent: true });
      if (estSignatureAtlas(fil >= 0 ? corps.slice(0, fil) : corps)) { await marquerEntete(item); return 'presente'; }
    } else {
      const fil = debutDuFilTexte(corps);
      const ecrit = fil >= 0 ? corps.slice(0, fil) : corps;
      if (/GOOD VIBES|floww/i.test(ecrit)) { await marquerEntete(item); return 'presente'; }
    }
    await desactiverSignatureOutlook(item);
    if (!(await poser(item, sig, format))) return 'impossible';
    await marquerEntete(item);
    return 'remise';
  } catch {
    return 'impossible';
  }
}

/** Depuis le volet du complément : basculer la signature d'une boîte partagée pour ce message. */
export async function choisirVarianteBoite(variante: VarianteBoite): Promise<{ partagee: boolean } | null> {
  varianteChoisie = variante;
  try { return (await poserSignature(varianteChoisie)) || null; } catch { return null; /* jamais bloquant */ }
}

/** Bandeau d'information discret sur le message en cours (jamais bloquant). */
function informer(message: string): void {
  try {
    const item = (globalThis as any).Office?.context?.mailbox?.item;
    const type = (globalThis as any).Office?.MailboxEnums?.ItemNotificationMessageType?.InformationalMessage ?? 'informationalMessage';
    item?.notificationMessages?.replaceAsync?.('atlasSignature', { type, message: message.slice(0, 150), icon: 'icon16', persistent: false });
  } catch { /* indisponible : rien à dire */ }
}

/**
 * Boutons « Signature › Marque seule / Avec mon nom » du ruban d'écriture (manifest.xml, ExecuteFunction).
 * Une boîte partagée seulement : depuis sa propre adresse, la signature porte déjà le nom de la personne.
 */
function commandeVariante(variante: VarianteBoite) {
  return async (event: any): Promise<void> => {
    let fini = false;
    const terminer = () => { if (fini) return; fini = true; try { event?.completed?.(); } catch { /* déjà terminé */ } };
    const garde = setTimeout(terminer, BUDGET_MS);
    try {
      const r = await choisirVarianteBoite(variante);
      if (r && !r.partagee) informer('Ce message part de ta propre adresse : ta signature porte déjà ton nom.');
      else if (r) informer(variante === 'marque' ? 'Signature de la boîte, sans ton nom, pour ce message.' : 'Signature de la boîte, avec ton nom, pour ce message.');
    } finally { clearTimeout(garde); terminer(); }
  };
}
export const atlasSignatureMarque = commandeVariante('marque');
export const atlasSignatureNom = commandeVariante('marque+nom');
