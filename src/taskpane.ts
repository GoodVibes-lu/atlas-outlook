/**
 * taskpane.ts · Le volet ATLAS dans Outlook (refonte du 12/12/2026, maquette validée par Charles :
 * .claude/apercus/outlook/complement-v1.html).
 *
 * Plus d'onglets : le volet montre UN écran selon ce qui est ouvert dans Outlook.
 *   un mail → ecran/mail.ts · aucun mail, ou la pastille « N à traiter » → ecran/journee.ts ·
 *   plusieurs mails → ecran/selection.ts · rédaction → ecran/ecrire.ts · rendez-vous → reunion-point.ts.
 * Adresses : ?mode=read|compose, ?tab=link|info|create|reunion|tableau|settings (menus du manifeste),
 * ?surface=mobile. Aucun appel IA à l'ouverture.
 */
import { EcranMail, mailOuvert, type Coque } from './ecran/mail';
import { lireElementReunion } from './api/reunion';
import { fetchJournee, journeeMemorisee } from './api/agent';
import { isMobile } from './api/platform';
import { initRoamingStorage } from './api/roaming-storage';
import { purgeLegacySecrets, prechaufferConnexion } from './api/worker';
import { attenteHtml, erreurHtml } from './ecran/dom';
import { icon } from './ui/icons';
import { humanError } from './api/net';
import type { AddinMode } from './types';
import './ecran/ecran.css';

interface Ecran { destroy: () => void; rafraichir?: () => void | Promise<void>; nom?: string; ouvrir?: (cle: string) => Promise<void> }

let ecran: Ecran | null = null;
let vue: 'mail' | 'journee' | 'selection' | 'ecrire' | 'reunion' | 'reglages' = 'journee';
/** Numéro de navigation : un écran chargé trop tard ne remplace jamais le suivant. */
let tour = 0;

// ── Message court ──

export function showToast(message: string, type: 'success' | 'error' | 'info' = 'info'): void {
  document.querySelectorAll('.toast').forEach(el => el.remove());
  const toast = document.createElement('div');
  toast.className = `toast toast-${type}`;
  toast.setAttribute('role', type === 'error' ? 'alert' : 'status');
  // Jamais de texte technique brut ni d'identifiant.
  const text = String(message || '')
    .replace(/\s*[([]?\b(?:rec|fld|tbl)(?=[a-z]{0,13}[A-Z0-9])[A-Za-z0-9]{14}\b[)\]]?/g, '') // jamais d'identifiant technique
    .replace(/[☀-➿\u{1F300}-\u{1FAFF}️‍✓✔✗⏰⏳]/gu, '')
    .replace(/\s{2,}/g, ' ').replace(/^[\s:·-]+|[\s:·-]+$/g, '').trim();
  toast.innerHTML = `${icon(type === 'success' ? 'check-circle' : type === 'error' ? 'alert' : 'info', 16)}<span></span>`;
  toast.querySelector('span')!.textContent = /load failed|failed to fetch|typeerror|networkerror/i.test(text) ? humanError(new Error(text)) : text;
  document.body.appendChild(toast);
  setTimeout(() => toast.remove(), type === 'error' ? 6000 : 3500);
}

/**
 * Message d'un geste dont le résultat vient d'être dessiné sur place : un succès n'y ajoute rien (il couvrait
 * le bas du volet avec « Action faite ») ; une erreur ou une information reste affichée.
 */
export function infoVolet(message: string, type: 'success' | 'error' | 'info' = 'info'): void {
  if (type !== 'success') showToast(message, type);
}

function getUserName(): string {
  let profileName = '';
  try { profileName = Office.context?.mailbox?.userProfile?.displayName || ''; } catch { /* hors Outlook */ }
  return localStorage.getItem('atlas_addin_user_name') || profileName || 'Utilisateur';
}

function getUrlParams(): { mode: AddinMode; tab: string | null } {
  const params = new URLSearchParams(window.location.search);
  return { mode: (params.get('mode') as AddinMode) || 'read', tab: params.get('tab') };
}

/** Pas de rédaction sur mobile : lecture seule quoi qu'il arrive. */
const enRedaction = () => getUrlParams().mode === 'compose' && !isMobile();

const coque: Coque = {
  get userName() { return getUserName(); },
  jour: () => void afficher('journee'),
  tableau: (seance) => ouvrirTableau(!!seance),
  reglages: () => void afficher('reglages'),
  bug: (nom) => void import('./components/signaler-bug').then(m => m.ouvrirSignalerBug({ ecran: nom, mode: enRedaction() ? 'Rédaction' : 'Lecture', onInfo: showToast })),
};

// ── Coque : une ligne de tête, un écran ──

function monterCoque(): void {
  const app = document.getElementById('app')!;
  document.body.classList.toggle('is-mobile', isMobile());
  applyOfficeTheme();
  if (app.querySelector('#ecran')) return;
  app.className = 'v';
  app.innerHTML = `<header class="h"><img src="assets/icon-64.png" alt="" width="26" height="26"><strong>ATLAS</strong><button type="button" class="jr" id="pastille" hidden></button></header>
    <main id="ecran" class="ecran"></main>`;
  app.querySelector('#pastille')!.addEventListener('click', () => void (vue === 'mail' || vue === 'reunion' ? afficher('journee') : renderApp()));
}

/** Pastille : « N à traiter » sur un mail, « ‹ Ce mail » pour y revenir ; absente ailleurs. */
async function majPastille(): Promise<void> {
  const b = document.querySelector<HTMLButtonElement>('#pastille');
  if (!b) return;
  if (enRedaction()) { b.hidden = vue !== 'reglages'; b.textContent = '‹ Retour'; return; }
  if (vue === 'journee' || vue === 'reglages') {
    b.hidden = vue === 'journee' && !mailOuvert();
    b.textContent = mailOuvert() ? '‹ Ce mail' : '‹ Ma journée';
    return;
  }
  if (vue === 'selection') { b.hidden = true; return; }
  const dire = (n: number) => { b.textContent = n ? `${n} à traiter` : 'Ma journée'; b.hidden = false; };
  dire(journeeMemorisee()?.aTraiter || 0);
  const k = tour;
  const j = await fetchJournee().catch(() => null);
  if (j && k === tour) dire(j.aTraiter);
}

async function afficher(v: typeof vue, choisis: Array<{ itemId: string }> = []): Promise<void> {
  const k = ++tour;
  ecran?.destroy();
  ecran = null;
  vue = v;
  const host = document.getElementById('ecran')!;
  void majPastille();
  if (v === 'mail') {
    const item = mailOuvert();
    if (item) { host.innerHTML = ''; ecran = new EcranMail(host, item, coque); return; }
    vue = v = 'journee';
  }
  host.innerHTML = `<div class="s">${attenteHtml('Chargement')}</div>`;
  try {
    const e = await charger(v, host, choisis, () => k === tour);
    if (k !== tour) { e?.destroy(); return; }
    ecran = e;
  } catch (e) {
    if (k === tour) host.innerHTML = `<div class="s">${erreurHtml(humanError(e))}</div>`;
  }
}

async function charger(v: typeof vue, host: HTMLElement, choisis: Array<{ itemId: string }>, actuel: () => boolean): Promise<Ecran | null> {
  const page = () => { host.innerHTML = '<div class="s panneau"></div>'; return host.firstElementChild as HTMLElement; };
  switch (v) {
    case 'journee': { const { EcranJournee } = await import('./ecran/journee'); return actuel() ? new EcranJournee(host, coque) : null; }
    case 'selection': { const { EcranSelection } = await import('./ecran/selection'); return actuel() ? new EcranSelection(host, choisis) : null; }
    case 'ecrire': { const { EcranEcrire } = await import('./ecran/ecrire'); return actuel() ? new EcranEcrire(host, coque) : null; }
    case 'reunion': { const { ReunionPointPanel } = await import('./components/reunion-point'); return actuel() ? new ReunionPointPanel(page()) : null; }
    case 'reglages': { const { SettingsPanel } = await import('./components/settings'); return actuel() ? new SettingsPanel(page(), () => void renderApp()) : null; }
  }
  return null;
}

// Menus du ruban et clic droit (manifeste) : l'écran demandé s'ouvre sur le mail.
const TABS: Record<string, string> = { link: 'projet', info: 'fiche-projet', create: 'creer', ia: 'tri', reply: 'reponse' };
let tabVu = false;

/** Choisit l'écran d'après ce qu'Outlook montre. */
async function renderApp(): Promise<void> {
  monterCoque();
  if (enRedaction()) { await afficher('ecrire'); return; }
  const { tab } = getUrlParams();
  const premiere = !tabVu;
  tabVu = true;
  if (premiere && tab === 'settings') { await afficher('reglages'); return; }
  if (!isMobile()) {
    const { mailsChoisis } = await import('./ecran/selection');
    const k = tour;
    const choisis = await mailsChoisis();
    if (k !== tour) return;
    if (choisis.length > 1) { await afficher('selection', choisis); return; }
  }
  if (lireElementReunion()) { await afficher('reunion'); return; }
  await afficher(mailOuvert() ? 'mail' : 'journee');
  if (premiere && tab && TABS[tab]) await ecran?.ouvrir?.(TABS[tab]);
}

/**
 * Après toute écriture réussie (api/worker.ts) : mémoires déjà vidées par leurs modules, ce qui est
 * affiché est relu. Tableau affiché : relu au retour.
 */
window.addEventListener('atlas:mail-modifie', () => {
  if (enTableau) { mailChange = true; return; }
  void majPastille();
  void ecran?.rafraichir?.();
});

/** « Lier » demandé par un panneau métier (fiche projet) : l'écran du projet s'ouvre. */
window.addEventListener('atlas:ouvrir', (e) => void ecran?.ouvrir?.(String((e as CustomEvent).detail || '')));

/**
 * Thème : suit le thème d'Outlook quand Office.js le donne (fond du corps sombre ⇒ sombre), sinon
 * la préférence du système (CSS prefers-color-scheme).
 */
function applyOfficeTheme(): void {
  try {
    const bg = (Office.context as any)?.officeTheme?.bodyBackgroundColor as string | undefined;
    const m = bg && /^#?([0-9a-f]{6})$/i.exec(bg.trim());
    if (!m) return;
    const n = parseInt(m[1], 16);
    const lum = (0.2126 * ((n >> 16) & 255) + 0.7152 * ((n >> 8) & 255) + 0.0722 * (n & 255)) / 255;
    document.documentElement.setAttribute('data-theme', lum < 0.5 ? 'dark' : 'light');
  } catch { /* hors Outlook : préférence du système */ }
}

// ── Mode « Tableau de bord » du volet ──

/** Vrai tant que le volet montre le tableau de bord (l'écran du mail est caché). */
let enTableau = false;
/** Le mail a changé, ou une action a été faite, pendant que le tableau était affiché : redessiné au retour. */
let mailChange = false;

function ouvrirTableau(seance = false): void {
  enTableau = true;
  void import('./tableau-volet')
    .then(m => m.afficherTableauVolet({ onRetour: revenirAuMail, onInfo: showToast, seance }))
    .catch(e => { enTableau = false; showToast(humanError(e), 'error'); });
}

function revenirAuMail(): void {
  enTableau = false;
  void import('./tableau-volet').then(m => m.masquerTableauVolet());
  if (mailChange) { mailChange = false; void renderApp(); }
}

window.addEventListener('atlas:tableau', (e) => ouvrirTableau(!!(e as CustomEvent).detail?.seance));

// ── Démarrage ──

/** Volet épinglé : Outlook prévient à chaque changement de mail ou de sélection. */
function suivreOutlook(): void {
  let minuterie: number | undefined;
  const change = () => {
    if (enTableau) { mailChange = true; return; }
    // Un seul dessin quand Outlook envoie les deux événements à la suite.
    window.clearTimeout(minuterie);
    minuterie = window.setTimeout(() => void renderApp(), 60);
  };
  for (const ev of ['ItemChanged', 'SelectedItemsChanged']) {
    const type = (Office.EventType as any)?.[ev];
    if (!type) continue;
    try { Office.context.mailbox.addHandlerAsync(type, change); }
    catch (e) { console.warn(`[ATLAS] ${ev} indisponible :`, e); }
  }
}

Office.onReady(async (info) => {
  if (info.host === Office.HostType.Outlook) {
    // Connexion lancée tout de suite, en parallèle du premier rendu ; anciens secrets effacés du poste.
    prechaufferConnexion();
    await initRoamingStorage();
    void renderApp();
    // Commande « Tableau de bord » du ruban : volet ouvert directement sur le tableau.
    if (getUrlParams().tab === 'tableau' && !isMobile()) ouvrirTableau();
    if (!enRedaction()) suivreOutlook();
  } else {
    await purgeLegacySecrets();
    void renderApp();
  }
});
