/**
 * agent-panel.ts — Panneau LECTURE « Agent » (phase 1.5 de l'agent d'inbox).
 *
 * Maquette : .claude/BACKLOG-AGENT-INBOX.md §7.
 *   En-tête (pile + catégorie) · résumé en une ligne · faits utiles · action principale +
 *   « Autre action ▾ » · Correspondant (fiche ATLAS) · Brouillon prêt (masqué sans brouillon) ·
 *   « Pourquoi cette proposition ? » (source / règle / catégorie).
 *
 * Règle d'or : AUCUN appel IA à l'ouverture d'un mail. L'état vient de
 * GET /api/plugin/agent/state (calculé une seule fois par l'agent serveur). S'il est « pending »,
 * on affiche « Analyse en cours » (le worker enfile alors le mail en priorité) et on relit à 5 s, 15 s, 30 s, puis bouton « Actualiser ». La ré-analyse
 * reste une action volontaire (onglet IA, bouton « Re-analyser »).
 *
 * Tant que l'état est en mode `blanc` (mode à blanc, phase 1.7), l'action principale et le menu
 * « Autre action » sont désactivés avec la mention « Agent en observation ».
 *
 * Phase 2 : mail d'un expéditeur inconnu (pile `a_filtrer`) → encart « Nouvel expéditeur » avec
 * Accepter / Refuser (POST /api/plugin/agent/expediteur, une fois pour toutes) ; section repliable
 * « Ce que l'agent a fait » (journal + Annuler), lue seulement quand on la déplie.
 *
 * Phase 3 / 4 (04/10/2026, tout à la demande, rien n'est notifié) : « Que faire de ce mail ? »
 * (3 cartes au plus, choix du projet si requis, « Fait » + Annuler, actions déjà faites en grisé),
 * « Plus tard » (mail reçu) ou « Relancer si pas de réponse » (mail envoyé), réunions
 * liées (liens ATLAS), brouillon prêt (intention + alertes du contrôle avant envoi), « Résumer le
 * fil », « Poser une question à ma boîte » : voir agent-outils.ts.
 *
 * Phase 5 (good@ et équipe) : pour un mail de good@ (membres autorisés), bloc « Équipe » (assigné
 * à / pris par, Je prends / Relâcher / Attribuer à…, avertissement de collision, commentaires
 * internes) : voir agent-equipe.ts. L'état est cherché dans toutes les boîtes visibles de la
 * personne (la sienne d'abord, puis good@) ; un mail de good@ garde ses actions métier sur good@.
 *
 * Phase 6 (à la demande) : encart « À savoir » (rebond / départ, absence avec date de retour,
 * candidature : `detections` de l'état), « Traduire » (FR / EN / DE / LB), « Modèles de réponse »
 * (texte à copier ; « Répondre avec ce texte » par displayReplyForm, Mailbox 1.0, hors mobile),
 * fiche mémoire du contact (la personne seule), pièces jointes lourdes → lien court.
 *
 * Mobile : une colonne, boutons larges, aucun survol, aucune fonction de rédaction ; seules des
 * API Mailbox ≤ 1.5 sont appelées sans garde (les autres passent par platform.ts). Les boutons
 * d'écriture (actions, rappels) restent disponibles : ils appellent le worker, pas Office.js.
 */

import { autresParticipants, contactDuMailLu, monAdresse, ouvrirReponse } from '../api/repondre';
import { fetchAgentState, fetchEmailSuggestions, decideExpediteur, fetchDetections, definirPreferenceTri, ciblePreference, type EmailActionSuggestion, type AgentPile } from '../api/agent';
import type { InboxMessageState, InboxEngagement } from '../api/inbox-agent.types';
import { renderJournal } from './agent-lists';
import { refreshJourneeBanner } from './journee-banner';
import { infoVolet, showToast } from '../taskpane';
import { getAllContacts, getAllTiers, getProjetsByClient, fetchContactArgoProfile } from '../api/airtable';
import { lireEtatAgent } from '../api/agent';
import { lireVueMail, fetchCorrespondant, vueMemorisee, memoriserVue, statutDuProjet, type VueMail, type FicheCorrespondant, type StatutProjetDuMail } from '../api/vue-mail';
import { AtlasError } from '../api/net';
import { isMac, isMobile, openExternal, supportsMailbox } from '../api/platform';
import { lienEcranAtlas } from '../api/worker';
import type { ActionProposee, ActionFaite } from '../api/inbox-actions.types';
import {
  renderActionsMetier, renderRappels, renderResumeFil, renderQuestion, lienReunion,
  renderTraduction, renderModeles, renderFicheContact, renderDetections, renderPiecesLourdes,
} from './agent-outils';
import { renderEquipe } from './agent-equipe';
import { boutonDeSuggestion, boutonSansCarte, CARTES_DE_L_ACTION, type BoutonAction, type Geste } from './action-mail';
import { archiverMail, ficheDeTri } from '../api/actions-mail';
import { annulerAction } from '../api/agent';
import { convertToRestId } from '../api/graph';
import { rangerDansDossierDuProjet, renderOffreRecue, renderClasserOutlook } from './agent-dossiers';
import { renderCartePret } from './carte-pret';
import { renderReponsePrete } from './reponse-prete';
import { renderBoiteZero, soirDeSemaine } from './boite-zero';
import { fetchTraites, type TraiteARanger } from '../api/tableau';
import { renderPlusActions, type ClePlus } from './agent-parite';
import { LIBELLES_URGENCE, niveauAgent } from '../api/urgence';
import { renderSecurite } from './agent-securite';
import { escapeHtml } from '../utils/html';
import { humanError } from '../api/net';
import { icon } from '../ui/icons';
import { MESSAGERIES_PUBLIQUES } from '../shared/domaines-publics';

type EtatAvecBrouillon = InboxMessageState;

/** Motif du brouillon préparé, en clair. */
const MOTIF_BROUILLON: Record<string, string> = {
  reponse: 'Réponse',
  'relance-engagement': 'Relance d\'une promesse échue',
  'relance-envoi': 'Relance d\'un envoi sans réponse',
};

/** Relectures espacées de l'état tant que l'agent analyse (puis bouton « Actualiser »). */
const PENDING_RETRY_DELAYS_MS = [5000, 15000, 30000];

const PILE_LABELS: Record<AgentPile, string> = {
  a_traiter: 'À traiter par toi',
  en_attente: 'En attente d\'une réponse',
  pour_info: 'Pour info',
  bruit: 'Bruit',
  a_filtrer: 'À filtrer',
  plus_tard: 'Plus tard',
};

const PILE_CLASSES: Record<AgentPile, string> = {
  a_traiter: 'pile-a-traiter',
  en_attente: 'pile-en-attente',
  pour_info: 'pile-pour-info',
  bruit: 'pile-bruit',
  a_filtrer: 'pile-a-filtrer',
  plus_tard: 'pile-pour-info',
};

/** Domaines de messagerie grand public : jamais rattachés à un client par le domaine (source unique d'ATLAS, copie générée ../shared/domaines-publics.ts). */
const GENERIC_DOMAINS: Set<string> = MESSAGERIES_PUBLIQUES;

/** Statuts de projet considérés comme clos (pour « N projets en cours »). */
const CLOSED_STATUS = /termin|factur|annul|archiv|perdu|refus|clos/i;


function humanize(code: string): string {
  const s = String(code || '').replace(/[_-]+/g, ' ').trim();
  return s ? s.charAt(0).toUpperCase() + s.slice(1) : '';
}

/** Date seule (AAAA-MM-JJ) affichée telle quelle ; horodatage UTC affiché à l'heure du Luxembourg. */
function formatDate(value: string | undefined): string {
  if (!value) return '';
  const d = new Date(value);
  if (Number.isNaN(d.getTime())) return value;
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    return d.toLocaleDateString('fr-FR', { timeZone: 'UTC', day: 'numeric', month: 'short' });
  }
  return d.toLocaleString('fr-FR', {
    timeZone: 'Europe/Luxembourg', day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit',
  });
}

/** 'fait' = promesse faite par la personne de la boîte ; 'recu' = promesse faite par le correspondant. */
function engagementLabel(sens: InboxEngagement['sens']): string {
  return sens === 'fait' ? 'Promis par toi' : 'Promis à toi';
}

interface CurrentItem {
  messageId: string;
  itemId: string;
  conversationId: string;
  subject: string;
  fromEmail: string;
  fromName: string;
  receivedAt: string;
  mailbox: string;
}

function readCurrentItem(): CurrentItem | null {
  try {
    const item = Office.context.mailbox?.item as any;
    if (!item) return null;
    return {
      messageId: String(item.internetMessageId || ''),
      itemId: String(item.itemId || ''),
      conversationId: String(item.conversationId || ''),
      subject: typeof item.subject === 'string' ? item.subject : '',
      fromEmail: String(item.from?.emailAddress || ''),
      fromName: String(item.from?.displayName || ''),
      receivedAt: item.dateTimeCreated ? new Date(item.dateTimeCreated).toISOString() : new Date().toISOString(),
      mailbox: String(Office.context.mailbox?.userProfile?.emailAddress || ''),
    };
  } catch {
    return null;
  }
}

export class AgentPanel {
  private root: HTMLElement;
  private navigate: (tabId: string) => void;
  private mobile = isMobile();
  private destroyed = false;
  private retryTimer: number | null = null;
  private tentatives = 0;
  private item: CurrentItem | null = null;
  private state: EtatAvecBrouillon | null = null;
  private suggestions: EmailActionSuggestion[] | null = null;
  /** Empreinte de l'état affiché (vue mémorisée) : la vue fraîche ne redessine que s'il a changé. */
  private signatureEtat = '';
  /** Lot 5 : réponse prête affichée (le bloc « Brouillon » de l'état est alors masqué) ; texte en cours d'édition = jamais redessiné. */
  private reponseAffichee = false;
  private reponseEnCours = false;
  /** Section du dernier clic, et celle qu'un rafraîchissement laisse telle quelle (son résultat vient d'y être dessiné). */
  private sectionDuGeste: HTMLElement | null = null;
  private sectionGardee: HTMLElement | null = null;
  /** Boîte du mail : celle que le worker a retrouvée (good@), sinon celle de la personne. */
  private boiteMail = '';
  /** Cartes réellement affichées ; null tant qu'elles ne sont pas lues. */
  private cartes: ActionProposee[] | null = null;
  private faites: ActionFaite[] = [];
  private cartesEnErreur = false;
  /** Action du parcours préparé à l'arrivée : proposée comme une carte, jamais à deux endroits. */
  private carteParcours: ActionProposee | null = null;
  private vue: VueMail | null = null;
  private signatureParite = '';

  constructor(root: HTMLElement, navigate: (tabId: string) => void) {
    this.root = root;
    this.navigate = navigate;
    this.item = readCurrentItem();
    this.renderShell();
    this.root.addEventListener('click', ev => { this.sectionDuGeste = (ev.target as HTMLElement)?.closest?.('section.agent-section') || null; }, true);
    // Lot 1 « vitesse » (09/10/2026) : dernière vue de ce mail affichée tout de suite (avant même la
    // connexion), puis UNE vue fraîche du worker (état, sécurité, projet, correspondant, traité) ;
    // les autres cartes partent en parallèle.
    this.chargerVue();
    this.renderOutils();
  }

  destroy(): void {
    this.destroyed = true;
    if (this.retryTimer !== null) window.clearTimeout(this.retryTimer);
    this.retryTimer = null;
  }

  private $(id: string): HTMLElement | null {
    return this.root.querySelector<HTMLElement>(`#${id}`);
  }

  // ── Squelette ──

  private renderShell(): void {
    if (!this.item) {
      this.root.innerHTML = '<p class="empty-state">Aucun mail sélectionné.</p>';
      return;
    }
    // Ordre (04/11/2026) : le mail, sa décision et son résultat d'abord ; le reste, utile mais rare, sous un seul repli.
    this.root.innerHTML = `
      <div class="agent-panel ${this.mobile ? 'is-mobile' : ''}">
        <section id="agent-securite" class="agent-securite" hidden></section>

        <div id="agent-state" class="agent-state">
          <div class="state-loading" aria-busy="true" aria-label="Chargement du mail"><div class="skeleton-line skeleton-lg" style="width:58%"></div><div class="skeleton-line" style="width:92%"></div><div class="skeleton-line" style="width:76%"></div></div>
        </div>

        <section id="agent-actions-metier" class="agent-section" hidden></section>
        <div id="agent-principal" class="agent-actions" hidden></div>

        <section id="agent-pret" class="agent-section" hidden></section>
        <section id="agent-reponse-prete" class="agent-section" hidden></section>
        <section id="agent-detections" class="agent-section" hidden></section>
        <section id="agent-equipe" class="agent-section agent-equipe" hidden></section>
        <section id="agent-classer" class="agent-section" hidden></section>

        <section class="agent-section">
          <div class="agent-section-title">Correspondant</div>
          <div id="agent-correspondant" class="agent-correspondant">
            <div class="state-loading" aria-busy="true"><div class="skeleton-line" style="width:70%"></div><div class="skeleton-line skeleton-sm" style="width:45%"></div></div>
          </div>
          <div id="agent-fiche-contact" class="agent-fiche-contact" hidden></div>
        </section>

        <section id="agent-pj-lourdes" class="agent-section" hidden></section>
        <section id="agent-reunions" class="agent-section" hidden></section>
        <section id="agent-brouillon" class="agent-section" hidden></section>
        <section id="agent-boite-zero" class="agent-section" hidden></section>

        <details id="agent-autres" class="disclosure agent-autres">
          <summary>${icon('chevron-right', 14)}Autres actions</summary>
          <div class="disclosure-body">
            <div id="agent-more" class="agent-more"></div>
            <section id="agent-parite" class="agent-section" hidden></section>
            <section id="agent-offre" class="agent-section" hidden></section>
            <section id="agent-rappels" class="agent-section" hidden></section>
            <section id="agent-resume-fil-wrap" class="agent-section" hidden></section>
            <section id="agent-traduction" class="agent-section" hidden></section>
            <section id="agent-modeles" class="agent-section" hidden></section>
            <section id="agent-question" class="agent-section"></section>
            <section class="agent-section">
              <button type="button" class="agent-link" id="agent-journal-toggle" aria-expanded="false">${icon('activity', 14)}Ce que l'agent a fait</button>
              <div id="agent-journal" hidden></div>
            </section>
            <div id="agent-why-wrap" class="agent-why-wrap" hidden>
              <button type="button" class="agent-link" id="agent-why-toggle" aria-expanded="false">${icon('question', 14)}Pourquoi cette proposition ?</button>
              <div id="agent-why" class="agent-why" hidden></div>
            </div>
            <div class="agent-footer">
              <button type="button" class="btn btn-secondary btn-block agent-btn" data-nav="ia"
                title="Thème, urgence et correction du tri">${icon('tag', 14)}Voir le tri</button>
            </div>
          </div>
        </details>
      </div>
    `;
    this.$('agent-autres')?.addEventListener('toggle', () => { if ((this.$('agent-autres') as HTMLDetailsElement)?.open) void this.chargerSuggestions(); });
    this.root.querySelectorAll<HTMLButtonElement>('button[data-nav]').forEach(btn => {
      btn.addEventListener('click', () => this.navigate(btn.dataset.nav!));
    });
    this.$('agent-journal-toggle')?.addEventListener('click', () => this.toggleJournal());
    this.$('agent-why-toggle')?.addEventListener('click', () => {
      const why = this.$('agent-why');
      const toggle = this.$('agent-why-toggle');
      if (!why || !toggle) return;
      why.hidden = !why.hidden;
      toggle.setAttribute('aria-expanded', String(!why.hidden));
    });
  }

  // ── Vue du mail en un appel (lot 1 « vitesse », 09/10/2026) ──

  private async chargerVue(): Promise<void> {
    const it = this.item;
    if (!it) return;
    const memo = vueMemorisee(it.messageId);
    if (memo) this.appliquerVue(memo, true);
    let v: VueMail;
    try {
      v = await lireVueMail({ messageId: it.messageId, conversationId: it.conversationId, from: it.fromEmail, nom: it.fromName, sujet: it.subject });
    } catch (e) {
      if (this.destroyed) return;
      // Worker pas encore à jour (route absente) ou vue indisponible : appels séparés, comme avant.
      console.warn('[AgentPanel] vue du mail indisponible :', e instanceof AtlasError ? e.detail || e.message : e);
      this.loadSecurite();
      void this.loadState();
      void this.loadCorrespondant();
      this.chargerClasser();
      return;
    }
    if (this.destroyed || this.item !== it) return;
    memoriserVue(it.messageId, v);
    this.appliquerVue(v, false);
  }

  /**
   * Après une écriture réussie (`atlas:mail-modifie`) : tout est relu et redessiné, sauf la section où la
   * personne vient d'agir tant qu'elle y a un « Annuler » ouvert : son résultat vient d'y être dessiné.
   */
  rafraichir(): void {
    if (this.destroyed || !this.item) return;
    const garder = this.sectionDuGeste?.isConnected && this.sectionDuGeste.querySelector('button[data-annuler]:not(:disabled), button[data-annuler-rangement]:not(:disabled), button[data-annuler-faite]:not(:disabled), [data-res]:not([hidden]) [data-go], input:focus, textarea:focus')
      ? this.sectionDuGeste : null;
    this.sectionGardee = garder;
    this.signatureEtat = '';
    void this.chargerVue().finally(() => { this.sectionGardee = null; });
    const actions = this.$('agent-actions-metier');
    if (actions && actions !== garder) this.dessinerCartes();
    this.suggestions = null;
    const details = this.$('agent-autres') as HTMLDetailsElement | null;
    if (details?.open) void this.chargerSuggestions();
  }

  /** Boîte du mail ouvert (good@ pour un mail de la boîte partagée). */
  private boite(): string {
    return this.boiteMail || this.item?.mailbox || '';
  }

  /** Cartes « Que faire de ce mail ? » : la carte de l'action du mail d'abord, c'est le bouton principal. */
  private dessinerCartes(): void {
    const host = this.$('agent-actions-metier');
    const it = this.item;
    if (!host || !it) return;
    void renderActionsMetier(host, {
      messageId: it.messageId, mailbox: this.boite(), onInfo: infoVolet,
      ...(this.mobile ? {} : { repondre: (html: string) => this.repondreHtml(html) }),
      enPlus: this.carteParcours,
      principale: () => CARTES_DE_L_ACTION[String(this.state?.actionProbable?.type || '')] || [],
      onCartes: (r) => {
        this.cartes = r.cartes; this.faites = r.faites; this.cartesEnErreur = r.erreur;
        this.dessinerPrincipal();
        this.appliquerOrganisation();
      },
    });
  }

  /**
   * Bouton principal, seulement quand aucune carte ne porte l'action du mail : il fait ce qu'il dit (parcours du
   * complément, sinon « Ouvrir dans ATLAS »). Aucune action réelle : pas de bouton. Le libellé de l'IA n'est jamais affiché.
   */
  private dessinerPrincipal(): void {
    const host = this.$('agent-principal');
    if (!host) return;
    const s = this.state;
    host.hidden = true;
    host.innerHTML = '';
    if (!s || this.cartes === null || s.mode !== 'actif') {
      if (s && s.mode !== 'actif') { host.hidden = false; host.innerHTML = '<div class="agent-observation">Agent en observation : les actions seront proposées plus tard.</div>'; }
      return;
    }
    const type = String(s.actionProbable?.type || '');
    // Facture dont les cartes n'ont pas pu être lues : un clic sans effet est impossible, on le dit.
    if (this.cartesEnErreur) return;
    if (this.cartes.length || !type || type === 'aucune') return;
    // Déjà fait sur ce mail : le résultat suffit.
    if (this.faites.some(f => !f.annuleLe && (CARTES_DE_L_ACTION[type] || []).includes(String(f.type)))) return;
    const bouton = boutonSansCarte(type, { mobile: this.mobile, aProjet: !!this.vue?.projet });
    if (!bouton || !this.gesteRealisable(bouton.geste)) return;
    host.hidden = false;
    host.innerHTML = `<button type="button" class="btn btn-primary btn-block agent-btn" id="agent-main-action">${escapeHtml(bouton.libelle)}</button><div id="agent-main-res" hidden></div>`;
    this.$('agent-main-action')?.addEventListener('click', () => void this.faireGeste(bouton));
  }

  /** Une section n'est proposée que si le mail s'y prête. */
  private gesteRealisable(g: Geste): boolean {
    return g.quoi !== 'section' || g.section === 'classer' || (g.section === 'offre' ? this.offreVisible() : this.sectionVisible(g.section));
  }

  private async faireGeste(b: BoutonAction): Promise<void> {
    const g = b.geste;
    if (g.quoi === 'onglet') { this.navigate(g.onglet); return; }
    if (g.quoi === 'atlas') {
      const projet = g.avecProjet ? this.vue?.projet?.id : '';
      openExternal(lienEcranAtlas(g.avecProjet && !projet ? 'accueil' : g.ecran, projet ? { id: projet } : g.avecMail || g.avecProjet ? { mail: this.item?.messageId || '' } : {}));
      return;
    }
    if (g.quoi === 'archiver') { await this.archiver(); return; }
    this.ouvrirSection(g.section);
  }

  /** Ouvre le repli et la section demandée, puis la montre. */
  private ouvrirSection(section: string): void {
    const details = this.$('agent-autres') as HTMLDetailsElement | null;
    if (section === 'classer') {
      const c = this.$('agent-classer');
      c?.scrollIntoView({ block: 'start' });
      c?.querySelector<HTMLInputElement>('[data-recherche]')?.focus();
      return;
    }
    if (details) details.open = true;
    const cible = section === 'offre' ? this.$('agent-offre')?.querySelector<HTMLButtonElement>('[data-ouvrir]') : this.$('agent-parite')?.querySelector<HTMLButtonElement>(`[data-ouvrir="${section}"]`);
    if (!cible) { showToast('Cette action n\'est pas disponible pour ce mail.', 'info'); return; }
    if (cible.getAttribute('aria-expanded') !== 'true' && !(section === 'offre' && this.$('agent-offre')?.querySelector('[data-zone]:not([hidden])'))) cible.click();
    cible.scrollIntoView({ block: 'start' });
  }

  /** « Archiver » : le mail part vraiment, le résultat et « Annuler » s'affichent sur place. */
  private async archiver(): Promise<void> {
    const it = this.item;
    const zone = this.$('agent-more');
    if (!it || !zone) return;
    const res = zone.querySelector<HTMLElement>('#agent-more-res');
    if (res) { res.hidden = false; res.innerHTML = '<div class="agent-loading"><div class="spinner"></div><span>Archivage…</span></div>'; }
    try {
      const m = { messageId: it.messageId, restId: this.emailPayload().emailId, conversationId: it.conversationId, ...(this.boite() !== it.mailbox ? { mailbox: this.boite() } : {}) };
      const r = await archiverMail(m, await ficheDeTri(m));
      if (res) {
        res.innerHTML = `<div class="${r.partiel ? 'agent-avertissements' : 'agent-fait'}" role="status"><span>${escapeHtml(r.message)}</span>${r.actionId ? ' <button type="button" class="agent-link" data-annuler-rangement>Annuler</button>' : ''}</div>`;
        const b = res.querySelector<HTMLButtonElement>('[data-annuler-rangement]');
        b?.addEventListener('click', async () => {
          b.disabled = true;
          try { await annulerAction(r.actionId!); b.replaceWith(Object.assign(document.createElement('span'), { className: 'agent-muted', textContent: 'Annulé : mail remis à sa place' })); }
          catch (e) { b.disabled = false; showToast(`Annulation impossible : ${humanError(e)}`, 'error'); }
        });
      }
    } catch (e) {
      if (res) res.innerHTML = `<p class="agent-error" role="alert">Archivage impossible : ${escapeHtml(humanError(e))}</p>`;
    }
  }

  private estFacture(): boolean {
    const s = this.state;
    return /factur/i.test(String(s?.categorie || '')) || s?.actionProbable?.type === 'facture_import' || (this.cartes || []).some(c => /^facture/.test(String(c.type))) || this.faites.some(f => /^facture/.test(String(f.type)));
  }

  private aDesPieces(): boolean {
    return this.piecesJointes().some(p => !p.isInline);
  }

  /** Offre fournisseur : seulement si le mail s'y prête, et jamais en double de la carte « Offre ». */
  private offreVisible(): boolean {
    if ((this.cartes || []).some(c => c.type === 'devis-fournisseur')) return false;
    if (this.faites.some(f => f.type === 'devis-fournisseur' && !f.annuleLe)) return false;
    const s = this.state;
    if (s?.actionProbable?.type === 'devis_fournisseur' || /devis_fournisseur|confirmation_fournisseur/.test(String(s?.categorie || ''))) return true;
    if (this.estFacture() || /newsletter|notification|bruit/.test(`${s?.categorie || ''} ${s?.pile || ''}`)) return false;
    return this.aDesPieces();
  }

  /** Sections d'« Autres actions » utiles à CE mail : le reste n'est pas affiché. */
  private sectionVisible(cle: ClePlus): boolean {
    const s = this.state;
    const sansInteret = /newsletter|notification|bruit/.test(`${s?.categorie || ''} ${s?.pile || ''}`);
    const corr = this.vue?.correspondant;
    switch (cle) {
      // « Changer de projet » de la carte Classer fait déjà ce travail ici.
      case 'reclasser': return false;
      case 'pieces': return this.aDesPieces();
      case 'rdv': return !this.estFacture() && !sansInteret && !(this.item?.fromEmail && this.item.fromEmail.toLowerCase() === this.boite().toLowerCase());
      case 'tiers': return !corr?.connu && !corr?.interne && !sansInteret;
      case 'prospection': return !this.estFacture() && !sansInteret && !corr?.interne && !/fournisseur/i.test(`${s?.categorie || ''} ${corr?.categorie || ''}`) && !this.faites.some(f => /fournisseur/.test(String(f.type))) && !(this.cartes || []).some(c => /fournisseur/.test(String(c.type)));
      default: return true;
    }
  }

  /** Après lecture de l'état et des cartes : ce qui ne se prête pas à ce mail disparaît. */
  private appliquerOrganisation(): void {
    const it = this.item;
    if (!it) return;
    const offre = this.$('agent-offre');
    if (offre && !this.mobile) {
      const visible = this.offreVisible();
      if (visible && !offre.querySelector('[data-ouvrir]')) renderOffreRecue(offre, { messageId: it.messageId, mailbox: this.boite(), onInfo: infoVolet, repondre: (html: string) => this.repondreHtml(html) });
      // Le résultat d'un dépôt qui vient d'être fait reste affiché.
      if (!visible && !offre.querySelector('.is-fait')) { offre.hidden = true; offre.innerHTML = ''; }
    }
    const parite = this.$('agent-parite');
    // Redessinée seulement si la liste change : une section ouverte n'est jamais refermée sous les yeux.
    const signature = `${this.boite()}|${(['reclasser', 'pieces', 'rdv', 'tiers', 'prospection'] as ClePlus[]).filter(c => this.sectionVisible(c)).join(',')}`;
    if (parite && signature !== this.signatureParite) {
      this.signatureParite = signature;
      const [prenomExp, ...nomExp] = String(it.fromName || '').trim().split(/\s+/);
      renderPlusActions(parite, {
        messageId: it.messageId, mailbox: this.boite(), onInfo: infoVolet,
        ...(this.mobile ? {} : { repondre: (html: string) => this.repondreHtml(html) }),
        visibles: (cle) => this.sectionVisible(cle),
        prefillTiers: { email: '', contactPrenom: prenomExp || '', contactNom: nomExp.join(' '), contactEmail: it.fromEmail || '' },
      });
    }
  }

  /** Dessine une vue (mémorisée : état, sécurité et correspondant seulement ; fraîche : tout). */
  private appliquerVue(v: VueMail, memorisee: boolean): void {
    const it = this.item;
    if (!it) return;
    const manque = new Set(v.aCharger);
    // Sécurité : verdict de l'agent ; sinon (mail sans verdict) demandé à part.
    const secu = this.$('agent-securite');
    if (secu) {
      if (v.securite) void renderSecurite(secu, { messageId: it.messageId, onInfo: showToast, reponse: v.securite });
      else if (!memorisee && manque.has('securite')) this.loadSecurite();
    }
    // État identique à la vue mémorisée déjà affichée : rien à redessiner (ni à redemander).
    const signature = JSON.stringify(v.etat);
    if (memorisee || signature !== this.signatureEtat) this.appliquerEtat(lireEtatAgent(v.etat));
    this.signatureEtat = signature;
    if (v.correspondant) this.afficherCorrespondant(v.correspondant);
    else if (!memorisee) {
      if (manque.has('correspondant')) void this.correspondantSeul();
      else this.afficherCorrespondant(null);
    }
    // Vue mémorisée : jamais de projet, de carte ni de réponse d'avant (seule une vue fraîche les dessine).
    if (memorisee) return;
    this.vue = v;
    // Parcours préparé à l'arrivée : son action est une carte comme les autres (mêmes choix, même Annuler).
    const pa = v.pret?.parcours?.fait ? null : v.pret?.parcours?.action || null;
    const dejaLa = !!pa && (this.cartes || []).some(c => c.type === pa.type);
    const nouvelle: ActionProposee | null = pa ? { type: pa.type, libelle: pa.libelle, confiance: pa.confiance, donnees: {}, apercu: pa.apercu || v.pret?.parcours?.note || '', ...(pa.avertissements?.length ? { avertissements: pa.avertissements } : {}) } as ActionProposee : null;
    const change = (nouvelle?.type || '') !== (this.carteParcours?.type || '');
    this.carteParcours = nouvelle;
    if (change && !dejaLa && this.cartes !== null && this.$('agent-actions-metier') !== this.sectionGardee) this.dessinerCartes();
    // Lot 2 (10/10/2026) : carte « Prêt » (projet reconnu à l'arrivée, Lier et classer), sans appel de plus.
    const pret = this.$('agent-pret');
    // Facture à importer : la carte porte déjà le projet et ses choix, pas de second bloc qui le redit.
    const carteFacture = ((v.etat?.data?.actionsProposees || []) as Array<{ type?: string }>).some(a => a?.type === 'facture-projet');
    if (pret && carteFacture && (!v.projet || statutDuProjet(v.projet) !== 'lie') && pret !== this.sectionGardee) { pret.hidden = true; pret.innerHTML = ''; }
    else if (pret && !this.mobile && pret !== this.sectionGardee) {
      renderCartePret(pret, v.pret || null, {
        messageId: it.messageId, mailbox: this.boite(), conversationId: it.conversationId, onInfo: infoVolet,
        // Une carte porte la décision du mail : « Lier et classer » n'y est jamais le bouton principal.
        lierSecondaire: ((v.etat?.data?.actionsProposees || []) as unknown[]).length > 0,
        onChange: p => this.chargerClasser(p ? { projetId: p.id, projetLibelle: p.libelle } : { sansProjet: true }),
      });
    }
    // Lot 5 (10/10/2026) : réponse prête de l'agent (une seule relecture), réponses courtes, long fil résumé.
    const rep = this.$('agent-reponse-prete');
    if (rep && !this.reponseEnCours) {
      this.reponseAffichee = renderReponsePrete(rep, v.reponse || null, v.reponsesCourtes || [], {
        messageId: it.messageId, mailbox: this.boite(), mobile: this.mobile, onInfo: infoVolet,
        contactEmail: contactDuMailLu(),
        ...(v.projet && statutDuProjet(v.projet) !== 'propose' && !this.mobile ? { classerApresEnvoi: (zone: HTMLElement) => void rangerDansDossierDuProjet(zone, { messageId: it.messageId, mailbox: this.boite(), onInfo: infoVolet }, v.projet!.id, 'Réponse envoyée, mais mail non classé') } : {}),
        autres: (() => { try { return autresParticipants(Office.context.mailbox?.item, monAdresse()).length; } catch { return 0; } })(),
        ...(this.mobile ? {} : { ouvrirDansOutlook: (texte: string, tous?: boolean) => this.repondreAvec(texte, tous) }),
      });
      rep.addEventListener('focusin', () => { this.reponseEnCours = true; }, { once: true });
      if (this.reponseAffichee) { const b = this.$('agent-brouillon'); if (b) { b.hidden = true; b.innerHTML = ''; } }
    }
    const fil = this.$('agent-resume-fil-wrap');
    if (fil && v.resumeFil?.lignes.length && it.conversationId) {
      // Long fil déjà résumé : utile tout de suite, hors du repli.
      this.$('agent-classer')?.insertAdjacentElement('beforebegin', fil);
      renderResumeFil(fil, { conversationId: it.conversationId, mailbox: this.boite(), deja: v.resumeFil });
    }
    if (this.$('agent-classer') === this.sectionGardee) return;
    this.chargerClasser({
      ...(v.dossier && v.projet && !v.pret?.auto?.range ? { dossier: v.dossier } : {}),
      ...(v.projet ? { projetId: v.projet.id, projetLibelle: v.projet.libelle, projetPropose: statutDuProjet(v.projet) === 'propose', projetStatut: statutDuProjet(v.projet) } : manque.has('projet') ? {} : { sansProjet: true }),
      // La carte « Projet de ce mail » est là : Changer et Délier une seule fois.
      sansLiensProjet: !!this.$('agent-pret')?.querySelector('[data-changer]'),
      secondaire: ((v.etat?.data?.actionsProposees || []) as unknown[]).length > 0 || !!this.$('agent-main-action'),
      ...(v.traite && v.traite.statut === 'a_ranger' ? { repondu: v.traite } : {}),
      traiteAFaire: manque.has('traite'),
    });
  }

  // ── Sécurité du mail (backlog reczJ0zLhPXqkWF9S) : bandeau rouge en tête, masqué si risque faible ──

  private loadSecurite(): void {
    const host = this.$('agent-securite');
    if (!host || !this.item?.messageId) return;
    void renderSecurite(host, { messageId: this.item.messageId, onInfo: showToast });
  }

  // ── État de l'agent (sans IA) ──

  private async loadState(): Promise<void> {
    if (!this.item) return;
    // Boîte vide : le worker cherche dans toutes les boîtes visibles (la sienne d'abord, puis good@
    // pour ses membres) ; un mail de good@ est ainsi reconnu même ouvert depuis la boîte partagée.
    const r = await fetchAgentState(this.item.messageId, '');
    if (this.destroyed) return;
    this.appliquerEtat(r);
  }

  private appliquerEtat(r: Awaited<ReturnType<typeof fetchAgentState>>): void {
    if (this.destroyed) return;
    const host = this.$('agent-state');
    if (!host) return;

    if (r.kind === 'state') {
      this.state = r.state as EtatAvecBrouillon;
      this.renderState(host, this.state);
      this.adapterBoitePartagee(this.state);
      this.dessinerPrincipal();
      this.appliquerOrganisation();
      // État lu après les cartes : la carte de l'action du mail passe en tête.
      const voulues = CARTES_DE_L_ACTION[String(this.state.actionProbable?.type || '')] || [];
      if (this.cartes && this.cartes.length > 1 && !voulues.includes(String(this.cartes[0].type)) && this.cartes.some(c => voulues.includes(String(c.type)))) this.dessinerCartes();
      this.renderBrouillon(this.state);
      this.renderReunions(this.state);
      this.renderDetectionsDuMail(this.state);
      this.renderWhy(this.state);
      if (this.item && !this.item.conversationId && this.state.conversationId) {
        this.item.conversationId = this.state.conversationId;
        const wrap = this.$('agent-resume-fil-wrap');
        if (wrap) renderResumeFil(wrap, { conversationId: this.item.conversationId, mailbox: this.item.mailbox });
      }
      return;
    }

    if (r.kind === 'pending') {
      host.innerHTML = `
        <div class="agent-notice">
          <div class="spinner"></div>
          <div><strong>Analyse en cours</strong><br/><span class="agent-muted">L'agent traite ce mail, résultat dans quelques secondes.</span></div>
        </div>
      `;
      const delai = PENDING_RETRY_DELAYS_MS[this.tentatives];
      if (delai !== undefined) {
        // Relectures espacées (5 s, 15 s, 30 s) ; jamais d'appel IA ici.
        this.tentatives++;
        this.retryTimer = window.setTimeout(() => {
          this.retryTimer = null;
          if (!this.destroyed) this.loadState();
        }, delai);
      } else {
        host.innerHTML = `
          <div class="agent-notice">
            <div><strong>Analyse en cours</strong><br/><span class="agent-muted">L'agent n'a pas encore fini ce mail. Réessaie dans un instant.</span></div>
          </div>
          <button type="button" class="btn btn-secondary btn-block agent-btn" id="agent-reload">Actualiser</button>
        `;
        this.$('agent-reload')?.addEventListener('click', () => {
          this.tentatives = 0;
          host.innerHTML = '<div class="agent-loading"><div class="spinner"></div><span>Lecture…</span></div>';
          this.loadState();
        });
      }
      return;
    }

    if (r.kind === 'non_analyse') {
      host.innerHTML = `
        <div class="agent-notice agent-notice-muted">
          <div>${r.raison === 'ancien'
            ? 'Ce mail est trop ancien pour l\'agent : les autres onglets restent utilisables.'
            : 'L\'agent ne retrouve pas ce mail dans la boîte : les autres onglets restent utilisables.'}</div>
        </div>
      `;
      return;
    }

    const why = r.kind === 'error'
      ? `Lecture de ce mail indisponible : ${escapeHtml(r.message)}`
      : 'L\'agent n\'a pas lu ce mail : cette boîte n\'est pas suivie, ou il n\'est pas encore arrivé.';
    host.innerHTML = `
      <div class="agent-notice agent-notice-muted">
        <div>${why}<br/><span class="agent-muted">Les onglets Tri, Lier et Projet restent disponibles.</span></div>
      </div>
    `;
  }

  private renderState(host: HTMLElement, s: EtatAvecBrouillon): void {
    const pile = (PILE_LABELS[s.pile as AgentPile] ? s.pile : 'pour_info') as AgentPile;
    const facts: string[] = [];
    if (s.urgence > 0) facts.push(`<li class="fact-urgence-${niveauAgent(s.urgence)}">${LIBELLES_URGENCE[niveauAgent(s.urgence)]}</li>`);
    if (s.besoinReponse) facts.push('<li>Réponse attendue de ta part</li>');
    for (const e of s.engagements || []) {
      const ech = e.echeance ? ` · échéance ${escapeHtml(formatDate(e.echeance))}` : '';
      facts.push(`<li><strong>${engagementLabel(e.sens)}</strong> : ${escapeHtml(e.texte)}${ech}</li>`);
    }
    if (s.langue && s.langue !== 'FR') facts.push(`<li>Langue : ${s.langue === 'AUTRE' ? 'autre' : escapeHtml(s.langue)}</li>`);

    host.innerHTML = `
      <div class="agent-head ${PILE_CLASSES[pile]}">
        <span class="agent-pile">${escapeHtml(PILE_LABELS[pile])}</span>
        ${s.categorie ? `<span class="agent-cat">· ${escapeHtml(humanize(s.categorie))}</span>` : ''}
        ${s.marqueTraiteLe ? '<span class="agent-cat">· Traité</span>' : ''}
      </div>
      ${pile === 'a_filtrer' ? this.filtreHtml(s) : ''}
      ${this.preferenceHtml(s, pile)}
      ${s.resume ? `<p class="agent-resume">« ${escapeHtml(s.resume)} »</p>` : ''}
      ${facts.length ? `<ul class="agent-facts">${facts.join('')}</ul>` : ''}
    `;
    if (pile === 'a_filtrer') this.bindFiltre(s);
    this.bindPreference(s);
  }

  // ── Filtre des nouveaux expéditeurs (pile « À filtrer ») ──

  private filtreHtml(s: EtatAvecBrouillon): string {
    const email = s.from?.email || this.item?.fromEmail || '';
    return `
      <div class="agent-filtre" id="agent-filtre">
        <div class="agent-filtre-title">Nouvel expéditeur</div>
        <div class="agent-muted">Premier mail de <strong>${escapeHtml(s.from?.name || email)}</strong>${s.from?.name && email ? ` (${escapeHtml(email)})` : ''}. Le laisser arriver dans ta boîte ?</div>
        <div class="agent-filtre-btns">
          <button type="button" class="btn btn-primary agent-btn" data-decision="accepter" ${email ? '' : 'disabled'}>Accepter</button>
          <button type="button" class="btn btn-secondary agent-btn" data-decision="refuser" ${email ? '' : 'disabled'}>Refuser</button>
        </div>
        <div class="agent-muted">Une fois pour toutes : « Refuser » envoie ses prochains mails au bruit (annulable dans « Ce que l'agent a fait »).</div>
      </div>
    `;
  }

  private bindFiltre(s: EtatAvecBrouillon): void {
    const box = this.$('agent-filtre');
    const email = s.from?.email || this.item?.fromEmail || '';
    if (!box || !email) return;
    box.querySelectorAll<HTMLButtonElement>('button[data-decision]').forEach(btn => {
      btn.addEventListener('click', async () => {
        const decision = btn.dataset.decision === 'accepter' ? 'accepter' : 'refuser';
        box.querySelectorAll<HTMLButtonElement>('button').forEach(b => { b.disabled = true; });
        try {
          await decideExpediteur(email, decision);
          if (this.destroyed) return;
          box.innerHTML = decision === 'accepter'
            ? `<div class="agent-filtre-title">Expéditeur accepté</div><div class="agent-muted">Les prochains mails de ${escapeHtml(email)} arriveront normalement.</div>`
            : `<div class="agent-filtre-title">Expéditeur refusé</div><div class="agent-muted">Les prochains mails de ${escapeHtml(email)} iront au bruit.</div>`;
          showToast(decision === 'accepter' ? 'Expéditeur accepté' : 'Expéditeur refusé', 'success');
          refreshJourneeBanner(document.getElementById('journee-host'), { onInfo: showToast }).catch(() => { /* bandeau facultatif */ });
        } catch (e) {
          box.querySelectorAll<HTMLButtonElement>('button').forEach(b => { b.disabled = false; });
          showToast(`${humanError(e)}`, 'error');
        }
      });
    });
  }

  // ── Préférence de tri (09/10/2026) : « Toujours me montrer ce type de mail » / « C'est du bruit » ──

  private preferenceHtml(s: EtatAvecBrouillon, pile: AgentPile): string {
    const email = s.from?.email || this.item?.fromEmail || '';
    const auto = /^(newsletter|notification_systeme|expediteur_refuse)$/.test(String(s.categorie || '')) || /(no-?reply|notifications?|notice|alerts?|mailer|newsletters?|automated|billing|invoice|receipts?)/i.test(email);
    if (!email || (pile !== 'bruit' && !auto && !s.preference)) return '';
    const etat = s.preference ? escapeHtml(s.preference.raison) : pile === 'bruit' ? 'Classé en bruit.' : 'Envoi automatisé.';
    return `
      <div class="agent-filtre" id="agent-preference">
        <div class="agent-muted">${etat}</div>
        <div class="agent-filtre-btns">
          <button type="button" class="btn btn-secondary agent-btn" data-pref="montrer">Toujours me montrer ce type de mail</button>
          <button type="button" class="btn btn-secondary agent-btn" data-pref="bruit">C'est du bruit</button>
        </div>
      </div>
    `;
  }

  private bindPreference(s: EtatAvecBrouillon): void {
    const box = this.$('agent-preference');
    const email = s.from?.email || this.item?.fromEmail || '';
    if (!box || !email) return;
    box.querySelectorAll<HTMLButtonElement>('button[data-pref]').forEach(btn => {
      btn.addEventListener('click', async () => {
        const effet = btn.dataset.pref === 'bruit' ? 'bruit' : 'montrer';
        box.querySelectorAll<HTMLButtonElement>('button').forEach(b => { b.disabled = true; });
        try {
          const r = await definirPreferenceTri(email, effet);
          if (this.destroyed) return;
          const cible = ciblePreference(r);
          box.innerHTML = `<div class="agent-muted">${effet === 'montrer' ? 'Toujours montré' : 'Bruit désormais'} : ${escapeHtml(cible)}${r.reclasses ? ` (${r.reclasses} mail${r.reclasses > 1 ? 's' : ''} récent${r.reclasses > 1 ? 's' : ''} reclassé${r.reclasses > 1 ? 's' : ''})` : ''}.</div>`;
          showToast(effet === 'montrer' ? `Toujours montré : ${cible}` : `Bruit désormais : ${cible}`, 'success');
          refreshJourneeBanner(document.getElementById('journee-host'), { onInfo: showToast }).catch(() => { /* bandeau facultatif */ });
        } catch (e) {
          box.querySelectorAll<HTMLButtonElement>('button').forEach(b => { b.disabled = false; });
          showToast(humanError(e), 'error');
        }
      });
    });
  }

  // ── Journal « Ce que l'agent a fait » (lu au premier dépliage) ──

  private toggleJournal(): void {
    const host = this.$('agent-journal');
    const toggle = this.$('agent-journal-toggle');
    if (!host || !toggle) return;
    host.hidden = !host.hidden;
    toggle.setAttribute('aria-expanded', String(!host.hidden));
    toggle.textContent = `${host.hidden ? '▸' : '▾'} Ce que l'agent a fait`;
    if (!host.hidden && !host.dataset.loaded) {
      host.dataset.loaded = '1';
      renderJournal(host, { limite: 30, onInfo: infoVolet });
    }
  }

  // ── Suggestions du repli « Autres actions » (sans IA, lues à la première ouverture) ──

  private async chargerSuggestions(): Promise<void> {
    const menu = this.$('agent-more');
    if (!menu) return;
    if (this.suggestions === null) {
      menu.innerHTML = '<div class="agent-loading"><div class="spinner"></div><span>Actions…</span></div>';
      let erreur = false;
      try { this.suggestions = await fetchEmailSuggestions(this.emailPayload()); }
      catch (e) { console.warn('[AgentPanel] suggestions indisponibles :', e); this.suggestions = []; erreur = true; }
      if (this.destroyed) return;
      if (erreur) { menu.innerHTML = '<p class="agent-muted">Suggestions indisponibles pour le moment.</p>'; this.suggestions = null; return; }
    } else if (menu.querySelector('[data-sugg]')) return;
    const contexte = { mobile: this.mobile, aProjet: !!this.vue?.projet, cartes: (this.cartes || []).map(c => String(c.type)), pieces: this.aDesPieces() };
    const vus = new Set<string>();
    const boutons = (this.suggestions || []).slice().sort((a, b) => a.priority - b.priority)
      .map(s => boutonDeSuggestion(s, contexte))
      .filter((b): b is BoutonAction => !!b && this.gesteRealisable(b.geste) && !vus.has(b.libelle) && !!vus.add(b.libelle));
    menu.innerHTML = `${boutons.map((b, i) => `<button type="button" class="agent-menu-item" data-sugg="${i}">${b.geste.quoi === 'atlas' ? icon('external', 14) : ''}${escapeHtml(b.libelle)}</button>`).join('')}
      <button type="button" class="agent-menu-item" data-atlas>${icon('external', 14)}Ouvrir ce mail dans ATLAS</button>
      <div id="agent-more-res" hidden></div>`;
    menu.querySelectorAll<HTMLButtonElement>('button[data-sugg]').forEach(btn => {
      btn.addEventListener('click', () => { const b = boutons[Number(btn.dataset.sugg)]; if (b) void this.faireGeste(b); });
    });
    menu.querySelector('[data-atlas]')?.addEventListener('click', () => this.openInAtlas());
  }

  /** Ouvre ce mail dans la boîte d'ATLAS (accueil?mail=<internetMessageId>), qui propose ensuite ses actions. */
  private openInAtlas(): void {
    openExternal(lienEcranAtlas('accueil', { mail: this.item?.messageId || '' }));
  }

  private emailPayload() {
    const it = this.item!;
    let emailId = this.state?.graphId || '';
    if (!emailId && it.itemId) {
      try {
        emailId = Office.context.mailbox.convertToRestId(it.itemId, Office.MailboxEnums.RestVersion.v2_0);
      } catch { emailId = it.itemId; }
    }
    return {
      emailId,
      conversationId: it.conversationId || undefined,
      subject: it.subject,
      fromEmail: it.fromEmail,
      fromName: it.fromName,
      receivedAt: it.receivedAt,
      bodyPreview: this.state?.resume || '',
      hasAttachments: this.aDesPieces(),
    };
  }

  /**
   * Mail d'une boîte partagée (good@, phase 5) : TOUT vise la boîte ouverte (cartes, Offre, Classer, autres
   * actions, Traduire, Modèles…), jamais la boîte personnelle. Les rappels personnels ne s'y appliquent pas : masqués.
   */
  private adapterBoitePartagee(s: EtatAvecBrouillon): void {
    const it = this.item;
    if (!it || !s.mailbox || s.mailbox.toLowerCase() === this.boite().toLowerCase()) return;
    this.boiteMail = s.mailbox;
    const offre = this.$('agent-offre');
    if (offre) offre.innerHTML = '';
    this.renderOutils();
    if (this.vue) this.appliquerVue(this.vue, false);
  }

  // ── Outils à la demande (actions métier, rappels, résumé du fil, question) ──

  private renderOutils(): void {
    // Lot 6 (10/10/2026) : boîte zéro du soir (jour de semaine après 17 h seulement : aucun appel en journée).
    const bz = this.$('agent-boite-zero');
    if (bz && soirDeSemaine()) void renderBoiteZero(bz, { style: 'volet', onInfo: showToast });
    const it = this.item;
    if (!it) return;
    const onInfo = infoVolet;
    const mailbox = this.boite();
    const partagee = mailbox.toLowerCase() !== (it.mailbox || '').toLowerCase();
    const onChange = () => {
      refreshJourneeBanner(document.getElementById('journee-host'), { onInfo: showToast }).catch(() => { /* bandeau facultatif */ });
    };
    // Fiche mémoire du contact : demandée tout de suite, en parallèle de la vue du mail (lot 1 « vitesse »).
    const ficheContact = this.$('agent-fiche-contact');
    const exp = (it.fromEmail || '').toLowerCase();
    if (ficheContact && exp && !exp.endsWith('@vibes.lu')) { ficheContact.dataset.email = exp; void renderFicheContact(ficheContact, { email: exp }); }
    const equipe = this.$('agent-equipe');
    // Phase 5 : bloc masqué si le mail n'est pas dans good@ ou si la personne n'en est pas membre.
    if (equipe) renderEquipe(equipe, { messageId: it.messageId, onInfo, onChange });
    this.dessinerCartes();
    // « Classer ce mail » : dessinée avec la vue du mail (projet et mail répondu déjà connus), cf. chargerClasser.
    // Offre fournisseur et autres actions : dessinées une fois l'état et les cartes connus (appliquerOrganisation).
    const rappels = this.$('agent-rappels');
    // Mail envoyé par la personne (Éléments envoyés, ou lu dans un fil) : relance ; sinon plus tard.
    const envoye = !!it.fromEmail && !!it.mailbox && it.fromEmail.toLowerCase() === it.mailbox.toLowerCase();
    if (rappels) {
      if (partagee) { rappels.hidden = true; rappels.innerHTML = ''; }
      else renderRappels(rappels, { messageId: it.messageId, envoye, onInfo, onChange });
    }
    const fil = this.$('agent-resume-fil-wrap');
    if (fil) renderResumeFil(fil, { conversationId: it.conversationId, mailbox });
    const question = this.$('agent-question');
    if (question) renderQuestion(question, { mailbox, onInfo });
    // Phase 6 : boîte non précisée → le worker cherche dans les boîtes permises (la sienne, good@).
    const traduction = this.$('agent-traduction');
    if (traduction) renderTraduction(traduction, { messageId: it.messageId, ...(partagee ? { mailbox } : {}), onInfo });
    const modeles = this.$('agent-modeles');
    if (modeles) renderModeles(modeles, { messageId: it.messageId, ...(partagee ? { mailbox } : {}), onInfo, ...(this.mobile ? {} : { repondre: (texte: string) => this.repondreAvec(texte) }) });
    const pj = this.$('agent-pj-lourdes');
    // Dépôt sur le cloud (transit 30 jours) : le worker lit les pièces par Graph (identifiant REST du mail).
    if (pj) {
      void renderPiecesLourdes(pj, {
        pieces: this.piecesJointes(), onInfo,
        depot: {
          source: async () => ({ messageId: this.emailPayload().emailId, ...(mailbox ? { mailbox } : {}) }),
          idRest: (id: string) => convertToRestId(id),
        },
      });
    }
  }

  /**
   * Carte « Classer ce mail » avec ce que la vue du mail sait déjà (projet, mail répondu) ; sinon la
   * carte le demande elle-même. Traités à ranger (08/10/2026) : mail déjà répondu → la carte passe en
   * tête, suggestion mise en avant.
   */
  private chargerClasser(o: { projetId?: string; projetLibelle?: string; projetPropose?: boolean; projetStatut?: StatutProjetDuMail; sansProjet?: boolean; sansLiensProjet?: boolean; secondaire?: boolean; repondu?: TraiteARanger; traiteAFaire?: boolean; dossier?: VueMail['dossier'] } = { traiteAFaire: true }): void {
    const it = this.item;
    const classer = this.$('agent-classer');
    if (!it || !classer) return;
    const base = { messageId: it.messageId, mailbox: this.boite(), conversationId: it.conversationId, onInfo: infoVolet };
    const { traiteAFaire, repondu, ...projet } = o;
    const enTete = () => { const etat = this.$('agent-state'); if (etat?.parentElement) etat.insertAdjacentElement('afterend', classer); };
    if (repondu) {
      enTete();
      renderClasserOutlook(classer, { ...base, repondu, ...(repondu.destination.projetId ? { projetId: repondu.destination.projetId, projetLibelle: repondu.destination.libelle } : projet) });
      return;
    }
    renderClasserOutlook(classer, { ...base, ...projet });
    if (!traiteAFaire) return;
    void fetchTraites(it.messageId).then(r => {
      const t = r.traites?.[0];
      if (!t || t.statut !== 'a_ranger' || this.destroyed || this.item !== it || !classer.isConnected) return;
      enTete();
      renderClasserOutlook(classer, { ...base, repondu: t, ...(t.destination.projetId ? { projetId: t.destination.projetId, projetLibelle: t.destination.libelle } : {}) });
    }).catch(() => { /* suggestion facultative */ });
  }

  /** Réponse préremplie (HTML déjà prêt, ex. remerciement ARGO) : rien n'est envoyé. */
  private repondreHtml(html: string): void {
    try { ouvrirReponse(Office.context.mailbox.item, html); }
    catch (e) { console.warn('[AgentPanel] réponse préremplie impossible :', e); showToast('Réponse préremplie impossible ici : copie le texte.', 'error'); }
  }

  /** Pièces jointes du mail lu (item.attachments, Mailbox 1.0, mobile compris). */
  private piecesJointes(): Array<{ id?: string; nom: string; octets: number; isInline?: boolean }> {
    try {
      const atts = (Office.context.mailbox?.item as any)?.attachments;
      if (!Array.isArray(atts)) return [];
      return atts.map((a: any) => ({ id: a?.id ? String(a.id) : undefined, nom: String(a?.name || ''), octets: Number(a?.size) || 0, isInline: !!a?.isInline }));
    } catch { return []; }
  }

  /**
   * « Répondre avec ce texte » (modèle rempli) : formulaire de réponse d'Outlook prérempli
   * à tous dès qu'une autre personne est dans l'échange (api/repondre.ts, Mailbox 1.1 ; bureau et
   * web, jamais sur mobile). Rien n'est envoyé.
   */
  private repondreAvec(texte: string, tous?: boolean): void {
    const html = texte.split(/\n{2,}/).map(p => `<p>${escapeHtml(p).replace(/\n/g, '<br/>')}</p>`).join('');
    try {
      ouvrirReponse(Office.context.mailbox.item, html, tous);
    } catch (e) {
      console.warn('[AgentPanel] réponse préremplie impossible :', e);
      showToast('Réponse préremplie impossible ici : copie le texte.', 'error');
    }
  }

  // ── Détections (rebond, absence, candidature) ──

  private renderDetectionsDuMail(s: EtatAvecBrouillon): void {
    const host = this.$('agent-detections');
    if (!host) return;
    if (s.detections) { renderDetections(host, s.detections); return; }
    // Mail lu avant le branchement des détections : relecture côté worker, seulement pour un mail automatique.
    if (s.regle === 'rebond' || s.regle === 'reponse-automatique' || s.categorie === 'rebond' || s.categorie === 'absence') {
      fetchDetections(s.messageId, s.mailbox)
        .then(d => { if (!this.destroyed && host.isConnected) renderDetections(host, d); })
        .catch(() => { /* encart facultatif */ });
    }
  }

  // ── Réunions liées (comptes rendus ATLAS du même tiers / projet, lecture seule) ──

  private renderReunions(s: EtatAvecBrouillon): void {
    const host = this.$('agent-reunions');
    if (!host) return;
    const reunions = (s.reunionsLiees || []).filter(r => r && r.id);
    if (!reunions.length) { host.hidden = true; host.innerHTML = ''; return; }
    host.hidden = false;
    host.innerHTML = `
      <div class="agent-section-title">Réunions liées</div>
      <ul class="agent-reunions">
        ${reunions.slice(0, 5).map((r, i) => `
          <li><button type="button" class="agent-link" data-reunion="${i}">${escapeHtml(r.titre || 'Compte rendu')}</button>
          ${r.date ? `<span class="agent-muted"> · ${escapeHtml(formatDate(r.date))}</span>` : ''}</li>`).join('')}
      </ul>`;
    host.querySelectorAll<HTMLButtonElement>('button[data-reunion]').forEach(btn => {
      btn.addEventListener('click', () => {
        const r = reunions[Number(btn.dataset.reunion)];
        if (r) openExternal(lienReunion(r.id));
      });
    });
  }

  // ── Brouillon prêt (masqué tant qu'il n'y en a pas) ──

  private renderBrouillon(s: EtatAvecBrouillon): void {
    const host = this.$('agent-brouillon');
    if (!host) return;
    const b = s.brouillon;
    if (this.reponseAffichee || !b || (!b.graphId && !b.resumeIntention)) { host.hidden = true; host.innerHTML = ''; return; }
    const depose = !!b.cree && !!b.graphId;
    // displayMessageForm (Mailbox 1.0) + convertToEwsId (Mailbox 1.3) : bureau et web seulement ; mobile : il n'existe pas.
    // Nouvel Outlook pour Mac : il n'ouvre pas un brouillon déposé. On propose la réponse préremplie, qui marche.
    const mac = isMac();
    const peutOuvrir = depose && !this.mobile && !mac && supportsMailbox('1.3');
    // Outlook de bureau seulement (nouvel Outlook pour Mac) : jamais de lien vers Outlook sur le web.
    const lienWeb = '';
    const alertes = (b.alertes || []).filter(a => a && a.message);
    host.hidden = false;
    host.innerHTML = `
      <div class="agent-section-title">${depose ? 'Brouillon prêt dans le fil' : 'Brouillon préparé'}</div>
      ${b.resumeIntention ? `<p class="agent-resume">« ${escapeHtml(b.resumeIntention)} »</p>` : ''}
      ${b.motif && MOTIF_BROUILLON[b.motif] ? `<div class="agent-muted">${escapeHtml(MOTIF_BROUILLON[b.motif])}${b.prepareLe ? ` · préparé ${escapeHtml(formatDate(b.prepareLe))}` : ''}</div>` : ''}
      ${alertes.length ? `
        <ul class="agent-avertissements" aria-label="Contrôle avant envoi">
          ${alertes.map(a => `<li class="${a.gravite === 'bloquant' ? 'is-bloquant' : ''}">${a.gravite === 'bloquant' ? '<strong>À corriger :</strong> ' : ''}${escapeHtml(a.message)}</li>`).join('')}
        </ul>` : ''}
      ${!depose
        ? (b.simuleMotif === 'autonomie'
          ? '<p class="agent-muted">Préparé sans être déposé : tes réglages d\'autonomie (ATLAS › Mon agent) demandent de garder les brouillons ici.</p>'
          : '<p class="agent-muted">Agent en observation : rien n\'a été déposé dans ta boîte.</p>')
        : peutOuvrir
          ? '<button type="button" class="btn btn-secondary btn-block agent-btn" id="agent-open-draft">Ouvrir le brouillon</button>'
          : lienWeb
            ? '<button type="button" class="btn btn-secondary btn-block agent-btn" id="agent-open-draft-web">Ouvrir le brouillon (Outlook sur le web)</button>'
            : `<p class="agent-muted">Le brouillon est dans ton dossier Brouillons, dans le fil de ce mail.</p>${mac && !this.mobile ? '<button type="button" class="btn btn-secondary btn-block agent-btn" id="agent-repondre-outlook">Répondre dans Outlook</button>' : ''}`}
      ${depose ? '<div class="agent-muted">Jamais envoyé par l\'agent, sans signature : relis-le et envoie-le toi-même.</div>' : ''}
    `;
    this.$('agent-open-draft')?.addEventListener('click', () => {
      try {
        const ewsId = Office.context.mailbox.convertToEwsId(b.graphId, Office.MailboxEnums.RestVersion.v2_0);
        Office.context.mailbox.displayMessageForm(ewsId);
      } catch (e) {
        console.warn('[AgentPanel] ouverture du brouillon impossible :', e);
        if (lienWeb) openExternal(lienWeb);
        else showToast('Brouillon impossible à ouvrir d\'ici : il est dans ton dossier Brouillons.', 'error');
      }
    });
    this.$('agent-open-draft-web')?.addEventListener('click', () => openExternal(lienWeb));
    this.$('agent-repondre-outlook')?.addEventListener('click', () => this.repondreAvec(''));
  }

  // ── Pourquoi cette proposition ? ──

  private renderWhy(s: EtatAvecBrouillon): void {
    const wrap = this.$('agent-why-wrap');
    const why = this.$('agent-why');
    if (!wrap || !why) return;
    const rows: Array<[string, string]> = [
      ['Lu par', s.source === 'regles' ? 'ATLAS, sans ARGO' : 'ARGO, une seule fois'],
      ['Rangé en', PILE_LABELS[s.pile as AgentPile] || 'Pour info'],
    ];
    if (s.categorie) rows.push(['Sujet', humanize(s.categorie)]);
    if (s.traiteLe) rows.push(['Lu le', formatDate(s.traiteLe)]);
    why.innerHTML = `<dl class="agent-why-list">${rows.map(([k, v]) => `<dt>${escapeHtml(k)}</dt><dd>${escapeHtml(v)}</dd>`).join('')}</dl>`;
    wrap.hidden = false;
  }

  // ── Correspondant (fiche calculée par le worker, sans IA) ──

  /** Fiche du correspondant (vue du mail ou atlas/correspondant) ; null = expéditeur sans adresse. */
  private afficherCorrespondant(f: FicheCorrespondant | null): void {
    const host = this.$('agent-correspondant');
    const it = this.item;
    if (!host || !it || this.destroyed) return;
    if (!f) { host.innerHTML = `<p class="agent-muted">${it.fromEmail ? 'Fiche ATLAS indisponible.' : 'Expéditeur inconnu.'}</p>`; return; }
    if (f.interne) {
      host.innerHTML = `<div class="agent-corr-name">${escapeHtml(it.fromName || f.email)}</div><div class="agent-muted">Collègue GOOD VIBES</div>`;
      return;
    }
    const details: string[] = [];
    const n = f.projetsEnCours.length;
    if (n) details.push(`${n} projet${n > 1 ? 's' : ''} en cours`);
    // Tu ou vous : le calcul de la rédaction (registreComplet). Worker pas encore à jour : ton de la fiche, s'il est clair.
    const tu = f.registre ? f.registre.tu : f.registre === undefined && f.ton === 'Amical' ? true : f.registre === undefined && f.ton === 'Professionnel' ? false : null;
    if (tu !== null) details.push(tu ? 'tutoiement' : 'vouvoiement');
    if (f.langue) details.push(`langue ${f.langue}`);
    const fiche = this.$('agent-fiche-contact');
    if (fiche && fiche.dataset.email !== f.email.toLowerCase()) { fiche.dataset.email = f.email.toLowerCase(); void renderFicheContact(fiche, { email: f.email }); }
    host.innerHTML = `
      <div class="agent-corr-name">${escapeHtml(f.nom || it.fromName || f.email)}${f.societe ? ` · ${escapeHtml(f.societe)}` : ''}${f.categorie ? ` <span class="agent-muted">(${escapeHtml(f.categorie.toLowerCase())})</span>` : ''}</div>
      ${f.fonction ? `<div class="agent-muted">${escapeHtml(f.fonction)}</div>` : ''}
      ${details.length ? `<div class="agent-muted">${escapeHtml(details.join(' · '))}</div>` : ''}
      ${f.connu ? '' : '<div class="agent-muted">Pas encore de fiche dans ATLAS.</div>'}
      <button type="button" class="btn btn-secondary btn-block agent-btn" id="agent-corr-open">Ouvrir dans ATLAS</button>
    `;
    this.$('agent-corr-open')?.addEventListener('click', () => {
      if (n === 1) openExternal(lienEcranAtlas('projets', { id: f.projetsEnCours[0].id }));
      else this.openInAtlas();
    });
  }

  /** Fiche seule (la vue ne l'avait pas prête) ; worker plus ancien : calcul d'avant dans le volet. */
  private async correspondantSeul(): Promise<void> {
    const it = this.item;
    if (!it?.fromEmail) { this.afficherCorrespondant(null); return; }
    try {
      const f = await fetchCorrespondant(it.fromEmail, it.fromName);
      if (!this.destroyed && this.item === it) this.afficherCorrespondant(f);
    } catch (e) {
      if (this.destroyed) return;
      if (e instanceof AtlasError && e.status === 404) { void this.loadCorrespondant(); return; }
      this.afficherCorrespondant(null);
    }
  }

  /** Ancien calcul dans le volet (tables entières) : seulement si le worker n'a pas encore la route correspondant. */
  private async loadCorrespondant(): Promise<void> {
    const host = () => this.$('agent-correspondant');
    const it = this.item;
    if (!it || !host()) return;
    const email = (it.fromEmail || '').toLowerCase();
    if (!email) { host()!.innerHTML = '<p class="agent-muted">Expéditeur inconnu.</p>'; return; }
    const domain = email.split('@')[1] || '';
    if (domain === 'vibes.lu') {
      host()!.innerHTML = `<div class="agent-corr-name">${escapeHtml(it.fromName || email)}</div><div class="agent-muted">Collègue GOOD VIBES</div>`;
      return;
    }
    try {
      const [contacts, tiers] = await Promise.all([getAllContacts().catch(() => []), getAllTiers().catch(() => [])]);
      const contact = contacts.find(c => (c.email || '').toLowerCase() === email);
      let tier = contact?.relationSociete
        ? tiers.find(t => (t.relation || '').toLowerCase() === contact.relationSociete.toLowerCase())
        : undefined;
      if (!tier && domain && !GENERIC_DOMAINS.has(domain)) {
        tier = tiers.find(t => (t.email || '').toLowerCase().endsWith(`@${domain}`));
      }
      const company = contact?.relationSociete || tier?.relation || '';
      const [projets, profile] = await Promise.all([
        company ? getProjetsByClient(company).catch(() => []) : Promise.resolve([]),
        fetchContactArgoProfile(email).catch(() => null),
      ]);
      if (this.destroyed || !host()) return;
      const enCours = projets.filter(p => !CLOSED_STATUS.test(p.statut || ''));
      const name = contact?.personneDeContact || it.fromName || email;
      const details: string[] = [];
      if (enCours.length) details.push(`${enCours.length} projet${enCours.length > 1 ? 's' : ''} en cours`);
      if (profile?.tonPrefere === 'Amical') details.push('tutoiement');
      else if (profile?.tonPrefere === 'Professionnel') details.push('vouvoiement');
      if (profile?.languePreferee) details.push(`langue ${profile.languePreferee}`);
      const known = !!(contact || tier);
      const fiche = this.$('agent-fiche-contact');
      if (fiche) void renderFicheContact(fiche, { email });
      host()!.innerHTML = `
        <div class="agent-corr-name">${escapeHtml(name)}${company ? ` · ${escapeHtml(company)}` : ''}${tier?.categorie ? ` <span class="agent-muted">(${escapeHtml(tier.categorie.toLowerCase())})</span>` : ''}</div>
        ${contact?.fonction ? `<div class="agent-muted">${escapeHtml(contact.fonction)}</div>` : ''}
        ${details.length ? `<div class="agent-muted">${escapeHtml(details.join(' · '))}</div>` : ''}
        ${known ? '' : '<div class="agent-muted">Pas encore de fiche dans ATLAS.</div>'}
        <button type="button" class="btn btn-secondary btn-block agent-btn" id="agent-corr-open">Ouvrir dans ATLAS</button>
      `;
      this.$('agent-corr-open')?.addEventListener('click', () => {
        if (enCours.length === 1) openExternal(lienEcranAtlas('projets', { id: enCours[0].id }));
        else this.openInAtlas();
      });
    } catch (e) {
      if (this.destroyed || !host()) return;
      host()!.innerHTML = `<div class="agent-corr-name">${escapeHtml(it.fromName || email)}</div><div class="agent-muted">Fiche ATLAS indisponible.</div>`;
      const fiche = this.$('agent-fiche-contact');
      if (fiche) void renderFicheContact(fiche, { email });
      console.warn('[AgentPanel] correspondant :', e);
    }
  }
}
