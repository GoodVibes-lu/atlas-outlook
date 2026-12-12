/**
 * mail.ts · L'écran « un mail » du volet (refonte du 12/12/2026, maquette validée par Charles).
 *
 * Une question, une phrase, ce qu'ARGO a préparé, une action jaune, son résultat avec « Annuler », puis la
 * réponse prête ou le mail suivant. Tout le reste est dans « Plus ». Aucun appel IA à l'ouverture : l'état
 * et le dossier viennent du worker, qui les a préparés à l'arrivée du mail. Ce que l'écran dit est décidé
 * par modele-mail.ts ; ici : lecture, clics, résultats.
 */
import { autresParticipants, monAdresse, ouvrirReponse } from '../api/repondre';
import {
  annulerAction, decideExpediteur, executerAction, fetchActions, fetchAgentState, fetchDetections, fetchListe, invalidateJournee, lireEtatAgent,
  rangerDansDossier, type AgentStateResult,
} from '../api/agent';
import { archiverMail, annulerTraite, marquerTraite, reporterDemain, type MailCourant, type ResultatAction } from '../api/actions-mail';
import { annulerCreation, creerDepuisDossier, creerTacheSuite, lireDossier, suivreCreation, type CreationDossier, type DossierVolet, type SuiteVolet } from '../api/dossier';
import type { InboxMessageState } from '../api/inbox-agent.types';
import type { ActionFaite, ActionProposee } from '../api/inbox-actions.types';
import { fetchCorrespondant, lireVueMail, memoriserVue, statutDuProjet, vueMemorisee, type VueMail } from '../api/vue-mail';
import { changerProjet, delierProjet, lierEtClasser } from '../api/projet-mail';
import { fetchCreneauxRdv, propositionRdv, type CreneauRdv } from '../api/parite';
import { annulerTraite as annulerTraiteRange, fetchTraites, rangerTraite, type TraiteARanger } from '../api/tableau';
import { AtlasError, humanError } from '../api/net';
import { isMobile, openExternal } from '../api/platform';
import { lienEcranAtlas } from '../api/worker';
import { copierTexte, lienAtlasOuvrable, renderDetections } from '../components/agent-outils';
import { monterSuiteOffre, renderDossierProjet } from '../components/agent-dossiers';
import { renderEquipe } from '../components/agent-equipe';
import { renderSecurite } from '../components/agent-securite';
import { openAgentMail } from '../components/agent-lists';
import type { BoutonAction } from '../components/action-mail';
import { showToast } from '../taskpane';
import { icon } from '../ui/icons';
import { attenteHtml, enParagraphes, erreurHtml, faitHtml, h, ligneHtml } from './dom';
import { composerEcran, estBruit, faitSuite, type Action, type EcranDuMail, type Ligne } from './modele-mail';
import { ouvrirPlus } from './plus';
import type { CtxSous } from './sous';

export interface Coque {
  userName: string;
  jour: () => void;
  tableau: (seance?: boolean) => void;
  reglages: () => void;
  bug: (ecran: string) => void;
}

export interface MailOuvert {
  messageId: string;
  itemId: string;
  conversationId: string;
  subject: string;
  fromEmail: string;
  fromName: string;
  mailbox: string;
}

/** Mail affiché par Outlook ; null : aucun (ou un rendez-vous). */
export function mailOuvert(): MailOuvert | null {
  try {
    const item = Office.context.mailbox?.item as any;
    if (!item || typeof item.subject === 'object') return null;
    if (!item.internetMessageId && !item.itemId) return null;
    return {
      messageId: String(item.internetMessageId || ''),
      itemId: String(item.itemId || ''),
      conversationId: String(item.conversationId || ''),
      subject: String(item.subject || ''),
      fromEmail: String(item.from?.emailAddress || ''),
      fromName: String(item.from?.displayName || ''),
      mailbox: monAdresse(),
    };
  } catch { return null; }
}

interface Resultat {
  texte: string;
  apres?: Ligne[];
  annuler?: () => Promise<void>;
  /** Écran d'ATLAS à voir. */
  lien?: string;
  /** Suite à montrer sous le résultat (offre déposée, dossier à créer). */
  suite?: (zone: HTMLElement) => void;
  /** Réponse déjà ouverte ou envoyée : on passe au mail suivant. */
  repondu?: boolean;
}

/** Relectures espacées tant que l'agent lit le mail. */
const RELECTURES_MS = [5000, 15_000, 30_000];
const memeAdresse = (a: string, b: string) => !!a && a.toLowerCase() === b.toLowerCase();
const chemin = (c: string) => c.split('/').map(x => x.trim()).filter(Boolean).join(' / ');

export class EcranMail {
  private racine!: HTMLElement;
  private sous: { destroy?: () => void; rafraichir?: () => void | Promise<void> } | null = null;
  private fermerPlus: (() => void) | null = null;
  private detruit = false;
  private minuterie: number | null = null;
  private essais = 0;
  private boite: string;
  private vue: VueMail | null = null;
  private lu: AgentStateResult | null = null;
  private dossier: DossierVolet | SuiteVolet | null | undefined = undefined;
  private cartes: ActionProposee[] | undefined = undefined;
  private faites: ActionFaite[] = [];
  /** Pourquoi les actions n'ont pas pu être lues (vide : elles l'ont été). */
  private panne = '';
  private traite: TraiteARanger | null = null;
  private suitesFaites = new Set<number>();
  private resultat: Resultat | null = null;
  private erreur = '';
  private occupe = false;
  private creneaux: CreneauRdv[] | null = null;
  private creneauxChoisis = new Set<number>();
  private texteReponse = '';
  private rangeDans = '';
  private ecran: EcranDuMail | null = null;
  private readonly mobile = isMobile();

  constructor(private readonly host: HTMLElement, private readonly item: MailOuvert, private readonly coque: Coque) {
    this.boite = item.mailbox;
    this.squelette();
    void this.lire(true);
    void this.lireCartes();
    void this.lireDossier();
    const equipe = this.$('equipe');
    if (equipe) void renderEquipe(equipe, { messageId: item.messageId, onInfo: showToast, onChange: () => invalidateJournee() });
  }

  destroy(): void {
    this.detruit = true;
    this.sous?.destroy?.();
    this.fermerPlus?.();
    if (this.minuterie !== null) window.clearTimeout(this.minuterie);
  }

  /** Écran d'où part un signalement de bug. */
  get nom(): string { return this.host.querySelector<HTMLElement>('[data-ecran]:not([hidden])')?.dataset.titre || 'Ce mail'; }

  private $(cle: string): HTMLElement | null { return this.racine.querySelector<HTMLElement>(`[data-zone="${cle}"]`); }

  private squelette(): void {
    const tard = !this.envoye();
    this.host.innerHTML = `
      <div class="s" data-ecran="mail" data-titre="Ce mail">
        <div data-zone="securite" hidden></div>
        <div data-zone="corps">${attenteHtml('Lecture du mail')}</div>
        <div data-zone="suite"></div>
        <div data-zone="contexte"></div>
        <div data-zone="equipe" hidden></div>
        <div data-zone="detections" hidden></div>
      </div>
      <div class="s" data-ecran="sous" hidden></div>
      <div class="pied" style="--n:${tard ? 4 : 3}">
        ${this.mobile ? '' : `<button type="button" data-a="repondre">${icon('reply', 19)}Répondre</button>`}
        ${tard ? `<button type="button" data-a="tard" title="Revient demain à 8 h">${icon('clock', 19)}Plus tard</button>` : ''}
        <button type="button" data-a="traite">${icon('check', 19)}Traité</button>
        <button type="button" data-a="plus" aria-haspopup="dialog" aria-expanded="false">${icon('more', 19)}Plus</button>
      </div>`;
    this.racine = this.host.querySelector<HTMLElement>('[data-ecran="mail"]')!;
    this.racine.addEventListener('click', ev => {
      const b = (ev.target as HTMLElement).closest<HTMLButtonElement>('button[data-a], button[data-l], button[data-cr]');
      if (b && this.racine.contains(b)) void this.clic(b);
    });
    this.host.querySelector('.pied')!.addEventListener('click', ev => {
      const b = (ev.target as HTMLElement).closest<HTMLButtonElement>('button[data-a]');
      if (b) void this.clic(b);
    });
  }

  // ── Lectures (aucune n'appelle l'IA) ──

  private async lire(premiere = false): Promise<void> {
    const it = this.item;
    if (premiere) {
      const memo = vueMemorisee(it.messageId);
      if (memo) { this.vue = { ...memo, projet: null, dossier: null, reponse: null, pret: null, traite: null }; this.lu = lireEtatAgent(memo.etat); this.dessiner(); }
    }
    // Le serveur est réinterrogé seul pendant quelques secondes : on le dit, au lieu d'un chargement muet.
    window.setTimeout(() => {
      const corps = this.$('corps');
      if (!this.detruit && !this.lu && corps) corps.innerHTML = `<h2 class="q">${h(it.fromName || 'Ce mail')}</h2><p class="dit" role="status">ATLAS met du temps à répondre.</p><button type="button" class="b" data-a="actualiser">Actualiser</button>${attenteHtml('Lecture du mail', 2)}`;
    }, 4000);
    try {
      const v = await lireVueMail({ messageId: it.messageId, conversationId: it.conversationId, from: it.fromEmail, nom: it.fromName, sujet: it.subject });
      if (this.detruit) return;
      memoriserVue(it.messageId, v);
      this.vue = v;
      this.appliquerEtat(lireEtatAgent(v.etat));
      this.traite = v.traite && v.traite.statut === 'a_ranger' ? v.traite : null;
      const secu = this.$('securite');
      if (secu && (v.securite || v.aCharger.includes('securite'))) void renderSecurite(secu, { messageId: it.messageId, onInfo: showToast, ...(v.securite ? { reponse: v.securite } : {}) });
      if (v.aCharger.includes('traite')) void fetchTraites(it.messageId).then(r => { this.traite = r.traites?.find(t => t.statut === 'a_ranger') || null; this.dessiner(); }).catch(() => undefined);
      if (!v.correspondant && v.aCharger.includes('correspondant') && it.fromEmail) void fetchCorrespondant(it.fromEmail, it.fromName).then(f => { if (this.vue === v && f) { v.correspondant = f; this.dessiner(); } }).catch(() => undefined);
    } catch (e) {
      if (this.detruit) return;
      console.warn('[EcranMail] vue du mail indisponible :', e instanceof AtlasError ? e.detail || e.message : e);
      const secu = this.$('securite');
      if (secu) void renderSecurite(secu, { messageId: it.messageId, onInfo: showToast });
      this.appliquerEtat(await fetchAgentState(it.messageId, ''));
    }
    this.dessiner();
  }

  private appliquerEtat(r: AgentStateResult): void {
    if (this.detruit) return;
    this.lu = r;
    if (r.kind === 'pending') {
      const delai = RELECTURES_MS[this.essais++];
      if (delai !== undefined) this.minuterie = window.setTimeout(() => void this.relire(), delai);
      return;
    }
    if (r.kind !== 'state') return;
    const s = r.state as InboxMessageState;
    if (!this.item.conversationId && s.conversationId) this.item.conversationId = s.conversationId;
    // Mail d'une boîte partagée (good@) : tout vise cette boîte, jamais la boîte personnelle.
    if (s.mailbox && !memeAdresse(s.mailbox, this.boite)) {
      this.boite = s.mailbox;
      void this.lireCartes();
      void this.lireDossier();
    }
    const tard = this.host.querySelector<HTMLButtonElement>('.pied [data-a="tard"]');
    if (tard && this.partagee()) { tard.remove(); this.host.querySelector<HTMLElement>('.pied')!.style.setProperty('--n', '3'); }
    const det = this.$('detections');
    if (det) {
      if (s.detections) renderDetections(det, s.detections);
      else if (s.regle === 'rebond' || s.regle === 'reponse-automatique') fetchDetections(s.messageId, s.mailbox).then(d => { if (!this.detruit) renderDetections(det, d); }).catch(() => undefined);
    }
  }

  private async relire(): Promise<void> {
    this.minuterie = null;
    this.appliquerEtat(await fetchAgentState(this.item.messageId, ''));
    this.dessiner();
    if (this.lu?.kind === 'state') { void this.lireCartes(); void this.lireDossier(); }
  }

  private async lireCartes(): Promise<void> {
    const boite = this.boite;
    let lues: ActionProposee[] = [];
    let faites: ActionFaite[] = [];
    let panne = '';
    try {
      const r = await fetchActions(this.item.messageId, boite);
      faites = r.faites;
      const types = new Set(faites.filter(f => !f.annuleLe).map(f => String(f.type)));
      lues = r.actions.filter(a => a?.type && !types.has(a.type));
    } catch (e) {
      console.warn('[EcranMail] actions indisponibles :', e);
      panne = humanError(e);
    }
    if (this.detruit || boite !== this.boite) return;
    this.panne = panne;
    if (panne) { this.dessiner(); return; } // les actions déjà lues restent ; jamais « Archiver » par défaut sur une panne
    this.cartes = lues;
    this.faites = faites;
    this.dessiner();
  }

  private async lireDossier(): Promise<void> {
    const boite = this.boite;
    let d: DossierVolet | SuiteVolet | null = null;
    try { d = await lireDossier(this.item.messageId, this.partagee() ? boite : undefined); }
    catch (e) { console.warn('[EcranMail] dossier indisponible :', e); }
    if (this.detruit || boite !== this.boite) return;
    this.dossier = d;
    if (d?.type === 'demande' && d.creation?.equipe === 'en-cours') this.suivre();
    this.dessiner();
  }

  /** Après une écriture (ici ou ailleurs) : tout est relu ; le résultat qui vient d'être montré reste. */
  rafraichir(): void {
    if (this.detruit) return;
    void this.lire();
    void this.lireCartes();
    void this.lireDossier();
    void this.sous?.rafraichir?.();
  }

  // ── Ce que sait l'écran ──

  private etat(): InboxMessageState | null { return this.lu?.kind === 'state' ? (this.lu.state as InboxMessageState) : null; }
  private envoye(): boolean { return memeAdresse(this.item.fromEmail, this.item.mailbox); }
  private partagee(): boolean { return !memeAdresse(this.boite, this.item.mailbox); }
  private boiteSiPartagee(): { mailbox?: string } { return this.partagee() ? { mailbox: this.boite } : {}; }
  private pieces(): Array<{ id?: string; nom: string; octets: number; isInline?: boolean }> {
    try {
      const atts = (Office.context.mailbox?.item as any)?.attachments;
      return Array.isArray(atts) ? atts.map((a: any) => ({ id: a?.id ? String(a.id) : undefined, nom: String(a?.name || ''), octets: Number(a?.size) || 0, isInline: !!a?.isInline })) : [];
    } catch { return []; }
  }
  private restId(): string {
    const g = this.etat()?.graphId;
    if (g) return g;
    try { return Office.context.mailbox.convertToRestId(this.item.itemId, Office.MailboxEnums.RestVersion.v2_0); } catch { return this.item.itemId; }
  }
  private mailCourant(): MailCourant {
    return { messageId: this.item.messageId, restId: this.restId(), conversationId: this.item.conversationId, ...this.boiteSiPartagee() };
  }
  private reponseTexte(): string { return this.texteReponse || this.dossier?.reponse || this.vue?.reponse?.texte || ''; }

  /** Actions lues, plus celle du parcours préparé à l'arrivée si elle n'y est pas. */
  private actions(): ActionProposee[] | undefined {
    if (!this.cartes) return undefined;
    const p = this.vue?.pret?.parcours;
    const a = p && !p.fait ? p.action : null;
    if (!a || this.cartes.some(c => c.type === a.type) || this.faites.some(f => f.type === a.type && !f.annuleLe)) return this.cartes;
    return [...this.cartes, { type: a.type, libelle: a.libelle, confiance: a.confiance, donnees: {}, apercu: a.apercu || p!.note || '', ...(a.avertissements?.length ? { avertissements: a.avertissements } : {}) } as ActionProposee];
  }

  private composer(): EcranDuMail {
    const s = this.etat();
    const p = this.vue?.projet || null;
    const d = this.dossier;
    const dossier = d?.type === 'suite' ? { ...d, actions: d.actions.map(a => (this.suitesFaites.has(a.index) ? { ...a, faite: true } : a)) } : d;
    return composerEcran({
      etat: s ? {
        pile: String(s.pile), categorie: String(s.categorie || ''), resume: s.resume, urgence: s.urgence, besoinReponse: s.besoinReponse, langue: s.langue,
        engagements: s.engagements, ...(s.actionProbable ? { actionProbable: { type: String(s.actionProbable.type) } } : {}),
        ...(s.marqueTraiteLe ? { marqueTraiteLe: s.marqueTraiteLe } : {}), brouillonDepose: !!(s.brouillon?.cree && s.brouillon.graphId),
      } : null,
      dossier, cartes: this.actions(), faites: this.faites,
      projet: p ? { id: p.id, libelle: p.libelle, statut: statutDuProjet(p) } : null,
      ...(this.traite?.destination?.chemin ? { aRanger: chemin(this.traite.destination.chemin) } : {}),
      reponse: !!this.reponseTexte() || !!this.vue?.reponsesCourtes?.length,
      envoye: this.envoye(), interne: !!this.vue?.correspondant?.interne, pieces: this.pieces().some(x => !x.isInline), mobile: this.mobile,
      ...(this.vue?.resumeFil?.lignes.length ? { nbFil: this.vue.resumeFil.nbMails } : {}),
    });
  }

  // ── Dessin ──

  private dessiner(): void {
    const corps = this.$('corps');
    if (!corps || this.detruit) return;
    if (!this.lu) return;
    const e = this.ecran = this.composer();
    const s = this.etat();
    let html = '';
    if (!s && !this.resultat) {
      if (this.lu.kind === 'pending' && this.essais <= RELECTURES_MS.length) {
        corps.innerHTML = `<h2 class="q">ARGO lit ce mail</h2><p class="dit">Quelques secondes.</p>${attenteHtml('Lecture en cours')}`;
        this.dessinerContexte(false);
        return;
      }
      e.titre = this.envoye() ? e.titre : this.item.fromName || 'Ce mail';
      e.phrase = this.lu.kind === 'non_analyse' && this.lu.raison === 'ancien' ? 'Mail ancien, pas lu par ARGO.'
        : 'Pas encore lu par ARGO.';
      if (this.lu.kind === 'pending') html += '<button type="button" class="b" data-a="actualiser">Actualiser</button>';
    }
    const lu = s?.langue === 'LU' ? ' <button type="button" class="lien" data-a="traduire">Mail en luxembourgeois</button>' : '';
    html = `<h2 class="q">${h(e.titre)}${(s?.urgence || 0) >= 3 ? ' <span class="urgent">Urgent</span>' : ''}</h2>${e.phrase || lu ? `<p class="dit">${h(e.phrase)}${lu}</p>` : ''}${html}`;

    const r = this.resultat || this.dejaFait();
    // Serveur ou réseau absent : une phrase, un bouton. Aucune action n'est proposée sur un mail mal lu.
    const panne = !r && (this.lu.kind === 'error' ? this.lu.message : !this.cartes?.length && !this.dossier ? this.panne : '');
    this.racine.toggleAttribute('data-panne', !!panne);
    if (panne) {
      if (!this.occupe) corps.innerHTML = `<h2 class="q">${h(s ? e.titre : this.item.fromName || 'Ce mail')}</h2><p class="dit" role="alert">${h(panne)}</p><button type="button" class="b j" data-a="actualiser">Actualiser</button>`;
      this.dessinerContexte(!!this.vue);
      return;
    }
    if (this.erreur) html += erreurHtml(this.erreur);
    if (r) {
      html += faitHtml(r.texte, !!r.annuler);
      if (r.apres?.length) html += `<div class="carte">${r.apres.map(l => ligneHtml(l)).join('')}</div>`;
      if (r.lien) html += '<button type="button" class="b" data-a="voir">Voir dans ATLAS</button>';
      const suite = this.suiteApres(r, e);
      html += suite;
    } else {
      if (e.principale?.action.quoi === 'rdv') html += this.creneauxHtml();
      else if (e.lignes.length) html += `<div class="carte">${e.lignes.map((l, i) => ligneHtml(l, l.geste ? `data-l="${i}"` : '')).join('')}</div>`;
      if (e.attente) html += attenteHtml('Préparation', 2);
      else if (e.principale) html += this.boutonHtml(e);
    }
    // Un geste en cours garde son bouton : rien n'est redessiné sous le doigt.
    if (!this.occupe) corps.innerHTML = html;
    this.dessinerContexte(!e.bruit && s?.pile !== 'a_filtrer' && (!!this.vue || this.lu.kind !== 'state'));
  }

  private boutonHtml(e: EcranDuMail): string {
    const p = e.principale!;
    const bloque = p.action.quoi === 'rdv' && this.creneaux === null;
    return `<button type="button" class="b j" data-a="agir" ${bloque ? 'disabled' : ''}>${h(p.libelle)}</button>
      ${p.action.quoi === 'filtrer' ? '<button type="button" class="b" data-a="refuser">Refuser</button>' : ''}
      ${p.note ? `<p class="note">${h(p.note)}</p>` : ''}
      ${p.action.quoi === 'rdv' ? '<button type="button" class="lien centre" data-a="rdv-detail">Lieu et durée</button>' : ''}
      ${e.autres ? `<button type="button" class="lien centre" data-a="autres">${e.autres > 1 ? `${e.autres} autres actions` : 'Autre action possible'}</button>` : ''}`;
  }

  private suiteApres(r: Resultat, e: EcranDuMail): string {
    const texte = !r.repondu && !e.bruit && !this.envoye() && !this.mobile && !!this.reponseTexte();
    const reste = e.principale && !['suivant', 'reponse', 'archiver', 'lier', 'preparer', 'filtrer', 'relance', 'ranger-repondu'].includes(e.principale.action.quoi) && !e.attente ? e.principale : null;
    // Une autre action attend encore sur ce mail (2e correction, tâche…) : elle passe devant.
    if (reste && !r.repondu) return `<button type="button" class="b j" data-a="agir">${h(reste.libelle)}</button>${texte ? '<button type="button" class="b" data-a="repondre">Lire la réponse prête</button>' : ''}<button type="button" class="b" data-a="suivant">Mail suivant</button>`;
    return texte
      ? '<button type="button" class="b j" data-a="repondre">Lire la réponse prête</button><button type="button" class="b" data-a="suivant">Mail suivant</button>'
      : '<button type="button" class="b j" data-a="suivant">Mail suivant</button>';
  }

  /** Ce qui est déjà fait sur ce mail, relu du worker : le résultat et son « Annuler » restent à la réouverture. */
  private dejaFait(): Resultat | null {
    const d = this.dossier;
    if (d?.type === 'demande' && d.creation) return this.resultatCreation(d.creation);
    const f = this.faites.find(x => !x.annuleLe);
    if (f) {
      const autres = this.faites.filter(x => x !== f && !x.annuleLe).slice(0, 3).map((x): Ligne => ({ ton: 'ok', titre: x.resume || 'Action faite' }));
      return {
        texte: f.resume || 'Fait', ...(autres.length ? { apres: autres } : {}), ...(lienAtlasOuvrable(f.lien) ? { lien: lienAtlasOuvrable(f.lien) } : {}),
        ...(f.annulable && f.actionId ? { annuler: () => annulerAction(f.actionId) } : {}),
      };
    }
    const s = this.etat();
    if (s?.marqueTraiteLe) return { texte: 'Traité', annuler: () => annulerTraite({ lus: [{ messageId: this.item.messageId, graphId: this.restId() }], ...this.boiteSiPartagee() }) };
    return null;
  }

  private resultatCreation(c: CreationDossier): Resultat {
    const jours = c.jours ? `${c.jours} journée${c.jours > 1 ? 's' : ''} Event Staff créée${c.jours > 1 ? 's' : ''}` : '';
    const equipe: Record<CreationDossier['equipe'], string> = { sans: 'Projet ouvert dans ATLAS', 'en-cours': 'Équipe en préparation…', fait: jours || c.equipeDetail || 'Équipe préparée', echec: c.equipeDetail || 'Équipe à préparer dans ATLAS' };
    return {
      texte: c.mailLie ? 'Projet créé, mail lié' : 'Projet créé',
      apres: [
        { ton: c.equipe === 'echec' ? 'alerte' : 'ok', titre: c.numero ? `#${c.numero} ${c.libelle.replace(/^#\d+\s*/, '')}` : c.libelle, detail: equipe[c.equipe] },
        ...(!c.mailLie ? [{ ton: 'alerte', titre: 'Mail pas encore lié', ...(c.mailDetail ? { detail: c.mailDetail } : {}) } as Ligne] : []),
      ],
      lien: lienEcranAtlas('projets', { id: c.projetId }),
      annuler: async () => { await annulerCreation(this.item.messageId, this.partagee() ? this.boite : undefined); if (this.dossier?.type === 'demande') this.dossier.creation = null; },
    };
  }

  private dessinerContexte(visible: boolean): void {
    const z = this.$('contexte');
    if (!z) return;
    if (!visible) { z.innerHTML = ''; return; }
    const p = this.vue?.projet || null;
    const statut = p ? statutDuProjet(p) : null;
    const d = this.dossier;
    const aCreer = !p && d?.type === 'demande' && !d.creation && d.projet.mode === 'creer';
    const projet = p ? p.libelle : aCreer ? 'À créer' : 'Aucun';
    const dos = this.vue?.dossier;
    const cible = this.rangeDans || dos?.existant?.chemin || dos?.propose || '';
    const auto = this.vue?.pret?.auto;
    const range = !!this.rangeDans || !!auto?.range;
    z.innerHTML = `<div class="carte ctx" data-statut="${statut || ''}">
      <div class="l"><em>Projet</em>${p ? `<button type="button" class="val" data-a="projet-voir">${h(projet)}</button>` : `<div>${h(projet)}</div>`}
        <button type="button" class="lien" data-a="projet">${p ? 'Changer' : 'Lier'}</button>
        ${statut === 'propose' ? '<small>Proposé, pas encore lié</small>' : statut === 'retenu' ? '<small>Retenu pour ce fil</small>' : auto?.lie ? '<small>Lié seul, comme demandé</small>' : ''}</div>
      <div class="l"><em>Dossier</em>${cible ? `<button type="button" class="val" data-a="dossier-choisir">${h(chemin(cible))}</button>` : '<div>À choisir</div>'}
        ${range ? '<button type="button" class="lien" data-a="dossier-choisir">Changer</button>' : cible && p ? '<button type="button" class="lien" data-a="dossier">Ranger</button>' : '<button type="button" class="lien" data-a="dossier-choisir">Choisir</button>'}</div>
    </div>`;
  }

  // ── Créneaux d'un rendez-vous ──

  private creneauxHtml(): string {
    if (this.creneaux === null) { if (!this.occupe) void this.lireCreneaux(); return attenteHtml('Créneaux libres', 3); }
    if (!this.creneaux.length) return '<p class="note">Aucun créneau libre : la réponse demandera ses disponibilités.</p>';
    return `<div class="carte">${this.creneaux.map((c, i) => {
      const on = this.creneauxChoisis.has(i);
      return `<button type="button" class="l" data-cr="${i}" aria-pressed="${on}"><span class="r${on ? '' : ' n'}" aria-hidden="true">${on ? '✓' : ''}</span><div><b>${h(c.libelle)}</b></div></button>`;
    }).join('')}</div>`;
  }

  private lectureCreneaux = false;
  private async lireCreneaux(): Promise<void> {
    if (this.lectureCreneaux) return;
    this.lectureCreneaux = true;
    try {
      const r = await fetchCreneauxRdv(this.item.messageId, this.boite || undefined, 60);
      const libres = r.creneaux.filter(c => !c.conflit);
      const proposes = libres.filter(c => c.propose);
      this.creneaux = [...proposes, ...libres.filter(c => !c.propose)].slice(0, 4);
      this.creneauxChoisis = new Set(this.creneaux.map((_, i) => i).filter(i => (proposes.length ? this.creneaux![i].propose : i < 2)));
    } catch (e) { this.creneaux = []; this.erreur = `Agenda indisponible. ${humanError(e)}`; }
    this.dessiner();
  }

  // ── Clics ──

  private async clic(b: HTMLButtonElement): Promise<void> {
    if (b.dataset.cr !== undefined) {
      const i = Number(b.dataset.cr);
      if (this.creneauxChoisis.has(i)) this.creneauxChoisis.delete(i); else this.creneauxChoisis.add(i);
      this.dessiner();
      this.racine.querySelector<HTMLButtonElement>(`[data-cr="${i}"]`)?.focus();
      return;
    }
    if (b.dataset.l !== undefined) { const g = this.ecran?.lignes[Number(b.dataset.l)]?.geste; if (g) await this.agir(g, b); return; }
    switch (b.dataset.a) {
      case 'agir': if (this.ecran?.principale) await this.agir(this.ecran.principale.action, b); return;
      case 'annuler': await this.annuler(b); return;
      case 'refuser': await this.filtrer('refuser', b); return;
      case 'actualiser': this.essais = 0; this.lu = null; this.$('corps')!.innerHTML = attenteHtml('Lecture du mail'); void this.lire(); void this.lireCartes(); void this.lireDossier(); return;
      case 'autres': await this.ouvrir('actions'); return;
      case 'rdv-detail': await this.ouvrir('rdv'); return;
      case 'traduire': await this.ouvrir('traduire'); return;
      case 'repondre': await this.ouvrir('reponse'); return;
      case 'suivant': await this.suivant(b); return;
      case 'voir': { const r = this.resultat || this.dejaFait(); if (r?.lien) openExternal(r.lien); return; }
      case 'projet': await this.ouvrir('projet'); return;
      case 'projet-voir': await this.ouvrir('fiche-projet'); return;
      case 'dossier': await this.geste(b, 'Rangement…', () => this.ranger()); return;
      case 'dossier-choisir': await this.ouvrir('dossier'); return;
      case 'tard': await this.geste(b, '', async () => this.depuis(await reporterDemain(this.mailCourant()), 'Revient demain à 8 h')); return;
      case 'traite': await this.geste(b, '', async () => this.depuis(await marquerTraite(this.mailCourant()), 'Traité')); return;
      case 'plus': this.plus(b); return;
    }
  }

  /** Un geste : bouton occupé, résultat sur place, ou l'erreur en clair ; jamais un succès non vérifié. */
  private async geste(b: HTMLButtonElement, pendant: string, faire: () => Promise<Resultat | null>): Promise<void> {
    if (this.occupe) return;
    const avant = b.innerHTML;
    this.occupe = true;
    this.erreur = '';
    b.disabled = true;
    b.setAttribute('aria-busy', 'true');
    if (pendant) b.textContent = pendant;
    try {
      const r = await faire();
      if (r) { this.resultat = r; const z = this.$('suite'); if (z) { z.innerHTML = ''; r.suite?.(z); } }
    } catch (e) {
      this.erreur = humanError(e);
    } finally {
      this.occupe = false;
      if (b.isConnected) { b.disabled = false; b.removeAttribute('aria-busy'); b.innerHTML = avant; }
      if (!this.detruit) { this.dessiner(); if (this.erreur || this.resultat) this.racine.scrollTop = 0; }
    }
  }

  private depuis(r: ResultatAction, texte: string): Resultat {
    return { texte: r.partiel ? r.message : texte, ...(r.annuler ? { annuler: r.annuler } : {}) };
  }

  private async annuler(b: HTMLButtonElement): Promise<void> {
    const r = this.resultat || this.dejaFait();
    if (!r?.annuler) return;
    await this.geste(b, 'Annulation…', async () => {
      await r.annuler!();
      this.resultat = null;
      this.rangeDans = '';
      for (const f of this.faites) if (f.resume === r.texte) f.annuleLe = new Date().toISOString();
      const s = this.etat();
      if (s) delete s.marqueTraiteLe;
      const z = this.$('suite');
      if (z) z.innerHTML = '';
      showToast('Annulé', 'info');
      return null;
    });
  }

  private async agir(a: Action, b: HTMLButtonElement): Promise<void> {
    switch (a.quoi) {
      case 'filtrer': return this.filtrer('accepter', b);
      case 'ranger-repondu': return this.geste(b, 'Rangement…', async () => {
        const r = await rangerTraite({ messageId: this.item.messageId });
        this.rangeDans = r.dossier.chemin;
        this.traite = null;
        return { texte: `Rangé dans ${chemin(r.dossier.chemin)}`, repondu: true, annuler: async () => { await annulerTraiteRange(this.item.messageId); } };
      });
      case 'creer': return this.creer(b);
      case 'assistant': return this.ouvrir('creer');
      case 'lier': return this.geste(b, 'Liaison…', () => this.lier(a.projetId, false));
      case 'suite': return this.faireSuite(a.index, b);
      case 'metier': return this.faireMetier(a.type, b);
      case 'choix': return this.ouvrir('actions');
      case 'rdv': return this.geste(b, 'ARGO prépare…', async () => {
        const choisis = [...this.creneauxChoisis].sort((x, y) => x - y).map(i => this.creneaux?.[i]?.debut).filter((x): x is number => typeof x === 'number');
        const p = await propositionRdv({ messageId: this.item.messageId, ...(this.boite ? { mailbox: this.boite } : {}), lieu: 'teams', duree: 60, creneaux: choisis });
        this.texteReponse = p.texte;
        await this.ouvrir('reponse');
        return null;
      });
      case 'geste': return this.faireGeste(a.bouton, b);
      case 'reponse': case 'preparer': return this.ouvrir('reponse', a.quoi === 'preparer');
      case 'relance': return this.ouvrir('relance');
      case 'resume': return this.ouvrir('resume');
      case 'archiver': return this.geste(b, 'Archivage…', () => this.archiver());
      case 'suivant': return this.suivant(b);
    }
  }

  private async filtrer(decision: 'accepter' | 'refuser', b: HTMLButtonElement): Promise<void> {
    const email = this.etat()?.from?.email || this.item.fromEmail;
    if (!email) return;
    await this.geste(b, '…', async () => {
      await decideExpediteur(email, decision);
      const s = this.etat();
      if (s) (s as { pile: string }).pile = decision === 'accepter' ? 'a_traiter' : 'bruit';
      return { texte: decision === 'accepter' ? 'Expéditeur accepté' : 'Expéditeur refusé', annuler: async () => { await decideExpediteur(email, decision === 'accepter' ? 'refuser' : 'accepter'); } };
    });
  }

  private async archiver(): Promise<Resultat> {
    return this.depuis(await archiverMail(this.mailCourant()), 'Archivé');
  }

  private async creer(b: HTMLButtonElement): Promise<void> {
    let assistant = false;
    await this.geste(b, 'Création…', async () => {
      try {
        const r = await creerDepuisDossier(this.item.messageId, this.partagee() ? this.boite : undefined);
        if (this.dossier?.type === 'demande') this.dossier.creation = r.creation;
        if (r.creation.equipe === 'en-cours') this.suivre();
        return null;
      } catch (e) {
        // Il manque une date ou un client : la fiche préremplie s'ouvre, jamais une création devinée.
        if (e instanceof AtlasError && e.status === 422) { assistant = true; return null; }
        throw e;
      }
    });
    if (assistant) await this.ouvrir('creer');
  }

  private suivi: number | null = null;
  private suivre(): void {
    if (this.suivi !== null) return;
    let n = 0;
    const tour = async () => {
      this.suivi = null;
      if (this.detruit || ++n > 40) return;
      try {
        const { creation } = await suivreCreation(this.item.messageId, this.partagee() ? this.boite : undefined);
        if (this.detruit || this.dossier?.type !== 'demande' || !this.dossier.creation) return;
        if (creation) this.dossier.creation = creation;
        if (creation && creation.equipe !== 'en-cours') { this.dessiner(); return; }
      } catch { /* nouvelle lecture au tour suivant */ }
      this.suivi = window.setTimeout(() => void tour(), 3000);
    };
    this.suivi = window.setTimeout(() => void tour(), 3000);
  }

  private async lier(projetId: string, changer: boolean): Promise<Resultat> {
    const ancien = this.vue?.projet && statutDuProjet(this.vue.projet) !== 'propose' ? this.vue.projet : null;
    const base = { messageId: this.item.messageId, projetId, ...(this.boite ? { mailbox: this.boite } : {}) };
    const r = changer && ancien ? await changerProjet({ ...base, ancienProjetId: ancien.id }) : await lierEtClasser(base);
    const ou = r.rangement?.dossier?.chemin || '';
    if (ou) this.rangeDans = ou;
    if (this.vue) this.vue.projet = { id: r.projet.id, libelle: r.projet.libelle, source: 'lie', statut: 'lie' };
    return {
      texte: ou ? 'Lié et rangé' : 'Lié au projet',
      apres: [{ ton: 'ok', titre: r.projet.libelle, ...(ou ? { detail: chemin(ou) } : {}) }, ...(r.rangementErreur ? [{ ton: 'alerte', titre: 'Mail pas rangé', detail: r.rangementErreur } as Ligne] : [])],
      annuler: async () => {
        await delierProjet({ messageId: this.item.messageId, projetId: r.projet.id, conversationId: this.item.conversationId, ...(r.rangement?.actionId ? { actionRangementId: r.rangement.actionId } : {}), ...(this.boite ? { mailbox: this.boite } : {}) });
        if (ancien && ancien.id !== r.projet.id) await lierEtClasser({ ...base, projetId: ancien.id, ranger: false });
        if (this.vue) this.vue.projet = ancien && ancien.id !== r.projet.id ? ancien : null;
      },
    };
  }

  private async ranger(): Promise<Resultat> {
    const d = this.vue?.dossier;
    const projetId = this.vue?.projet?.id;
    const cible = d?.existant ? { dossierId: d.existant.id } : { creer: { chemin: d?.propose || '', ...(projetId ? { projetId } : {}) } };
    const r = await rangerDansDossier({ messageId: this.item.messageId, ...(this.boite ? { mailbox: this.boite } : {}), ...cible, ...(projetId ? { projetId } : {}) });
    this.rangeDans = r.dossier.chemin;
    return { texte: `Rangé dans ${chemin(r.dossier.chemin)}`, ...(r.actionId ? { annuler: () => annulerAction(r.actionId!) } : {}) };
  }

  private async faireSuite(index: number, b: HTMLButtonElement): Promise<void> {
    const a = this.dossier?.type === 'suite' ? this.dossier.actions.find(x => x.index === index) : null;
    if (!a) return;
    await this.geste(b, '…', async () => {
      if (a.action === 'creer_tache') await creerTacheSuite(this.item.messageId, index, this.partagee() ? this.boite : undefined);
      else {
        const copie = a.points.length ? await copierTexte(a.points.map(p => `• ${p}`).join('\n')) : true;
        if (a.action === 'appeler' && a.tel) openExternal(`tel:${a.tel.replace(/[^+\d]/g, '')}`);
        else openExternal(lienAtlasOuvrable(a.lien) || lienEcranAtlas('accueil', { mail: this.item.messageId }));
        if (!copie) { this.suitesFaites.add(index); return { texte: 'Ouvert dans ATLAS', apres: a.points.map((p): Ligne => ({ ton: 'alerte', titre: p })) }; }
      }
      this.suitesFaites.add(index);
      return { texte: faitSuite(a) };
    });
  }

  private async faireMetier(type: string, b: HTMLButtonElement): Promise<void> {
    const a = this.actions()?.find(x => x.type === type);
    if (!a) return;
    let choisir = false;
    await this.geste(b, 'En cours…', async () => {
      const r = await executerAction({ messageId: this.item.messageId, ...(this.boite ? { mailbox: this.boite } : {}), type: a.type, donnees: a.donnees });
      if (!r.ok) {
        if (r.erreur === 'choix-requis') { choisir = true; return null; }
        throw new AtlasError('requete', r.resume || 'Action impossible : rien n\'a été fait.');
      }
      const d = (a.donnees || {}) as Record<string, any>;
      const ctx = { messageId: this.item.messageId, mailbox: this.boite, onInfo: showToast, ...(this.mobile ? {} : { repondre: (x: string) => this.repondreHtml(x) }) };
      const texte = /^facture/.test(a.type) && a.type !== 'facture-hors-projet' ? (/rangé dans/i.test(r.resume || '') ? 'Facture importée, mail rangé' : 'Facture importée')
        : a.type === 'devis-fournisseur' ? 'Offre déposée' : r.resume || 'Fait';
      this.faites = [...this.faites, { type: a.type, actionId: r.actionId || '', resume: r.resume || texte, at: new Date().toISOString(), annulable: !!r.actionId }];
      this.cartes = (this.cartes || []).filter(x => x.type !== a.type && !(/^facture/.test(a.type) && /^facture/.test(x.type)));
      return {
        texte: r.simule ? 'Simulé, rien n\'a été écrit' : texte,
        ...(texte !== r.resume && r.resume ? { apres: [{ ton: 'ok', titre: r.resume } as Ligne] } : {}),
        ...(lienAtlasOuvrable(r.cible?.lien, r.cible) ? { lien: lienAtlasOuvrable(r.cible?.lien, r.cible) } : {}),
        ...(r.actionId && !r.simule ? { annuler: () => annulerAction(r.actionId!) } : {}),
        suite: (zone: HTMLElement) => {
          if (a.type === 'devis-fournisseur' && !r.simule) monterSuiteOffre(zone, ctx, { devisId: String(d.devisId || ''), projetId: String(d.projetId || '') });
          if (r.dossierACreer?.chemin) {
            const z = document.createElement('div');
            zone.appendChild(z);
            void renderDossierProjet(z, { ...ctx, propose: r.dossierACreer.chemin, ...(r.dossierACreer.projetId ? { projetId: r.dossierACreer.projetId } : {}), ...(r.dossierACreer.mandatId ? { mandatId: r.dossierACreer.mandatId } : {}) });
          }
        },
      };
    });
    if (choisir) await this.ouvrir('actions');
  }

  private async faireGeste(x: BoutonAction, b: HTMLButtonElement): Promise<void> {
    const g = x.geste;
    if (g.quoi === 'archiver') { await this.geste(b, 'Archivage…', () => this.archiver()); return; }
    if (g.quoi === 'atlas') {
      const projet = g.avecProjet ? this.vue?.projet?.id : '';
      openExternal(lienEcranAtlas(g.avecProjet && !projet ? 'accueil' : g.ecran, projet ? { id: projet } : g.avecMail || g.avecProjet ? { mail: this.item.messageId } : {}));
      return;
    }
    const ONGLETS: Record<string, string> = { link: 'projet', info: 'fiche-projet', create: 'creer', ia: 'tri' };
    const SECTIONS: Record<string, string> = { rdv: 'rdv', tiers: 'tiers', offre: 'offre', pieces: 'pieces', prospection: 'prospection', classer: 'dossier' };
    await this.ouvrir(g.quoi === 'onglet' ? ONGLETS[g.onglet] : SECTIONS[g.section]);
  }

  private async suivant(b: HTMLButtonElement): Promise<void> {
    if (this.occupe) return;
    b.disabled = true;
    try {
      const liste = await fetchListe('a_traiter', 10);
      const el = liste.find(x => x.messageId !== this.item.messageId);
      if (!el || !openAgentMail(el)) this.coque.jour();
    } catch { this.coque.jour(); }
    finally { if (b.isConnected) b.disabled = false; }
  }

  /** Réponse préremplie d'Outlook : rien n'est envoyé. */
  private repondreHtml(html: string, tous?: boolean): void {
    try { ouvrirReponse(Office.context.mailbox.item, html, tous); this.resultat = { texte: 'Réponse ouverte dans Outlook', repondu: true }; this.dessiner(); }
    catch (e) { console.warn('[EcranMail] réponse préremplie impossible :', e); showToast('Réponse préremplie impossible ici : copie le texte.', 'error'); }
  }

  // ── « Plus » et les écrans suivants ──

  private plus(b: HTMLButtonElement): void {
    const pieces = this.pieces().some(x => !x.isInline);
    const bruit = estBruit(this.etat() ? { pile: String(this.etat()!.pile), categorie: String(this.etat()!.categorie || '') } : null);
    const si = (ok: boolean, cle: string, libelle: string) => (ok ? [{ cle, libelle }] : []);
    const perso = !this.partagee();
    b.setAttribute('aria-expanded', 'true');
    this.fermerPlus = ouvrirPlus(this.host, [
      { titre: 'Ce mail', actions: [
        { cle: 'traduire', libelle: 'Traduire' },
        ...si(!!this.item.conversationId, 'resume', 'Résumer le fil'),
        ...si(!this.mobile && !this.envoye(), 'rdv', 'Proposer un rendez-vous'),
        ...si(perso, 'relance', this.envoye() ? 'Demander une relance' : 'Revenir plus tard'),
        ...si(pieces, 'pieces', 'Pièces jointes au projet'),
        ...si(pieces, 'lourds', 'Fichiers lourds'),
        ...si(!bruit, 'archiver', 'Archiver'),
        { cle: 'tri', libelle: 'Corriger le tri' },
        { cle: 'prive', libelle: 'Mail privé' },
      ] },
      { titre: 'Lier et créer', actions: [
        { cle: 'tiers', libelle: 'Client ou contact' },
        ...si(!this.mobile && !(this.vue?.projet && statutDuProjet(this.vue.projet) !== 'propose'), 'creer', 'Créer un projet'),
        ...si(!this.mobile, 'offre', 'Offre fournisseur'),
        { cle: 'prospection', libelle: 'Vers Prospection' },
        ...si(perso, 'confier', 'Confier à un collègue'),
      ] },
      { titre: 'ATLAS', actions: PLUS_ATLAS(this.mobile) },
    ], cle => void this.choisirPlus(cle), () => { this.fermerPlus = null; b.setAttribute('aria-expanded', 'false'); });
  }

  private async choisirPlus(cle: string): Promise<void> {
    if (cle === 'archiver') { await this.geste(this.host.querySelector<HTMLButtonElement>('.pied [data-a="plus"]')!, '', () => this.archiver()); return; }
    if (cle === 'atlas') { openExternal(lienEcranAtlas('accueil', { mail: this.item.messageId })); return; }
    if (actionPlusAtlas(cle, this.coque, this.nom)) return;
    await this.ouvrir(cle);
  }

  /** Ouvre un écran suivant à la place du mail, avec « ‹ Ce mail » pour revenir. */
  async ouvrir(cle: string, preparer = false): Promise<void> {
    const zone = this.host.querySelector<HTMLElement>('[data-ecran="sous"]')!;
    this.sous?.destroy?.();
    this.sous = null;
    this.racine.hidden = true;
    this.host.querySelector<HTMLElement>('.pied')!.hidden = true;
    zone.hidden = false;
    zone.dataset.cle = cle;
    zone.innerHTML = attenteHtml('Chargement');
    const { monterSous } = await import('./sous');
    if (this.detruit || zone.dataset.cle !== cle) return;
    const ctx: CtxSous = {
      item: this.item, boite: this.boite, partagee: this.partagee(), envoye: this.envoye(), mobile: this.mobile, userName: this.coque.userName,
      etat: this.etat(), vue: this.vue, actions: this.actions() || [], pieces: this.pieces(), restId: this.restId(),
      reponse: this.reponseTexte(), preparer, langueReponse: this.dossier?.langue || this.etat()?.langue || '',
      autres: (() => { try { return autresParticipants(Office.context.mailbox?.item, monAdresse()).length; } catch { return 0; } })(),
      registre: (this.dossier?.type === 'demande' && this.dossier.registre) || (this.vue?.correspondant?.registre ? (this.vue.correspondant.registre.tu ? 'tu' : 'vous') : ''),
      retour: () => this.fermerSous(),
      ouvrir: (c) => void this.ouvrir(c),
      repondre: (texte, tous) => { this.repondreHtml(enParagraphes(texte), tous); this.fermerSous(); },
      repondreHtml: (html) => { this.repondreHtml(html); this.fermerSous(); },
      garderReponse: (t) => { this.texteReponse = t; },
      lier: (id) => this.depuisSous(() => this.lier(id, true)),
      delier: () => this.depuisSous(async () => {
        const p = this.vue?.projet;
        if (!p) return null;
        await delierProjet({ messageId: this.item.messageId, projetId: p.id, conversationId: this.item.conversationId, ...(this.boite ? { mailbox: this.boite } : {}) });
        if (this.vue) this.vue.projet = null;
        return { texte: 'Délié du projet', annuler: async () => { await lierEtClasser({ messageId: this.item.messageId, projetId: p.id, ranger: false, ...(this.boite ? { mailbox: this.boite } : {}) }); } };
      }),
      fini: (texte, annuler) => { this.resultat = { texte, ...(annuler ? { annuler } : {}) }; this.fermerSous(); },
    };
    zone.innerHTML = `<button type="button" class="lien retour" data-retour>‹ Ce mail</button><div data-sous></div>`;
    zone.scrollTop = 0;
    zone.querySelector('[data-retour]')!.addEventListener('click', () => this.fermerSous());
    try { this.sous = await monterSous(cle, zone.querySelector<HTMLElement>('[data-sous]')!, ctx); }
    catch (e) { zone.querySelector<HTMLElement>('[data-sous]')!.innerHTML = erreurHtml(humanError(e)); }
    zone.dataset.titre = zone.querySelector('.q, .section-heading')?.textContent || 'Ce mail';
  }

  private async depuisSous(faire: () => Promise<Resultat | null>): Promise<void> {
    const r = await faire();
    if (r) this.resultat = r;
    this.fermerSous();
  }

  fermerSous(): void {
    this.sous?.destroy?.();
    this.sous = null;
    const zone = this.host.querySelector<HTMLElement>('[data-ecran="sous"]')!;
    zone.hidden = true;
    zone.innerHTML = '';
    delete zone.dataset.cle;
    this.racine.hidden = false;
    this.host.querySelector<HTMLElement>('.pied')!.hidden = false;
    this.racine.scrollTop = 0;
    this.erreur = '';
    this.dessiner();
  }
}

/** Actions d'ATLAS : les mêmes avec ou sans mail ouvert. */
export const PLUS_ATLAS = (mobile: boolean, avecMail = true) => [
  ...(avecMail ? [{ cle: 'atlas', libelle: 'Ouvrir dans ATLAS' }] : []),
  { cle: 'question', libelle: 'Questionner ma boîte' },
  ...(mobile ? [] : [{ cle: 'seance', libelle: 'Séance de tri' }, { cle: 'tableau', libelle: 'Tableau de bord' }]),
  { cle: 'journal', libelle: 'Ce qu\'ATLAS a fait' },
  { cle: 'reglages', libelle: 'Réglages' },
  { cle: 'bug', libelle: 'Signaler un bug' },
];

/** Vrai si l'action est prise en charge par le volet lui-même. */
export function actionPlusAtlas(cle: string, coque: Coque, ecran: string): boolean {
  if (cle === 'seance' || cle === 'tableau') coque.tableau(cle === 'seance');
  else if (cle === 'reglages') coque.reglages();
  else if (cle === 'bug') coque.bug(ecran);
  else return false;
  return true;
}
