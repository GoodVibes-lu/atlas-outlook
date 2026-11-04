/**
 * Project Info Panel · Onglet « Projet » : le projet ATLAS de ce mail.
 * Le projet vient de la lecture unique (api/vue-mail.ts) : lié, retenu pour le fil, ou proposé (agent,
 * #NNN de l'objet : jamais un rattachement).
 * Fiche projet, mails liés, profil ARGO de l'expéditeur, lien vers ATLAS.
 *
 * Refonte 05/10/2026 (retour « Load failed ») : chaque bloc a son propre état. La détection en
 * échec affiche un message lisible + « Réessayer » ; les compléments (nombre de mails, champs
 * détaillés, profil ARGO) sont lus en parallèle avec allSettled : l'un en échec n'empêche pas la
 * fiche de s'afficher. Jamais de texte technique à l'écran (ui/states.ts).
 */

import {
  getAllProjets,
  countLinkedEmails,
  fetchContactArgoProfile,
  getProjetExtraFields,
} from '../api/airtable';
import { lireVueMail, paramsMailCourant, statutDuProjet, type FicheCorrespondant, type ProjetDuMailVue, type StatutProjetDuMail } from '../api/vue-mail';
import { openExternal } from '../api/platform';
import { lienEcranAtlas } from '../api/worker';
import type { Projet, ArgoProfile } from '../types';
import { escapeHtml } from '../utils/html';
import { icon } from '../ui/icons';
import { loadingHtml, emptyHtml, renderError } from '../ui/states';

/** Statut → ton sémantique (statut réel seulement, cf. DS : pas de couleur décorative). */
const STATUS_TONE: Record<string, 'neutral' | 'info' | 'success' | 'warning' | 'danger' | 'muted'> = {
  'Demande': 'warning',
  'Devis envoyé': 'info',
  'Confirmé': 'success',
  'En cours': 'info',
  'Terminé': 'muted',
  'Facturé': 'muted',
  'Annulé': 'danger',
  'Archivé': 'muted',
};

function statusBadge(statut: string): string {
  if (!statut) return '';
  const tone = STATUS_TONE[statut] || 'neutral';
  return `<span class="badge badge-${tone}">${escapeHtml(statut)}</span>`;
}

function fmtDate(iso: string | undefined): string {
  if (!iso) return '';
  const d = new Date(iso);
  return Number.isNaN(d.getTime()) ? '' : d.toLocaleDateString('fr-LU', { day: 'numeric', month: 'long', year: 'numeric' });
}

type Extra = { type?: string; budget?: string; descriptif?: string };

export class ProjectInfoPanel {
  private container: HTMLElement;
  private destroyed = false;
  private senderEmail = '';
  private fiche: FicheCorrespondant | null = null;

  constructor(container: HTMLElement) {
    this.container = container;
    this.container.innerHTML = `
      <div class="panel-scroll">
        <div id="project-info-content"></div>
        <div id="argo-contact-card"></div>
      </div>
    `;
    void this.detectProject();
  }

  private get content(): HTMLElement | null { return this.container.querySelector('#project-info-content'); }

  private async detectProject(): Promise<void> {
    const content = this.content;
    if (!content) return;
    content.innerHTML = loadingHtml('Recherche du projet de ce mail…', 3);

    let item: any = null;
    try { item = Office.context.mailbox.item; } catch { item = null; }
    if (!item) {
      content.innerHTML = emptyHtml({ icon: 'mail', title: 'Aucun mail sélectionné', text: 'Ouvre un mail pour voir le projet ATLAS auquel il se rattache.' });
      return;
    }
    const subject: string = item.subject || '';
    this.senderEmail = item.from?.emailAddress || '';

    let projet: Projet | null = null;
    let lu: ProjetDuMailVue | null = null;
    try {
      const params = paramsMailCourant();
      const vue = params ? await lireVueMail(params) : null;
      lu = vue?.projet || null;
      this.fiche = vue?.correspondant || null;
      if (lu) {
        const id = lu.id;
        projet = (await getAllProjets()).find(p => p.id === id) || null;
      }
    } catch (err) {
      if (this.destroyed) return;
      renderError(content, err, () => { void this.detectProject(); }, { title: 'Projet non vérifié' });
      // Le profil de l'expéditeur ne dépend pas du projet : on le tente quand même.
      void this.loadArgoCard();
      return;
    }
    if (this.destroyed) return;

    if (!lu) {
      content.innerHTML = emptyHtml({
        icon: 'folder',
        title: 'Aucun projet rattaché',
        text: 'Ce mail n\'est lié à aucun projet, et ATLAS n\'en reconnaît aucun. Lie-le depuis l\'onglet « Lier ».',
        action: { id: 'goto-link', label: 'Lier ce mail', icon: 'link' },
      });
      content.querySelector('[data-action="goto-link"]')?.addEventListener('click', () => {
        document.querySelector<HTMLButtonElement>('.nav-tab[data-tab="link"]')?.click();
      });
      void this.loadArgoCard();
      return;
    }

    // Projet retiré de la liste chargée : la fiche reste affichée avec ce que le résolveur a rendu.
    projet = projet || { id: lu.id, noProjet: lu.numero ? String(lu.numero) : '', denomination: lu.libelle, statut: '' } as unknown as Projet;

    // Compléments en parallèle : un échec n'empêche pas la fiche.
    const [count, extra, profile] = await Promise.allSettled([
      countLinkedEmails(projet.id),
      getProjetExtraFields(projet.id) as Promise<Extra>,
      this.senderEmail ? fetchContactArgoProfile(this.senderEmail) : Promise.resolve(null),
    ]);
    if (this.destroyed) return;
    this.showProjectInfo(content, projet, statutDuProjet(lu),
      extra.status === 'fulfilled' ? (extra.value || {}) : {},
      count.status === 'fulfilled' ? count.value : null,
      extra.status === 'rejected' || count.status === 'rejected');
    this.showArgoCard(profile.status === 'fulfilled' ? profile.value : null);
  }

  private showProjectInfo(container: HTMLElement, p: Projet, statut: StatutProjetDuMail, extra: Extra, emailCount: number | null, partial: boolean): void {
    const ref = p.refProjet ? p.refProjet : `#${p.noProjet}`;
    const descriptif = extra.descriptif
      ? (extra.descriptif.length > 220 ? `${extra.descriptif.slice(0, 220)}…` : extra.descriptif)
      : '';
    const rows: Array<[string, string]> = [];
    if (p.client) rows.push(['Client', p.client]);
    if (extra.type) rows.push(['Type', extra.type]);
    if (extra.budget) rows.push(['Budget', extra.budget]);
    if (p.enCharge) rows.push(['En charge', p.enCharge]);
    if (p.dateDebut) rows.push(['Début', fmtDate(p.dateDebut)]);
    if (p.dateFin) rows.push(['Fin', fmtDate(p.dateFin)]);

    container.innerHTML = `
      <article class="card project-card" aria-labelledby="pi-title">
        <header class="card-head">
          <span class="eyebrow">${icon('folder', 12)}Projet ${escapeHtml(ref)}</span>
          ${statusBadge(p.statut)}
        </header>
        <p class="${statut === 'lie' ? 'status-linked' : 'agent-muted'}" data-statut-projet="${statut}">${statut === 'lie' ? `${icon('check-circle', 14)}Mail lié à ce projet` : statut === 'retenu' ? `${icon('info', 14)} Retenu pour ce fil, pas encore lié` : `${icon('info', 14)} Projet proposé par ATLAS, à confirmer`}</p>
        <h2 class="card-title" id="pi-title">${escapeHtml(p.denomination || ref)}</h2>
        ${rows.length ? `<dl class="facts">${rows.map(([k, v]) => `<dt>${escapeHtml(k)}</dt><dd>${escapeHtml(v)}</dd>`).join('')}</dl>` : ''}
        ${descriptif ? `<p class="card-note">${escapeHtml(descriptif)}</p>` : ''}
        <footer class="card-foot">
          <span class="meta">${icon('mail', 14)}${emailCount === null ? 'Mails liés : indisponible' : `${emailCount} mail${emailCount !== 1 ? 's' : ''} lié${emailCount !== 1 ? 's' : ''}`}</span>
          <button id="btn-open-atlas" type="button" class="btn btn-secondary btn-sm">${icon('external', 14)}Ouvrir dans ATLAS</button>
        </footer>
        ${statut === 'lie' ? '' : `<button type="button" class="btn btn-primary btn-block" id="pi-lier" style="margin-top:10px;">${icon('link', 14)}Lier ce mail</button>`}
        ${partial ? `<p class="help">Certains détails n'ont pas pu être lus. <button type="button" class="link-btn" id="pi-retry">Réessayer</button></p>` : ''}
      </article>
    `;

    container.querySelector('#btn-open-atlas')?.addEventListener('click', () => openExternal(lienEcranAtlas('projets', { id: p.id })));
    container.querySelector('#pi-lier')?.addEventListener('click', () => {
      document.querySelector<HTMLButtonElement>('.nav-tab[data-tab="link"]')?.click();
    });
    container.querySelector('#pi-retry')?.addEventListener('click', () => { void this.detectProject(); });
  }

  /** Profil ARGO de l'expéditeur (silencieux s'il est absent ou indisponible). */
  private async loadArgoCard(): Promise<void> {
    if (!this.senderEmail) return;
    try {
      const profile = await fetchContactArgoProfile(this.senderEmail);
      if (!this.destroyed) this.showArgoCard(profile);
    } catch { /* bloc facultatif */ }
  }

  private showArgoCard(a: ArgoProfile | null): void {
    const card = this.container.querySelector<HTMLElement>('#argo-contact-card');
    if (!card) return;
    if (!a) { card.innerHTML = ''; return; }
    const fullName = [a.prenom, a.nom].filter(Boolean).join(' ') || this.senderEmail;
    // Tu ou vous : le calcul de la rédaction, comme Ce mail. Worker pas encore à jour : ton de la fiche.
    const r = this.fiche?.registre;
    const ton = r ? (r.tu ? 'Tutoiement' : 'Vouvoiement') : r === null ? '' : a.tonPrefere === 'Amical' ? 'Tutoiement' : a.tonPrefere === 'Professionnel' ? 'Vouvoiement' : '';
    card.innerHTML = `
      <section class="section" aria-labelledby="pi-argo">
        <h2 class="section-heading" id="pi-argo">Expéditeur, selon ARGO</h2>
        <div class="card person-card">
          <div class="person-avatar" aria-hidden="true">${icon('user', 16)}</div>
          <div class="person-body">
            <p class="person-name">${escapeHtml(fullName)}</p>
            <p class="meta">${escapeHtml(this.senderEmail)}</p>
            ${ton || a.languePreferee ? `<div class="chips">${ton ? `<span class="chip">${ton}</span>` : ''}${a.languePreferee ? `<span class="chip">${escapeHtml(a.languePreferee)}</span>` : ''}</div>` : ''}
            ${a.tutoiementAvec.length > 0 ? `<p class="help">Tutoie : ${a.tutoiementAvec.map(t => escapeHtml(t)).join(', ')}</p>` : ''}
          </div>
        </div>
      </section>
    `;
  }

  /** Après une écriture réussie : relue. */
  rafraichir(): void {
    if (!this.destroyed) void this.detectProject();
  }

  destroy(): void {
    this.destroyed = true;
    this.container.innerHTML = '';
  }
}
