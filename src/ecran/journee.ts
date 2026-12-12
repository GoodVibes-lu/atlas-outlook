/**
 * journee.ts · « Ma journée », sans mail ouvert ou depuis la pastille « N à traiter » : les mails préparés
 * par ARGO, un bouton « Commencer », puis seulement ce qui demande un geste. Aucun appel IA.
 */
import { fetchJournee, fetchListe, journeeMemorisee, type AgentJournee, type AgentListeElement, type AgentListePile } from '../api/agent';
import { openAgentMail, PILE_LIBELLES, renderMailList } from '../components/agent-lists';
import { renderBoiteZero, soirDeSemaine } from '../components/boite-zero';
import { monAdresse } from '../api/repondre';
import { humanError } from '../api/net';
import { isMobile } from '../api/platform';
import { infoVolet, showToast } from '../taskpane';
import { icon } from '../ui/icons';
import { attenteHtml, erreurHtml, h } from './dom';
import { actionPlusAtlas, PLUS_ATLAS, type Coque } from './mail';
import { titreDuMail } from './modele-mail';
import { ouvrirPlus } from './plus';

const AFFICHES = 6;
const s = (n: number) => (n > 1 ? 's' : '');

interface Compteur { titre: string; detail: string; pile?: AgentListePile }

/** Ce qui attend un geste, hors des mails à traiter ; rien d'affiché à zéro. */
export function compteursDuJour(j: AgentJournee): Compteur[] {
  const l: Array<Compteur | false> = [
    j.clientsPlus48h > 0 && { titre: `${j.clientsPlus48h} client${s(j.clientsPlus48h)} ${j.clientsPlus48h > 1 ? 'attendent' : 'attend'}`, detail: 'depuis plus de 48 h' },
    j.relancesDues > 0 && { titre: `${j.relancesDues} relance${s(j.relancesDues)} due${s(j.relancesDues)}`, detail: 'à relire' },
    j.aFiltrer > 0 && { titre: `${j.aFiltrer} ${j.aFiltrer > 1 ? 'nouveaux expéditeurs' : 'nouvel expéditeur'}`, detail: 'à accepter ou refuser', pile: 'a_filtrer' as const },
    !!j.equipe && j.equipe.aAttribuer > 0 && { titre: `${j.equipe.aAttribuer} à attribuer`, detail: 'dans good@', pile: 'equipe_a_attribuer' as const },
    !!j.equipe && j.equipe.pourMoi > 0 && { titre: `${j.equipe.pourMoi} pour toi`, detail: 'dans good@', pile: 'equipe_pour_moi' as const },
    j.enAttente > 0 && { titre: `${j.enAttente} en attente`, detail: 'd\'une réponse', pile: 'en_attente' as const },
    j.plusTard > 0 && { titre: `${j.plusTard} plus tard`, detail: 'reviennent seuls', pile: 'plus_tard' as const },
  ];
  return l.filter((x): x is Compteur => !!x);
}

const societe = (el: AgentListeElement) => el.from?.name || el.from?.email || 'Expéditeur inconnu';

export class EcranJournee {
  private detruit = false;
  private tous = false;
  private liste: AgentListeElement[] | null = null;
  private erreur = '';
  private jour: AgentJournee | null = journeeMemorisee();
  private fermerPlus: (() => void) | null = null;
  readonly nom = 'Ma journée';

  constructor(private readonly host: HTMLElement, private readonly coque: Coque) {
    this.host.innerHTML = `
      <div class="s" data-ecran="journee">
        <div data-zone="corps">${attenteHtml('Ma journée', 4)}</div>
        <div data-zone="soir" hidden></div>
      </div>
      <div class="s" data-ecran="sous" hidden></div>
      <div class="pied" style="--n:${isMobile() ? 2 : 3}">
        ${isMobile() ? '' : `<button type="button" data-a="tableau">${icon('inbox', 19)}Tableau</button>`}
        <button type="button" data-a="question">${icon('question', 19)}Questionner</button>
        <button type="button" data-a="plus" aria-haspopup="dialog">${icon('more', 19)}Plus</button>
      </div>`;
    this.host.querySelector('.pied')!.addEventListener('click', ev => {
      const a = (ev.target as HTMLElement).closest<HTMLButtonElement>('button[data-a]')?.dataset.a;
      if (a === 'tableau') this.coque.tableau();
      else if (a === 'question') void this.ouvrir('question');
      else if (a === 'plus') this.fermerPlus = ouvrirPlus(this.host, [{ titre: 'ATLAS', actions: PLUS_ATLAS(isMobile(), false) }], cle => { if (!actionPlusAtlas(cle, this.coque, this.nom)) void this.ouvrir(cle); });
    });
    this.zone('corps').addEventListener('click', ev => {
      const b = (ev.target as HTMLElement).closest<HTMLButtonElement>('button');
      if (b) this.clic(b);
    });
    void this.lire();
    if (soirDeSemaine()) void renderBoiteZero(this.zone('soir'), { style: 'volet', onInfo: showToast });
  }

  destroy(): void { this.detruit = true; this.fermerPlus?.(); }
  rafraichir(): void { if (!this.detruit) void this.lire(); }
  private zone(c: string): HTMLElement { return this.host.querySelector<HTMLElement>(`[data-zone="${c}"]`)!; }

  private async lire(): Promise<void> {
    const [liste, jour] = await Promise.all([
      fetchListe('a_traiter', 30).then(x => { this.erreur = ''; return x; }).catch(e => { this.erreur = humanError(e); return null; }),
      fetchJournee().catch(() => null),
    ]);
    if (this.detruit) return;
    this.liste = liste;
    this.jour = jour || this.jour;
    this.dessiner();
  }

  private dessiner(): void {
    const z = this.zone('corps');
    const n = this.liste ? Math.max(this.liste.length, this.jour?.aTraiter || 0) : 0;
    const cs = this.jour ? compteursDuJour(this.jour) : [];
    let html: string;
    if (!this.liste) html = `<h2 class="q">Ma journée</h2>${erreurHtml(this.erreur)}<button type="button" class="b" data-a="relire">Réessayer</button>`;
    // La liste est courte ou en retard sur le compteur : jamais « Tout est traité » s'il reste des mails.
    else if (!this.liste.length && n) html = `<h2 class="q">${n} mail${s(n)} à traiter</h2><p class="dit">Préparés par ARGO.</p><button type="button" class="b j" data-a="commencer">Commencer</button>`;
    else if (!this.liste.length) html = '<h2 class="q">Tout est traité</h2><p class="dit">Rien n\'attend de réponse.</p>';
    else {
      const vus = this.tous ? this.liste : this.liste.slice(0, AFFICHES);
      html = `<h2 class="q">${n} mail${s(n)} à traiter</h2><p class="dit">Préparés par ARGO.</p>
        <div class="carte">${vus.map((el, i) => `<button type="button" class="l" data-mail="${i}"><span class="r a" aria-hidden="true">${el.urgence >= 3 ? '!' : '•'}</span><div><b>${h(titreDuMail(el.categorie, true))} · ${h(societe(el))}</b><small class="une">${h(el.resume || el.subject || (el.brouillonPret ? 'Réponse prête' : ''))}</small></div></button>`).join('')}</div>
        ${this.liste.length > vus.length ? `<button type="button" class="lien centre" data-a="tous">Voir les ${this.liste.length}</button>` : ''}
        <button type="button" class="b j" data-a="commencer">Commencer</button>`;
    }
    if (cs.length) html += `<div class="carte">${cs.map((c, i) => `<button type="button" class="l" data-c="${i}" ${c.pile ? 'aria-expanded="false"' : ''}><div><b>${h(c.titre)}</b><small>${h(c.detail)}</small></div></button>${c.pile ? `<div class="pile" data-pile="${c.pile}" hidden></div>` : ''}`).join('')}</div>`;
    // Une liste ouverte (accepter, remettre maintenant…) n'est pas refermée par la relecture.
    if (z.querySelector('.pile:not([hidden])')) return;
    z.innerHTML = html;
  }

  private clic(b: HTMLButtonElement): void {
    if (b.dataset.mail !== undefined) { this.ouvrirMail(this.liste?.[Number(b.dataset.mail)]); return; }
    if (b.dataset.c !== undefined) {
      const c = this.jour ? compteursDuJour(this.jour)[Number(b.dataset.c)] : null;
      if (!c) return;
      if (!c.pile) { if (!isMobile()) this.coque.tableau(); return; }
      const pile = b.nextElementSibling as HTMLElement;
      pile.hidden = !pile.hidden;
      b.setAttribute('aria-expanded', String(!pile.hidden));
      if (!pile.hidden) { pile.setAttribute('aria-label', PILE_LIBELLES[c.pile]); void renderMailList(pile, c.pile, { limite: 50, onInfo: infoVolet }); }
      return;
    }
    if (b.dataset.a === 'tous') { this.tous = true; this.dessiner(); }
    else if (b.dataset.a === 'relire') { this.zone('corps').innerHTML = attenteHtml('Ma journée', 4); void this.lire(); }
    else if (b.dataset.a === 'commencer') { if (isMobile()) this.ouvrirMail(this.liste?.[0]); else this.coque.tableau(true); }
  }

  private ouvrirMail(el: AgentListeElement | undefined): void {
    if (el && !openAgentMail(el)) showToast('Ce mail ne peut pas être ouvert d\'ici.', 'error');
  }

  async ouvrir(cle: string): Promise<void> {
    const [liste, sous, pied] = [this.host.querySelector<HTMLElement>('[data-ecran="journee"]')!, this.host.querySelector<HTMLElement>('[data-ecran="sous"]')!, this.host.querySelector<HTMLElement>('.pied')!];
    liste.hidden = pied.hidden = true;
    sous.hidden = false;
    sous.innerHTML = '<button type="button" class="lien retour" data-retour>‹ Ma journée</button><div data-sous></div>';
    sous.querySelector('[data-retour]')!.addEventListener('click', () => { sous.hidden = true; sous.innerHTML = ''; liste.hidden = pied.hidden = false; void this.lire(); });
    const m = await import('./sous');
    const z = sous.querySelector<HTMLElement>('[data-sous]');
    if (!z) return;
    await (cle === 'question' ? m.question(z, monAdresse()) : m.journal(z));
  }
}
