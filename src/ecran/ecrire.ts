/**
 * ecrire.ts · Le volet pendant la rédaction (bureau) : dire ce qu'on veut, ou prendre un modèle ; les
 * contrôles avant envoi sont sous les yeux. ARGO ne rédige qu'au clic, rien n'est envoyé, jamais de
 * signature (Exclaimer l'ajoute).
 */
import { fetchRegistreContact, generateFreeReply, type RegistreContact } from '../api/argo';
import { fetchAutoDraft, fetchQuickReply, type QuickReplyType } from '../api/agent';
import { fetchContactArgoProfile } from '../api/airtable';
import { supportsMailbox } from '../api/platform';
import { humanError } from '../api/net';
import { checkAvantEnvoi, detectLang, momentEnvoi, quotedText, registreDuTexte, texteRedige, type SendCheckInput } from '../utils/send-check';
import { getAsyncValue, readComposeItem, type ComposeItemInput } from '../utils/send-check-office';
import { enrichWithAtlas } from '../components/send-check-panel';
import { attenteHtml, enParagraphes, erreurHtml, faitHtml, h, ligneHtml } from './dom';
import type { Coque } from './mail';
import type { Ligne } from './modele-mail';

const MODELES: Array<[QuickReplyType, string]> = [['acknowledge', 'Bien reçu'], ['quote_pending', 'Le devis suit'], ['polite_refusal', 'Refus poli'], ['reschedule', 'Reporter']];
const LANGUES = { FR: 'français', EN: 'anglais', DE: 'allemand' } as const;
type Langue = keyof typeof LANGUES;

const estMoi = (e: string) => /@vibes\.lu$/i.test(e);

export class EcranEcrire {
  private detruit = false;
  private mode: 'rediger' | 'modeles' = 'rediger';
  private lu: ComposeItemInput | null = null;
  private registre: RegistreContact | null = null;
  private ton: 'tu' | 'vous' | null = null;
  private langue: Langue | null = null;
  private langueDuFil: Langue = 'FR';
  private consigne = '';
  private tous: { destroy: () => void } | null = null;
  private minuterie: number | null = null;
  private numero = 0;
  readonly nom = 'Rédaction';

  constructor(private readonly host: HTMLElement, private readonly coque: Coque) {
    this.host.innerHTML = `<div class="s" data-ecran="ecrire">
      <div class="seg" role="group" aria-label="Écrire"><button type="button" class="b" data-mode="rediger">Rédiger</button><button type="button" class="b" data-mode="modeles">Modèles</button></div>
      <div data-zone="corps"></div><div data-zone="controle"></div></div>`;
    this.host.querySelectorAll<HTMLButtonElement>('[data-mode]').forEach(b => b.addEventListener('click', () => { this.mode = b.dataset.mode as 'rediger' | 'modeles'; this.dessiner(); }));
    this.dessiner();
    void this.lire();
    this.ecouter();
  }

  destroy(): void { this.detruit = true; this.tous?.destroy(); if (this.minuterie !== null) window.clearTimeout(this.minuterie); }
  private zone(c: string): HTMLElement { return this.host.querySelector<HTMLElement>(`[data-zone="${c}"]`)!; }

  /** Destinataire ou pièce jointe changés : contrôles relus (Mailbox 1.7 et 1.8). */
  private ecouter(): void {
    const item = Office.context.mailbox?.item as any;
    const relire = () => { if (this.minuterie !== null) window.clearTimeout(this.minuterie); this.minuterie = window.setTimeout(() => void this.lire(), 600); };
    for (const ev of ['RecipientsChanged', 'AttachmentsChanged']) {
      try { const t = (Office.EventType as any)?.[ev]; if (t && typeof item?.addHandlerAsync === 'function') item.addHandlerAsync(t, () => { if (!this.detruit) relire(); }); } catch { /* relecture au bouton */ }
    }
  }

  private destinataire() { const to = this.lu?.to || []; return to.find(r => !estMoi(r.email)) || to[0] || null; }

  private async lire(): Promise<void> {
    const n = ++this.numero;
    const c = this.zone('controle');
    if (!c.innerHTML) c.innerHTML = attenteHtml('Contrôles', 3);
    try {
      this.lu = await readComposeItem();
      const fil = quotedText(this.lu.html || '');
      const l = detectLang(fil).lang;
      this.langueDuFil = l === 'EN' || l === 'DE' ? l : 'FR';
      const d = this.destinataire();
      const [registre, complet] = await Promise.all([d ? fetchRegistreContact(d.email, d.name || '') : Promise.resolve(null), enrichWithAtlas(this.lu)]);
      if (this.detruit || n !== this.numero) return;
      this.registre = registre;
      this.majQui();
      this.controler(complet.input, complet.atlas);
    } catch (e) {
      if (!this.detruit && n === this.numero) c.innerHTML = `${erreurHtml(humanError(e))}<button type="button" class="b" data-relire>Réessayer</button>`;
      c.querySelector('[data-relire]')?.addEventListener('click', () => void this.lire());
    }
  }

  private tonCourant(): 'tu' | 'vous' { return this.ton || (this.registre?.tu ? 'tu' : 'vous'); }
  private langueCourante(): Langue { return this.langue || this.langueDuFil; }

  private majQui(): void {
    const q = this.host.querySelector<HTMLElement>('[data-qui]');
    if (!q) return;
    const d = this.destinataire();
    q.innerHTML = `${d ? `${h(d.name || d.email)} · ` : ''}<button type="button" class="lien" data-ton title="Changer">${this.tonCourant()}</button> · <button type="button" class="lien" data-lang title="Changer">${LANGUES[this.langueCourante()]}</button>`;
    q.querySelector('[data-ton]')!.addEventListener('click', () => { this.ton = this.tonCourant() === 'tu' ? 'vous' : 'tu'; this.majQui(); this.host.querySelector<HTMLElement>('[data-ton]')?.focus(); });
    q.querySelector('[data-lang]')!.addEventListener('click', () => { const l = Object.keys(LANGUES) as Langue[]; this.langue = l[(l.indexOf(this.langueCourante()) + 1) % l.length]; this.majQui(); this.host.querySelector<HTMLElement>('[data-lang]')?.focus(); });
  }

  private dessiner(): void {
    this.tous?.destroy();
    this.tous = null;
    this.host.querySelectorAll<HTMLButtonElement>('[data-mode]').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.mode === this.mode)));
    const z = this.zone('corps');
    this.zone('controle').hidden = false;
    if (this.mode === 'rediger') {
      z.innerHTML = `<h2 class="q">Que veux-tu dire ?</h2><p class="dit" data-qui></p>
        <textarea rows="5" data-consigne maxlength="1500" aria-label="Que veux-tu dire ?" placeholder="Confirme la version 3 pour demain">${h(this.consigne)}</textarea>
        <button type="button" class="b j apres-texte" data-rediger>Rédiger avec ARGO</button><div data-res></div>`;
      z.querySelector<HTMLTextAreaElement>('[data-consigne]')!.addEventListener('input', ev => { this.consigne = (ev.target as HTMLTextAreaElement).value; });
      z.querySelector('[data-rediger]')!.addEventListener('click', ev => void this.rediger(ev.currentTarget as HTMLButtonElement));
    } else {
      z.innerHTML = `<h2 class="q">Modèles</h2><p class="dit" data-qui></p>
        <div class="carte">${MODELES.map(([t, l]) => `<button type="button" class="l" data-type="${t}"><div><b>${l}</b></div></button>`).join('')}<button type="button" class="l" data-tous-modeles><div><b>Tous les modèles</b></div></button></div><div data-res></div>`;
      z.querySelectorAll<HTMLButtonElement>('[data-type]').forEach(b => b.addEventListener('click', () => void this.modele(b)));
      z.querySelector('[data-tous-modeles]')!.addEventListener('click', () => void this.tousLesModeles());
    }
    this.majQui();
  }

  private async tousLesModeles(): Promise<void> {
    const z = this.zone('corps');
    this.zone('controle').hidden = true;
    z.innerHTML = '<button type="button" class="lien retour" data-retour>‹ Modèles</button><div data-tous></div>';
    z.querySelector('[data-retour]')!.addEventListener('click', () => this.dessiner());
    const { ComposePanel } = await import('../components/compose-panel');
    const hote = z.querySelector<HTMLElement>('[data-tous]');
    if (hote && !this.detruit) this.tous = new ComposePanel(hote, this.coque.userName);
  }

  /** Insère en tête du message (le fil cité reste dessous). */
  private async inserer(texte: string): Promise<void> {
    const item = Office.context.mailbox?.item as any;
    if (!item?.body?.prependAsync) throw new Error('Insertion impossible dans ce message.');
    const type = await getAsyncValue<string>(item.body.getTypeAsync?.bind(item.body), 'html');
    const html = String(type).toLowerCase() === 'html';
    const contenu = html ? (/<(p|div|br)\b/i.test(texte) ? texte : enParagraphes(texte)) : `${texte.replace(/<br\s*\/?>/gi, '\n').replace(/<\/p>/gi, '\n\n').replace(/<[^>]+>/g, '')}\n\n`;
    await new Promise<void>((ok, ko) => item.body.prependAsync(contenu, { coercionType: html ? Office.CoercionType.Html : Office.CoercionType.Text },
      (r: Office.AsyncResult<void>) => (r.status === Office.AsyncResultStatus.Succeeded ? ok() : ko(new Error('Outlook n\'a pas inséré le texte.')))));
  }

  private async faire(b: HTMLButtonElement, pendant: string, f: () => Promise<string>): Promise<void> {
    const res = this.zone('corps').querySelector<HTMLElement>('[data-res]')!;
    const avant = b.innerHTML;
    b.disabled = true;
    if (pendant) b.textContent = pendant;
    res.innerHTML = '';
    try { const t = await f(); res.innerHTML = faitHtml(t, false); void this.lire(); }
    catch (e) { res.innerHTML = erreurHtml(humanError(e)); }
    finally { b.disabled = false; b.innerHTML = avant; }
  }

  private async rediger(b: HTMLButtonElement): Promise<void> {
    await this.faire(b, 'ARGO écrit…', async () => {
      const lu = this.lu = await readComposeItem();
      const d = this.destinataire();
      const fil = quotedText(lu.html || '').trim();
      const consigne = this.consigne.trim();
      if (!consigne && !fil) throw new Error('Dis en quelques mots ce que tu veux écrire.');
      const sujet = String(lu.subject || '').replace(/^(re|tr|aw|fw|fwd)\s*:\s*/i, '');
      let texte: string;
      if (!consigne) {
        const item = Office.context.mailbox?.item as any;
        const r = await fetchAutoDraft({ address: this.tonCourant(), email: { id: String(item?.itemId || 'compose-new'), subject: sujet, from: { name: d?.name || '', email: d?.email || '' }, receivedAt: new Date().toISOString(), bodyPreview: fil.slice(0, 500) }, fullBody: fil.slice(0, 8000) });
        texte = r?.body || '';
      } else {
        const profil = d ? await fetchContactArgoProfile(d.email).catch(() => null) : null;
        const langue = this.langue || !fil ? `\nÉcris en ${LANGUES[this.langueCourante()]}.` : '';
        texte = await generateFreeReply(sujet, fil, d?.name || '', `${consigne}${langue}`, profil, this.coque.userName, { contactEmail: d?.email || '', contactNom: d?.name || '', nbAutres: Math.max(0, (lu.to?.length || 0) + (lu.cc?.length || 0) - 1), registreChoisi: this.tonCourant() });
      }
      if (!texte.trim()) throw new Error('ARGO n\'a rien écrit : réessaie.');
      await this.inserer(texte);
      return 'Texte inséré, à relire';
    });
  }

  private async modele(b: HTMLButtonElement): Promise<void> {
    await this.faire(b, '', async () => {
      const d = this.destinataire();
      const texte = await fetchQuickReply({ type: b.dataset.type as QuickReplyType, language: this.langueCourante(), address: this.tonCourant(), recipientName: (d?.name || '').split(/\s+/)[0] || '' });
      if (!texte) throw new Error('Modèle vide.');
      await this.inserer(texte);
      return 'Modèle inséré';
    });
  }

  // ── Contrôles avant envoi (sans IA, les mêmes qu'à l'envoi) ──

  private controler(input: SendCheckInput, atlas: boolean): void {
    const z = this.zone('controle');
    const pbs = checkAvantEnvoi(input);
    const lignes: Ligne[] = pbs.slice(0, 5).map(p => ({ ton: 'alerte', titre: p.message }));
    const codes = pbs.map(p => String(p.code)).join(' ');
    const ecrit = texteRedige(input.html || '');
    if (input.to?.length && !/homonym|client|fournisseur|repondre/i.test(codes)) lignes.push(atlas ? { ton: 'ok', titre: 'Destinataire correct' } : { ton: 'neutre', titre: 'Destinataire non vérifié', detail: 'ATLAS ne répond pas' });
    const r = registreDuTexte(ecrit);
    if (r && !/registre|tutoiement/i.test(codes)) lignes.push({ ton: 'ok', titre: r === 'tu' ? 'Tutoiement cohérent' : 'Vouvoiement cohérent' });
    if (input.piecesJointes === null || input.piecesJointes === undefined) lignes.push({ ton: 'neutre', titre: 'Pièces jointes non vérifiées' });
    z.innerHTML = `${lignes.length ? `<div class="carte">${lignes.map(l => ligneHtml(l)).join('')}</div>` : ''}<div data-moment></div>
      <p class="note">Vérifié à nouveau quand tu envoies. <button type="button" class="lien" data-relire>Revérifier</button></p>`;
    z.querySelector('[data-relire]')!.addEventListener('click', () => { z.innerHTML = ''; void this.lire(); });
    this.moment(z.querySelector<HTMLElement>('[data-moment]')!, input);
  }

  /** Destinataire hors de ses heures : report proposé par Outlook (Mailbox 1.13). */
  private moment(z: HTMLElement, input: SendCheckInput): void {
    const d = (input.to || []).find(r => !estMoi(r.email));
    const m = d ? momentEnvoi(Date.now(), d.email) : null;
    const item = Office.context.mailbox?.item as any;
    if (!m?.horsHeures || !m.conseil || !supportsMailbox('1.13') || typeof item?.delayDeliveryTime?.setAsync !== 'function') return;
    z.innerHTML = `<button type="button" class="b" data-differer>Envoyer ${h(m.libelle || 'plus tard')}</button>`;
    z.querySelector('[data-differer]')!.addEventListener('click', () => item.delayDeliveryTime.setAsync(new Date(m.conseil!), (r: Office.AsyncResult<void>) => {
      z.innerHTML = r.status === Office.AsyncResultStatus.Succeeded ? faitHtml(`Partira ${m.libelle || 'plus tard'}, après « Envoyer »`, false) : erreurHtml('Outlook n\'a pas accepté ce report.');
    }));
  }
}
