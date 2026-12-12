/**
 * selection.ts · Plusieurs mails choisis dans la liste d'Outlook : une action pour tous, annulable.
 * Outlook ne donne que leurs identifiants ; le worker retrouve la clé de chacun. Aucun appel IA.
 */
import { mettrePlusTard, retirerPlusTard } from '../api/agent';
import { annulerGroupe } from '../api/seance';
import { actionLot, identifierMails, type MailChoisi } from '../api/dossier';
import { delierProjet, lierEtClasser } from '../api/projet-mail';
import { humanError } from '../api/net';
import { showToast } from '../taskpane';
import { attenteHtml, erreurHtml, faitHtml } from './dom';

export interface ElementChoisi { itemId: string; subject?: string }

/** Mails choisis dans la liste (Mailbox 1.13) ; vide si Outlook ne le permet pas. */
export function mailsChoisis(): Promise<ElementChoisi[]> {
  return new Promise(ok => {
    try {
      const mb = Office.context.mailbox as any;
      if (typeof mb?.getSelectedItemsAsync !== 'function') { ok([]); return; }
      mb.getSelectedItemsAsync((r: any) => ok(r.status === Office.AsyncResultStatus.Succeeded && Array.isArray(r.value)
        ? r.value.filter((x: any) => x?.itemId && (!x.itemType || /message/i.test(String(x.itemType)))).map((x: any) => ({ itemId: String(x.itemId), subject: String(x.subject || '') })) : []));
    } catch { ok([]); }
  });
}

const enRest = (id: string) => { try { return Office.context.mailbox.convertToRestId(id, Office.MailboxEnums.RestVersion.v2_0); } catch { return id; } };
const s = (n: number) => (n > 1 ? 's' : '');

interface Bilan { faits: number; echecs: number; annuler?: () => Promise<void> }

/** Un par un, pour les gestes sans route de lot : les réussis restent annulables même si un autre échoue. */
async function unParUn(mails: MailChoisi[], faire: (m: MailChoisi) => Promise<() => Promise<unknown>>): Promise<Bilan> {
  const defaire: Array<() => Promise<unknown>> = [];
  let echecs = 0;
  let derniere: unknown = null;
  for (const m of mails) { try { defaire.push(await faire(m)); } catch (e) { echecs++; derniere = e; } }
  if (!defaire.length && derniere) throw derniere;
  return {
    faits: defaire.length, echecs,
    annuler: async () => {
      let rates = 0;
      for (const d of defaire) { try { await d(); } catch { rates++; } }
      if (rates) throw new Error(`${rates} mail${s(rates)} pas remis en place.`);
    },
  };
}

export class EcranSelection {
  private detruit = false;
  private mails: Promise<{ mails: MailChoisi[]; absents: number }>;
  readonly nom = 'Plusieurs mails';

  constructor(private readonly host: HTMLElement, private readonly choisis: ElementChoisi[]) {
    this.mails = identifierMails(choisis.map(c => enRest(c.itemId))).then(r => ({ mails: r.mails || [], absents: Math.max(0, choisis.length - (r.mails?.length || 0)) }));
    this.mails.catch(() => undefined);
    this.dessiner();
  }

  destroy(): void { this.detruit = true; }

  private dessiner(erreur = ''): void {
    const n = this.choisis.length;
    this.host.innerHTML = `<div class="s" data-ecran="selection">
      <h2 class="q">${n} mails choisis</h2><p class="dit">Une action pour tous.</p>
      ${erreur ? erreurHtml(erreur) : ''}
      <div data-zone="actions">
        <button type="button" class="b j" data-a="archiver">Archiver</button>
        <button type="button" class="b" data-a="traites">Marquer traités</button>
        <button type="button" class="b" data-a="projet">Ranger dans un projet</button>
        <button type="button" class="b" data-a="tard">Plus tard</button>
      </div></div>`;
    this.host.querySelectorAll<HTMLButtonElement>('button[data-a]').forEach(b => b.addEventListener('click', () => void this.agir(b.dataset.a!)));
  }

  private async agir(a: string): Promise<void> {
    if (a === 'projet') { await this.choisirProjet(); return; }
    if (a === 'archiver') await this.lancer(x => `${x} mail${s(x)} archivé${s(x)}`, ms => this.lot('archiver', ms));
    else if (a === 'traites') await this.lancer(x => `${x} mail${s(x)} traité${s(x)}`, ms => this.lot('marquer-lu', ms, true));
    else await this.lancer(x => `${x} mail${s(x)} : demain à 8 h`, ms => unParUn(ms, async m => { await mettrePlusTard(m.messageId, 'demain'); return () => retirerPlusTard(m.messageId); }));
  }

  private async lot(action: 'archiver' | 'marquer-lu', mails: MailChoisi[], traite = false): Promise<Bilan> {
    const r = await actionLot({ action, mails, ...(traite ? { traite: true } : {}) });
    return { faits: r.faits, echecs: r.echecs, ...(r.faits ? { annuler: async () => { await annulerGroupe({ actionIds: r.actionIds || [], lus: r.lus || [] }); } } : {}) };
  }

  private async choisirProjet(): Promise<void> {
    const z = this.host.querySelector<HTMLElement>('[data-zone="actions"]')!;
    const { monterChoixProjet } = await import('../components/carte-pret');
    if (this.detruit) return;
    z.innerHTML = '<div data-choix></div><button type="button" class="lien centre" data-retour>Retour</button>';
    z.querySelector('[data-retour]')!.addEventListener('click', () => this.dessiner());
    monterChoixProjet(z.querySelector<HTMLElement>('[data-choix]')!, p => this.lancer(x => `${x} mail${s(x)} dans ${p.libelle}`, ms => unParUn(ms, async m => {
      const r = await lierEtClasser({ messageId: m.messageId, projetId: p.id });
      return () => delierProjet({ messageId: m.messageId, projetId: p.id, ...(r.rangement?.actionId ? { actionRangementId: r.rangement.actionId } : {}) });
    })));
  }

  private async lancer(texte: (n: number) => string, faire: (m: MailChoisi[]) => Promise<Bilan>): Promise<void> {
    const z = this.host.querySelector<HTMLElement>('[data-zone="actions"]')!;
    z.innerHTML = attenteHtml('En cours', 2);
    try {
      const { mails, absents } = await this.mails;
      if (!mails.length) throw new Error('ATLAS ne retrouve pas ces mails dans ta boîte.');
      const r = await faire(mails);
      if (this.detruit) return;
      const rates = r.echecs + absents;
      if (!r.faits) throw new Error('Rien n\'a été fait.');
      z.innerHTML = `${faitHtml(texte(r.faits), !!r.annuler)}${rates ? erreurHtml(`${rates} mail${s(rates)} non traité${s(rates)}.`) : ''}`;
      const b = z.querySelector<HTMLButtonElement>('[data-a="annuler"]');
      b?.addEventListener('click', async () => {
        b.disabled = true;
        try { await r.annuler!(); if (!this.detruit) this.dessiner(); showToast('Annulé', 'info'); }
        catch (e) { b.disabled = false; showToast(humanError(e), 'error'); }
      });
    } catch (e) {
      if (!this.detruit) this.dessiner(humanError(e));
    }
  }
}
