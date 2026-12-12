/**
 * reponse-prete.ts · « Réponse prête » dans le volet du mail (lot 5 du complément, 10/10/2026).
 *
 * L'agent a rédigé la réponse à l'arrivée du mail, dans ton style (profil de conversation, tu / vous
 * selon le profil ARGO, prénom seul en tutoiement, sans signature : Exclaimer l'ajoute à l'envoi).
 * Une seule relecture, ici :
 *   - le texte est modifiable ; les réponses courtes le remplacent d'un clic ;
 *   - « Envoyer » : le worker prépare la réponse dans ta boîte, tu confirmes « Envoyer à X ? », le mail
 *     part en quelques secondes et « Annuler » le retient tant qu'il n'est pas parti (même route que
 *     le tableau de bord) ;
 *   - « Ouvrir dans Outlook » : formulaire de réponse de l'application, prérempli (rien n'est envoyé).
 * Rien ne part sans ton clic.
 */
import { abandonnerEnvoi, confirmerEnvoi, preparerEnvoi } from '../api/tableau';
import { questionEnvoi } from '../tableau/envoi-direct';
import { humanError } from '../api/net';
import type { ReponsePrete } from '../api/vue-mail';
import { escapeHtml } from '../utils/html';
import { traduire, type LangueTraduction } from '../api/agent';
import { brancherBoutonRegistre } from './bouton-registre';

type InfoFn = (msg: string, kind?: 'success' | 'error' | 'info') => void;

export interface CtxReponsePrete {
  messageId: string;
  mailbox: string;
  mobile: boolean;
  onInfo: InfoFn;
  /** Formulaire de réponse d'Outlook prérempli avec ce texte (bureau ; absent sur mobile). */
  ouvrirDansOutlook?: (texte: string, tous?: boolean) => void;
  /** Autres personnes dans l'échange : « Répondre à tous » coché, décochable. */
  autres?: number;
  /** Répondre et classer : range le mail une fois l'envoi parti (dossier du projet ; absent sans projet). */
  classerApresEnvoi?: (zone: HTMLElement) => void;
  /** Personne à qui l'on répond : le registre choisi d'un clic devient celui de son profil. */
  contactEmail?: string;
  /** « Anglais · vous ». */
  langue?: string;
  /** « Plus court » : réécriture par ARGO, au clic seulement. */
  raccourcir?: (texte: string) => Promise<string>;
  /** Après un envoi parti (le mail peut passer à « fait »). */
  apresEnvoi?: () => void;
}

const LANGUES: Array<[LangueTraduction, string]> = [['FR', 'Français'], ['EN', 'Anglais'], ['DE', 'Allemand'], ['LB', 'Luxembourgeois']];

/** Réponse prête (et réponses courtes) ; masquée s'il n'y a ni l'une ni les autres. Rend true si un texte de réponse est affiché. */
export function renderReponsePrete(host: HTMLElement, r: ReponsePrete | null, courtes: string[], ctx: CtxReponsePrete): boolean {
  if (!r && !courtes.length) { host.hidden = true; host.innerHTML = ''; return false; }
  host.hidden = false;
  const alertes = (r?.alertes || []).filter(a => a?.message);
  host.innerHTML = `
    <h2 class="q">Réponse prête</h2>
    ${ctx.langue ? `<p class="dit">${escapeHtml(ctx.langue)}</p>` : ''}
    ${alertes.length ? `<ul class="carte" aria-label="À vérifier">${alertes.map(a => `<li class="l"><span class="r a" aria-hidden="true">!</span><div><b>${escapeHtml(a.message)}</b></div></li>`).join('')}</ul>` : ''}
    ${courtes.length ? `<div class="courtes" role="group" aria-label="Réponses courtes">${courtes.map((t, i) => `<button type="button" class="lien" data-courte="${i}">${escapeHtml(t.length > 60 ? `${t.slice(0, 57)}…` : t)}</button>`).join('')}</div>` : ''}
    <div data-redaction ${r?.texte ? '' : 'hidden'}>
      <textarea data-texte rows="13" aria-label="Texte de la réponse">${escapeHtml(r?.texte || '')}</textarea>
      <div class="seg" data-retouches>
        ${ctx.raccourcir ? '<button type="button" class="b" data-court>Plus court</button>' : ''}
        <span data-registre></span>
        <button type="button" class="b" data-langue aria-expanded="false">Langue</button>
      </div>
      <div class="seg" data-langues hidden>${LANGUES.map(([k, l]) => `<button type="button" class="b" data-vers="${k}" title="${l}">${k === 'LB' ? 'LU' : k}</button>`).join('')}</div>
      ${ctx.autres ? `<label class="coche"><input type="checkbox" data-tous checked> Répondre à tous (${ctx.autres + 1} personnes)</label>` : ''}
      ${ctx.ouvrirDansOutlook ? '<button type="button" class="b j" data-ouvrir>Ouvrir dans Outlook</button><p class="note">Tu relis et tu envoies.</p>' : ''}
      <div class="duo-b">
        <button type="button" class="b${ctx.ouvrirDansOutlook ? '' : ' j'}" data-envoyer>Envoyer d'ici</button>
        ${ctx.classerApresEnvoi ? '<button type="button" class="b" data-envoyer-classer>Envoyer et ranger</button>' : ''}
      </div>
    </div>
    <div data-confirmer></div>`;
  const zone = host.querySelector<HTMLTextAreaElement>('[data-texte]')!;
  const confirmer = host.querySelector<HTMLElement>('[data-confirmer]')!;
  const envoyer = host.querySelector<HTMLButtonElement>('[data-envoyer]')!;
  const tous = () => host.querySelector<HTMLInputElement>('[data-tous]')?.checked !== false;
  const bascule = brancherBoutonRegistre(host.querySelector<HTMLElement>('[data-registre]')!, {
    format: 'texte', zone, lire: () => zone.value, ecrire: (t) => { zone.value = t; }, classe: 'b', libelle: 'Tu / vous',
  });
  /** Réécriture demandée d'un clic : le texte n'est remplacé que s'il n'a pas bougé entre-temps. */
  const retoucher = async (btn: HTMLButtonElement, refaire: (texte: string) => Promise<string>) => {
    const avant = zone.value;
    if (!avant.trim()) return;
    const libelle = btn.textContent || '';
    btn.disabled = true; btn.textContent = '…';
    try {
      const neuf = (await refaire(avant)).trim();
      if (!neuf) throw new Error('Réécriture impossible : le texte n\'a pas changé.');
      if (zone.value !== avant) ctx.onInfo('Tu as modifié le texte : il n\'a pas été remplacé.', 'info');
      else { zone.value = neuf; bascule.rafraichir(); }
    } catch (e) { ctx.onInfo(`${humanError(e)} Le texte n'a pas changé.`, 'error'); }
    finally { btn.disabled = false; btn.textContent = libelle; }
  };
  const court = host.querySelector<HTMLButtonElement>('[data-court]');
  court?.addEventListener('click', () => void retoucher(court, ctx.raccourcir!));
  const langue = host.querySelector<HTMLButtonElement>('[data-langue]')!;
  const langues = host.querySelector<HTMLElement>('[data-langues]')!;
  langue.addEventListener('click', () => { langues.hidden = !langues.hidden; langue.setAttribute('aria-expanded', String(!langues.hidden)); });
  langues.querySelectorAll<HTMLButtonElement>('[data-vers]').forEach(b => b.addEventListener('click', () => void retoucher(b, async (texte) =>
    (await traduire({ vers: b.dataset.vers as LangueTraduction, texte, brouillon: true })).texte)));
  host.querySelectorAll<HTMLButtonElement>('[data-courte]').forEach(b => b.addEventListener('click', () => {
    zone.value = courtes[Number(b.dataset.courte)];
    host.querySelector<HTMLElement>('[data-redaction]')!.hidden = false;
    bascule.rafraichir();
    zone.focus();
  }));
  host.querySelector('[data-ouvrir]')?.addEventListener('click', () => {
    ctx.ouvrirDansOutlook?.(zone.value, tous());
    if (ctx.contactEmail) bascule.memoriser(ctx.contactEmail);
  });
  const envoyerClasser = host.querySelector<HTMLButtonElement>('[data-envoyer-classer]');
  const envoi = async (classer: boolean) => {
    const texte = zone.value.trim();
    if (!texte) { ctx.onInfo('Écris d\'abord ta réponse', 'error'); return; }
    envoyer.disabled = true;
    if (envoyerClasser) envoyerClasser.disabled = true;
    try {
      const p = await preparerEnvoi(ctx.messageId, ctx.mailbox, texte, tous());
      if (!p?.pret || !p.brouillonId) throw new Error('Envoi indisponible : réponds depuis Outlook');
      confirmer.innerHTML = `
        <p><strong>${escapeHtml(questionEnvoi(p))}</strong></p>
        <button type="button" class="b j" data-ok>Envoyer</button>
        <button type="button" class="b" data-non>Annuler</button>`;
      const ok = await new Promise<boolean>(res => {
        confirmer.querySelector('[data-ok]')?.addEventListener('click', () => res(true));
        confirmer.querySelector('[data-non]')?.addEventListener('click', () => res(false));
      });
      confirmer.innerHTML = '';
      if (!ok) { await abandonnerEnvoi(p.brouillonId).catch(() => undefined); envoyer.disabled = false; if (envoyerClasser) envoyerClasser.disabled = false; return; }
      const r2 = await confirmerEnvoi(p.brouillonId, ctx.messageId);
      if (!r2?.envoye) throw new Error('Envoi refusé : réponds depuis Outlook');
      if (ctx.contactEmail) bascule.memoriser(ctx.contactEmail);
      host.innerHTML = `
        <div class="fait" role="status"><b>✓ Envoyé</b><button type="button" class="lien" data-retenir>Annuler l'envoi</button></div>
        <div data-apres-envoi></div>`;
      const retenir = host.querySelector<HTMLButtonElement>('[data-retenir]')!;
      const delai = Math.max(3000, (r2.annulableS || 10) * 1000 - 2000);
      const fin = window.setTimeout(() => {
        retenir.remove();
        // Répondre et classer : le classement attend que l'envoi ne puisse plus être annulé.
        if (classer) ctx.classerApresEnvoi?.(host.querySelector<HTMLElement>('[data-apres-envoi]')!);
        ctx.apresEnvoi?.();
      }, delai);
      retenir.addEventListener('click', async () => {
        window.clearTimeout(fin);
        retenir.disabled = true;
        try { await abandonnerEnvoi(p.brouillonId); ctx.onInfo('Envoi annulé : le mail n\'est pas parti', 'info'); renderReponsePrete(host, { ...(r || { resumeIntention: '', depose: false }), texte }, courtes, ctx); }
        catch (e) { ctx.onInfo(/déjà parti/i.test(humanError(e)) ? 'Trop tard : le mail est déjà parti' : humanError(e), 'error'); retenir.remove(); }
      });
      ctx.onInfo('Réponse envoyée', 'success');
    } catch (e) {
      confirmer.innerHTML = '';
      envoyer.disabled = false;
      if (envoyerClasser) envoyerClasser.disabled = false;
      ctx.onInfo(humanError(e), 'error');
    }
  };
  envoyer.addEventListener('click', () => void envoi(false));
  envoyerClasser?.addEventListener('click', () => void envoi(true));
  return !!r?.texte;
}
