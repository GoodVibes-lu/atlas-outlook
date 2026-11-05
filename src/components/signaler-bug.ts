/**
 * « Signaler un bug » du complément (04/11/2026, recGoWcq9aPsJWRKF) : fiche Backlog sans repasser par ATLAS.
 * Passe par le worker avec le jeton Microsoft de la personne (POST agent/signaler), jamais de jeton de boîte.
 * Part : le texte de la personne, l'écran du volet, le mode, la plateforme, les versions, la taille du volet.
 * Ne part jamais : sujet, expéditeur, corps ou identifiant du mail (l'élément Outlook n'est pas lu ici).
 * Pas de capture : elle montrerait le mail ; au besoin, l'écran Backlog d'ATLAS permet d'en joindre une.
 */
import { humanError } from '../api/net';
import { workerRequest } from '../api/worker';
import { ADDIN_VERSION } from '../version';

export interface ContexteVolet {
  /** Libellé de l'écran du volet (« Ce mail », « Tri »…), jamais une donnée du mail. */
  ecran: string;
  mode: string;
  onInfo: (message: string, type?: 'success' | 'error' | 'info') => void;
}

function contexteTechnique(): Record<string, string> {
  let plateforme = '';
  let versionHote = '';
  try {
    plateforme = String(Office.context?.diagnostics?.platform || '');
    versionHote = String(Office.context?.diagnostics?.version || '');
  } catch { /* Office indisponible : le signalement part quand même */ }
  return { version: ADDIN_VERSION, plateforme, versionHote, fenetre: `${window.innerWidth}×${window.innerHeight}` };
}

export function ouvrirSignalerBug(ctx: ContexteVolet): void {
  if (document.querySelector('.signaler-fond')) return;
  const avant = document.activeElement as HTMLElement | null;
  const fond = document.createElement('div');
  fond.className = 'signaler-fond';
  fond.innerHTML = `
    <div class="signaler-carte" role="dialog" aria-modal="true" aria-labelledby="signaler-titre">
      <h2 class="section-heading" id="signaler-titre">Signaler un bug</h2>
      <p class="signaler-note">Le contenu du mail n’est jamais envoyé, seulement ton texte et l’écran du volet.</p>
      <textarea class="form-input" id="signaler-texte" rows="5" maxlength="2000" aria-label="Ce qui ne marche pas" placeholder="Ce que tu faisais, ce qui s’est passé…"></textarea>
      <p class="agent-error" id="signaler-erreur" role="alert" hidden></p>
      <div class="signaler-actions">
        <button type="button" class="btn btn-ghost" id="signaler-annuler">Annuler</button>
        <button type="button" class="btn btn-primary" id="signaler-envoyer" disabled>Envoyer</button>
      </div>
    </div>`;
  document.body.appendChild(fond);

  const texte = fond.querySelector<HTMLTextAreaElement>('#signaler-texte')!;
  const envoyer = fond.querySelector<HTMLButtonElement>('#signaler-envoyer')!;
  const erreur = fond.querySelector<HTMLElement>('#signaler-erreur')!;
  const fermer = () => {
    fond.remove();
    document.removeEventListener('keydown', clavier, true);
    avant?.focus?.();
  };
  const clavier = (e: KeyboardEvent) => {
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); fermer(); }
  };
  document.addEventListener('keydown', clavier, true);
  fond.querySelector('#signaler-annuler')?.addEventListener('click', fermer);
  texte.addEventListener('input', () => { envoyer.disabled = texte.value.trim().length < 3; });
  envoyer.addEventListener('click', async () => {
    envoyer.disabled = true;
    envoyer.textContent = 'Envoi…';
    erreur.hidden = true;
    try {
      // Écriture : jamais retentée seule (pas de doublon) ; en cas d'échec, le texte reste à l'écran.
      await workerRequest('POST', 'agent/signaler', { description: texte.value.trim(), ecran: ctx.ecran, mode: ctx.mode, ...contexteTechnique() });
      fermer();
      ctx.onInfo('C’est envoyé : la fiche est créée dans ATLAS à ton nom.', 'success');
    } catch (e) {
      erreur.textContent = `Envoi impossible : ${humanError(e)}`;
      erreur.hidden = false;
      envoyer.disabled = false;
      envoyer.textContent = 'Réessayer';
    }
  });
  texte.focus();
}
