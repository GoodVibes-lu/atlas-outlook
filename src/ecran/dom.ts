/** dom.ts · Les quelques blocs de l'écran (ligne, bandeau « fait », bouton), une seule écriture partout. */
import { escapeHtml } from '../utils/html';
import type { Ligne } from './modele-mail';

export const h = escapeHtml;

const SIGNE = { ok: '✓', alerte: '!', neutre: '•' } as const;
const CLASSE = { ok: '', alerte: ' a', neutre: ' n' } as const;

export function ligneHtml(l: Ligne, attribut = ''): string {
  const tag = attribut ? 'button' : 'div';
  return `<${tag}${attribut ? ` type="button" ${attribut}` : ''} class="l"><span class="r${CLASSE[l.ton]}" aria-hidden="true">${SIGNE[l.ton]}</span><div><b>${h(l.titre)}</b>${l.detail ? `<small>${h(l.detail)}</small>` : ''}</div></${tag}>`;
}

export function faitHtml(texte: string, annulable: boolean, attribut = 'data-a="annuler"'): string {
  return `<div class="fait" role="status"><b>✓ ${h(texte)}</b>${annulable ? `<button type="button" class="lien" ${attribut}>Annuler</button>` : ''}</div>`;
}

export const attenteHtml = (libelle: string, lignes = 3) =>
  `<div class="carte attente" aria-busy="true" aria-label="${h(libelle)}">${Array.from({ length: lignes }, (_, i) => `<div class="l"><span class="r n"></span><div><i style="width:${[58, 74, 46][i % 3]}%"></i></div></div>`).join('')}</div>`;

export const erreurHtml = (texte: string) => `<p class="erreur" role="alert">${h(texte)}</p>`;

/** Texte simple → paragraphes, pour le formulaire de réponse d'Outlook. */
export const enParagraphes = (texte: string) => texte.split(/\n{2,}/).map(p => `<p>${h(p).replace(/\n/g, '<br/>')}</p>`).join('');

/** HTML rendu par ARGO → texte de la zone de réponse. */
export function enTexte(html: string): string {
  const d = new DOMParser().parseFromString(html.replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li)>/gi, '\n\n'), 'text/html');
  return (d.body.textContent || '').replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}
