/**
 * plus.ts · La feuille « Plus » : tout ce qui est utile de temps en temps, une ligne de mots par action.
 * Elle liste seulement ; `choisir` ouvre l'écran demandé.
 */
import { h } from './dom';

export interface GroupePlus { titre: string; actions: Array<{ cle: string; libelle: string }> }

export function ouvrirPlus(hote: HTMLElement, groupes: GroupePlus[], choisir: (cle: string) => void, fermee?: () => void): () => void {
  hote.querySelector('.plus')?.remove();
  const origine = document.activeElement as HTMLElement | null;
  const f = document.createElement('div');
  f.className = 'plus';
  f.setAttribute('role', 'dialog');
  f.setAttribute('aria-label', 'Plus');
  f.innerHTML = `<h3>Plus <button type="button" class="lien" data-a="fermer">Fermer</button></h3>${groupes.filter(g => g.actions.length).map(g =>
    `<h4>${h(g.titre)}</h4><div class="g">${g.actions.map(a => `<button type="button" class="b" data-plus="${a.cle}">${h(a.libelle)}</button>`).join('')}</div>`).join('')}`;
  const voile = document.createElement('div');
  voile.className = 'voile';
  const fermer = () => { f.remove(); voile.remove(); document.removeEventListener('keydown', touche); fermee?.(); if (origine?.isConnected) origine.focus(); };
  const touche = (e: KeyboardEvent) => { if (e.key === 'Escape') fermer(); };
  document.addEventListener('keydown', touche);
  voile.addEventListener('click', fermer);
  f.querySelector('[data-a="fermer"]')!.addEventListener('click', fermer);
  f.querySelectorAll<HTMLButtonElement>('[data-plus]').forEach(b => b.addEventListener('click', () => { fermer(); choisir(b.dataset.plus!); }));
  hote.append(voile, f);
  f.querySelector<HTMLButtonElement>('button')?.focus();
  return fermer;
}
