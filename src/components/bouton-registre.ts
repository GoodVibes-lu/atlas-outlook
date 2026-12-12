/**
 * bouton-registre.ts · « Passer au tutoiement / au vouvoiement » sur un texte de réponse du complément,
 * comme la fenêtre d'envoi d'ATLAS (EmailConfirmModal) et par le même service (worker, Agency Brain).
 *
 * Le texte réécrit est celui de la zone AU MOMENT DU CLIC, modifications comprises. Si la réécriture
 * échoue, ou si la personne a retouché le texte entre-temps, rien n'est remplacé. Pas de bouton sur un
 * texte sans tu ni vous (mail en anglais). Quand le texte part vers Outlook, `memoriser` fait du registre
 * choisi celui du profil, comme ATLAS à l'envoi : les mails suivants partent directement au bon registre.
 */
import { callAtlasWorker } from '../api/worker';
import { humanError } from '../api/net';
import { memoriserRegistreChoisi } from '../api/argo';
import { registreDuTexte } from '../utils/send-check';

export interface OptionsBoutonRegistre {
  format: 'html' | 'texte';
  lire: () => string;
  ecrire: (valeur: string) => void;
  /** Zone éditée : le libellé suit ce que la personne tape. */
  zone?: HTMLElement;
  classe?: string;
  /** Libellé fixe (« Tu / vous ») ; absent : dit le registre obtenu. */
  libelle?: string;
  /** Après une réécriture réussie (registre obtenu). */
  apres?: (vers: 'tu' | 'vous') => void;
}

export interface BoutonRegistre { rafraichir: () => void; memoriser: (contactEmail: string) => void }

export function brancherBoutonRegistre(host: HTMLElement, o: OptionsBoutonRegistre): BoutonRegistre {
  host.innerHTML = '<button type="button" data-bascule hidden></button><p class="help" data-bascule-erreur role="alert" hidden></p>';
  const btn = host.querySelector<HTMLButtonElement>('[data-bascule]')!;
  const erreur = host.querySelector<HTMLElement>('[data-bascule-erreur]')!;
  btn.className = o.classe || 'btn btn-secondary btn-block agent-btn';
  let enCours = false;
  let choisi: 'tu' | 'vous' | null = null;
  const montrerErreur = (m: string) => { erreur.textContent = m; erreur.hidden = !m; };
  const rafraichir = () => {
    if (enCours) return;
    const r = registreDuTexte(o.lire());
    btn.hidden = !r;
    const vers = r === 'tu' ? 'Passer au vouvoiement' : 'Passer au tutoiement';
    btn.textContent = o.libelle || vers;
    btn.title = vers;
  };
  btn.addEventListener('click', async () => {
    const source = o.lire();
    const r = registreDuTexte(source);
    if (!r || enCours) return;
    const vers = r === 'tu' ? 'vous' : 'tu';
    enCours = true;
    btn.disabled = true;
    btn.textContent = 'ARGO réécrit le mail…';
    montrerErreur('');
    try {
      const rep = await callAtlasWorker<{ html?: string; texte?: string; erreur?: string }>(
        'ai/bascule-registre', { [o.format === 'html' ? 'html' : 'texte']: source, vers },
      );
      const valeur = o.format === 'html' ? rep.html : rep.texte;
      if (rep.erreur || !valeur) montrerErreur(rep.erreur || 'Réécriture impossible : le mail n\'a pas changé.');
      else if (o.lire() !== source) montrerErreur('Tu as modifié le texte pendant la réécriture : il n\'a pas été remplacé, clique à nouveau.');
      else { o.ecrire(valeur); choisi = vers; o.apres?.(vers); }
    } catch (e) {
      montrerErreur(`${humanError(e)} Le mail n'a pas changé.`);
    } finally {
      enCours = false;
      btn.disabled = false;
      rafraichir();
    }
  });
  o.zone?.addEventListener('input', rafraichir);
  rafraichir();
  return {
    rafraichir,
    // Seulement si le texte qui part est bien à ce registre (la personne a pu le réécrire à la main).
    memoriser: (contactEmail) => {
      if (!choisi || registreDuTexte(o.lire()) !== choisi) return;
      memoriserRegistreChoisi(contactEmail, choisi);
      choisi = null;
    },
  };
}
