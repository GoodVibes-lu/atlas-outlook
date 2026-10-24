// COPIE GÉNÉRÉE de src/utils/domaines-publics.ts (le complément est publié seul : il ne peut pas importer hors de
// son dossier). Ne pas modifier ici : modifier l'original puis lancer node scripts/copier-domaines-publics-complement.mjs.
/**
 * Messageries publiques et grand public : SOURCE UNIQUE d'ATLAS (app et worker, pur, sans dépendance).
 *
 * Tout le monde peut y créer son adresse : le domaine ne dit rien de la société. Il n'est donc jamais
 * un domaine « de société » (rattachement à un tiers, domaine client ou fournisseur), jamais un domaine
 * « connu » de référence pour la sécurité (annuaire, liens légitimes, Reply-To connu) et jamais un
 * « sosie » d'un autre domaine (bug du 24/10/2026 : « gmail.com imite email.lu », candidature de
 * Joseph Prygiel classée protégée parce qu'un contact en @email.lu avait fait d'email.lu un domaine connu).
 *
 * Domaines luxembourgeois vérifiés (24/10/2026) :
 * - pt.lu : messagerie des clients de POST Telecom (webmail.pt.lu) ;
 * - email.lu : messagerie gratuite d'Éditus (Luxweb), reprise par Global Media Systems (mail.email.lu) ;
 * - vo.lu : boîtes des abonnés de Visual Online (smail.vo.lu) ;
 * - internet.lu : boîtes des abonnés de Luxembourg Online (accès internet grand public) ;
 * - tango.lu : ancienne boîte gratuite des clients Tango (supprimée, adresses encore vues) ;
 * - gmail.lu, hotmail.lu, outlook.lu, live.lu, yahoo.lu, gmx.lu : couverts par les familles ci-dessous.
 * Volontairement ABSENTS : post.lu (domaine de l'entreprise POST Luxembourg, ses clients sont en
 * @pt.lu), education.lu (enseignants, domaine de l'État), vodafone.lu (pas d'offre grand public),
 * mail.lu (aucune messagerie grand public vérifiée).
 */

/** Domaines exacts (un sous-domaine compte aussi : mail.email.lu, smail.vo.lu). */
export const LISTE_MESSAGERIES_PUBLIQUES: readonly string[] = [
  // Internationales
  'gmail.com', 'googlemail.com', 'outlook.com', 'hotmail.com', 'live.com', 'msn.com', 'windowslive.com', 'passport.com',
  'yahoo.com', 'ymail.com', 'rocketmail.com', 'icloud.com', 'me.com', 'mac.com', 'aol.com', 'aim.com',
  'proton.me', 'protonmail.com', 'protonmail.ch', 'pm.me', 'tutanota.com', 'tutanota.de', 'tutamail.com', 'tuta.io', 'tuta.com',
  'zoho.com', 'zohomail.com', 'zohomail.eu', 'mail.com', 'email.com', 'usa.com', 'post.com', 'gmx.com', 'gmx.net',
  'yandex.com', 'yandex.ru', 'ya.ru', 'mail.ru', 'inbox.ru', 'list.ru', 'bk.ru', 'fastmail.com', 'fastmail.fm', 'hey.com', 'ik.me',
  'mailbox.org', 'posteo.de', 'posteo.net', 'hushmail.com', 'qq.com', '163.com', '126.com', 'naver.com', 'rediffmail.com',
  // Luxembourg
  'pt.lu', 'email.lu', 'vo.lu', 'internet.lu', 'tango.lu',
  // France
  'free.fr', 'orange.fr', 'wanadoo.fr', 'sfr.fr', 'neuf.fr', 'cegetel.net', 'club-internet.fr', 'laposte.net', 'bbox.fr',
  'numericable.fr', 'noos.fr', 'aliceadsl.fr', 'voila.fr',
  // Belgique
  'skynet.be', 'telenet.be', 'proximus.be', 'scarlet.be', 'belgacom.net', 'pandora.be',
  // Allemagne, Suisse, Autriche
  'web.de', 't-online.de', 'freenet.de', 'arcor.de', 'bluewin.ch',
  // Pays-Bas
  'ziggo.nl', 'kpnmail.nl', 'kpnplanet.nl', 'planet.nl', 'home.nl', 'hetnet.nl', 'xs4all.nl', 'casema.nl', 'upcmail.nl',
  'chello.nl', 'quicknet.nl',
  // Italie, Espagne, Portugal, Pologne, Tchéquie
  'libero.it', 'virgilio.it', 'tiscali.it', 'alice.it', 'terra.es', 'sapo.pt', 'wp.pl', 'o2.pl', 'onet.pl', 'interia.pl', 'seznam.cz',
];

const EXACTES = new Set(LISTE_MESSAGERIES_PUBLIQUES);

/**
 * Familles publiques quelle que soit l'extension : gmail.lu, hotmail.fr, outlook.be, live.nl, yahoo.co.uk,
 * gmx.lu, aol.de… (extension de 2 ou 3 lettres, ou co./com./net./org. + pays).
 */
const FAMILLES = /^(?:gmail|googlemail|hotmail|outlook|live|windowslive|yahoo|ymail|rocketmail|gmx|aol|protonmail|yandex)\.(?:[a-z]{2,3}|(?:co|com|net|org)\.[a-z]{2})$/;

/** « Jean <Jean.Dupont@Gmail.COM> », « @gmail.com », « *@gmail.com », « Mail.Gmail.com. » → « gmail.com » (domaine nu, minuscules). Pur. */
export function domaineNormalise(domaineOuAdresse: string | null | undefined): string {
  let s = String(domaineOuAdresse || '').trim().toLowerCase();
  const at = s.lastIndexOf('@');
  if (at >= 0) s = s.slice(at + 1);
  return s.replace(/^[\s<"'*.]+/, '').replace(/[\s>"',;.]+$/, '');
}

/**
 * Le domaine (ou l'adresse) est-il une messagerie publique / grand public ? Robuste : casse, adresse
 * complète, chevrons, point final, sous-domaines (mail.email.lu), familles (gmail.*, hotmail.*, outlook.*,
 * live.*, yahoo.*, gmx.*). Pur.
 */
export function estMessageriePublique(domaineOuAdresse: string | null | undefined): boolean {
  let d = domaineNormalise(domaineOuAdresse);
  if (!d || !d.includes('.')) return false;
  for (;;) {
    if (EXACTES.has(d) || FAMILLES.test(d)) return true;
    const reste = d.slice(d.indexOf('.') + 1);
    if (!reste.includes('.')) return false;
    d = reste;
  }
}

/**
 * Vue « Set » de la même source pour le code qui attend un ensemble (`.has(d)`, `instanceof Set`) :
 * `has` applique `estMessageriePublique` (familles et sous-domaines compris) ; l'itération donne la liste exacte.
 * Lecture seule : ne jamais y ajouter un domaine (passer par LISTE_MESSAGERIES_PUBLIQUES).
 */
export const MESSAGERIES_PUBLIQUES: Set<string> = Object.assign(new Set(LISTE_MESSAGERIES_PUBLIQUES), {
  has: (d: string) => estMessageriePublique(d),
});
