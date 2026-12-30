/**
 * signature-outlook.ts · Repérer la signature automatique d'Outlook dans un corps de mail (19/12/2026).
 * Pur, sans dépendance : partagé par le moteur (src/utils/signature-mail.ts : mails envoyés par ATLAS) et par
 * le complément Outlook (outlook-addin/src/utils/signature-office.ts), pour remplacer la signature du poste
 * par la bonne au lieu de laisser les deux.
 *
 * Formes reconnues, seulement dans la partie écrite, AU-DESSUS du fil cité. Les anciens mails auxquels on répond
 * (et la signature des clients, des collègues, ou la sienne d'avant) ne sont jamais modifiés :
 *   - Outlook Web, nouvel Outlook, Mac, iOS, Android : <div id="Signature"> (ou class « Signature », x_Signature) ;
 *   - Outlook classique Windows (Word) : signet <a name="_MailAutoSig">, du paragraphe qui le porte jusqu'au
 *     fil cité ou à la fin du texte.
 * Une signature ATLAS (images servies par le worker, marque data-gv-signature, texte de secours) n'est jamais
 * prise pour une signature Outlook.
 */

// Repères sûrs : balises que seuls les clients mail écrivent.
const REPERES_FIL = [
  // Graph createReply / Outlook Web : <hr tabindex="-1"> juste avant divRplyFwdMsg (le filet fait partie du fil).
  /<hr[^>]*\btabindex=["']?-1[^>]*>\s*(?=<div[^>]*\bid=["']?(?:x_)*divRplyFwdMsg)/i,
  /<div[^>]*\bid=["']?(?:x_)*(?:divRplyFwdMsg|appendonsend|mail-editor-reference-message-container)\b/i,
  /<hr[^>]*\bid=["']?(?:x_)*stopSpelling/i,
  /<div[^>]*\bclass=["']?(?:x_)*(?:gmail_quote|gmail_attr|OutlookMessageHeader|moz-cite-prefix|yahoo_quoted)\b/i,
  /<div[^>]*style=["']?border:none;\s*border-top:solid #(?:E1E1E1|B5C4DF)/i,
];
// Repères faibles : une personne peut aussi les écrire (« Le client nous a écrit : », une citation).
//  - prudent (avant de REMPLACER quoi que ce soit) : ils comptent toujours, au plus tôt ;
//  - pour PLACER la signature dans une réponse : seulement à défaut de repère sûr (sinon une phrase de la personne
//    passerait pour le début du fil) ; jamais dans un nouveau message (la signature tomberait au milieu du texte).
// Le lookbehind (?<=…) garde l'index sur le texte, jamais sur le « > » d'une balise (sinon HTML coupé en deux).
const REPERES_FAIBLES = [
  /<blockquote\b/i,
  /-{3,}\s*(?:Original Message|Message d['’]origine|Ursprüngliche Nachricht|Oorspronkelijk bericht|Forwarded message|Message transféré|Weitergeleitete Nachricht)/i,
  /(?<=^|>|\n)[ \t]*(?:Le|On|Am|Op)\s[^<\n]{6,160}?(?:a écrit|wrote|schrieb|schreef)\s*:/i,
];

function premier(corps: string, liste: RegExp[]): number {
  let debut = -1;
  for (const re of liste) {
    const i = corps.search(re);
    if (i >= 0 && (debut < 0 || i < debut)) debut = i;
  }
  return debut;
}

/**
 * Début du fil cité (réponse, transfert), -1 s'il n'y en a pas : tout ce qui suit appartient aux anciens messages
 * et n'est jamais modifié. Repères : Outlook Web / nouvel Outlook (divRplyFwdMsg, appendonsend, aussi préfixés x_
 * une fois cités, filet tabindex -1), Outlook Mac (mail-editor-reference-message-container), Outlook classique
 * (filet E1E1E1 / B5C4DF, OutlookMessageHeader, « -----Original Message----- »), Gmail (gmail_quote, gmail_attr),
 * Apple Mail, iOS, Thunderbird (blockquote, moz-cite-prefix), Outlook mobile et autres (« Le … a écrit : »,
 * « On … wrote: », « Am … schrieb »).
 */
export function debutDuFil(corps: string, o: { prudent?: boolean; reponse?: boolean } = {}): number {
  const fort = premier(corps, REPERES_FIL);
  if (o.prudent) {
    const faible = premier(corps, REPERES_FAIBLES);
    return fort < 0 ? faible : faible < 0 ? fort : Math.min(fort, faible);
  }
  if (fort >= 0) return fort;
  return o.reponse || sembleUneReponse(corps) ? premier(corps, REPERES_FAIBLES) : -1;
}

/** Début du fil cité dans un mail en TEXTE BRUT (lignes « > », en-têtes De / From, « Le … a écrit : »), ou -1. */
export function debutDuFilTexte(corps: string): number {
  const m = /^(?:-{3,}\s*(?:Original Message|Message d['’]origine|Ursprüngliche Nachricht|Forwarded message|Message transféré).*|(?:De|From|Von|Van)[ \t]*:.*\n(?:.*\n){0,3}?(?:Envoyé|Sent|Gesendet|Verzonden|Date|Datum)[ \t]*:.*|(?:Le|On|Am|Op)\s.{6,160}?(?:a écrit|wrote|schrieb|schreef)\s*:.*|>.*)$/im.exec(corps);
  return m ? m.index : -1;
}

/**
 * Le corps ressemble-t-il à une réponse ou un transfert (en-têtes « De : … Envoyé : … », « From: … Sent: … ») ?
 * Sert de garde-fou : une réponse dont on ne trouve pas le début du fil n'est jamais touchée. « De » doit être
 * un mot entier suivi de « : » (« Devis n° 42 … Date : » n'en est pas une) ; &nbsp; et balises acceptés.
 */
export function sembleUneReponse(corps: string): boolean {
  return /\b(?:De|From|Von|Van|Da)(?:\s|&nbsp;|<\/?[a-z]+[^>]*>)*:[\s\S]{0,400}?\b(?:Envoyé|Sent|Gesendet|Verzonden|Inviato|Date|Datum)(?:\s|&nbsp;|<\/?[a-z]+[^>]*>)*:/i.test(corps);
}

/** Traces d'une signature ATLAS : images et liens du worker, marque d'insertion, feuille fond foncé, texte de secours. */
// Le texte de secours est cherché sans ses balises ni styles : Outlook réécrit souvent <b> et les attributs.
const NOTRE = /gvsigatlas|\/api\/partage\/signature\/|data-gv-signature|data-gv="sombre"|GOOD VIBES(?:\s*<\/?[a-z]+[^>]*>)*\s*events (?:&amp;|&) communications/i;

export function estSignatureAtlas(html: string): boolean {
  return NOTRE.test(html);
}

/** Fin (index après </div>) du <div> ouvert à `debut`, en comptant les <div> imbriqués ; -1 si non fermé. */
function finDuDiv(html: string, debut: number): number {
  const re = /<\/?div\b[^>]*>/gi;
  re.lastIndex = debut;
  let profondeur = 0;
  for (let m = re.exec(html); m; m = re.exec(html)) {
    if (m[0][1] === '/') { profondeur--; if (profondeur === 0) return re.lastIndex; } else profondeur++;
  }
  return -1;
}

/**
 * Emplacement de la signature Outlook (pas la nôtre) dans la partie écrite, ou null.
 * Prudence d'abord : rien n'est trouvé (donc rien remplacé) si le message est une réponse ou un transfert dont
 * on ne sait pas où commence le fil cité. Mieux vaut une ancienne signature de trop qu'une signature de
 * client ou de collègue modifiée dans un ancien mail.
 */
export function signatureOutlook(corps: string, o: { reponse?: boolean } = {}): { debut: number; fin: number } | null {
  const fil = debutDuFil(corps, { prudent: true });
  if (fil < 0 && (o.reponse || sembleUneReponse(corps))) return null;
  const limite = fil >= 0 ? fil : corps.length;
  const ecrit = corps.slice(0, limite);

  // Pas de préfixe x_ : Outlook l'ajoute aux identifiants d'un message CITÉ (x_Signature = signature d'un autre).
  const div = /<div\b[^>]*\b(?:id|class)=["']?Signature\b[^>]*>/gi;
  for (let m = div.exec(ecrit); m; m = div.exec(ecrit)) {
    const fin = finDuDiv(corps, m.index);
    if (fin < 0 || fin > limite) continue;
    if (estSignatureAtlas(corps.slice(m.index, fin))) { div.lastIndex = fin; continue; }
    return { debut: m.index, fin };
  }

  const signet = /<a\b[^>]*\bname=["']?_MailAutoSig\b/i.exec(ecrit);
  if (signet) {
    const p = ecrit.lastIndexOf('<p', signet.index);
    const debut = p >= 0 && p > ecrit.lastIndexOf('</p>', signet.index) ? p : signet.index;
    // Word écrit la signature en paragraphes : elle s'arrête au premier bloc <div> qui suit (fin de la section
    // Word, fil cité, ou bloc posé par le complément), sinon à la fin de la partie écrite.
    const suite = ecrit.slice(signet.index).search(/<\/?div\b/i);
    const fin = suite >= 0 ? signet.index + suite : limite;
    if (!estSignatureAtlas(corps.slice(debut, fin))) return { debut, fin };
  }
  return null;
}

/** Remplace la signature Outlook par `html` (chaîne vide : la retire). Corps inchangé s'il n'y en a pas. */
export function remplacerSignatureOutlook(corps: string, html: string, o: { reponse?: boolean } = {}): { corps: string; remplacee: boolean } {
  const s = signatureOutlook(corps, o);
  if (!s) return { corps, remplacee: false };
  return { corps: corps.slice(0, s.debut) + html + corps.slice(s.fin), remplacee: true };
}
