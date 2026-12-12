/**
 * send-check-panel.ts · Données ATLAS du contrôle avant l'envoi (écran Rédiger : ecran/ecrire.ts) :
 * contrôles avant l'envoi de l'agent d'inbox (phase 2, `.claude/BACKLOG-AGENT-INBOX.md`).
 *
 * Lit le message en cours (objet, destinataires, corps HTML avec le fil cité, pièces jointes) et
 * applique les contrôles PURS de `utils/send-check.ts` : pièce jointe annoncée mais absente,
 * homonyme / client d'un autre projet que celui du fil, « répondre à tous » inutile, tutoiement
 * incohérent avec le fil. Les données ATLAS (contacts, clients, projet lié au fil, profil de
 * conversation) viennent des routes existantes `/api/plugin/atlas/*` (cache 5 min) ; si elles
 * sont indisponibles, seuls les contrôles locaux sont faits. Aucun appel IA, rien n'est envoyé ni
 * modifié.
 *
 * Contrôle manuel (« Relire avant envoi ») ET automatique : depuis le 08/10/2026 (décision de la
 * direction), l'événement d'envoi `OnMessageSend` (Smart Alerts, Mailbox 1.12, SendMode SoftBlock)
 * est activé dans manifest.xml ; commands.ts (runtime navigateur) et launch-event.ts (Outlook
 * classique Windows) appliquent les MÊMES contrôles via utils/send-check-office.ts. Le mobile
 * (Mailbox 1.5) perd le complément : accepté par la direction.
 *
 * API Office : getAsync des destinataires / objet (Mailbox 1.1), body.getAsync (1.3),
 * getAttachmentsAsync (1.8, sous garde : sinon le contrôle de pièce jointe est sauté).
 *
 * « Relire avant envoi » (Assistant inbox, 07/10/2026) : en plus, tutoiement d'un client, langue
 * habituelle du correspondant (profil de conversation), date incohérente avec le projet du fil,
 * fournisseur visible d'un client, « Cordialement ». ENVOI AU BON MOMENT : destinataire hors de ses
 * heures (fuseau d'après le domaine) → conseil ; « Différer l'envoi » par `item.delayDeliveryTime`
 * (Mailbox 1.13 : nouvel Outlook pour Mac 1.1 à 1.14, web, Windows), sinon rappel de la commande
 * d'Outlook « Programmer l'envoi ». L'annulation d'envoi est un réglage d'Outlook lui-même.
 * Vérification Microsoft (doc « Activate add-ins with events », relue le 08/10/2026) : `OnMessageSend`
 * (Smart Alerts, 1.12) est pris en charge par le nouvel Outlook pour Mac, le web et Windows (nouveau
 * et classique) avec le manifeste XML ; exige un déploiement par l'administrateur (Applications
 * intégrées) et Mailbox 1.12 dans les Requirements du VersionOverrides (coupe le mobile).
 */

import { GENERIC_DOMAINS, type SendCheckInput } from '../utils/send-check';
import { readComposeItem } from '../utils/send-check-office';
import { getAllContacts, getAllTiers, getAllProjets, getLinkedConversationIds, fetchContactArgoProfile } from '../api/airtable';

/** Lecture du message en cours : utils/send-check-office.ts (partagé avec le gestionnaire d'envoi). */
export { readComposeItem };

/** Complète l'entrée avec les données ATLAS (contacts, clients, projet du fil, tutoiement connu). */
export async function enrichWithAtlas(input: SendCheckInput & { conversationId: string }): Promise<{ input: SendCheckInput; atlas: boolean }> {
  try {
    const [contacts, tiers, projets, linked] = await Promise.all([
      getAllContacts(), getAllTiers(), getAllProjets(), getLinkedConversationIds().catch(() => new Map()),
    ]);
    // Projet du fil : conversation liée dans ATLAS, sinon « #NNN » dans l'objet.
    let projet = input.conversationId ? projets.find(p => p.id === linked.get(input.conversationId)?.projetId) : undefined;
    if (!projet) {
      const no = (input.subject || '').match(/#\s*(\d{2,4})\b/)?.[1];
      if (no) projet = projets.find(p => String(p.noProjet).replace(/\D/g, '') === no);
    }
    const clients = Array.from(new Set(projets.map(p => p.client).filter(Boolean)));
    const domainesClients: Record<string, string> = {};
    const domainesFournisseurs: Record<string, string> = {};
    const estFournisseur = (cat: string) => /fournisseur|prestataire|supplier|traiteur|r[ée]gie/i.test(cat || '');
    for (const t of tiers) {
      const dom = (t.email || '').toLowerCase().split('@')[1];
      if (dom && !GENERIC_DOMAINS.has(dom) && !domainesClients[dom]) domainesClients[dom] = t.relation;
      if (dom && !GENERIC_DOMAINS.has(dom) && estFournisseur(t.categorie) && !domainesFournisseurs[dom]) domainesFournisseurs[dom] = t.relation;
    }
    const fournisseurs = tiers.filter(t => estFournisseur(t.categorie)).map(t => t.relation).filter(Boolean)
      // Un tiers à la fois client et fournisseur n'est pas « caché » au client.
      .filter(f => !clients.some(c => c.toLowerCase() === f.toLowerCase()));
    // Tutoiement connu : profil de conversation du destinataire principal (un seul).
    let tutoiementConnu = false;
    let langueHabituelle: string | null = null;
    const principal = [...(input.to || [])].find(r => !/@vibes\.lu$/i.test(r.email));
    if (principal) {
      const profile = await fetchContactArgoProfile(principal.email).catch(() => null);
      if ((input.to || []).length === 1) tutoiementConnu = profile?.tonPrefere === 'Amical';
      langueHabituelle = profile?.languePreferee || null;
    }
    return {
      atlas: true,
      input: {
        ...input,
        contacts: contacts.map(c => ({ email: c.email, nom: c.personneDeContact, societe: c.relationSociete })),
        projetDuFil: projet ? { nom: projet.noProjet ? `#${projet.noProjet} ${projet.denomination}` : projet.denomination, client: projet.client } : null,
        clients,
        domainesClients,
        tutoiementConnu,
        langueHabituelle,
        fournisseurs,
        domainesFournisseurs,
        datesProjet: projet?.dateDebut ? { debut: projet.dateDebut, fin: projet.dateFin || projet.dateDebut } : null,
      },
    };
  } catch (e) {
    console.warn('[SendCheck] données ATLAS indisponibles, contrôles locaux seulement :', e);
    return { input, atlas: false };
  }
}
