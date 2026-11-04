/**
 * action-mail.ts · Ce que fait réellement l'action d'un mail (04/11/2026, « un bouton fait ce qu'il annonce »).
 *
 * L'agent note un TYPE d'action (src/services/inbox-read.service.ts › ACTIONS) et un libellé libre écrit par
 * l'IA. Le libellé n'est jamais affiché : chaque type mène ici à un parcours réel du complément (la carte du
 * mail, une section, un onglet), ou dit clairement « Ouvrir dans ATLAS ». Sans parcours réel : pas de bouton.
 * Mêmes règles pour chaque suggestion du menu « Autres actions » (email-action-suggestions.service.ts).
 */

/** Cartes de « Que faire de ce mail ? » qui portent chaque type d'action. */
export const CARTES_DE_L_ACTION: Record<string, readonly string[]> = {
  facture_import: ['facture-projet', 'facture', 'facture-hors-projet'],
  projet_brouillon: ['demande-client'],
  rdv: ['rdv'],
  contact: ['signature-contact', 'nouveau-contact-copie'],
  devis_fournisseur: ['devis-fournisseur', 'confirmation-fournisseur'],
  accord_client: ['accord-client'],
  bat_creation: ['bat'],
  changement_projet: ['changement-projet'],
  candidature: ['candidature'],
  hotesse: ['hotesse'],
  prospection: ['reponse-prospect'],
  piece_jointe_projet: ['pieces-jointes'],
  studio: ['reservation-studio'],
  presse: ['mention-presse'],
};

/** Ce qu'un bouton fait, sans carte. `atlas` : écran d'ATLAS ; `section` : ouvre une section d'« Autres actions » ; `onglet` : change d'onglet. */
export type Geste =
  | { quoi: 'onglet'; onglet: 'link' | 'info' | 'create' | 'ia' }
  | { quoi: 'section'; section: 'rdv' | 'tiers' | 'offre' | 'pieces' | 'prospection' | 'classer' }
  | { quoi: 'atlas'; ecran: string; avecMail?: boolean; avecProjet?: boolean }
  | { quoi: 'archiver' };

export interface BoutonAction { libelle: string; geste: Geste }

/** Type d'action sans carte disponible : le parcours du complément, sinon ATLAS ; null = pas de bouton. */
export function boutonSansCarte(type: string, o: { mobile: boolean; aProjet: boolean }): BoutonAction | null {
  switch (type) {
    case 'projet_brouillon': return o.mobile ? null : { libelle: 'Créer le projet', geste: { quoi: 'onglet', onglet: 'create' } };
    case 'rdv': return o.mobile ? null : { libelle: 'Proposer un rendez-vous', geste: { quoi: 'section', section: 'rdv' } };
    case 'contact': return { libelle: 'Créer la fiche de ce contact', geste: { quoi: 'section', section: 'tiers' } };
    case 'devis_fournisseur': return o.mobile ? null : { libelle: 'Déposer l\'offre sur une demande de devis', geste: { quoi: 'section', section: 'offre' } };
    case 'piece_jointe_projet': return { libelle: 'Attacher les pièces jointes au projet', geste: { quoi: 'section', section: 'pieces' } };
    case 'prospection': return { libelle: 'Déplacer vers Prospection', geste: { quoi: 'section', section: 'prospection' } };
    case 'changement_projet': return { libelle: 'Lier à un autre projet', geste: { quoi: 'onglet', onglet: 'link' } };
    case 'accord_client': return { libelle: 'Ouvrir dans ATLAS : accord du client', geste: o.aProjet ? { quoi: 'atlas', ecran: 'projets', avecProjet: true } : { quoi: 'atlas', ecran: 'accueil', avecMail: true } };
    case 'bat_creation': return { libelle: 'Ouvrir dans ATLAS : retour sur la création', geste: { quoi: 'atlas', ecran: 'accueil', avecMail: true } };
    case 'candidature': return { libelle: 'Ouvrir dans ATLAS : candidature', geste: { quoi: 'atlas', ecran: 'accueil', avecMail: true } };
    case 'hotesse': return { libelle: 'Ouvrir dans ATLAS : hôtesse', geste: { quoi: 'atlas', ecran: 'staff' } };
    case 'studio': return { libelle: 'Ouvrir dans ATLAS : studio', geste: { quoi: 'atlas', ecran: 'studio' } };
    case 'presse': return { libelle: 'Ouvrir dans ATLAS : presse', geste: { quoi: 'atlas', ecran: 'accueil', avecMail: true } };
    default: return null; // facture_import sans carte, aucune, type inconnu : aucune action réelle.
  }
}

/** Retire les emojis du libellé d'une suggestion. */
function sansEmoji(s: string): string {
  return String(s || '').replace(/[☀-➿\u{1F300}-\u{1FAFF}️‍]/gu, '').replace(/\s{2,}/g, ' ').trim();
}

/**
 * Une suggestion du menu : ce qui se fait ici le fait vraiment ; le reste dit « Ouvrir dans ATLAS ». Le libellé
 * de la suggestion n'est gardé que s'il dit vrai.
 */
export function boutonDeSuggestion(s: { type: string; label: string; payload?: Record<string, unknown> }, o: { mobile: boolean; aProjet: boolean; cartes: readonly string[]; pieces: boolean }): BoutonAction | null {
  const texte = sansEmoji(s.label);
  const projet = typeof s.payload?.projetId === 'string' && s.payload.projetId;
  const dansAtlas = (quoi: string, ecran = 'accueil', extra: Partial<Extract<Geste, { quoi: 'atlas' }>> = { avecMail: true }): BoutonAction => ({ libelle: `Ouvrir dans ATLAS : ${quoi}`, geste: { quoi: 'atlas', ecran, ...extra } });
  switch (s.type) {
    case 'view-projet': return { libelle: 'Voir le projet', geste: { quoi: 'onglet', onglet: 'info' } };
    case 'link-projet-direct': return { libelle: 'Lier à un projet', geste: { quoi: 'onglet', onglet: 'link' } };
    case 'create-projet-devis': return o.mobile ? null : { libelle: 'Créer un projet', geste: { quoi: 'onglet', onglet: 'create' } };
    case 'create-tier-from-email': return { libelle: 'Créer la fiche de cette société', geste: { quoi: 'section', section: 'tiers' } };
    case 'move-to-project-folder':
    case 'move-to-custom-folder': return { libelle: 'Classer dans un dossier', geste: { quoi: 'section', section: 'classer' } };
    case 'mark-handled': return { libelle: 'Archiver', geste: { quoi: 'archiver' } };
    case 'process-devis-fournisseur-recu': return o.mobile || o.cartes.includes('devis-fournisseur') ? null : { libelle: 'Déposer l\'offre sur une demande de devis', geste: { quoi: 'section', section: 'offre' } };
    // Facture : la carte du mail fait le travail ; rien à proposer en double. Pas de carte : ATLAS.
    case 'process-facture-fournisseur': return o.cartes.some(c => /^facture/.test(c)) ? null : dansAtlas('traiter la facture');
    case 'process-offre-signee-client': return o.cartes.includes('accord-client') ? null : projet ? dansAtlas('offre signée', 'projets', { avecProjet: true }) : dansAtlas('offre signée');
    case 'process-refus-client': return projet ? dansAtlas('refus du client', 'projets', { avecProjet: true }) : dansAtlas('refus du client');
    case 'update-projet-status': return dansAtlas('changer le statut du projet', 'projets', { avecProjet: true });
    case 'open-prospection': return { libelle: 'Ouvrir la prospection dans ATLAS', geste: { quoi: 'atlas', ecran: 'prospection' } };
    case 'process-note-rapide': return dansAtlas('ajouter aux notes');
    case 'always-archive-sender': return dansAtlas('toujours archiver cet expéditeur');
    case 'always-delete-sender': return dansAtlas('toujours supprimer cet expéditeur');
    default: return texte ? dansAtlas(texte.charAt(0).toLowerCase() + texte.slice(1)) : null;
  }
}
