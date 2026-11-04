/**
 * urgence.ts · UNE seule échelle d'urgence à l'écran : faible, moyenne, haute.
 * L'agent note de 0 à 3, la fiche de tri de 1 à 5 : les deux sont dites avec les mêmes mots.
 */
export type NiveauUrgence = 0 | 1 | 2 | 3;

export const LIBELLES_URGENCE: Record<NiveauUrgence, string> = { 0: 'Non évaluée', 1: 'Urgence faible', 2: 'Urgence moyenne', 3: 'Urgence haute' };

/** Note de l'agent (0 à 3). */
export function niveauAgent(n: unknown): NiveauUrgence {
  const v = Math.round(Number(n) || 0);
  return (v <= 0 ? 0 : v >= 3 ? 3 : v) as NiveauUrgence;
}

/** Note de la fiche de tri (1 à 5). */
export function niveauFiche(n: unknown): NiveauUrgence {
  const v = Math.round(Number(n) || 0);
  return v <= 0 ? 0 : v <= 2 ? 1 : v === 3 ? 2 : 3;
}
