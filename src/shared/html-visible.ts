/**
 * html-visible.ts · point d'accès de `email-body-clean.ts` à la garde anti-injection (19/10/2026),
 * côté complément : `injection-guard.ts` est la COPIE de src/services/argo/injection-guard.ts
 * (vérifiée identique par scripts/test-injection-externe.mjs).
 */
export { retirerHtmlCache } from './injection-guard';
