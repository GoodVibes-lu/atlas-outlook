/**
 * Settings Panel · Réglages : profil, assistant de boîte, Diagnostic en français clair et à propos.
 * 04/11/2026 : plus de jeton collé à la main ; « Créer les catégories » et l'index local des dossiers
 * (ils ne marchaient qu'avec ce jeton, et l'index ne servait à aucun écran) sont retirés.
 *
 * Plus de clé Anthropic ni de jeton Airtable (03/10/2026) : données ATLAS et ARGO passent par le
 * worker avec le compte Microsoft de l'utilisateur (cf. api/worker.ts).
 * Refonte 05/10/2026 : DS ATLAS, icônes SVG, Diagnostic discret (cf. api/net.ts).
 */

import { showToast } from '../taskpane';
import { persistKey } from '../api/roaming-storage';
import { escapeHtml } from '../utils/html';
import { getDiag, humanError } from '../api/net';
import { callAtlasWorker, resetWorkerToken } from '../api/worker';
import { icon } from '../ui/icons';
import { inlineLoadingHtml } from '../ui/states';
import { monterReglagesAssistant } from './assistant-inbox-reglages';
import { monterAutonomie } from './carte-pret';

/** Version affichée : la même que manifest.xml. */
const ADDIN_VERSION = '1.6.0';

export class SettingsPanel {
  private container: HTMLElement;
  private onSave: () => void;

  constructor(container: HTMLElement, onSave: () => void) {
    this.container = container;
    this.onSave = onSave;
    this.render();
  }

  private render(): void {
    // Pré-rempli avec le profil Outlook (plus d'écran de configuration initiale).
    const profile = (() => { try { return Office.context?.mailbox?.userProfile; } catch { return undefined; } })();
    const userName = localStorage.getItem('atlas_addin_user_name') || profile?.displayName || '';
    const userEmail = localStorage.getItem('atlas_addin_user_email') || profile?.emailAddress || '';

    this.container.innerHTML = `
      <div class="panel-scroll settings">
        <section class="section" aria-labelledby="set-profil">
          <h2 class="section-heading" id="set-profil">Ton profil</h2>
          <div class="form-group">
            <label class="form-label" for="setting-name">Nom affiché</label>
            <input type="text" class="form-input" id="setting-name" value="${escapeHtml(userName)}" placeholder="Prénom Nom" autocomplete="name" />
          </div>
          <div class="form-group">
            <label class="form-label" for="setting-email">Adresse e-mail</label>
            <input type="email" class="form-input" id="setting-email" value="${escapeHtml(userEmail)}" placeholder="prenom@vibes.lu" autocomplete="email" />
          </div>
          <p class="help">Projets, liaisons et ARGO passent par le serveur ATLAS avec ton compte Microsoft : aucune clé à saisir ici.</p>

          <button class="btn btn-primary btn-block" id="save-settings-btn">${icon('check', 14)}Enregistrer</button>
        </section>

        <section class="section" aria-labelledby="set-assistant">
          <h2 class="section-heading" id="set-assistant">Assistant de boîte</h2>
          <div id="autonomie-reglages" class="tool-row-body"></div>
          <div id="assistant-inbox-reglages"></div>
        </section>

        <section class="section">
          <details class="disclosure" id="diag-details">
            <summary>${icon('activity', 14)}Diagnostic</summary>
            <div class="disclosure-body">
              <p class="help">« Copier » prend le détail, à transmettre en cas de souci. Aucun contenu de mail n'y figure.</p>
              <dl class="diag-list" id="diag-list"></dl>
              <div class="btn-row">
                <button class="btn btn-secondary btn-sm" id="diag-test">${icon('refresh', 14)}Tester la connexion</button>
                <button class="btn btn-ghost btn-sm" id="diag-copy">${icon('copy', 14)}Copier</button>
              </div>
              <div id="diag-test-res" class="tool-row-result" aria-live="polite"></div>
            </div>
          </details>
        </section>

        <footer class="settings-about">
          ATLAS pour Outlook · ${ADDIN_VERSION}<br/>
          GOOD VIBES events &amp; communications · <a href="https://vibes.lu" target="_blank" rel="noopener">vibes.lu</a>
        </footer>
      </div>
    `;

    document.getElementById('save-settings-btn')?.addEventListener('click', () => this.saveSettings());
    const assistant = document.getElementById('assistant-inbox-reglages');
    if (assistant) monterReglagesAssistant(assistant);
    const autonomie = document.getElementById('autonomie-reglages');
    if (autonomie) monterAutonomie(autonomie, showToast);

    // Diagnostic : lu à l'ouverture du bloc (et après un test).
    document.getElementById('diag-details')?.addEventListener('toggle', () => this.renderDiag());
    document.getElementById('diag-copy')?.addEventListener('click', () => {
      const text = JSON.stringify(getDiag(), null, 2);
      const done = () => showToast('Diagnostic copié', 'success');
      try {
        navigator.clipboard.writeText(text).then(done, () => { this.copyFallback(text); done(); });
      } catch { this.copyFallback(text); done(); }
    });
    document.getElementById('diag-test')?.addEventListener('click', async () => {
      const btn = document.getElementById('diag-test') as HTMLButtonElement;
      const out = document.getElementById('diag-test-res');
      btn.disabled = true;
      if (out) out.innerHTML = inlineLoadingHtml('Test en cours…');
      try {
        resetWorkerToken();
        await callAtlasWorker('templates/list', {});
        if (out) out.innerHTML = `<span class="ok-text">${icon('check-circle', 14)}ATLAS répond, ton compte est reconnu.</span>`;
      } catch (e) {
        if (out) out.textContent = humanError(e);
      } finally {
        btn.disabled = false;
        this.renderDiag();
      }
    });
  }

  /** Bloc Diagnostic : origine, URL du worker, jeton, dernière erreur, derniers appels. */
  private renderDiag(): void {
    const dl = document.getElementById('diag-list');
    if (!dl) return;
    const d = getDiag();
    const fmt = (t: number) => (t ? new Date(t).toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit', second: '2-digit' }) : '');
    const tokenState = d.token.until > Date.now()
      ? `active jusqu'à ${fmt(d.token.until)}`
      : d.token.lastError ? `échec à ${fmt(d.token.lastErrorAt)}` : 'pas encore demandée';
    const rows: Array<[string, string]> = [
      ['Serveur ATLAS', d.workerUrl],
      ['Réseau', d.online ? 'en ligne' : 'hors ligne'],
      ['Outlook', [d.host, d.platform, d.version].filter(Boolean).join(' · ') || 'non reconnu'],
      ['Connexion à ton compte', tokenState],
    ];
    if (d.lastError) {
      rows.push(['Dernier problème', `${fmt(d.lastError.at)} · ${d.lastError.status ? 'refusé par le serveur' : 'le serveur n\'a pas répondu'}`]);
    } else rows.push(['Dernier problème', 'aucun']);
    dl.innerHTML = rows.map(([k, v]) => `<dt>${escapeHtml(k)}</dt><dd>${escapeHtml(v)}</dd>`).join('');
  }

  private copyFallback(text: string): void {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand('copy'); } catch { /* sans presse-papiers */ }
    ta.remove();
  }

  private saveSettings(): void {
    const name = (document.getElementById('setting-name') as HTMLInputElement).value.trim();
    const email = (document.getElementById('setting-email') as HTMLInputElement).value.trim();

    if (!name || !email) {
      showToast('Indique ton nom et ton adresse e-mail.', 'error');
      return;
    }

    // Persiste à la fois en localStorage (rapide) ET roamingSettings
    // (survit aux cache clears + sync multi-device). Best effort en parallèle.
    Promise.all([
      persistKey('atlas_addin_user_name', name),
      persistKey('atlas_addin_user_email', email),
    ]).catch((e) => console.warn('[Settings] persistKey failed:', e));
    showToast('Réglages enregistrés', 'success');
    this.onSave();
  }

  destroy(): void {
    this.container.innerHTML = '';
  }
}
