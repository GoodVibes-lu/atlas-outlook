import { defineConfig } from 'vite';
import { resolve } from 'path';
import { copyFileSync, cpSync, mkdirSync, existsSync } from 'fs';
import { buildSync } from 'esbuild';

export default defineConfig({
  root: '.',
  base: './',
  build: {
    outDir: 'dist',
    emptyOutDir: true,
    rollupOptions: {
      input: {
        main: resolve(__dirname, 'index.html'),
        commands: resolve(__dirname, 'commands.html'),
        // Tableau de bord de la barre de gauche (application Microsoft 365, teams-app/manifest.json).
        tableauDeBord: resolve(__dirname, 'tableau-de-bord.html'),
      },
    },
  },
  server: {
    port: 3000,
    https: true, // Office.js requires HTTPS even in dev
  },
  plugins: [
    {
      name: 'copy-manifest-and-assets',
      closeBundle() {
        const dist = resolve(__dirname, 'dist');
        // Smart Alerts (OnMessageSend) sur Outlook CLASSIQUE Windows : runtime JavaScript seul, qui
        // exige UN fichier .js sans import (manifest.xml, bt:Url « smartAlertsJsUrl »). IIFE esbuild.
        buildSync({
          entryPoints: [resolve(__dirname, 'src/launch-event.ts')],
          bundle: true,
          format: 'iife',
          platform: 'browser',
          target: 'es2019',
          minify: true,
          outfile: resolve(dist, 'launch-event.js'),
          logLevel: 'error',
        });
        // Signature sur Outlook iPhone / Android (19/12/2026) : complément séparé (manifest-signature-mobile.xml),
        // une page qui charge un .js seul, aussi utilisé tel quel par Outlook classique Windows.
        buildSync({
          entryPoints: [resolve(__dirname, 'src/signature-mobile.ts')],
          bundle: true,
          format: 'iife',
          platform: 'browser',
          target: 'es2019',
          minify: true,
          outfile: resolve(dist, 'signature-mobile.js'),
          logLevel: 'error',
        });
        copyFileSync(resolve(__dirname, 'signature-mobile.html'), resolve(dist, 'signature-mobile.html'));
        copyFileSync(resolve(__dirname, 'manifest-signature-mobile.xml'), resolve(dist, 'manifest-signature-mobile.xml'));
        // SSO des fichiers .js seuls (launch-event.js, signature-mobile.js) : Microsoft lit cette liste à la RACINE
        // du domaine, https://goodvibes-lu.github.io/.well-known/microsoft-officeaddins-allowed.json. Copiée ici pour
        // être reprise dans le dépôt de la racine du domaine (le site du complément vit sous /atlas-outlook/).
        mkdirSync(resolve(dist, '.well-known'), { recursive: true });
        copyFileSync(resolve(__dirname, 'well-known/microsoft-officeaddins-allowed.json'), resolve(dist, '.well-known/microsoft-officeaddins-allowed.json'));
        // Copy manifests
        copyFileSync(resolve(__dirname, 'manifest.xml'), resolve(dist, 'manifest.xml'));
        copyFileSync(resolve(__dirname, 'manifest.json'), resolve(dist, 'manifest.json'));
        // Copy assets
        const assetsDir = resolve(dist, 'assets');
        if (!existsSync(assetsDir)) mkdirSync(assetsDir, { recursive: true });
        cpSync(resolve(__dirname, 'assets'), assetsDir, { recursive: true });
      },
    },
  ],
});
