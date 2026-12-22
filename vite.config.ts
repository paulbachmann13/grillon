import { readFileSync } from 'node:fs';
import { VitePWA } from 'vite-plugin-pwa';
import { defineConfig } from 'vitest/config';

// GitHub Pages sert l'app sous /grillon/ ; en local (dev, Tauri) on reste à la racine.
const base = process.env.GRILLON_BASE ?? '/';

const { version } = JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf8')) as { version: string };

/**
 * Politique de sécurité de la page (site et application Mac) : seul le code livré avec Grillon s'exécute, et rien n'est chargé
 * ni envoyé ailleurs. Dernier rempart si un classeur piégé réussissait à glisser du HTML dans la page (dans l'application Mac,
 * la page peut lire et écrire des fichiers). `ipc:` : communication avec la partie native de Tauri.
 */
const CSP = [
  "default-src 'self'",
  "script-src 'self' 'wasm-unsafe-eval'",
  "worker-src 'self' blob:",
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' data: blob:",
  "font-src 'self' data:",
  "connect-src 'self' data: blob: ipc: http://ipc.localhost",
  "object-src 'none'",
  "base-uri 'none'",
  "form-action 'none'",
].join('; ');

export default defineConfig({
  base,
  define: { __APP_VERSION__: JSON.stringify(version) },
  build: { target: 'es2022', chunkSizeWarningLimit: 8000 },
  worker: { format: 'es' },
  // Sous Windows, certains dossiers sont redirigés (chemin « réel » différent) : sans cette
  // option, le serveur de développement ne trouve plus le worker de calcul des formules.
  resolve: { preserveSymlinks: true },
  plugins: [
    {
      name: 'grillon-csp',
      apply: 'build', // le serveur de développement a besoin de scripts en ligne
      transformIndexHtml: () => [{ tag: 'meta', attrs: { 'http-equiv': 'Content-Security-Policy', content: CSP }, injectTo: 'head-prepend' as const }],
    },
    VitePWA({
      registerType: 'prompt',
      injectRegister: false,
      includeAssets: ['favicon.ico', 'apple-touch-icon-180x180.png', 'icon.svg'],
      manifest: {
        name: 'Grillon — tableur',
        short_name: 'Grillon',
        description: 'Tableur local et gratuit, compatible Excel (.xlsx), qui fonctionne hors ligne.',
        lang: 'fr',
        theme_color: '#1f7a4d',
        background_color: '#ffffff',
        display: 'standalone',
        orientation: 'any',
        start_url: '.',
        scope: '.',
        icons: [
          { src: 'pwa-64x64.png', sizes: '64x64', type: 'image/png' },
          { src: 'pwa-192x192.png', sizes: '192x192', type: 'image/png' },
          { src: 'pwa-512x512.png', sizes: '512x512', type: 'image/png' },
          { src: 'maskable-icon-512x512.png', sizes: '512x512', type: 'image/png', purpose: 'maskable' },
        ],
        file_handlers: [
          {
            action: '.',
            accept: {
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
              'application/vnd.ms-excel': ['.xls'],
              'application/vnd.oasis.opendocument.spreadsheet': ['.ods'],
              'text/csv': ['.csv'],
            },
          },
        ],
      },
      workbox: {
        // Univer + ExcelJS font plusieurs Mo : on les met tous en cache pour le hors-ligne.
        maximumFileSizeToCacheInBytes: 20 * 1024 * 1024,
        globPatterns: ['**/*.{js,css,html,ico,png,svg,woff,woff2,wasm}'],
        navigateFallback: 'index.html',
      },
    }),
  ],
  test: {
    include: ['tests/unit/**/*.test.ts'],
    testTimeout: 120_000,
  },
});
