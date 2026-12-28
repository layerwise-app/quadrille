import { tanstackStart } from '@tanstack/react-start/plugin/vite';
import { defineConfig } from 'vite';
import viteReact from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';
import { cloudflare } from '@cloudflare/vite-plugin';
import {
  layerwise,
  layerwiseEmailWorker,
  layerwiseStorageWorker
} from '@layerwise/vite';

export default defineConfig({
  server: {
    host: process.env.HOSTNAME || '127.0.0.1',
    watch: {
      ignored: [
        '**/.layerwise/**',
        '**/.local/**',
        '**/migration-source/**',
        '**/.tanstack/**',
        '**/.wrangler/**',
        '**/dist/**'
      ]
    }
  },
  resolve: {
    alias: {
      '@tanstack/start': '@tanstack/react-start'
    },
    tsconfigPaths: true
  },
  // The editor loads on demand. Naming its packages here keeps the preview from
  // reloading the first time somebody opens a workbook.
  optimizeDeps: {
    include: [
      '@univerjs/presets',
      '@univerjs/engine-formula',
      '@univerjs/preset-sheets-core',
      '@univerjs/preset-sheets-core/worker',
      '@univerjs/preset-sheets-core/locales/en-US',
      ...[
        'conditional-formatting',
        'data-validation',
        'drawing',
        'filter',
        'find-replace',
        'hyper-link',
        'note',
        'sort',
        'table'
      ].flatMap((name) => [
        `@univerjs/preset-sheets-${name}`,
        `@univerjs/preset-sheets-${name}/locales/en-US`
      ]),
      'fflate',
      'idb',
      'numfmt'
    ]
  },
  plugins: [
    layerwise(),
    tailwindcss(),
    cloudflare({
      viteEnvironment: { name: 'ssr' },
      auxiliaryWorkers: [layerwiseStorageWorker(), layerwiseEmailWorker()]
    }),
    tanstackStart(),
    viteReact()
  ]
});
