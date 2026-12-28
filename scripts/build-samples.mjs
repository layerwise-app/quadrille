/**
 * Writes the 4 sample workbooks to public/samples with the app's own exporter:
 * pnpm run samples
 */
import { runnerImport } from 'vite';

// The formula engine expects to run in a browser worker.
globalThis.self ??= globalThis;
globalThis.addEventListener ??= () => {};
globalThis.postMessage ??= () => {};

const { module } = await runnerImport('./scripts/samples/index.ts', {
  configFile: false,
  logLevel: 'error',
  resolve: { tsconfigPaths: true }
});
await module.build();
process.exit(0);
