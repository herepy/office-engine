import { defineConfig } from 'vite'
import { thirdPartyLicenses } from './scripts/third-party-licenses.ts'

// Standalone module worker for strict-CSP hosts: <DocViewer worker={() => new Worker(url, { type: 'module' })} />
// The lazy chunks (the math typesetter is one) are inlined: a host serves this one file, and a chunk it does not
// serve would make a formula fall back to its linear text for no visible reason.
export default defineConfig({
  plugins: [thirdPartyLicenses()],
  build: {
    outDir: 'dist',
    emptyOutDir: false,
    target: 'es2022',
    lib: { entry: 'src/core/worker/worker.ts', formats: ['es'], fileName: () => 'office-engine.worker.js' },
    // one file: the lazy chunks are inlined too (see above); `codeSplitting` does not reach a lib build, this does
    rollupOptions: { output: { inlineDynamicImports: true } },
  },
})
