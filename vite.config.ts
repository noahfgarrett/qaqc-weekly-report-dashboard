import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { viteSingleFile } from 'vite-plugin-singlefile'
import { readFileSync } from 'node:fs'
import path from 'node:path'
import { CHANGELOG } from './src/data/changelog'

const pkg = JSON.parse(readFileSync('package.json', 'utf-8')) as {
  version: string
  repository?: { url?: string } | string
}

function repoSlug(): string {
  const raw = typeof pkg.repository === 'string' ? pkg.repository : pkg.repository?.url
  const match = raw?.match(/github\.com[:/](.+?)(?:\.git)?$/)
  return match?.[1] ?? 'noahfgarrett/qaqc-weekly-report-dashboard'
}

export default defineConfig({
  base: './',
  plugins: [
    react(),
    viteSingleFile(),
    {
      name: 'dashboard-release-manifest',
      generateBundle() {
        const latest = CHANGELOG[0]
        if (latest.version !== pkg.version) this.error('Update the changelog to match package.json.')
        this.emitFile({
          type: 'asset',
          fileName: 'latest.json',
          source: JSON.stringify({ version: pkg.version, notes: latest.notes }, null, 2) + '\n',
        })
      },
    },
  ],
  define: {
    __APP_VERSION__: JSON.stringify(pkg.version),
    __GITHUB_REPO__: JSON.stringify(repoSlug()),
  },
  resolve: {
    alias: {
      '@': path.resolve(__dirname, 'src'),
    },
  },
  build: {
    target: 'esnext',
    cssCodeSplit: false,
    chunkSizeWarningLimit: 10000,
    rollupOptions: {
      output: {
        inlineDynamicImports: true,
        manualChunks: undefined,
      },
    },
  },
})
