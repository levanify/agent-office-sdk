import { readFileSync } from 'node:fs'
import { defineConfig } from 'vite'

export default defineConfig(({ isPreview }) => ({
  plugins: [{
    name: 'office-development-manifests',
    generateBundle() {
      for (const fileName of ['excel.xml', 'powerpoint.xml']) {
        this.emitFile({ type: 'asset', fileName, source: readFileSync(new URL(fileName, import.meta.url)) })
      }
    },
  }],
  preview: {
    host: 'localhost',
    port: 4630,
    strictPort: true,
    https: isPreview ? { cert: readFileSync(process.env.OFFICE_PREVIEW_CERT), key: readFileSync(process.env.OFFICE_PREVIEW_KEY) } : undefined,
  },
}))
