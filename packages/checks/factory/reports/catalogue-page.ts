import type { Feature } from './feature-record.ts'
import { readFile, mkdir, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { build } from 'rolldown'
import { pageData } from './feature-catalogue.ts'

export async function writeCatalogue(root: string, version: string, items: readonly Feature[]) {
  const { output } = await build({
    input: fileURLToPath(new URL('./catalogue-browser.ts', import.meta.url)),
    platform: 'browser',
    write: false,
    output: { format: 'iife', minify: true },
  })
  const shell = await readFile(new URL('./catalogue.html', import.meta.url), 'utf8')
  const script = output[0].code
  const html = shell.replace('__CLIENT__', () => script).replace('__SNAPSHOT__', () => pageData([version, items]))
  const folder = join(root, '.local', 'factory')
  await mkdir(folder, { recursive: true })
  const destination = join(folder, 'features.html')
  await writeFile(destination, html)
  console.log(items.length + ' feature records in ' + destination)
}
