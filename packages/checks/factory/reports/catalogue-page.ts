import type { Feature } from './feature-record.ts'
import { readFile, mkdir, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { pageData } from './feature-catalogue.ts'

export async function writeCatalogue(root: string, version: string, items: readonly Feature[]) {
  const build = await Bun.build({
    entrypoints: [fileURLToPath(new URL('./catalogue-browser.ts', import.meta.url))],
    target: 'browser',
    format: 'iife',
    minify: true,
  })
  const client = build.outputs[0]
  if (!build.success || client === undefined) throw Error('Cannot build feature catalogue')
  const shell = await readFile(new URL('./catalogue.html', import.meta.url), 'utf8')
  const script = await client.text()
  const html = shell.replace('__CLIENT__', () => script).replace('__SNAPSHOT__', () => pageData([version, items]))
  const folder = join(root, '.local', 'factory')
  await mkdir(folder, { recursive: true })
  const destination = join(folder, 'features.html')
  await writeFile(destination, html)
  console.log(items.length + ' feature records in ' + destination)
}
