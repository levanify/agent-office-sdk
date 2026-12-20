import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

export interface WorkerEntry { readonly file: URL; readonly remove?: () => Promise<void> }

export async function workerEntry(entry: URL): Promise<WorkerEntry> {
  if (entry.protocol !== 'file:') throw new Error('Use a local worker file')
  if (!entry.pathname.endsWith('.ts')) return { file: entry }
  const build = await Bun.build({
    target: 'bun', entrypoints: [fileURLToPath(entry)], minify: { syntax: true, whitespace: true },
    plugins: [{
      name: 'workspace',
      setup(builder) {
        builder.onResolve({ filter: /^[a-z@]/ }, ({ path, resolveDir }) => {
          if (path.startsWith('@office/') || path.startsWith('node:') || path.startsWith('bun:')) return undefined
          return { path: Bun.resolveSync(path, resolveDir), external: true }
        })
      },
    }],
  })
  const [script] = build.outputs
  if (script?.kind !== 'entry-point' || build.outputs.length !== 1) throw new Error('The file worker needs a single executable entry')
  const folder = await mkdtemp(join(tmpdir(), 'office-worker-'))
  const file = join(folder, 'worker.mjs')
  const remove = () => rm(folder, { recursive: true, force: true })
  try {
    await writeFile(file, new Uint8Array(await script.arrayBuffer()), { flag: 'wx', mode: 0o600 })
    return { file: pathToFileURL(file), remove }
  } catch (error) {
    await remove()
    throw error
  }
}
