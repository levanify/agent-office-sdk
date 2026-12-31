import { Effect } from 'effect'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { asItCame, onDisk, type DiskRefused } from '../store/db/trouble.ts'

export interface WorkerEntry {
  readonly file: URL
  readonly remove?: Effect.Effect<void>
}

export const workerEntry = Effect.fn('workerEntry')(function* (entry: URL): Effect.fn.Return<WorkerEntry, DiskRefused> {
  if (entry.protocol !== 'file:') return yield* Effect.die(new Error('Use a local worker file'))
  if (!entry.pathname.endsWith('.ts')) return { file: entry }
  const build = yield* onDisk(() =>
    Bun.build({
      target: 'bun',
      entrypoints: [fileURLToPath(entry)],
      minify: { syntax: true, whitespace: true },
      plugins: [
        {
          name: 'workspace',
          setup(builder) {
            builder.onResolve({ filter: /^[a-z@]/ }, ({ path, resolveDir }) => {
              if (path.startsWith('@office/') || path.startsWith('node:') || path.startsWith('bun:')) return undefined
              return { path: Bun.resolveSync(path, resolveDir), external: true }
            })
          },
        },
      ],
    }),
  )
  const [script] = build.outputs
  if (script?.kind !== 'entry-point' || build.outputs.length !== 1)
    return yield* Effect.die(new Error('The file worker needs a single executable entry'))
  const folder = yield* onDisk(() => mkdtemp(join(tmpdir(), 'office-worker-')))
  const file = join(folder, 'worker.mjs')
  const remove = asItCame<void, never, never>(onDisk(() => rm(folder, { recursive: true, force: true }))),
    text = yield* onDisk(() => script.arrayBuffer())
  yield* onDisk(() => writeFile(file, new Uint8Array(text), { flag: 'wx', mode: 0o600 })).pipe(
    Effect.onError(() => remove),
  )
  return { file: pathToFileURL(file), remove }
})
