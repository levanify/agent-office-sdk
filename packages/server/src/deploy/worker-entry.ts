import { Effect } from 'effect'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

export interface WorkerEntry {
  readonly file: URL
  readonly remove?: Effect.Effect<void>
}

export const workerEntry = Effect.fn('workerEntry')(function* (entry: URL): Effect.fn.Return<WorkerEntry> {
  if (entry.protocol !== 'file:') throw new Error('Use a local worker file')
  if (!entry.pathname.endsWith('.ts')) return { file: entry }
  const build = yield* Effect.promise(() =>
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
    throw new Error('The file worker needs a single executable entry')
  const folder = yield* Effect.promise(() => mkdtemp(join(tmpdir(), 'office-worker-')))
  const file = join(folder, 'worker.mjs')
  const remove = Effect.promise(() => rm(folder, { recursive: true, force: true })),
    text = yield* Effect.promise(() => script.arrayBuffer())
  yield* Effect.promise(() => writeFile(file, new Uint8Array(text), { flag: 'wx', mode: 0o600 })).pipe(
    Effect.onError(() => remove),
  )
  return { file: pathToFileURL(file), remove }
})
