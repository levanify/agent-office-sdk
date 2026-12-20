import { fileURLToPath } from 'node:url'

export async function workerEntry(entry: URL): Promise<URL> {
  if (!entry.pathname.endsWith('.ts')) return entry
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
  return new URL('data:text/javascript;base64,' + Buffer.from(await script.arrayBuffer()).toString('base64'))
}
