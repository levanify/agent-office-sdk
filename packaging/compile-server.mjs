import { join } from 'node:path'
import { pathToFileURL } from 'node:url'

const root = process.cwd(),
  folder = join(root, 'server'),
  entry = join(folder, 'serve.js')
if (Bun.version !== '1.5.0') throw new Error('Compile the server with Bun 1.5.0')
const built = await Bun.build({
  target: 'bun',
  entrypoints: [entry],
  compile: {
    outfile: join(root, 'office-server'),
    autoloadDotenv: false,
    autoloadBunfig: false,
    autoloadTsconfig: false,
    autoloadPackageJson: true,
    execArgv: ['--no-env-file', '--no-install'],
  },
  define: { 'import.meta.url': JSON.stringify(pathToFileURL(entry).href) },
  plugins: [
    {
      name: 'installed-server',
      setup(builder) {
        builder.onResolve(
          { filter: /^(@office\/(?:server|core)|@agent-access\/client|effect)(\/.*)?$/ },
          ({ path }) => ({
            path: Bun.resolveSync(path, folder),
            external: true,
          }),
        )
      },
    },
  ],
})
if (!built.success) throw new AggregateError(built.logs, 'The office server executable could not be built')
