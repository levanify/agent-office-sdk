import { execFile } from 'node:child_process'
import { cp, mkdir, readFile, realpath, rm, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { promisify } from 'node:util'
import { build } from 'rolldown'
import { create } from 'tar'
import { Schema } from 'effect'

const run = promisify(execFile)
const root = join(import.meta.dirname, '../../../..')
const manifest = Schema.Record(Schema.String, Schema.Unknown)
const pinned = Schema.Struct({ dependencies: Schema.Struct({ effect: Schema.String }) })

export const quietNpm = (home: string) => ({
  HOME: home,
  PATH: `${dirname(process.execPath)}:/usr/bin:/bin`,
  npm_config_cache: join(home, 'cache'),
  npm_config_audit: 'false',
  npm_config_fund: 'false',
  npm_config_ignore_scripts: 'true',
  npm_config_offline: 'true',
  npm_config_update_notifier: 'false',
})
export const npm = async (home: string, cwd: string, ...args: readonly string[]): Promise<string> =>
  (await run('npm', args, { cwd, env: quietNpm(home) })).stdout

async function packedCore(folder: string): Promise<{ readonly core: string; readonly effect: string }> {
  const core = join(root, 'packages/core'),
    source = join(folder, 'source'),
    library = await realpath(join(core, 'node_modules/effect'))
  const card = Schema.decodeUnknownSync(manifest)(JSON.parse(await readFile(join(core, 'package.json'), 'utf8')))
  const { effect } = Schema.decodeUnknownSync(pinned)(card).dependencies
  Schema.decodeUnknownSync(Schema.Struct({ name: Schema.Literal('effect'), version: Schema.Literal(effect) }))(
    JSON.parse(await readFile(join(library, 'package.json'), 'utf8')),
  )
  await mkdir(source)
  await cp(join(core, 'src'), join(source, 'src'), { recursive: true })
  await build({
    input: join(core, 'src/public.ts'),
    external: /^effect(\/|$)/,
    output: { file: join(source, 'dist/public.js') },
  })
  const entry = { types: './src/public.ts', default: './dist/public.js' }
  await writeFile(join(source, 'package.json'), JSON.stringify({ ...card, exports: { '.': entry } }))
  const packed = (await npm(folder, folder, 'pack', '--silent', source)).trim()
  await create({ file: join(folder, 'effect.tgz'), cwd: library, prefix: 'package' }, ['.'])
  await rm(source, { recursive: true })
  return { core: `file:./${packed}`, effect: 'file:./effect.tgz' }
}

export async function installCore(folder: string, consumer: string): Promise<void> {
  const { core, effect } = await packedCore(folder)
  await writeFile(
    join(folder, 'package.json'),
    JSON.stringify({
      private: true,
      type: 'module',
      dependencies: { '@office/core': core, effect },
      overrides: { effect },
    }),
  )
  await npm(folder, folder, 'install')
  await writeFile(join(folder, 'consumer.ts'), consumer)
  await writeFile(
    join(folder, 'tsconfig.json'),
    JSON.stringify({
      compilerOptions: {
        strict: true,
        noEmit: true,
        module: 'esnext',
        target: 'esnext',
        moduleResolution: 'bundler',
        allowImportingTsExtensions: true,
        skipLibCheck: true,
        types: [],
      },
      files: ['consumer.ts'],
    }),
  )
  await run(process.execPath, [join(root, 'node_modules/typescript/bin/tsc'), '-p', '.'], { cwd: folder })
}
