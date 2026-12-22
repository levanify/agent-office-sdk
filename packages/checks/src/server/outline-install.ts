import { execFile } from 'node:child_process'
import { cp, mkdtemp, readFile, readdir, realpath, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { promisify } from 'node:util'
import { z } from 'zod'
import type { Caller } from './test-office.ts'

const consumer = `import { actionClient, isRefusal, refuse } from '@office/core'
type Request = { id: string; what: 'outline' | 'object'; place?: string }
export async function inspect(send: (input: Readonly<Record<string, unknown>>) => Promise<unknown>, ask: Request) {
  const client = actionClient(async (name, input) => {
    if (name !== 'fetch') throw Error('Expected an outline or object read')
    const answer = await send(input)
    if (typeof answer === 'object' && answer !== null && 'refused' in answer) {
      if (typeof answer.refused !== 'string' || !('message' in answer) || typeof answer.message !== 'string') throw Error('Invalid refusal')
      return refuse(answer.refused, answer.message)
    }
    return answer
  })
  const result = await client.act('fetch', ask)
  if (isRefusal(result)) return result
  const revision: number = result.revision
  return { revision, outline:result.outline, objects:result.objects }
}
`
type Read = (who: Caller, input: Readonly<Record<string, unknown>>) => Promise<unknown>
export async function installedOutline(check: (read: Read) => Promise<void>) {
  const folder = await mkdtemp(join(tmpdir(), 'office-headings-'))
  const run = async (cwd: string, ...args: readonly string[]) =>
    promisify(execFile)(process.execPath, ['--no-env-file', ...args], {
      cwd,
      env: { PATH: process.env['PATH'], HOME: folder, BUN_INSTALL_CACHE_DIR: join(folder, 'cache') },
    })
  try {
    const core = join(import.meta.dirname, '../../../core')
    const source = join(folder, 'source')
    await cp(join(core, 'src'), join(source, 'src'), { recursive: true })
    await cp(join(core, 'package.json'), join(source, 'package.json'))
    const pin = z
      .object({ dependencies: z.object({ zod: z.string() }) })
      .parse(JSON.parse(await readFile(join(source, 'package.json'), 'utf8')))
    const zod = await realpath(join(core, 'node_modules/zod'))
    z.object({ name: z.literal('zod'), version: z.literal(pin.dependencies.zod) }).parse(
      JSON.parse(await readFile(join(zod, 'package.json'), 'utf8')),
    )
    await run(source, 'pm', 'pack', '--ignore-scripts', '--destination', folder)
    const [archive] = z.tuple([z.string()]).parse((await readdir(folder)).filter((name) => name.endsWith('.tgz')))
    await rm(source, { recursive: true })
    await cp(zod, source, { recursive: true })
    await run(source, 'pm', 'pack', '--ignore-scripts', '--destination', folder)
    await rm(source, { recursive: true })
    const dependency = 'file:./zod-' + pin.dependencies.zod + '.tgz'
    await writeFile(
      join(folder, 'package.json'),
      JSON.stringify({
        private: true,
        type: 'module',
        dependencies: { '@office/core': 'file:./' + archive, zod: dependency },
        overrides: { zod: dependency },
      }),
    )
    await run(folder, 'install', '--offline', '--ignore-scripts')
    const file = join(folder, 'consumer.ts')
    await writeFile(file, consumer)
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
        },
        files: ['consumer.ts'],
      }),
    )
    await run(folder, '--no-install', 'check', '--no-script', '--all', '--threads=1')
    const module: unknown = await import(pathToFileURL(file).href)
    if (typeof module !== 'object' || module === null || !('inspect' in module) || typeof module.inspect !== 'function')
      throw Error('No installed outline reader')
    const inspect = module.inspect
    await check(async (who, input) => {
      const answer: unknown = await inspect((body: Readonly<Record<string, unknown>>) => who.send('fetch', body), input)
      return answer
    })
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}
