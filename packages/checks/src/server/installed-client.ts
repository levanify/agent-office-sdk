import { execFile, spawn } from 'node:child_process'
import { once } from 'node:events'
import { mkdtemp, readFile, realpath, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { createInterface } from 'node:readline'
import { promisify } from 'node:util'
import { actionClient, isRefusal, type ActionName, type OfficeActionClient } from '@office/core'
import { Schema } from 'effect'
import type { Caller } from './test-office.ts'

const consumer = `import { actionClient, type ActionName, type OfficeActionClient } from '@office/core'
export function execute(send: Parameters<typeof actionClient>[0], name: ActionName, input: Parameters<OfficeActionClient['act']>[1]) {
  const client: OfficeActionClient = actionClient(send)
  return client.act(name, input)
}
`
const bridge = `import { createInterface } from 'node:readline'
import { refuse } from '@office/core'
import { execute } from './consumer.ts'
const lines = createInterface({ input: process.stdin })[Symbol.asyncIterator]()
const read = async () => JSON.parse((await lines.next()).value)
const {name, input} = await read()
const result = await execute(async (action, body) => {
  console.log(JSON.stringify({action, body}))
  const answer = await read()
  return 'refused' in answer ? refuse(answer.refused, answer.message, answer.tryAgainIn, answer.old) : answer
}, name, input)
console.log(JSON.stringify(result))
`

export async function withInstalledClient<T>(
  check: (connect: (who: Caller) => OfficeActionClient) => Promise<T>,
): Promise<T> {
  const cwd = await mkdtemp(join(tmpdir(), 'office-client-'))
  const env = { HOME: cwd, PATH: dirname(process.execPath), BUN_INSTALL_CACHE_DIR: join(cwd, 'cache') }
  const run = async (folder: string, ...args: readonly string[]) =>
    promisify(execFile)(process.execPath, ['--no-env-file', ...args], { cwd: folder, env })
  try {
    const core = join(import.meta.dirname, '../../../core')
    const dependency = await realpath(join(core, 'node_modules/effect'))
    const pin = Schema.decodeUnknownSync(Schema.Struct({ dependencies: Schema.Struct({ effect: Schema.String }) }))(
      JSON.parse(await readFile(join(core, 'package.json'), 'utf8')),
    )
    Schema.decodeUnknownSync(
      Schema.Struct({ name: Schema.Literal('effect'), version: Schema.Literal(pin.dependencies.effect) }),
    )(JSON.parse(await readFile(join(dependency, 'package.json'), 'utf8')))
    for (const [folder, archive] of [
      [core, 'core.tgz'],
      [dependency, 'effect.tgz'],
    ] as const) {
      await run(folder, 'pm', 'pack', '--ignore-scripts', '--filename', join(cwd, archive))
    }
    const effect = 'file:./effect.tgz'
    await writeFile(
      join(cwd, 'package.json'),
      JSON.stringify({
        private: true,
        type: 'module',
        dependencies: { '@office/core': 'file:./core.tgz', effect },
        overrides: { effect },
      }),
    )
    await run(cwd, 'install', '--offline', '--ignore-scripts')
    await writeFile(join(cwd, 'consumer.ts'), consumer)
    await writeFile(join(cwd, 'run.mjs'), bridge)
    await writeFile(
      join(cwd, 'tsconfig.json'),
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
    await run(cwd, '--no-install', 'check', '--no-script', '--all', '--threads=1')
    async function execute(who: Caller, name: ActionName, input: Readonly<Record<string, unknown>>) {
      const child = spawn(process.execPath, ['--no-env-file', '--no-install', 'run.mjs'], { cwd, env, timeout: 30_000 })
      const stopped = once(child, 'close')
      const output = createInterface({ input: child.stdout })
      try {
        const lines = output[Symbol.asyncIterator]()
        child.stdin.write(JSON.stringify({ name, input }) + '\n')
        const request = await lines.next()
        if (request.done) throw Error('Missing request from installed client')
        const object = Schema.Record(Schema.String, Schema.Unknown)
        const { body } = Schema.decodeUnknownSync(Schema.Struct({ action: Schema.Literal(name), body: object }))(
          JSON.parse(request.value),
        )
        const answer = await who.send(name, body)
        child.stdin.end(JSON.stringify(answer) + '\n')
        const reply = await lines.next()
        if (reply.done || (await stopped)[0] !== 0) throw Error('Missing reply from installed client')
        const result = Schema.decodeUnknownSync(object)(JSON.parse(reply.value))
        if (!isRefusal(answer)) return result
        Schema.decodeUnknownSync(
          Schema.Struct({ refused: Schema.Literal(answer.refused), message: Schema.Literal(answer.message) }),
        )(result)
        return answer
      } finally {
        output.close()
        if (child.exitCode === null) child.kill()
        await stopped
      }
    }
    return await check((who) => actionClient((name, input) => execute(who, name, input)))
  } finally {
    await rm(cwd, { recursive: true, force: true })
  }
}
