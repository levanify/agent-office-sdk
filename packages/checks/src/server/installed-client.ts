import { spawn } from 'node:child_process'
import { once } from 'node:events'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { createInterface } from 'node:readline'
import { actionClient, isRefusal, type ActionName, type OfficeActionClient } from '@office/core'
import { Schema } from 'effect'
import { installCore } from './npm.ts'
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
  const env = { HOME: cwd, PATH: dirname(process.execPath) }
  try {
    await installCore(cwd, consumer)
    await writeFile(join(cwd, 'run.mjs'), bridge)
    async function execute(who: Caller, name: ActionName, input: Readonly<Record<string, unknown>>) {
      const child = spawn(process.execPath, ['run.mjs'], { cwd, env, timeout: 30_000 })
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
