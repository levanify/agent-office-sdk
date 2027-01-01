import { execFile } from 'node:child_process'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { promisify } from 'node:util'
import { expect, it } from 'vitest'
import { installCore } from './npm.ts'

it('T13 retries through the public entry point of an offline SDK installation [cap:WORK-K1]', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'office-action-consumer-'))
  try {
    await installCore(
      folder,
      [
        "import { actionClient, isRefusal, refuse } from '@office/core'",
        'const calls: string[] = []',
        'const client = actionClient(async (name, body) => {',
        "  calls.push(name + ' ' + body['changeId'])",
        "  return calls.length === 1 ? refuse('unreachable', 'Lost') :",
        "    {request:'q_1',seen:'q_1.2',generation:'g1',revision:5,status:'done',change:'h_1'}",
        '})',
        "const args = {id:'f_1',request:'q_1',seen:['q_1.1'],baseRevision:4,changeId:'g1-edit',edits:[{edit:'rename',title:'April'}]}",
        'const extra = {...args, extra:true}',
        "const invalid = await client.act('edit', extra)",
        "if (!isRefusal(invalid) || invalid.refused !== 'invalid' || calls.length !== 0) throw Error('Unexpected dispatch')",
        "const pending = client.prepare('edit', args)",
        'if (isRefusal(pending)) throw Error(pending.message)',
        "args.changeId = 'g1-replacement'",
        'const lost = await pending.send()',
        "if (!isRefusal(lost) || lost.refused !== 'unreachable') throw Error('Expected missing reply')",
        'const done = await pending.send()',
        'if (isRefusal(done)) throw Error(done.message)',
        'const revision: number | undefined = done.revision',
        'console.log(JSON.stringify({calls,revision}))',
      ].join('\n'),
    )
    expect((await promisify(execFile)(process.execPath, ['consumer.ts'], { cwd: folder })).stdout.trim()).toBe(
      JSON.stringify({ calls: ['edit g1-edit', 'edit g1-edit'], revision: 5 }),
    )
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}, 60000)
