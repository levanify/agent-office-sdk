import { isRefusal, type Refusal } from '@office/core'
import { unpackFiles } from '@office/ooxml'
import { fileWorkers, joinedTypes, type Reply, type ServerOptions } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sent } from './changed-in-office.ts'
import { noise } from './noise-picture.ts'
import { company, whomOf, good, idIn, joins, makePlace, numberIn, openOffice, type Caller } from './test-office.ts'

type Workshop = NonNullable<ServerOptions['workshop']>
type Group = () => Promise<unknown>
const fonts = new URL('../../../draw/fonts/', import.meta.url)
const Outcome = Schema.Struct({
  files: Schema.Array(Schema.Struct({ row: Schema.Finite, name: Schema.String })),
  refused: Schema.Array(Schema.Unknown),
})
const people = (count: number) => Array.from({ length: count }, (_, i) => ({ values: { client: `Person ${i + 1}` } }))
async function started() {
  const place = await makePlace(),
    types = await joinedTypes(fonts),
    groups: Group[] = [],
    first = openOffice(place)
  let runs = 0
  const { port } = await first.listen({ port: 0 })
  await first.close()
  const open = async () => {
    const inner = fileWorkers(fonts, () => undefined, { seconds: 300, secondsToStart: 300 })
    const workshop: Workshop = {
      run: async (name, takes, whose) => {
        const made = await inner.run(name, takes, whose)
        if (String(name) !== 'mergeFiles') return made
        runs++
        await groups.shift()?.()
        return made
      },
      close: inner.close,
    }
    const office = openOffice(place, { types, origin: `http://127.0.0.1:${port}`, workshop })
    await office.listen({ port })
    return office
  }
  const office = await open(),
    acme = await company(office, 'acme'),
    mia = await joins(office, acme, 'mia', 'editor'),
    id = idIn(await acme.boss.do('create', { type: 'document', title: 'Letter', in: acme.shared }))
  await acme.boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Dear {{client}}' }] }])
  const job = async (requestId: string, count: number) => ({
    id,
    format: 'office',
    mergeJob: {
      action: 'document.mailMerge',
      requestId,
      revision: numberIn(await acme.boss.read(id)),
      name: 'Letters',
      recipients: people(count),
    },
  })
  const cancel = (who: Caller, requestId: string) =>
    who.send('download', { id, format: 'office', mergeJob: { action: 'document.cancelMerge', requestId } })
  return { acme, cancel, groups, id, job, mia, office, open, place, runs: () => runs }
}
const outcome = (reply: Reply | Refusal) => (isRefusal(reply) ? reply.refused : reply['status'])
const works = async (reply: Reply | Refusal) => {
  const answer = await fetch(idIn(good(reply), 'url'))
  return answer.ok ? [...unpackFiles(new Uint8Array(await answer.arrayBuffer())).keys()] : []
}
it('W01 T12 stops a running merge before its next group when it is cancelled or the person loses the right [cap:DO-55]', async () => {
  const { acme, cancel, groups, id, job, mia, office, place, runs } = await started()
  try {
    const long = await job('running-1', 60)
    const told: unknown[] = []
    groups.push(async () => told.push(outcome(await cancel(mia, 'running-1'))))
    const stopped = await mia.send('download', long)
    expect(told).toEqual(['cancelled'])
    expect([outcome(stopped), runs()]).toEqual(['invalid', 1])
    groups.push(
      () => Promise.resolve(),
      async () => {
        const change = { kind: 'give', to: whomOf(acme, 'mia'), role: 'viewer' }
        good(
          await acme.boss.approve(
            await acme.boss.send('share', { id: acme.shared, change, changeId: acme.boss.changeId() }),
          ),
        )
      },
    )
    const lost = await mia.send('download', await job('running-2', 60))
    expect([outcome(lost), runs()]).toEqual(['not_allowed', 3])
    expect(await acme.boss.lines(id)).toContain('Dear {{client}}')
  } finally {
    await office.close()
    await place.drop()
  }
}, 180_000)
it('W01 T12 makes one ZIP for two equal requests at once and gives it again after a restart [cap:DO-55]', async () => {
  const { job, mia, office, open, place, runs } = await started()
  let last = office
  try {
    const wish = await job('both-0001', 30)
    const both = await Promise.all([mia.send('download', wish), mia.send('download', wish)])
    expect(both.map(outcome)).toEqual(['ready', 'ready'])
    const names = both.map((reply) =>
      Schema.decodeUnknownSync(Outcome)(good(reply)['mergeOutput']).files.map((f) => f.name),
    )
    expect(names[0]).toHaveLength(30)
    expect(names[1]).toEqual(names[0])
    const given = await Promise.all(both.map(works))
    expect(given.map((files) => files.length).toSorted((a, b) => a - b)).toEqual([0, 30])
    await last.close()
    last = await open()
    const before = runs()
    expect(await works(await mia.on(last).send('download', wish))).toEqual(names[0])
    expect(runs()).toBe(before)
  } finally {
    await last.close()
    await place.drop()
  }
}, 180_000)
it('W01 T12 refuses a merge whose files together are too large and gives none of them [cap:DO-55]', async () => {
  const { acme, id, job, mia, office, place } = await started()
  try {
    const upload = await sent(acme.boss, 'Noise.png', noise(900))
    await acme.boss.edit(id, [{ edit: 'addPicture', where: 'end', upload, description: 'Noise' }])
    const small = await mia.send('download', await job('large-0001', 2))
    expect(outcome(small)).toBe('ready')
    expect(await works(small)).toEqual(['Letters 1.docx', 'Letters 2.docx'])
    const large = await mia.send('download', await job('large-0002', 25))
    expect([outcome(large), isRefusal(large) && /48 MiB/.test(large.message)]).toEqual(['too_large', true])
  } finally {
    await office.close()
    await place.drop()
  }
}, 180_000)
