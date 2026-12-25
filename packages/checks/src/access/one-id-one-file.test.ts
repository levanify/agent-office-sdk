import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Refusal } from '@office/core'
import type { Reply } from '@office/server'
import {
  agentOf,
  company,
  whomOf,
  good,
  idIn,
  joins,
  makePlace,
  numberIn,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from '../server/test-office.ts'
import { goesLive } from '../server/live-person.ts'
import { sharesWith } from './marked-files.ts'

const missing = `a_${'z'.repeat(32)}`
const took = async (go: () => Promise<unknown>): Promise<number> => {
  const began = performance.now()
  await go()
  return performance.now() - began
}
const middle = (all: readonly number[]): number => [...all].sort((a, b) => a - b)[Math.floor(all.length / 2)] ?? 0
describe('a file that somebody may not open, in the keeper of open files', () => {
  let place: Place, acme: Company, otto: Caller, edi: Caller, secret: string
  const office = (): ReturnType<typeof openOffice> => openOffice(place)
  beforeAll(async () => {
    place = await makePlace()
    const first = office()
    acme = await company(first, 'acme')
    otto = await joins(first, acme, 'otto')
    edi = await joins(first, acme, 'edi')
    secret = await acme.boss.note('Secret', ['the word is plum'])
    for (let i = 0; i < 12; i++)
      await acme.boss.edit(
        secret,
        Array.from({ length: 900 }, (_, n) => ({
          edit: 'insertLine',
          after: 'start',
          line: { text: `${'long line '.repeat(30)}${i} ${n}` },
        })),
      )
    await sharesWith(acme.boss, secret, whomOf(acme, 'edi'), 'editor')
    await first.close()
  }, 600_000)
  afterAll(async () => {
    await place.drop()
  })
  const tries = (who: Caller, id: string): readonly (() => Promise<Reply | Refusal>)[] => [
    () => who.send('open', { id }),
    () =>
      who.send('edit', {
        id,
        baseRevision: 1,
        edits: [{ edit: 'insertLine', after: 'start', line: { text: 'x' } }],
        changeId: who.changeId(),
      }),
    () => who.send('share', { id, change: { kind: 'restrict', on: true }, changeId: who.changeId() }),
    () =>
      who.send('merge', { id, draft: `d_${'z'.repeat(32)}`, baseRevision: 1, close: true, changeId: who.changeId() }),
    () => who.send('restore', { id, revision: 1, changeId: who.changeId() }),
  ]

  it('P04 does not open a file for somebody who may not see it, so that the time tells nothing either', async () => {
    const its = office(),
      outside = otto.on(its),
      inside = edi.on(its)
    const there: number[] = [],
      not: number[] = []
    for (let turn = 0; turn < 6; turn++)
      for (const [i, go] of tries(outside, secret).entries()) {
        there.push(await took(go))
        not.push(await took(tries(outside, missing)[i] ?? go))
      }
    expect(Math.abs(middle(there) - middle(not))).toBeLessThan(5)
    const cold = await took(async () => {
        good(await inside.send('open', { id: secret }))
      }),
      warm = await took(async () => {
        good(await inside.send('open', { id: secret }))
      })
    expect(cold).toBeGreaterThan(warm * 2)
    await its.close()
  }, 600_000)
  it('P04 does not wait for a file, nor makes its people wait, when the one who asks may not see it', async () => {
    const its = office(),
      outside = otto.on(its)
    const busy = place.database.ask(
      `do $$ begin perform 1 from artifact where id = '${secret}' for update; perform pg_sleep(2); end $$`,
      [],
    )
    await place.database.ask('select pg_sleep(0.3)', [])
    const waits = its.act(edi.key, 'edit', {
      id: secret,
      baseRevision: 1,
      edits: [{ edit: 'insertLine', after: 'start', line: { text: 'x' } }],
      changeId: edi.changeId(),
    })
    await place.database.ask('select pg_sleep(0.2)', [])
    for (const go of tries(outside, secret)) expect(await took(go)).toBeLessThan(400)
    await Promise.all([busy, waits])
    await its.close()
  }, 600_000)
  it('G01 takes an ID as one ID: the ID of a file with that of a draft behind it opens nothing', async () => {
    const its = office(),
      boss = acme.boss.on(its),
      reads = edi.on(its),
      look = await boss.read(secret)
    const draft = idIn(
        good(
          await boss.send('edit', {
            id: secret,
            draft: 'new',
            changeId: boss.changeId(),
            request: idIn(look, 'request'),
            seen: [idIn(look, 'seen')],
            baseRevision: numberIn(look),
            edits: [{ edit: 'insertLine', after: 'start', line: { text: 'private thought' } }],
          }),
        ),
        'draft',
      ),
      odd = `${secret}/${draft}`
    const agent = await agentOf(reads),
      all = (who: Caller, id: string): readonly (() => Promise<Reply | Refusal>)[] => [
        ...tries(who, id),
        ...['content', 'outline', 'picture', 'history', 'trace'].map((what) => () => who.send('fetch', { id, what })),
        () => who.send('download', { id, format: 'office' }),
        () => who.send('download', { id, format: 'pdf' }),
      ]
    for (const who of [reads, agent])
      for (const id of [odd, `${odd}/main`, `${secret}/main`])
        for (const [i, go] of all(who, id).entries())
          expect([id, await go()]).toEqual([id, await all(who, missing)[i]?.()])
    const live = goesLive(its, reads, odd)
    expect(await live.next('closed')).toEqual({ kind: 'closed', why: 'no_access' })
    await its.close()
  }, 600_000)
})
