import { Effect, Schema } from 'effect'
import { ChangeId, RequestId, Revision } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { joinedTypes } from '../deploy/joined-types.ts'
import { HeldFile } from './held.ts'

const at = '2026-12-31T10:00:00.000Z'
it('E03 walks the history of a long task once, and leaves the file as it was [cap:ACTION-EDIT]', async () => {
  const type = (await Effect.runPromise(joinedTypes(new URL('../../../draw/fonts/', import.meta.url)))).find(
    (t) => t.name === 'document',
  )
  if (type === undefined) throw new Error('There are no documents here')
  const file = type.open(type.empty('T')),
    held = new HeldFile({ organisation: 'acme', artifact: 'a', branch: 'main' }, file, 0),
    count = 400
  for (let n = 1; n <= count; n++) {
    const edits = [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: `Line ${n}` }] }],
      recorded = file.request(edits, shelfContext(undefined), { now: at, fresh: 'no' })
    if ('refusal' in recorded) throw new Error(recorded.refusal.message)
    held.done({
      id: Schema.decodeUnknownSync(ChangeId)(`h_${n}`.padEnd(26, 'a')),
      revision: Schema.decodeUnknownSync(Revision)(n),
      changeId: crypto.randomUUID(),
      by: 'ann',
      byName: 'Ann',
      via: 'agent',
      session: 's',
      at,
      requestId: Schema.decodeUnknownSync(RequestId)('q_'.padEnd(26, 'a')),
      undoes: [],
      says: '',
      recorded,
    })
  }
  const lines = (): number =>
      Array.from({ length: count + 2 }, (_, i) => file.placeOf(`paragraph ${i + 1}`)).filter((p) => p !== undefined)
        .length,
    whole = lines()
  const took = (what: () => void): number => {
    const from = performance.now()
    what()
    return performance.now() - from
  }
  expect(held.walked((asOf) => [1, 7, 3, count].map((revision) => asOf(revision, lines)))).toEqual(
    [1, 7, 3, count].map((revision) => whole - count + revision),
  )
  expect(lines()).toBe(whole)
  const nothing = (): undefined => undefined,
    once = Math.max(1, ...[1, 2, 3].map(() => took(() => held.asOf(0, nothing)))),
    everywhere = took(() =>
      held.walked((asOf) => {
        for (let revision = 1; revision <= count; revision++) asOf(revision, nothing)
      }),
    )
  expect(everywhere).toBeLessThan(once * 20)
  const breaks = (): never => {
    throw new RangeError()
  }
  expect(() => held.walked((asOf) => asOf(3, breaks))).toThrow(RangeError)
  expect(lines()).toBe(whole)
})
