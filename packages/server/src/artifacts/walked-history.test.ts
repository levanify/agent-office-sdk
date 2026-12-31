import { ChangeId, RequestId, Revision } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it, vi } from 'vitest'
import { joinedTypes } from '../deploy/joined-types.ts'
import { HeldFile } from './held.ts'

const at = '2026-12-31T10:00:00.000Z'
it('E03 walks the history of a long task once, and leaves the file as it was [cap:ACTION-EDIT]', async () => {
  const type = (await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))).find((t) => t.name === 'document')
  if (type === undefined) throw new Error('There are no documents here')
  const file = type.open(type.empty('T')),
    held = new HeldFile({ organisation: 'acme', artifact: 'a', branch: 'main' }, file, 0),
    count = 40
  for (let n = 1; n <= count; n++) {
    const edits = [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: `Line ${n}` }] }],
      recorded = file.request(edits, shelfContext(undefined), { now: at, fresh: 'no' })
    if ('refusal' in recorded) throw new Error(recorded.refusal.message)
    held.done({
      id: ChangeId.parse(`h_${n}`.padEnd(26, 'a')),
      revision: Revision.parse(n),
      changeId: crypto.randomUUID(),
      by: 'ann',
      byName: 'Ann',
      via: 'agent',
      session: 's',
      at,
      requestId: RequestId.parse('q_'.padEnd(26, 'a')),
      undoes: [],
      says: '',
      recorded,
    })
  }
  const lines = (): number =>
      Array.from({ length: count + 2 }, (_, i) => file.placeOf(`paragraph ${i + 1}`)).filter((p) => p !== undefined)
        .length,
    whole = lines()
  const back = vi.spyOn(file, 'takeBack'),
    forth = vi.spyOn(file, 'replay')
  const seen = held.walked((asOf) => Array.from({ length: count }, (_, n) => asOf(n + 1, lines)))
  expect(seen).toEqual(Array.from({ length: count }, (_, n) => whole - count + n + 1))
  expect(lines()).toBe(whole)
  expect(back.mock.calls.length + forth.mock.calls.length).toBeLessThanOrEqual(count * 2)
  expect(() =>
    held.walked((asOf) =>
      asOf(3, () => {
        throw new Error('stop')
      }),
    ),
  ).toThrow('stop')
  expect(lines()).toBe(whole)
})
