import { expect, it } from 'vitest'
import { evolve } from '../../factory/expanded/action-contracts.ts'
import { original, specification } from '../../factory/expanded/catalog.ts'
import { ourRepository } from './small-repository.ts'
import { Schema } from 'effect'

it('C02 M04 updates only the reviewed wording of the named edit and refuses invalid histories [cap:WORK-G1]', async () => {
  const entries = Schema.decodeUnknownSync(Schema.Array(specification))(
    JSON.parse(await original(ourRepository, 'specifications.json')),
  )
  const picture = entries.find((entry) => entry.id === 'CMD-DECK-REPLACE-PICTURE')
  const service = entries.find((entry) => entry.id === 'ACTION-EDIT')
  if (picture === undefined || service === undefined) throw Error('Missing original edit contracts')
  const originalPurpose = picture.purpose
  const first = { id: picture.id, prior: originalPurpose, current: 'Fit the new picture inside the old frame.' }
  const next = {
    id: picture.id,
    prior: first.current,
    current: 'Keep the crop and fit the new picture inside the old frame.',
  }
  const apply = (wording: unknown) => evolve([picture, service], [], [], wording)
  expect(apply([first, next])[0]?.purpose).toBe(next.current)
  expect(apply([first, next])).toEqual([{ ...picture, purpose: next.current }, service])
  expect(picture.purpose).toBe(originalPurpose)
  for (const changes of [
    [next],
    [first, first],
    [first, { ...next, current: originalPurpose }],
    [{ ...first, current: originalPurpose }],
    [{ ...first, current: '   ' }],
    [{ ...first, current: ' padding ' }],
    [{ ...first, inputs: 'viewer' }],
    [{ ...first, id: 'CMD-NOT-PRESENT' }],
    [{ ...first, id: service.id, prior: service.purpose }],
  ])
    expect(() => apply(changes)).toThrow()
})
