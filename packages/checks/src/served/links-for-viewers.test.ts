import { Schema } from 'effect'
import { Address, ArtifactId, placeFrom } from '@office/core'
import { serve } from '@office/server'
import { expect, it } from 'vitest'
import { notesType } from '../server/notes-served.ts'

it('T10 builds the copy that a viewer may see only when the file has links to show [cap:WORK-K2]', () => {
  let copies = 0
  const counting = {
    ...notesType,
    snapshotFor: (...given: Parameters<typeof notesType.snapshotFor>) => {
      copies++
      return notesType.snapshotFor(...given)
    },
  }
  const without = serve({ ...counting, links: () => [], linksShown: () => [] })
  expect(without.open(without.empty('Memo')).linksShown('viewer', undefined)).toEqual([])
  expect(copies).toBe(0)
  const one = {
    id: 'l_1',
    shownAt: 'L1',
    shown: '7',
    artifact: Schema.decodeUnknownSync(ArtifactId)('a_1'),
    address: Schema.decodeUnknownSync(Address)('Sheet1!A1'),
    sourcePlace: placeFrom('w_1!r1c1'),
    revision: 1,
    mark: 'w_1!r1c1|7',
  }
  const linked = serve({ ...counting, links: () => [one], linksShown: () => [one] })
  expect(linked.open(linked.empty('Memo')).linksShown('viewer', undefined)).toHaveLength(1)
  expect(copies).toBe(1)
})
