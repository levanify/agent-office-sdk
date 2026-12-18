import { expect, it } from 'vitest'
import type { Entry } from '../connection/library.ts'
import { inOrder } from './in-order.ts'

const file = (id: string, at?: string): Entry => ({ id, kind: 'document', title: id, at })
it('U04 keeps folders above the files, and puts the newest file first only when it is asked to', () => {
  const entries: readonly Entry[] = [file('a', '2026-03-01T10:00:00.000Z'), { id: 'f', kind: 'folder', title: 'f' }, file('b', '2026-03-02T09:00:00.000Z'), file('never'), file('c', '2026-03-02T09:00:00.000Z')]
  expect(inOrder(entries, 'name').map((entry) => entry.id)).toEqual(['f', 'a', 'b', 'never', 'c'])
  expect(inOrder(entries, 'newest').map((entry) => entry.id)).toEqual(['f', 'b', 'c', 'a', 'never'])
})
