import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, type DocumentEdit } from '../public.ts'

function accepted<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}

it('W01 A11 replaces once in the union of literal filters and refuses different aliases before editing [cap:DO-06] [cap:CMD-DOCUMENT-REPLACE-TEXT]', () => {
  const doc = documents.create('Scopes', { context: shelfContext })
  try {
    accepted(
      doc.edit([
        { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'a' }, { paragraph: 'a' }, { paragraph: 'a' }] },
      ]),
    )
    const first = 'paragraph 1'
    const id = accepted(doc.read({ what: 'object', place: first })).objects?.[0]?.id
    if (id === undefined || id === first) throw new Error('Missing distinct paragraph ID')
    const read = () =>
      accepted(doc.read({ what: 'content' }))
        .text?.slice(0, 3)
        .map((line) => line.text)
    const replace = (places: readonly string[]): DocumentEdit => ({
      edit: 'replaceText',
      in: [...places],
      find: 'a',
      replacement: 'aa',
      wholeWords: false,
      matchCase: true,
    })
    const before = doc.revision
    for (const places of [[first, first, id], [id, first, id], Array.from({ length: 501 }, () => first)]) {
      expect(doc.edit([replace(places)])).toHaveProperty('refused', 'invalid')
      expect(doc.revision).toBe(before)
      expect(read()).toEqual(['a', 'a', 'a'])
    }
    const outcome = doc.edit([replace([first, 'paragraph 3', first])])
    expect(outcome).not.toHaveProperty('refused')
    expect(read()).toEqual(['aa', 'a', 'aa'])
    accepted(doc.undo())
    expect(read()).toEqual(['a', 'a', 'a'])
    accepted(doc.redo())
    expect(read()).toEqual(['aa', 'a', 'aa'])
  } finally {
    doc.dispose()
  }
})
