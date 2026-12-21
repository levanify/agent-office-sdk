import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, type DocumentEdit } from '../public.ts'

function accept<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

it('W01 rejects an invalid second replacement without committing the first and reopens a valid retry [cap:CMD-DOCUMENT-REPLACE-TEXT]', () => {
  const host = { context: shelfContext }, document = documents.create('Headings', host)
  accept(document.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'One two' }] }]))
  const original = document.revision
  const replace = (find: string, replacement: string): DocumentEdit => ({ edit: 'replaceText', find, replacement, matchCase: true, wholeWords: true })
  const words = () => accept(document.read({ what: 'object', place: 'paragraph 1' })).objects?.[0]
  const first = replace('One', 'Three')
  for (const replacement of ['four\udc00', 'four\rfive']) {
    expect(document.edit([first, replace('two', replacement)])).toHaveProperty('refused', 'invalid')
    expect(document.revision).toBe(original)
    expect(words()).toMatchObject({ text: 'One two' })
  }
  accept(document.edit([first, replace('two', 'café 🍵')]))
  expect(words()).toMatchObject({ text: 'Three café 🍵' })
  accept(document.undo())
  expect(words()).toMatchObject({ text: 'One two' })
  accept(document.redo())
  const reopened = accept(documents.importOffice(accept(document.exportOffice()).bytes, 'Headings.docx', host))
  expect(accept(reopened.read({ what: 'object', place: 'paragraph 1' })).objects?.[0]).toMatchObject({ text: 'Three café 🍵' })
})
