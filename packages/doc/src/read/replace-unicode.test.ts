import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, type DocumentEdit } from '../public.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
it('W01 refuses unpaired surrogates while retaining valid emoji in a cross-run replacement [cap:DO-06]', () => {
  const host = { context: shelfContext }, file = documents.create('Characters', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: [{ text: 'Blue ', style: { bold: true } }, { text: 'sky!' }] }] }]))
  const replace = (replacement: string): DocumentEdit => ({ edit: 'replaceText', find: 'Blue sky', matchCase: true, wholeWords: true, replacement })
  const base = file.revision
  for (const text of ['\ud800', 'x\udc00']) {
    expect(file.edit([replace(text)])).toHaveProperty('refused', 'invalid')
    expect(file.revision).toBe(base)
  }
  done(file.edit([replace('🌤️')]))
  const other = done(documents.importOffice(done(file.exportOffice()).bytes, 'Weather.docx', host))
  expect(done(other.read({ what: 'object', place: 'paragraph 1' })).objects?.[0]).toMatchObject({ text: '🌤️!', runs: [{ from: 0, to: 3, bold: true }, { from: 3, to: 4, bold: false }] })
})
