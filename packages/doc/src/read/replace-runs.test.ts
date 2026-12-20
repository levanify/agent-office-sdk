import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, childrenOf, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, type DocumentEdit } from '../public.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, at = 'paragraph 1'
const replace: DocumentEdit = { edit: 'replaceText', in: [at, at], find: 'abcd', replacement: 'Z', wholeWords: true, matchCase: false }
function mixed() {
  const file = documents.create('Replacement', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: [
    { text: '😀 ab', style: { bold: true } }, { text: 'cd / A', style: { italic: true } }, { text: 'BCD! abcde', style: { colour: '#456789' } },
  ] }, { paragraph: 'abcd' }] }]))
  return file
}
const inspect = (file: ReturnType<typeof mixed>) => done(file.read({ what: 'object', place: at })).objects?.[0]
it('W01 replaces repeated words across styled runs once within the selected paragraph [cap:DO-06]', () => {
  const file = mixed(), before = inspect(file), other = documents.open(done(file.save()), host), base = file.revision
  done(file.editAt(base, [replace]))
  const after = inspect(file)
  expect(after).toMatchObject({ text: '😀 Z / Z! abcde', runs: [
    { from: 0, to: 4, bold: true, italic: false }, { from: 4, to: 8, bold: false, italic: true }, { from: 8, to: 15, colour: '#456789' },
  ] })
  expect(file.editAt(base, [replace])).toHaveProperty('refused', 'changed_since')
  expect(file.edit([replace])).toHaveProperty('refused', 'invalid')
  done(file.undo())
  expect(inspect(file)).toEqual(before)
  done(file.redo())
  expect(inspect(file)).toEqual(after)
  expect(inspect(other)).toEqual(before)
  const bytes = done(file.exportOffice()).bytes
  const [first, second] = childrenOf(child(OfficePackage.open(bytes).xml('word/document.xml'), 'w:body'), 'w:p')
  expect(childrenOf(first, 'w:r').map((r) => [textOf(r), child(child(r, 'w:rPr'), 'w:b') !== undefined, child(child(r, 'w:rPr'), 'w:i') !== undefined])).toEqual([['😀 Z', true, false], [' / Z', false, true], ['! abcde', false, false]])
  expect(textOf(second)).toBe('abcd')
  expect(inspect(done(documents.importOffice(bytes, 'Replacement.docx', host)))?.runs).toEqual(after?.runs)
})
it('W01 refuses all paragraph break encodings in a cross-run replacement before changing the file [cap:DO-06]', () => {
  const file = mixed(), before = inspect(file), base = file.revision
  for (const separator of ['\n', '\r\n', '\r']) {
    expect(file.edit([
      { edit: 'setTextStyle', at, style: { highlight: '#ABCD00' } },
      { edit: 'replaceText', in: [at], find: 'abcd', matchCase: true, wholeWords: false, replacement: 'A' + separator + 'B' },
    ])).toHaveProperty('refused', 'invalid')
    expect(file.revision).toBe(base)
    expect(inspect(file)).toEqual(before)
  }
})
