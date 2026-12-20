import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, childrenOf, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, at = 'paragraph 1'
const inspect = (file: ReturnType<typeof documents.create>) => done(file.read({ what: 'object', place: at })).objects?.[0]
function mixed() {
  const file = documents.create('Fonts', host)
  done(file.edit([
    { edit: 'setNamedStyle', name: 'Lead', kind: 'paragraph', text: { font: 'Georgia', size: 12, italic: true } },
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'A😀BC', named: 'Lead' }] },
    { edit: 'setTextStyle', at, part: { find: 'A😀' }, style: { font: 'Arial', size: 11.5, bold: true, colour: '#125678' } },
    { edit: 'setTextStyle', at, part: { find: 'BC' }, style: { font: 'Calibri', size: 16, italic: false } },
  ]))
  return file
}
const left = { from: 0, to: 4, font: 'Arial', size: 11.5, bold: true, italic: true, colour: '#125678' }
const right = { from: 4, to: 6, font: 'Calibri', size: 16, italic: false }
const insert = { edit: 'setText', at, part: { from: 3, to: 3 }, text: '+' } as const

it('W01 inspects both sides of a boundary after insertion, undo, redo and a style reset [cap:DO-01]', () => {
  const file = mixed(), before = inspect(file), other = documents.open(done(file.save()), host)
  done(file.edit([insert]))
  expect(inspect(file)).toMatchObject({ id: before?.id, text: 'A😀+BC', runs: [left, right] })
  done(file.undo())
  expect(inspect(file)).toEqual(before)
  done(file.redo())
  expect(inspect(file)).toMatchObject({ runs: [left, right] })
  done(file.edit([{ edit: 'setText', at, part: { find: 'B' }, text: 'Z' }, { edit: 'setTextStyle', at, part: { find: 'C' }, style: { font: null, size: null, italic: null } }]))
  expect(inspect(file)).toMatchObject({ text: 'A😀+ZC', runs: [left, { ...right, to: 5 }, { from: 5, to: 6, font: 'Georgia', size: 12, italic: true }] })
  expect(inspect(other)).toEqual(before)
  expect(done(file.read({ place: at })).text?.[0]).not.toHaveProperty('runs')
})

it('W01 exports independent half-point sizes and reads effective fonts after DOCX import [cap:DO-01]', () => {
  const file = mixed()
  done(file.edit([insert]))
  const bytes = done(file.exportOffice()).bytes, root = OfficePackage.open(bytes).xml('word/document.xml')
  const paragraph = child(child(root, 'w:body'), 'w:p')
  if (paragraph === undefined) throw new Error('Missing paragraph')
  expect(childrenOf(paragraph, 'w:r').map((run) => {
    const properties = child(run, 'w:rPr')
    return [textOf(run), child(properties, 'w:rFonts')?.attributes['w:ascii'], child(properties, 'w:sz')?.attributes['w:val']]
  })).toEqual([['A😀+', 'Arial', '23'], ['BC', 'Calibri', '32']])
  expect(inspect(done(documents.importOffice(bytes, 'Fonts.docx', host)))).toMatchObject({ text: 'A😀+BC', runs: [left, right] })
})

it('W01 refuses a split emoji without applying an earlier font edit in the batch [cap:DO-01]', () => {
  const file = mixed(), before = inspect(file)
  expect(file.edit([{ edit: 'setTextStyle', at, style: { size: 30 } }, { ...insert, part: { from: 2, to: 2 } }])).toHaveProperty('refused')
  expect(inspect(file)).toEqual(before)
})
