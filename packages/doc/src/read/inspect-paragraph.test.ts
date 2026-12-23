import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'

const host = { context: shelfContext }
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function draft(style: Readonly<Record<string, unknown>>) {
  const file = documents.create('Settings', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Net sales' }, { paragraph: 'After' }] },
      {
        edit: 'setNamedStyle',
        name: 'Normal',
        kind: 'paragraph',
        style: { spaceBefore: 0, spaceAfter: 8, lineSpacing: 1.25 },
      },
      { edit: 'setParagraphStyle', at: 'paragraph 1', style },
    ]),
  )
  return file
}
type Draft = ReturnType<typeof draft>
const inspected = (file: Draft, place = 'paragraph 1') =>
  done(file.read({ what: 'object', place })).objects?.[0]?.documentParagraph
const plain = { align: 'left', indent: 0, firstLine: 0, spaceBefore: 0, spaceAfter: 8, lineSpacing: 1.25 }

it('W01 reads a hanging indent and alignment back in the words of the command [cap:DO-03]', () => {
  const file = draft({ align: 'justified', indent: 36, hanging: 18 })
  const set = { ...plain, style: 'Normal', align: 'justified', indent: 36, firstLine: -18 }
  expect(inspected(file)).toEqual(set)
  expect(inspected(file, 'paragraph 2')).toEqual({ ...plain, style: 'Normal' })
  done(file.edit([{ edit: 'setParagraphStyle', at: 'paragraph 1', style: { hanging: null, firstLine: 12 } }]))
  expect(inspected(file)).toEqual({ ...set, firstLine: 12 })
  done(file.undo())
  expect(inspected(file)).toEqual(set)
})
it('W01 reads inherited line spacing beside spacing set on the paragraph [cap:DO-04]', () => {
  const file = draft({ spaceBefore: 6 })
  expect(inspected(file)).toMatchObject({ spaceBefore: 6, spaceAfter: 8, lineSpacing: 1.25 })
  done(file.edit([{ edit: 'setParagraphStyle', at: 'paragraph 1', style: { lineSpacing: { points: 20 } } }]))
  expect(inspected(file)).toMatchObject({ spaceBefore: 6, spaceAfter: 8, lineSpacing: { points: 20 } })
})
it('W01 reads each frame line, the divider and the background of a paragraph [cap:DO-05]', () => {
  const line = { width: 1.5, colour: '#325784' as const }
  const file = draft({ fill: '#DDEEFF', lineAbove: line, lineLeft: { ...line, dash: 'double' }, lineBetween: line })
  const seen = { width: 1.5, colour: '#325784', kind: 'single' }
  expect(inspected(file)).toMatchObject({
    fill: '#DDEEFF',
    lines: { above: seen, left: { ...seen, kind: 'double' }, between: seen },
  })
  expect(inspected(file, 'paragraph 2')).not.toHaveProperty('lines')
})
it('W01 reads tab stops in order with their leaders [cap:DO-09]', () => {
  const file = draft({
    tabs: [
      { at: 300, align: 'right', leader: 'dot' },
      { at: 90, align: 'decimal' },
    ],
  })
  expect(inspected(file)).toMatchObject({
    tabs: [
      { at: 90, align: 'decimal' },
      { at: 300, align: 'right', leader: 'dot' },
    ],
  })
  expect(inspected(file, 'paragraph 2')).not.toHaveProperty('tabs')
})
it('W04 reads only the page rules that differ from the usual ones [cap:DO-22]', () => {
  const file = draft({ keepWithNext: true, keepLinesTogether: true, widowControl: false })
  const rules = { keepWithNext: true, keepLinesTogether: true, widowControl: false }
  expect(inspected(file)).toEqual({ ...plain, style: 'Normal', ...rules })
  expect(inspected(file, 'paragraph 2')).toEqual({ ...plain, style: 'Normal' })
  const dated = done(file.read({ what: 'object', place: 'paragraph 1', historyDisplay: '2026-12-19' }))
  expect(dated.objects?.[0]).not.toHaveProperty('documentParagraph')
})
