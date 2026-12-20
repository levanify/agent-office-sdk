import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, childrenOf, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot } from '../public.ts'
import { copiedHtml } from './copy-html.ts'
import { ParagraphOrder } from './paragraph-order.ts'

const host = { context: shelfContext }, at = 'paragraph 1'
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function decorated() {
  const file = documents.create('Scripts', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: [
    { text: 'x' }, { text: '2', style: { raised: 'super', strike: true, highlight: '#ABCDEF' } },
    { text: 'i', style: { raised: 'sub', highlight: '#FFFF00' } }, { text: '.' },
  ] }] }]))
  return file
}
const read = (file: ReturnType<typeof documents.create>) => done(file.read({ what: 'object', place: at })).objects?.[0]
it('W08 copies the custom and palette backgrounds of adjacent struck and lowered text [cap:DO-02]', () => {
  const doc = openSnapshot(done(decorated().save())), flow = new ParagraphOrder().body(doc), block = flow.ids[0] ?? ''
  const html = copiedHtml({ doc, lostIn: () => [] }, flow, { from: { block, at: 1 }, to: { block, at: 3 } }, undefined)
  expect(html).toContain('text-decoration:line-through')
  expect(html).toContain('vertical-align:super')
  expect(html).toContain('vertical-align:sub')
  expect(html).toContain('background-color:#FFFF00')
  expect(html).toContain('background-color:#ABCDEF')
  expect(html).toContain('&quot;highlight&quot;:&quot;#ABCDEF&quot;')
})
it('W01 reports the same decorations on each run after DOCX import and an independent reset [cap:DO-02]', () => {
  const file = decorated(), bytes = done(file.exportOffice()).bytes
  const paragraph = child(child(OfficePackage.open(bytes).xml('word/document.xml'), 'w:body'), 'w:p')
  if (paragraph === undefined) throw new Error('Missing paragraph')
  expect(childrenOf(paragraph, 'w:r').map((run) => {
    const p = child(run, 'w:rPr')
    return [textOf(run), child(p, 'w:vertAlign')?.attributes['w:val'], child(p, 'w:strike') !== undefined, child(p, 'w:shd')?.attributes['w:fill'], child(p, 'w:highlight')?.attributes['w:val']]
  })).toEqual([['x', undefined, false, undefined, undefined], ['2', 'superscript', true, 'ABCDEF', undefined], ['i', 'subscript', false, undefined, 'yellow'], ['.', undefined, false, undefined, undefined]])
  const other = done(documents.importOffice(bytes, 'Scripts.docx', host)), original = read(other)
  expect(original?.runs).toMatchObject([{ from: 0, to: 1 }, { from: 1, to: 2, raised: 'super', strike: true, highlight: '#ABCDEF' }, { from: 2, to: 3, raised: 'sub', highlight: '#FFFF00' }, { from: 3, to: 4 }])
  expect(original?.runs?.[0]).not.toHaveProperty('highlight')
  done(other.edit([{ edit: 'setTextStyle', at, part: { find: '2' }, style: { highlight: null } }]))
  const cleared = read(other)
  expect(cleared?.runs?.[1]).toMatchObject({ raised: 'super', strike: true })
  expect(cleared?.runs?.[1]).not.toHaveProperty('highlight')
  expect(cleared?.runs?.[2]).toEqual(original?.runs?.[2])
  done(other.undo())
  expect(read(other)).toEqual(original)
  done(other.redo())
  expect(read(documents.open(done(other.save()), host))).toEqual(cleared)
  expect(read(file)?.runs).toEqual(original?.runs)
})
it('W01 refuses a malformed highlight without applying its preceding baseline change [cap:DO-02]', () => {
  const file = decorated(), before = read(file)
  expect(file.edit([{ edit: 'setTextStyle', at, style: { raised: 'sub' } }, { edit: 'setTextStyle', at, style: { highlight: 'bad' } }])).toHaveProperty('refused', 'invalid')
  expect(read(file)).toEqual(before)
})
