import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, childrenOf, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext }, name = 'Report heading', kind = 'paragraph'
function draft() {
  const file = documents.create('Headings', host)
  done(file.edit([
    { edit: 'setNamedStyle', kind, name, headingLevel: 1, text: { colour: '#006699', size: 16 } },
    { edit: 'setNamedStyle', kind, name: 'Report child', basedOn: name, text: { bold: true } },
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Sales', named: 'Report child' }, { paragraph: 'Sales', named: 'Report child' }, { paragraph: 'Body' }] },
    { edit: 'setTextStyle', at: 'paragraph 2', style: { size: 19 } },
  ]))
  return file
}
type Draft = ReturnType<typeof draft>
const run = (file: Draft, n: number) => done(file.read({ what: 'object', place: 'paragraph ' + n })).objects?.[0]?.runs?.[0]
const headings = (file: Draft) => done(file.read({ what: 'outline' })).outline?.filter((item) => item.title.includes('Sales'))
it('W01 refuses a blank style rename and keeps the named heading and earlier text unchanged [cap:DO-11]', () => {
  const file = draft(), base = file.revision, outline = headings(file)
  expect(file.edit([{ edit: 'setText', at: 'paragraph 1', text: 'Changed' }, { edit: 'setNamedStyle', name, kind, newName: '   ' }])).toHaveProperty('refused', 'invalid')
  expect(file.edit([{ edit: 'setNamedStyle', name: '  ', kind, headingLevel: 1 }])).toHaveProperty('refused', 'invalid')
  expect(file.edit([{ edit: 'setNamedStyle', name, kind, basedOn: 'Report child' }])).toHaveProperty('refused', 'invalid')
  expect(file.revision).toBe(base)
  expect(headings(file)).toEqual(outline)
})
it('W02 propagates a base heading style through descendants without replacing direct sizes or filling the body [cap:DO-11]', () => {
  const file = draft(), previous = headings(file), body = run(file, 3), other = documents.open(done(file.save()), host), base = file.revision
  expect(previous?.map((h) => h.title)).toEqual(['Sales (heading 1)', 'Sales (heading 1)'])
  done(file.editAt(base, [{ edit: 'setNamedStyle', kind, name, text: { size: 22, colour: '#8D1045' }, headingLevel: 2 }]))
  expect(file.editAt(base, [{ edit: 'setNamedStyle', kind, name, headingLevel: 3 }])).toHaveProperty('refused', 'changed_since')
  expect(run(file, 1)).toMatchObject({ size: 22, colour: '#8D1045', bold: true })
  expect(run(file, 2)).toMatchObject({ size: 19, colour: '#8D1045', bold: true })
  expect(run(file, 3)).toEqual(body)
  expect(headings(file)?.map((h) => h.id)).toEqual(previous?.map((h) => h.id))
  expect(headings(file)?.map((h) => h.title)).toEqual(['Sales (heading 2)', 'Sales (heading 2)'])
  done(file.undo())
  expect(headings(file)).toEqual(previous)
  done(file.redo())
  expect(run(file, 1)?.size).toBe(22)
  expect(run(other, 1)?.size).toBe(16)
  const bytes = done(file.exportOffice()).bytes, pack = OfficePackage.open(bytes)
  const styles = childrenOf(pack.xml('word/styles.xml'), 'w:style')
  const named = (value: string) => styles.find((s) => child(s, 'w:name')?.attributes['w:val'] === value)
  expect(child(child(named(name), 'w:pPr'), 'w:outlineLvl')?.attributes['w:val']).toBe('1')
  expect(child(named('Report child'), 'w:basedOn')?.attributes['w:val']).toBe(named(name)?.attributes['w:styleId'])
  const bodyParagraphs = childrenOf(child(pack.xml('word/document.xml'), 'w:body'), 'w:p')
  expect(child(child(bodyParagraphs[0], 'w:pPr'), 'w:pStyle')?.attributes['w:val']).toBe(named('Report child')?.attributes['w:styleId'])
  expect(child(child(child(bodyParagraphs[1], 'w:r'), 'w:rPr'), 'w:sz')?.attributes['w:val']).toBe('38')
  const restored = done(documents.importOffice(bytes, 'Report.docx', host))
  expect(run(restored, 1)).toEqual(run(file, 1))
  expect(run(restored, 2)).toEqual(run(file, 2))
  done(restored.edit([{ edit: 'insertContents', where: 'start', from: 2, to: 2, title: '' }]))
  const tree = OfficePackage.open(done(restored.exportOffice()).bytes).xml('word/document.xml')
  if (tree === undefined) throw new Error('Missing body')
  const entries = [...everyElement(tree)].filter((e) => e.name === 'w:hyperlink' && textOf(e).includes('Sales'))
  expect(entries).toHaveLength(2)
  expect(new Set(entries.map((e) => e.attributes['w:anchor'])).size).toBe(2)
})
