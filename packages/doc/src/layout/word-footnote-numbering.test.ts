import { isRefusal, LocalSession } from '@office/core'
import type { Instruction } from '@office/draw'
import { at, checkPackage, element, everyElement, mapElements, OfficePackage, withChildren } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, documentPages, openSnapshot } from '../public.ts'
import { done, fonts, host, main } from './section-widths.cases.ts'

const note = (at: string, text: string) => ({ edit: 'addFootnote', at, text })
function twoSections() {
  const file = documents.create('Footnote numbering', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'Sales' }, { paragraph: 'Cost' }, { paragraph: 'Debt' }],
      },
      { edit: 'insertBreak', where: { before: 'paragraph 3' }, kind: 'section' },
    ]),
  )
  const session = new LocalSession(doc, done(file.save()), host)
  done(session.applyBatch([note('paragraph 2', 'Later'), note('paragraph 3', 'Annex'), note('paragraph 1', 'Earlier')]))
  return session
}
const native = (session: ReturnType<typeof twoSections>) =>
  OfficePackage.open(done(done(documents.open(done(session.save()), host)).exportOffice()).bytes)
const words = (items: readonly Instruction[]): string =>
  items
    .map((i): string => ('inside' in i ? words(i.inside) : i.kind === 'glyphs' ? i.text : ''))
    .join('')
    .replace(/\s/g, '')
function pages(session: ReturnType<typeof twoSections>) {
  const result = documentPages(openSnapshot(done(session.save())), fonts)
  return Array.from({ length: result.count }, (_, i) => words(result.page(i)?.instructions ?? []))
}
function reopen(pack: OfficePackage) {
  expect(checkPackage(pack)).toEqual([])
  const fresh = done(documents.importOffice(pack.save(), 'Notes.docx', host))
  return new LocalSession(doc, done(fresh.save()), host)
}
const expected = ['SalesIVCostVIVEarlierVLater', 'DebtCCAnnex']
it('W05 honors separate imported section counters on both footnote marks and their page notes [cap:DO-44]', () => {
  const pack = native(twoSections()),
    root = pack.xml(main)
  if (!root) throw Error('Missing body')
  let index = 0
  pack.setXml(
    main,
    mapElements(root, (node) => {
      if (node.name !== 'w:sectPr') return node
      index++
      const rule = element('w:footnotePr', {}, [
        element('w:numFmt', { 'w:val': index === 1 ? 'upperRoman' : 'upperLetter' }),
        element('w:numStart', { 'w:val': index === 1 ? '4' : '3' }),
        element('w:numRestart', { 'w:val': 'eachSect' }),
      ])
      return withChildren(node, [rule, ...node.children])
    }),
  )
  expect(index).toBe(2)
  const back = reopen(pack)
  expect(pages(back)).toEqual(expected)
  done(back.applyBatch([{ edit: 'setFootnote', footnote: 'footnote 1', text: null }]))
  expect(pages(back)).toEqual(['SalesCostIVIVLater', 'DebtCCAnnex'])
  done(back.undo())
  expect(pages(back)).toEqual(expected)
})
it('W05 writes ordered Word note properties and clears only the chosen section override [cap:DO-44]', () => {
  const session = twoSections()
  const rule = (section: string, format: string, start: number) => ({
    edit: 'setSection',
    section,
    footnoteNumbers: { format, start, restart: 'eachSect' },
  })
  expect(isRefusal(session.applyBatch([rule('section 1', 'upperRoman', 4), rule('section 2', 'upperLetter', 3)]))).toBe(
    false,
  )
  const pack = native(session),
    root = pack.xml(main)
  if (!root) throw Error('Missing document')
  const sections = [...everyElement(root)].filter((e) => e.name === 'w:sectPr')
  expect(
    sections.map((section) =>
      ['w:numFmt', 'w:numStart', 'w:numRestart'].map((name) => at(section, 'w:footnotePr', name)?.attributes['w:val']),
    ),
  ).toEqual([
    ['upperRoman', '4', 'eachSect'],
    ['upperLetter', '3', 'eachSect'],
  ])
  const back = reopen(pack)
  expect(pages(back)).toEqual(expected)
  const before = done(back.save())
  expect(back.applyBatch([rule('section 1', 'decimal', 10), rule('section 2', 'lowerRoman', 0)])).toHaveProperty(
    'refused',
    'invalid',
  )
  expect(done(back.save())).toEqual(before)
  done(back.applyBatch([{ edit: 'setSection', section: 'section 1', footnoteNumbers: null }]))
  expect(pages(back)).toEqual(['Sales1Cost21Earlier2Later', 'DebtCCAnnex'])
  done(back.undo())
  expect(pages(back)).toEqual(expected)
})
