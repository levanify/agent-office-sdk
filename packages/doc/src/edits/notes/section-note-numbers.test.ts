import { LocalSession } from '@office/core'
import type { Instruction } from '@office/draw'
import { element, mapElements, OfficePackage, withChildren } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documentPages, documents, openSnapshot } from '../../public.ts'
import { done, fonts, host, main } from '../../layout/section-widths.cases.ts'

const rules = [
  { format: 'upperRoman', start: '4' },
  { format: 'upperLetter', start: '3' },
] as const
const note = (at: string, text: string) => ({ edit: 'addFootnote', at, text })
function numberedBySection() {
  const file = documents.create('Notes by section', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: ['Sales', 'Cost', 'Debt'].map((paragraph) => ({ paragraph })) },
      { edit: 'insertBreak', where: { before: 'paragraph 3' }, kind: 'section' },
    ]),
  )
  const pack = OfficePackage.open(done(file.exportOffice()).bytes),
    body = pack.xml(main)
  if (body === undefined) throw new Error('The sample has no body')
  let section = 0
  pack.setXml(
    main,
    mapElements(body, (node) => {
      const rule = node.name === 'w:sectPr' ? rules[section++] : undefined
      if (rule === undefined) return node
      return withChildren(node, [
        element('w:footnotePr', {}, [
          element('w:numFmt', { 'w:val': rule.format }),
          element('w:numStart', { 'w:val': rule.start }),
          element('w:numRestart', { 'w:val': 'eachSect' }),
        ]),
        ...node.children,
      ])
    }),
  )
  const opened = done(documents.importOffice(pack.save(), 'Notes.docx', host))
  return new LocalSession(doc, done(opened.save()), host)
}
const words = (drawn: readonly Instruction[]): string =>
  drawn
    .map((each) => ('inside' in each ? words(each.inside) : each.kind === 'glyphs' ? each.text : ''))
    .join('')
    .replaceAll(/\s/g, '')
function printed(session: ReturnType<typeof numberedBySection>) {
  const pages = documentPages(openSnapshot(done(session.save())), fonts)
  return Array.from({ length: pages.count }, (_, i) => words(pages.page(i)?.instructions ?? []))
}

it('W05 prints an added footnote with the number of its own section [cap:CMD-DOCUMENT-ADD-FOOTNOTE]', () => {
  const session = numberedBySection()
  done(session.applyBatch([note('paragraph 1', 'First'), note('paragraph 3', 'Annex')]))
  const two = ['SalesIVCostIVFirst', 'DebtCCAnnex']
  expect(printed(session)).toEqual(two)
  done(session.applyBatch([note('paragraph 2', 'Second')]))
  const three = ['SalesIVCostVIVFirstVSecond', 'DebtCCAnnex']
  expect(printed(session)).toEqual(three)
  done(session.undo())
  expect(printed(session)).toEqual(two)
  done(session.redo())
  expect(printed(session)).toEqual(three)
})
it('W05 numbers the other footnotes of the section again when one is removed, and leaves the next section alone [cap:CMD-DOCUMENT-SET-FOOTNOTE]', () => {
  const session = numberedBySection()
  done(session.applyBatch([note('paragraph 1', 'First'), note('paragraph 2', 'Second'), note('paragraph 3', 'Annex')]))
  done(session.applyBatch([{ edit: 'setFootnote', footnote: 'footnote 1', text: null }]))
  expect(printed(session)).toEqual(['SalesCostIVIVSecond', 'DebtCCAnnex'])
  done(session.applyBatch([{ edit: 'setFootnote', footnote: 'footnote 2', text: 'Appendix' }]))
  expect(printed(session)).toEqual(['SalesCostIVIVSecond', 'DebtCCAppendix'])
  done(session.undo())
  done(session.undo())
  expect(printed(session)).toEqual(['SalesIVCostVIVFirstVSecond', 'DebtCCAnnex'])
})
