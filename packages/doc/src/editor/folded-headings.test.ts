import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook, type Instruction } from '@office/draw'
import { beforeAll, expect, it } from 'vitest'
import { documents, openSnapshot } from '../public.ts'
import { PageSource } from './page-source.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function report() {
  const file = documents.create('Review', { context: shelfContext }), heading = { named: 'Heading 1', paragraph: 'Sales' }
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [
    heading, { paragraph: 'West' }, { named: 'Heading 3', paragraph: 'Budget' }, { paragraph: 'Amounts' },
    { table: { headingRows: 0, totalRow: false, content: [[{ text: 'Total' }]] } },
    heading, { paragraph: 'East' },
  ] }]))
  return file
}
type File = ReturnType<typeof report>
const words = (items: readonly Instruction[]): string => items.map((i): string => 'inside' in i ? words(i.inside) : i.kind === 'glyphs' ? i.text : '').join('').replaceAll(/\s/g, '')
function drawn(view: PageSource, file: File, folded: ReadonlySet<string>) {
  const reader = openSnapshot(done(file.save())), pages = view.pages(reader, undefined, 0, folded)
  view.whole()
  return Array.from({ length: pages.count }, (_, i) => words(pages.page(i)?.instructions ?? [])).join('')
}
it('W08 folds a subtree by identity, moves it past its namesake and restores its nested fold [cap:DO-14]', () => {
  const file = report(), view = new PageSource(fonts), other = new PageSource(fonts), original = done(file.save())
  const doc = openSnapshot(original), first = doc.blocks[0]?.id ?? '', nested = doc.blocks[2]?.id ?? '', blocks = doc.blocks.slice(0, 5).map((b) => b.id)
  const both = new Set([first, nested]), none = new Set<string>()
  expect(drawn(view, file, both)).toBe('SalesSalesEast')
  expect(drawn(other, file, none)).toBe('SalesWestBudgetAmountsTotalSalesEast')
  expect(done(file.save())).toEqual(original)
  done(file.edit([{ edit: 'moveBlocks', blocks, where: 'end' }]))
  expect(drawn(view, file, both)).toBe('SalesEastSales')
  expect(drawn(view, file, new Set([nested]))).toBe('SalesEastSalesWestBudget')
  expect(drawn(view, file, none)).toBe('SalesEastSalesWestBudgetAmountsTotal')
  done(file.undo())
  expect(drawn(view, file, both)).toBe('SalesSalesEast')
  const copy = done(documents.importOffice(done(file.exportOffice()).bytes, 'Report.docx', { context: shelfContext }))
  expect(drawn(other, copy, none)).toBe('SalesWestBudgetAmountsTotalSalesEast')
})
