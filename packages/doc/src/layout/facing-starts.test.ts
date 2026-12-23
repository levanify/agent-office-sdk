import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type Instruction } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, type DocumentEdit } from '../public.ts'

const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const words = (items: readonly Instruction[]): string =>
  items.map((i): string => ('inside' in i ? words(i.inside) : i.kind === 'glyphs' ? i.text : '')).join('')
const foot = (pages: 'all' | 'even', text: string): DocumentEdit => ({
  edit: 'setHeaderFooter',
  section: 'all',
  kind: 'footer',
  pages,
  content: [{ paragraph: [{ text }, { field: 'page' }, { text: ' of ' }, { field: 'pages' }] }],
})
const mirror: DocumentEdit = { edit: 'setSection', section: 'all', mirror: true },
  even = foot('even', 'Even ')
interface Report {
  readonly before: 1 | 2
  readonly starts: 'next page' | 'odd page' | 'even page'
  readonly start?: number
  readonly facing?: DocumentEdit
}
function footers({ before, starts, start, facing }: Report) {
  const file = documents.create('Starts', { context: shelfContext })
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'One' },
          ...(before === 2 ? [{ paragraph: 'Two', style: { startOnNewPage: true } }] : []),
          { paragraph: 'Last' },
        ],
      },
    ]),
  )
  done(file.edit([{ edit: 'insertBreak', kind: 'section', starts, where: { before: `paragraph ${before + 1}` } }]))
  if (start !== undefined) done(file.edit([{ edit: 'setPageNumbers', section: 'section 2', start }]))
  done(file.edit([foot('all', 'Leaf '), ...(facing === undefined ? [] : [facing])]))
  const pages = done(file.pages(fonts))
  return Array.from(
    { length: pages.count },
    (_, i) => words(pages.page(i)?.instructions ?? []).match(/(?:Leaf|Even) \d+ of \d+/)?.[0] ?? '',
  )
}
it('W05 leaves an empty page where a restart puts two odd or two even pages beside each other as Word does [cap:DO-24]', () => {
  expect(footers({ before: 1, starts: 'next page', start: 1, facing: even })).toEqual([
    'Leaf 1 of 3',
    '',
    'Leaf 1 of 3',
  ])
  expect(footers({ before: 1, starts: 'next page', start: 1, facing: mirror })).toEqual([
    'Leaf 1 of 3',
    '',
    'Leaf 1 of 3',
  ])
  expect(footers({ before: 2, starts: 'next page', start: 4, facing: even })).toEqual([
    'Leaf 1 of 4',
    'Even 2 of 4',
    '',
    'Even 4 of 4',
  ])
  expect(footers({ before: 1, starts: 'odd page', start: 1, facing: even })).toEqual(['Leaf 1 of 3', '', 'Leaf 1 of 3'])
  expect(footers({ before: 1, starts: 'odd page', start: 2, facing: even })).toEqual(['Leaf 1 of 3', '', 'Leaf 3 of 3'])
})
it('W05 adds no empty page to a restart without facing pages or between an even and an odd page [cap:DO-24]', () => {
  expect(footers({ before: 1, starts: 'next page', start: 1 })).toEqual(['Leaf 1 of 2', 'Leaf 1 of 2'])
  expect(footers({ before: 2, starts: 'next page', start: 1, facing: even })).toEqual([
    'Leaf 1 of 3',
    'Even 2 of 3',
    'Leaf 1 of 3',
  ])
  expect(footers({ before: 1, starts: 'odd page', start: 1 })).toEqual(['Leaf 1 of 2', 'Leaf 1 of 2'])
  expect(footers({ before: 2, starts: 'even page', start: 4 })).toEqual(['Leaf 1 of 3', 'Leaf 2 of 3', 'Leaf 4 of 3'])
})
it('W05 numbers an odd or even section that has to pass a page as Word does [cap:DO-24]', () => {
  expect(footers({ before: 1, starts: 'odd page' })).toEqual(['Leaf 1 of 3', '', 'Leaf 3 of 3'])
  expect(footers({ before: 1, starts: 'odd page', facing: even })).toEqual(['Leaf 1 of 3', '', 'Leaf 3 of 3'])
  expect(footers({ before: 2, starts: 'even page' })).toEqual(['Leaf 1 of 4', 'Leaf 2 of 4', '', 'Leaf 4 of 4'])
  expect(footers({ before: 1, starts: 'odd page', start: 2 })).toEqual(['Leaf 1 of 2', 'Leaf 3 of 2'])
})
