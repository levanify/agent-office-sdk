import { isRefusal, LocalSession } from '@office/core'
import { checkPackage, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { doc, documents } from '../public.ts'
import { done, host, main } from './section-widths.cases.ts'

const marker = Schema.Struct({
  bookmark: Schema.Struct({
    name: Schema.String,
    mark: Schema.String,
    first: Schema.String,
    last: Schema.String,
    from: Schema.Finite,
    to: Schema.Finite,
  }),
})
const read = (session: ReturnType<typeof sample>, place: string) =>
  done(done(documents.open(done(session.save()), host)).read({ what: 'object', place })).objects ?? []
const make = (name: string) => ({ edit: 'bookmark', at: 'paragraph 3', name, part: { find: 'sales' } })
const change = (name: string, rename: string | null) => ({ edit: 'bookmark', name, rename })
const sample = () => {
  const file = documents.create('Targets', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Read', 'Report: ', 'Net sales', 'Appendix'].map((paragraph) => ({ paragraph })),
      },
    ]),
  )
  return new LocalSession(doc, done(file.save()), host)
}
it('W09 renames a Word bookmark and follows its live link after a split, move and DOCX reopen [cap:CMD-DOCUMENT-BOOKMARK] [cap:DO-46]', () => {
  const session = sample()
  expect(isRefusal(session.applyBatch([make('Sales')]))).toBe(false)
  const first = Schema.decodeUnknownSync(marker)(read(session, 'bookmark Sales')[0]).bookmark
  expect(first).toMatchObject({ name: 'Sales', from: 4, to: 9 })
  done(
    session.applyBatch([
      { edit: 'setHyperlink', at: 'paragraph 1', to: 'bookmark Sales' },
      { edit: 'addReference', at: 'paragraph 2', to: 'bookmark Sales', show: 'text' },
    ]),
  )
  done(
    session.applyBatch([
      change('Sales', 'Turnover'),
      { edit: 'splitParagraph', at: 'paragraph 3', offset: 3 },
      { edit: 'moveBlocks', blocks: ['paragraph 4'], where: 'start' },
    ]),
  )
  const after = read(session, 'bookmarks')
  expect(after).toHaveLength(1)
  const moved = Schema.decodeUnknownSync(marker)(after[0]).bookmark
  expect(moved).toMatchObject({ name: 'Turnover', mark: first.mark, from: 1, to: 6 })
  expect(moved.first).toBe(read(session, 'paragraph 1')[0]?.id)
  expect(moved.last).toBe(moved.first)
  expect(read(session, 'paragraph 3')[0]?.text).toBe('Report: sales')
  const bytes = done(done(documents.open(done(session.save()), host)).exportOffice()).bytes
  const pack = OfficePackage.open(bytes)
  expect(checkPackage(pack)).toEqual([])
  const root = pack.xml(main)
  if (!root) throw Error('Missing document')
  const all = [...everyElement(root)]
  const start = all.find((n) => n.name === 'w:bookmarkStart' && n.attributes['w:name'] === 'Turnover')
  expect(start).toBeDefined()
  expect(
    all.filter((n) => n.name === 'w:bookmarkEnd' && n.attributes['w:id'] === start?.attributes['w:id']),
  ).toHaveLength(1)
  expect(all.filter((n) => n.name === 'w:hyperlink').map((n) => n.attributes['w:anchor'])).toEqual(['Turnover'])
  expect(
    all
      .filter((n) => n.name === 'w:instrText')
      .map((n) => textOf(n))
      .join(''),
  ).toContain('REF Turnover')
  const back = done(documents.importOffice(bytes, 'Rename.docx', host))
  const again = new LocalSession(doc, done(back.save()), host)
  expect(read(again, 'bookmark Turnover')[0]).toMatchObject({
    text: 'sales',
    bookmark: { name: 'Turnover', from: 1, to: 6 },
  })
  done(again.applyBatch([change('Turnover', null)]))
  expect(read(again, 'bookmarks')).toMatchObject([{ bookmark: { name: 'Turnover', missing: true } }])
  expect(read(again, 'paragraph 3')[0]?.text).toContain('Error! Reference source not found.')
  done(again.undo())
  expect(read(again, 'paragraph 3')[0]?.text).toBe('Report: sales')
  expect(read(again, 'bookmarks')).toHaveLength(1)
})
it('W09 refuses duplicate Word bookmark names, broken destinations and invalid spans atomically [cap:CMD-DOCUMENT-BOOKMARK] [cap:DO-46]', () => {
  const session = sample()
  expect(isRefusal(session.applyBatch([make('Sales')]))).toBe(false)
  for (const invalid of [
    make('SALES'),
    make('not valid'),
    make('_Ref1'),
    { ...make('Far'), part: { from: 3, to: 50 } },
    change('Missing', null),
    { edit: 'setHyperlink', at: 'paragraph 2', to: 'bookmark Missing' },
  ]) {
    expect(isRefusal(session.applyBatch([make('Fresh'), invalid]))).toBe(true)
    expect(read(session, 'bookmarks')).toMatchObject([{ bookmark: { name: 'Sales' } }])
  }
})
