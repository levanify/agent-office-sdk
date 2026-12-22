import { isRefusal, LocalSession, type Refusal } from '@office/core'
import { doc, documents } from '@office/doc'
import { checkPackage, everyElement, OfficePackage, textOf, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { contextFrom } from './sample-document.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
const list = (label: string) => ({ edit: 'insertContents', where: 'end', title: label + ' index', label })
const update = (number: number) => ({ edit: 'updateContents' as const, contents: 'contents ' + number })
function sample() {
  const context = contextFrom('z'),
    host = { context: () => context }
  const file = documents.create('Pictures', host)
  const picture = (description: string) => ({ picture: { upload: 'u_logo', description } })
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'start',
        blocks: [
          picture('North'),
          { paragraph: 'Next' },
          picture('South'),
          { paragraph: 'Text' },
          { table: { headingRows: 0, totalRow: false, content: [['Amount']] } },
        ],
      },
      { edit: 'addCaption', at: 'picture 1', text: 'North' },
      { edit: 'addCaption', at: 'picture 2', text: 'South' },
      { edit: 'addCaption', at: 'table 1', text: 'Total' },
    ]),
  )
  const session = new LocalSession(doc, done(file.save()), host)
  const pack = () => OfficePackage.open(done(done(documents.open(done(session.save()), host)).exportOffice()).bytes)
  return { session, host, pack }
}
const words = (e: Element) =>
  [...everyElement(e)]
    .filter((n) => n.name === 'w:t')
    .map((n) => textOf(n))
    .join('')
function inspect(pack: OfficePackage) {
  expect(checkPackage(pack)).toEqual([])
  const root = pack.xml('word/document.xml')
  if (!root) throw Error('Missing document')
  const all = [...everyElement(root)]
  const captions = new Map<string, string>()
  for (const p of all.filter((n) => n.name === 'w:p')) {
    for (const mark of everyElement(p))
      if (mark.name === 'w:bookmarkStart') captions.set(mark.attributes['w:name'] ?? '', words(p))
  }
  const lists = all
    .filter((n) => n.name === 'w:instrText' && textOf(n).trim().startsWith('TOC '))
    .map((n) => textOf(n).trim())
  expect(lists).toHaveLength(2)
  expect(lists[0]).toContain('\\c "Figure"')
  expect(lists[1]).toContain('\\c "Table"')
  return all
    .filter((n) => n.name === 'w:hyperlink')
    .map((link) => {
      const name = link.attributes['w:anchor'] ?? '',
        target = captions.get(name)
      if (target === undefined || target === '') throw Error('Link has no caption')
      expect(words(link).startsWith(target)).toBe(true)
      expect([...everyElement(link)].filter((n) => n.name === 'w:instrText').map((n) => textOf(n).trim())).toEqual([
        'PAGEREF ' + name + ' \\h',
      ])
      return target
    })
}
it('W09 reorders two Word figures and refreshes links without moving the table sequence after DOCX reopen [cap:DO-47]', () => {
  const { session, pack, host } = sample()
  expect(isRefusal(session.applyBatch([list('Figure'), list('Table')]))).toBe(false)
  const before = ['Figure 1: North', 'Figure 2: South', 'Table 1: Total'],
    after = ['Figure 1: South', 'Figure 2: North', 'Table 1: Total']
  expect(inspect(pack())).toEqual(before)
  done(session.applyBatch([{ edit: 'moveBlocks', blocks: ['paragraph 4', 'paragraph 5'], where: 'start' }]))
  expect(inspect(pack())).toEqual(after)
  done(session.undo())
  expect(inspect(pack())).toEqual(before)
  done(session.redo())
  done(session.applyBatch([update(1), update(2)]))
  const saved = pack()
  expect(inspect(saved)).toEqual(after)
  const back = done(documents.importOffice(saved.save(), 'Figures.docx', host))
  done(back.edit([update(1), update(2)]))
  expect(inspect(OfficePackage.open(done(back.exportOffice()).bytes))).toEqual(after)
})
it('W09 refuses heading-level changes on a Word figure list and rejects invalid labels without mutation [cap:DO-47]', () => {
  const { session, pack } = sample()
  expect(isRefusal(session.applyBatch([list('Figure'), list('Table')]))).toBe(false)
  for (const invalid of [list(''), list('  '), list('\\c "Other"'), { ...update(1), to: 2 }]) {
    expect(isRefusal(session.applyBatch([invalid]))).toBe(true)
    expect(inspect(pack())).toEqual(['Figure 1: North', 'Figure 2: South', 'Table 1: Total'])
  }
})
