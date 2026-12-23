import { isRefusal } from '@office/core'
import type { Instruction } from '@office/draw'
import { documentPages, documents, openSnapshot, read } from '../public.ts'
import { expect, it } from 'vitest'
import { done, fonts, host } from './section-widths.cases.ts'
const words = (items: readonly Instruction[]): string =>
  items
    .map((i): string => ('inside' in i ? words(i.inside) : i.kind === 'glyphs' ? i.text : ''))
    .join('')
    .replace(/\s/g, '')
it('W05 resolves a stable footnote identity after insertion before its long continuation and after removal [cap:DO-44]', () => {
  const file = documents.create('Page notes', host)
  const names = Array.from({ length: 75 }, (_, i) => 'Line' + String(i) + '.')
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'Sales' }, { paragraph: 'Cost' }, { paragraph: 'Debt' }],
      },
      { edit: 'insertBreak', where: { before: 'paragraph 3' }, kind: 'section' },
      {
        edit: 'setSection',
        section: 'section 1',
        footnoteNumbers: { format: 'upperRoman', start: 4, restart: 'eachSect' },
      },
      { edit: 'addFootnote', at: 'paragraph 2', text: names.join('\n') },
    ]),
  )
  function inspect(place: string) {
    const found = done(file.read({ what: 'object', place })).objects?.[0]
    if (!found) throw Error('Missing object')
    return found
  }
  const original = inspect('footnote 1')
  const reference = inspect('paragraph 2').id
  expect(original).toMatchObject({
    documentNote: {
      kind: 'footnote',
      section: 1,
      reference,
      offset: 4,
      label: 'IV',
      format: 'upperRoman',
      start: 4,
      restart: 'eachSect',
    },
  })
  done(file.edit([{ edit: 'addFootnote', at: 'paragraph 1', text: 'Prior' }]))
  expect(inspect('footnote 2')).toMatchObject({ id: original.id, documentNote: { label: 'V', reference } })
  expect(inspect('footnote 1')).toMatchObject({ documentNote: { label: 'IV' } })
  const snapshot = openSnapshot(done(file.save()))
  const pages = documentPages(snapshot, fonts)
  const shown = Array.from({ length: pages.count }, (_, i) => words(pages.page(i)?.instructions ?? []))
  expect(shown.length).toBeGreaterThan(1)
  expect(shown[0]).toContain('SalesIVCostV')
  expect(shown[0]).toContain('IVPriorVLine0.')
  expect(shown.slice(1).join('')).toContain('Debt')
  expect(shown.slice(1).join('')).toContain('Line74.')
  expect(shown.join('').match(/Line\d+\./g)).toEqual(names)
  const old = read(snapshot, {
    role: 'editor',
    what: 'object',
    place: 'footnote 2',
    limit: 10,
    after: undefined,
    historyDisplay: '2026-12-19',
  })
  if (isRefusal(old)) throw Error(old.message)
  expect(old.objects?.[0]).not.toHaveProperty('documentNote')
  done(file.edit([{ edit: 'setFootnote', footnote: 'footnote 1', text: null }]))
  expect(inspect('footnote 1')).toMatchObject({ id: original.id, documentNote: { label: 'IV', reference } })
  done(file.undo())
  expect(inspect('footnote 2')).toMatchObject({ id: original.id, documentNote: { label: 'V', reference } })
})
