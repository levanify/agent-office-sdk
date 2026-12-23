import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { it, expect } from 'vitest'
function done<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}
function host() {
  let n = 0
  return {
    context: () => ({
      author: 'local',
      now: '2026-12-21T00:00:00.000Z',
      ids: { next: () => 'sample' + ++n },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
const at = 'Slide 1/Report'
const details = { edit: 'setHyperlink', at, part: { find: 'quarterly' }, to: 'Slide 3', tip: 'Jump' } as const
const web = 'https://example.invalid/report'
function prepared() {
  const book = decks.create('Presentation', host())
  for (let i = 0; i < 3; i++) done(book.edit([{ edit: 'addSlide', where: 'end', layout: 'Blank' }]))
  done(
    book.edit([
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        position: { x: 110, y: 90, width: 380, height: 140, rotation: 0, flipH: false, flipV: false },
        name: 'Report',
        text: 'Open\nquarterly report',
      },
    ]),
  )
  done(book.edit([{ edit: 'setTextStyle', at, part: { find: 'quart' }, style: { bold: true } }]))
  done(
    book.edit([
      { edit: 'setHyperlink', at, whole: true, to: 'Slide 2' },
      details,
      { edit: 'setHyperlink', at, part: { find: 'report' }, to: web },
    ]),
  )
  return book
}
const links = [
  { to: 'Slide 2' },
  { to: 'Slide 3', tip: 'Jump', part: { from: 5, to: 14 } },
  { to: web, part: { from: 15, to: 21 } },
]
it('D07 inspects word destinations across two text styles after a whole-shape link, undo and PowerPoint reopening [cap:SL-36] [cap:CMD-DECK-SET-HYPERLINK]', () => {
  const book = prepared()
  try {
    const read = () => done(book.read({ what: 'content', place: at })).text?.[0]
    expect(read()).toMatchObject({ text: 'Open\nquarterly report', hyperlinks: links })
    expect(done(book.read({ what: 'content' })).text?.[0]).not.toHaveProperty('hyperlinks')
    done(book.edit([{ ...details, to: null }]))
    expect(read()).toMatchObject({ hyperlinks: [links[0], links[2]] })
    done(book.undo())
    expect(read()).toMatchObject({ hyperlinks: links })
    done(book.redo())
    expect(read()).toMatchObject({ hyperlinks: [links[0], links[2]] })
    done(book.undo())
    const bytes = done(book.exportOffice()).bytes
    const file = OfficePackage.open(bytes)
    const firstSlide = file.relations('ppt/presentation.xml').find((r) => r.type.endsWith('/slide'))?.target
    if (firstSlide === undefined) throw new Error('Missing slide relationship')
    expect(
      file
        .relations(firstSlide)
        .filter((r) => r.type.endsWith('/hyperlink'))
        .map((r) => r.target),
    ).toContain(web)
    const copy = done(decks.importOffice(bytes, 'Links.pptx', host()))
    try {
      expect(done(copy.read({ what: 'content', place: at })).text?.[0]).toMatchObject({ hyperlinks: links })
      done(copy.edit([{ ...details, to: 'Slide 2' }]))
      expect(done(copy.read({ what: 'content', place: at })).text?.[0]).toMatchObject({
        hyperlinks: [links[0], { ...links[1], to: 'Slide 2' }, links[2]],
      })
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('D07 D09 exposes only the selected table cell link with its local offsets [cap:SL-36] [cap:CMD-DECK-SET-HYPERLINK]', () => {
  const book = prepared()
  try {
    const cell = 'Slide 1/Figures/B2'
    done(
      book.edit([
        {
          edit: 'addTable',
          slide: 'Slide 1',
          name: 'Figures',
          headingRow: true,
          bandedRows: true,
          totalRow: false,
          firstColumn: false,
          position: { x: 150, y: 290, width: 370 },
          content: [
            ['Year', 'Link'],
            ['2026', 'See sales'],
          ],
        },
      ]),
    )
    done(book.edit([{ edit: 'setHyperlink', at: cell, part: { find: 'sales' }, to: 'Slide 2' }]))
    expect(done(book.read({ what: 'content', place: cell })).text?.[0]).toMatchObject({
      text: 'See sales',
      hyperlinks: [{ to: 'Slide 2', part: { from: 4, to: 9 } }],
    })
    expect(done(book.read({ what: 'content', place: 'Slide 1/Figures/A2' })).text?.[0]).not.toHaveProperty('hyperlinks')
  } finally {
    book.dispose()
  }
})
