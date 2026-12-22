import { LocalSession } from '@office/core'
import type { Instruction } from '@office/draw'
import { child, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, documentPages, openSnapshot } from '../public.ts'
import { done, fonts, host, main } from './section-widths.cases.ts'

const shape = (items: readonly Instruction[]): string[] =>
  items.flatMap((item) =>
    'inside' in item
      ? shape(item.inside)
      : item.kind === 'glyphs'
        ? ['body']
        : item.kind === 'path' && item.stroke?.colour === '#392842'
          ? ['frame']
          : [],
  )
const layers = (pages: ReturnType<typeof documentPages>) =>
  pages.seats.map((_, index) =>
    shape(pages.page(index)?.instructions ?? []).filter(
      (value, i, all) => value === 'frame' || all.indexOf(value) === i,
    ),
  )
it('W05 selects the first or later physical pages and places three strokes behind text through DOCX and history [cap:DO-28-EXT] [cap:DO-28] [cap:CMD-DOCUMENT-SET-SECTION]', () => {
  const file = documents.create('Frame layers', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'First' }, { paragraph: 'Next' }] },
      { edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 2' } },
      { edit: 'setPageNumbers', section: 'section 1', start: 8 },
    ]),
  )
  const change = { edit: 'setSection', section: 'all' } as const
  const border = {
    edge: 'top',
    space: 14,
    offsetFrom: 'page',
    line: { width: 2, colour: '#392842', dash: 'triple' },
  } as const
  const first = file.edit([{ ...change, border: { ...border, display: 'firstPage', zOrder: 'back' } }])
  expect(first).not.toHaveProperty('refused')
  const behind = [['frame', 'frame', 'frame', 'body'], ['body']]
  const ahead = [['body'], ['body', 'frame', 'frame', 'frame']]
  const laid = documentPages(openSnapshot(done(file.save())), fonts)
  expect(layers(laid)).toEqual(behind)
  expect(
    laid
      .page(0)
      ?.instructions.flatMap((item) =>
        item.kind === 'group' && shape(item.inside).includes('frame') ? [item.matrix[5]] : [],
      ),
  ).toEqual([-4, 0, 4])
  const bytes = done(file.exportOffice()).bytes
  const section = child(child(OfficePackage.open(bytes).xml(main), 'w:body'), 'w:sectPr')
  expect(child(section, 'w:pgBorders')?.attributes).toMatchObject({
    'w:display': 'firstPage',
    'w:zOrder': 'back',
    'w:offsetFrom': 'page',
  })
  const again = done(documents.importOffice(bytes, 'Frames.docx', host))
  expect(layers(documentPages(openSnapshot(done(again.save())), fonts))).toEqual(behind)
  const session = new LocalSession(doc, done(again.save()), host)
  const view = (before?: ReturnType<typeof documentPages>) => {
    const reader = session.reader
    if (reader === undefined) throw Error('Section closed')
    return documentPages(reader, fonts, before)
  }
  const before = view()
  expect(layers(before)).toEqual(behind)
  done(session.applyBatch([{ ...change, border: { ...border, display: 'notFirstPage', zOrder: 'front' } }]))
  const after = view(before)
  expect(layers(after)).toEqual(ahead)
  done(session.undo())
  expect(layers(view(after))).toEqual(behind)
  done(session.redo())
  expect(layers(view())).toEqual(ahead)
  for (const dash of ['dotDash', 'dotDotDash', 'dashSmallGap']) {
    done(session.applyBatch([{ ...change, border: { ...border, line: { ...border.line, dash } } }]))
    const pages = view()
    expect(layers(pages)).toEqual([['body'], ['body', 'frame']])
    const found = pages.page(1)?.instructions.find((i) => i.kind === 'path' && i.stroke?.colour === '#392842')
    expect(found?.kind === 'path' ? found.stroke?.dash : undefined).toEqual(
      dash === 'dotDash' ? [8, 6, 2, 6] : dash === 'dotDotDash' ? [16, 6, 2, 6, 2, 6] : [6, 2],
    )
  }
  for (const invalid of [{ display: 'left' }, { zOrder: 'over' }, { line: { dash: 'unknown' } }]) {
    const revision = session.revision
    expect(session.applyBatch([{ ...change, border: { ...border, ...invalid } }])).toHaveProperty('refused', 'invalid')
    expect(session.revision).toBe(revision)
  }
})
