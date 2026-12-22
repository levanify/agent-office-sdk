import type { Instruction } from '@office/draw'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'
import { done, fonts, host } from './section-widths.cases.ts'

type Ink = Extract<Instruction, { readonly kind: 'glyphs' }>
function glyphs(items: readonly Instruction[]): readonly Ink[] {
  return items.flatMap((i) => ('inside' in i ? glyphs(i.inside) : i.kind === 'glyphs' ? [i] : []))
}
function drawing(file: ReturnType<typeof documents.create>) {
  const pages = done(file.pages(fonts))
  expect(pages.count).toBe(1)
  const page = pages.page(0)
  const ink = glyphs(page?.instructions ?? [])
  const labels = ink.filter((g) => /^\d+$/.test(g.text))
  return {
    digits: labels.map((g) => g.text),
    starts: labels.map((g) => g.glyphs[0]?.x),
    body: ink.filter((g) => !labels.includes(g)),
    notes: page?.notExact,
  }
}
it('W04 keeps five digit line numbers clear of the text in narrow margins [cap:DO-25]', () => {
  const file = documents.create('Margin', host)
  const section = 'all'
  const margins = { left: 3, right: 48, top: 24, bottom: 24 }
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Contract' }] },
      { edit: 'setSection', section, paper: { width: 240, height: 300 }, margins },
    ]),
  )
  const before = drawing(file)
  done(file.edit([{ edit: 'setSection', section, lineNumbers: { start: 10000, step: 1, restart: 'page' } }]))
  const right = drawing(file)
  expect(right.body).toEqual(before.body)
  expect(right.digits).toEqual(['10000'])
  expect(right.starts[0]).toBeGreaterThan(192)
  expect(right.starts[0]).toBeLessThan(215)
  expect(right.notes).toContain('Line numbers that do not fit on the left are shown on the right')
  const copy = done(documents.importOffice(done(file.exportOffice()).bytes, 'Margin.docx', host))
  expect(drawing(copy)).toEqual(right)
  done(file.edit([{ edit: 'setSection', section, margins: { right: 2 } }]))
  const cramped = drawing(file)
  expect(cramped.digits).toEqual([])
  expect(cramped.body).toEqual(before.body)
  expect(cramped.notes).toContain('Some line numbers do not fit in the available margin')
  done(file.edit([{ edit: 'setSection', section, margins: { left: 30 } }]))
  const left = drawing(file)
  expect(left.digits).toEqual(['10000'])
  expect(left.starts[0]).toBeGreaterThanOrEqual(0)
  expect(left.starts[0]).toBeLessThan(5)
  expect(left.notes).toEqual([])
  done(file.undo())
  expect(drawing(file)).toEqual(cramped)
})
it('W04 keeps numbering out of the preceding column when the column gap is narrow [cap:DO-25]', () => {
  const file = documents.create('Columns', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'First' }, { paragraph: 'Next' }] },
      { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'column' },
      {
        edit: 'setSection',
        section: 'all',
        paper: { width: 400, height: 500 },
        margins: { left: 48, right: 48, top: 24, bottom: 24 },
        columns: 2,
        between: 4,
        lineNumbers: { step: 1, start: 10000, restart: 'page' },
      },
    ]),
  )
  const numbered = drawing(file)
  expect(numbered.digits[0]).toBe('10000')
  expect(numbered.starts[0]).toBeLessThan(48)
  expect(numbered.starts.at(-1)).toBeGreaterThan(352)
  expect(numbered.body.map((g) => g.text)).toEqual(['First', 'Next'])
})
it('W04 counts natural wraps and skips tables across a shared page break [cap:DO-25]', () => {
  const file = documents.create('Shared', host)
  const lineNumbers = { step: 1, start: 7, restart: 'section' } as const
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'Alpha beta gamma delta epsilon zeta.' }, { paragraph: 'After' }, { paragraph: 'New' }],
      },
      { edit: 'setTextStyle', at: 'paragraph 1', style: { font: 'Liberation Mono', size: 12 } },
      {
        edit: 'setSection',
        section: 'all',
        paper: { width: 270, height: 440 },
        margins: { left: 54, right: 36, top: 24, bottom: 24 },
        lineNumbers,
      },
      { edit: 'insertBreak', kind: 'section', starts: 'same page', where: { before: 'paragraph 3' } },
      {
        edit: 'addTable',
        where: { before: 'paragraph 2' },
        content: [['One'], ['Two']],
        headingRows: 1,
        totalRow: false,
      },
    ]),
  )
  expect(drawing(file).digits).toEqual(['7', '8', '9', '7'])
  done(file.edit([{ edit: 'setSection', section: 'section 2', lineNumbers: { ...lineNumbers, restart: 'page' } }]))
  expect(drawing(file).digits).toEqual(['7', '8', '9', '10'])
  const copy = done(documents.importOffice(done(file.exportOffice()).bytes, 'Shared.docx', host))
  expect(drawing(copy).digits).toEqual(['7', '8', '9', '10'])
})
