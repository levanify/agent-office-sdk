import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'

const host = { context: shelfContext }
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function report() {
  const file = documents.create('Report', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Cover' }, { paragraph: 'Annex' }] },
      {
        edit: 'setSection',
        section: 'all',
        paper: 'A4',
        margins: { left: 72, right: 72, top: 60, bottom: 60, header: 36, footer: 36 },
      },
      { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section', starts: 'odd page' },
    ]),
  )
  return file
}
type Report = ReturnType<typeof report>
function setup(file: Report, place = 'section 2') {
  const answer = file.read({ what: 'object', place: 'Page setup of ' + place })
  return isRefusal(answer) ? undefined : answer.objects?.[0]
}
const facts = (file: Report, place?: string) => setup(file, place)?.documentSection

it('W05 reads the turned paper of one section and leaves the other upright [cap:DO-17]', () => {
  const file = report()
  done(file.edit([{ edit: 'setSection', section: 'section 2', direction: 'landscape' }]))
  expect(facts(file)).toMatchObject({ number: 2, paper: { width: 841.9, height: 595.3 }, direction: 'landscape' })
  expect(facts(file, 'section 1')).toMatchObject({ paper: { width: 595.3, height: 841.9 }, direction: 'portrait' })
  expect(setup(file, 'paragraph 2')).toEqual(setup(file))
  expect(file.read({ what: 'object', place: 'Page setup of section 3' })).toHaveProperty('refused', 'invalid')
})
it('W05 reads margins, binding space and mirroring for one section [cap:DO-18]', () => {
  const file = report()
  done(
    file.edit([
      { edit: 'setSection', section: 'section 2', margins: { left: 90, header: 20 }, gutter: 18 },
      { edit: 'setSection', section: 'all', mirror: true },
    ]),
  )
  const margins = { left: 72, right: 72, top: 60, bottom: 60, header: 36, footer: 36 }
  expect(facts(file)).toMatchObject({ margins: { ...margins, left: 90, header: 20 }, gutter: 18, mirrored: true })
  expect(facts(file, 'section 1')).toMatchObject({ margins, gutter: 0, mirrored: true })
})
it('W05 reads where a section begins and how its pages are numbered [cap:DO-19] [cap:DO-24]', () => {
  const file = report()
  expect(facts(file)).toMatchObject({ starts: 'odd page', pageNumbers: { look: '1' } })
  done(file.edit([{ edit: 'setPageNumbers', section: 'section 2', look: 'i', start: 4 }]))
  expect(facts(file)).toMatchObject({ pageNumbers: { look: 'i', start: 4 } })
  expect(facts(file, 'section 1')).toMatchObject({ starts: 'next page', pageNumbers: { look: '1' } })
})
it('W04 reads every column with the space after it and the rule between them [cap:DO-20]', () => {
  const file = report()
  done(file.edit([{ edit: 'setSection', section: 'section 2', columns: 2, between: 31.3, line: true }]))
  expect(facts(file)).toMatchObject({
    columns: [
      { width: 210, after: 31.3 },
      { width: 210, after: 0 },
    ],
    columnLine: true,
  })
  expect(facts(file, 'section 1')).toMatchObject({ columns: [{ width: 451.3, after: 0 }], columnLine: false })
})
it('W05 reads which running heads a section shows and which come from the section before [cap:DO-21]', () => {
  const file = report()
  const edit = 'setHeaderFooter' as const,
    kind = 'header' as const
  const write = (section: string, pages: 'others' | 'first', text: string) => ({
    edit,
    section,
    kind,
    pages,
    content: [{ paragraph: text }],
  })
  done(
    file.edit([
      write('all', 'others', 'Usual'),
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'End' }] },
      { edit: 'insertBreak', where: { before: 'paragraph 3' }, kind: 'section' },
    ]),
  )
  const usual = { kind: 'header', pages: 'others', text: 'Usual', inherited: false }
  expect(facts(file)).toMatchObject({ runningHeads: [usual] })
  expect(facts(file, 'section 3')).toMatchObject({ runningHeads: [{ ...usual, inherited: true }] })
  done(file.edit([write('section 3', 'first', 'Opening')]))
  expect(facts(file, 'section 3')).toMatchObject({
    runningHeads: [
      { ...usual, inherited: true },
      { ...usual, pages: 'first', text: 'Opening' },
    ],
  })
  expect(facts(file)).toMatchObject({ runningHeads: [usual] })
})
