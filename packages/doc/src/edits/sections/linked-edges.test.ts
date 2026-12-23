import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents } from '../../public.ts'

const host = { context: shelfContext }
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const header = { edit: 'setHeaderFooter', kind: 'header', pages: 'all' } as const
function report() {
  const file = documents.create('Report', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: ['Cover', 'Annex', 'Index'].map((paragraph) => ({ paragraph })) },
      { edit: 'insertBreak', where: { before: 'paragraph 3' }, kind: 'section' },
      { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section' },
      { ...header, section: 'all', content: [{ paragraph: 'Usual' }] },
      { ...header, section: 'section 2', content: [{ paragraph: 'Annex only' }] },
    ]),
  )
  return file
}
type Report = ReturnType<typeof report>
const heads = (file: Report) =>
  [1, 2, 3].map((n) =>
    done(file.read({ what: 'object', place: `Page setup of section ${n}` }))
      .objects?.[0]?.documentSection?.runningHeads.map((head) => [head.text, head.inherited])
      .flat(),
  )
const own = [
  ['Usual', false],
  ['Annex only', false],
  ['Usual', false],
]

it('W05 links a section to the header before it, keeps the next section as it was and reverses through DOCX [cap:DO-21]', () => {
  const file = report()
  expect(heads(file)).toEqual(own)
  const linked = file.edit([{ ...header, section: 'section 3', content: 'previous' }])
  expect(isRefusal(linked)).toBe(false)
  expect(heads(file)).toEqual([...own.slice(0, 2), ['Annex only', true]])
  done(file.edit([{ ...header, section: 'section 2', content: 'previous' }]))
  const after = [
    ['Usual', false],
    ['Usual', true],
    ['Annex only', false],
  ]
  expect(heads(file)).toEqual(after)
  done(file.undo())
  expect(heads(file)).toEqual([...own.slice(0, 2), ['Annex only', true]])
  done(file.redo())
  expect(heads(done(documents.importOffice(done(file.exportOffice()).bytes, 'Report.docx', host)))).toEqual(after)
})
it('W05 refuses to link the first section or every section and changes nothing [cap:DO-21]', () => {
  const file = report()
  for (const section of ['section 1', 'all']) {
    const answer = file.edit([{ ...header, section, content: 'previous' }])
    expect(isRefusal(answer) ? answer.message : 'accepted').toBe('Choose a section that has one before it')
  }
  expect(heads(file)).toEqual(own)
})
