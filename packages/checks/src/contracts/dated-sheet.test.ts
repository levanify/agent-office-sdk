import { Schema } from 'effect'
import { readFileSync } from 'node:fs'
import { isRefusal, OpenArtifact, Recorded, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { readSheet, sheet } from '@office/sheet'
import { expect, it } from 'vitest'
import { Histories, players } from './histories.ts'

const published = Schema.decodeUnknownSync(Histories)(
  JSON.parse(readFileSync(new URL('../../contract/2026-12-19-histories.json', import.meta.url), 'utf8')),
).spreadsheet
const historyDisplay = '2026-12-19'
const ask = { after: undefined, limit: 500, role: 'owner' } as const
const cellWords = ['error', 'formula', 'lastKnown', 'shown', 'state', 'value']
function apart<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function sample(edit: string) {
  const step = published.steps.find((s) => s.edit === edit),
    start = step === undefined ? undefined : published.starts[step.start]
  if (step === undefined || start === undefined) throw new Error('Expected the original workbook')
  return {
    file: new OpenArtifact(sheet, Buffer.from(start, 'base64')),
    change: Schema.decodeUnknownSync(Recorded)(step.recorded),
  }
}
function both(file: ReturnType<typeof sample>['file'], what: 'content' | 'outline' | 'object', place?: string) {
  const now = apart(readSheet(file.reader, { ...ask, what, place }))
  const dated = apart(readSheet(file.reader, { ...ask, what, place, historyDisplay }))
  return { now, dated }
}
it('C09 reads recorded cells with their published fields through replay and undo [cap:GATE-527]', () => {
  const { file, change } = sample('setCells')
  const inspect = () => {
    const { now, dated } = both(file, 'content', 'Revenue!A1:H18')
    expect(now.cells?.flat().filter((cell) => cell.fixedArray !== undefined)).toHaveLength(2)
    expect(dated.cells?.flat().filter((cell) => cell.fixedArray !== undefined)).toEqual([])
    const values = (cells: typeof now.cells) =>
      cells?.flat().map(({ state, value, formula }) => [state, value, formula])
    expect(values(dated.cells)).toEqual(values(now.cells))
    expect([dated.range, dated.marks, dated.next]).toEqual([now.range, now.marks, now.next])
    return dated
  }
  const before = inspect()
  file.replay(change)
  inspect()
  file.takeBack(change)
  expect(inspect()).toEqual(before)
})
it('C09 keeps fields added after the published release off the dated display only [cap:GATE-527]', () => {
  const { file } = sample('setCells')
  const done = file.request(
    [
      { edit: 'setCells', at: 'Revenue!F2', values: [['fixedArray · Drawing Box · Watched cell']] },
      { edit: 'setInputRule', range: 'Revenue!F3', rule: { allow: 'checkbox', checked: true, unchecked: false } },
      { edit: 'setCellWatch', cell: 'Revenue!F3', watched: true },
      { edit: 'setName', name: 'Twice', means: '=LAMBDA(x,x*2)' },
      {
        edit: 'addShape',
        at: 'Revenue!J2',
        kind: 'roundRect',
        name: 'Box',
        text: 'Inside words',
        width: 90,
        height: 40,
      },
    ],
    shelfContext(),
    players.spreadsheet.settle,
  )
  expect(done).not.toHaveProperty('refusal')
  const saved = file.save()
  const content = both(file, 'content', 'Revenue!A1:H18')
  expect(content.now.cells?.[2]?.[5]).toMatchObject({ watched: true, checkbox: { state: 'blank' } })
  expect(content.dated.cells?.[2]?.[5]).toEqual({ state: 'empty' })
  expect(content.dated.cells?.[1]?.[5]).toEqual({ state: 'typed', value: 'fixedArray · Drawing Box · Watched cell' })
  const words = new Set(content.dated.cells?.flat().flatMap((cell) => Object.keys(cell)))
  expect([...words].filter((word) => !cellWords.includes(word))).toEqual([])
  const outline = both(file, 'outline')
  expect(outline.now.outline?.find((entry) => entry.place === 'Twice')).toHaveProperty('namedFunction')
  expect(outline.now.outline?.map((entry) => entry.title)).toContain('Drawing Box · Inside words')
  expect(outline.dated.outline?.map((entry) => entry.title)).toContain('Drawing Box')
  expect(new Set(outline.dated.outline?.flatMap((entry) => Object.keys(entry)))).toEqual(
    new Set(['place', 'id', 'title']),
  )
  const object = both(file, 'object', 'Revenue!F3')
  expect(object.now.objects?.[0]?.cell).toHaveProperty('watched', true)
  expect(object.dated.objects?.[0]?.cell).toEqual({ state: 'empty' })
  expect(file.save()).toEqual(saved)
})
it('C09 refuses absent cells and keeps the same pages on both workbook displays [cap:GATE-527]', () => {
  const { file } = sample('rename')
  for (const display of [historyDisplay, undefined] as const) {
    const page = { ...ask, historyDisplay: display, limit: 2 } as const
    expect(isRefusal(readSheet(file.reader, { ...page, what: 'content', place: 'Missing!A1' }))).toBe(true)
    const first = apart(readSheet(file.reader, { ...page, what: 'outline', place: undefined }))
    expect(first.outline).toHaveLength(2)
    expect(first.next).toBe('2')
    const cells = apart(readSheet(file.reader, { ...page, what: 'content', place: 'Revenue!A1:B9' }))
    expect(cells.cells).toHaveLength(2)
    expect(cells.next).toBe('2')
  }
})
