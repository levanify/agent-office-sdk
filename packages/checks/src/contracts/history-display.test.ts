import { Schema } from 'effect'
import { readFileSync } from 'node:fs'
import { OpenArtifact, Recorded, isRefusal, type ArtifactType, type Refusal } from '@office/core'
import { deck, read as readDeck } from '@office/deck'
import { doc, read as readDocument } from '@office/doc'
import { expect, it } from 'vitest'
import { Histories, historyProblems } from './histories.ts'

const historyDisplay = '2026-12-19'
const history = Schema.decodeUnknownSync(Histories)(
  JSON.parse(readFileSync(new URL('../../contract/2026-12-19-histories.json', import.meta.url), 'utf8')),
)
const ask = { role: 'owner', place: undefined, after: undefined, limit: 500 } as const
const old = { ...ask, historyDisplay } as const

function apart<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function sample(saved: Histories['deck'], name: string) {
  const step = saved.steps.find(({ edit }) => edit === name)
  const start = step === undefined ? undefined : saved.starts[step.start]
  if (step === undefined || start === undefined) throw new Error('Missing saved example for ' + name)
  return { start: Buffer.from(start, 'base64'), change: Schema.decodeUnknownSync(Recorded)(step.recorded), step }
}

it('C09 replays and undoes all 241 published histories with their dated display [cap:GATE-527]', () => {
  expect([history.spreadsheet.steps.length, history.deck.steps.length, history.document.steps.length]).toEqual([
    108, 76, 57,
  ])
  expect(historyProblems(history, historyDisplay)).toEqual([])
}, 600_000)

it('C09 rejects divergent old opening and replay displays and unreadable changes [cap:GATE-527]', () => {
  const { step } = sample(history.document, 'rename')
  const empty = { starts: [], steps: [] }
  const document = {
    ...history.document,
    steps: [
      { ...step, showed: 'other' },
      { ...step, shows: 'other' },
      { ...step, recorded: { edits: 'lost' } },
    ],
  }
  const failures = historyProblems({ spreadsheet: empty, deck: empty, document }, historyDisplay)
  expect(failures).toHaveLength(3)
  expect(failures[0]).toContain('starts from a file that shows something else')
  expect(failures[1]).toContain('gives another file')
  expect(failures[2]).toContain('cannot be repeated')
})

it('C04 preserves heading identity and revision text across both displays [cap:GATE-527]', () => {
  const file = new OpenArtifact(doc, sample(history.document, 'rename').start)
  const rich = apart(readDocument(file.reader, { ...ask, what: 'outline' }))
  const dated = apart(readDocument(file.reader, { ...old, what: 'outline' }))
  const heading = { place: 'Results > By segment', id: 'k_s00005', title: 'By segment (heading 2)' }
  expect(rich.outline?.[2]).toEqual({ ...heading, parent: 'k_s00004', depth: 2 })
  expect(dated.outline?.[2]).toEqual(heading)
  expect(dated.marks).toEqual(rich.marks)
  const tracked = new OpenArtifact(doc, sample(history.document, 'reviewChanges').start)
  const outline = (options: typeof ask) =>
    apart(readDocument(tracked.reader, { ...options, what: 'outline' })).outline?.map((entry) => entry.title)
  expect(outline(ask)).toContain('Tracked: formatted by Ann in paragraph 5: "Bold now"')
  expect(outline(old)).toContain('Tracked: formatted by Ann in paragraph 5')
  expect(outline(old)).toContain('Tracked: added by Ann in paragraph 1: "12%"')
})

function chartDisplays<R, W extends R>(
  type: ArtifactType<string, R, W>,
  saved: Histories['deck'],
  read: (reader: R, options: typeof ask) => readonly string[],
) {
  const spacing = 'Clustered columns on the first axis · gap 60% · overlap -5%'
  const mismatch = 'The total "2025" says 30, but the steps before it add up to 28'
  const advice =
    'The total "2025" in row 3 says 30, but the steps before it add up to 28. Clear the value in row 3 and keep it marked as a total to use 28.'
  for (const name of ['setChartStyle', 'setFinanceParts']) {
    const { start, change } = sample(saved, name)
    const file = new OpenArtifact(type, start)
    const before = read(file.reader, ask)
    file.replay(change)
    const current = read(file.reader, ask)
    const dated = read(file.reader, old)
    if (name === 'setChartStyle') {
      expect(current).toHaveLength(1)
      expect(current).toEqual([dated[0] + '\n' + spacing])
    } else {
      expect(dated[0]).toContain(mismatch)
      expect(current[0]).toContain(advice)
      expect(current).toEqual(dated.map((text) => text.replace(mismatch, advice)))
    }
    file.takeBack(change)
    expect(read(file.reader, ask)).toEqual(before)
  }
}
it('C04 keeps direct chart objects consistent with dated content and bridge balances [cap:GATE-527]', () => {
  const { start, change } = sample(history.deck, 'setChartStyle')
  const file = new OpenArtifact(deck, start)
  file.replay(change)
  const place = 'Slide 3/Chart 6'
  const objects = apart(readDeck(file.reader, { ...old, what: 'object', place })).objects
  const content = apart(readDeck(file.reader, { ...old, what: 'content', place })).text
  expect(objects).toEqual(content)
  expect(objects?.[0]?.text).toBe(
    'A column chart: Growth\nLabel | Services | Devices\n2024 | 100 | 40\n2025 | 112 | 41\n2026 | 131 | 39',
  )
  chartDisplays(doc, history.document, (reader, options) =>
    (apart(readDocument(reader, { ...options, what: 'content' })).text ?? [])
      .filter((item) => item.kind === 'chart')
      .map((item) => item.text),
  )
  chartDisplays(deck, history.deck, (reader, options) =>
    (apart(readDeck(reader, { ...options, what: 'content' })).text ?? [])
      .filter((item) => item.kind === 'chart')
      .map((item) => item.text),
  )
})
