import { Schema } from 'effect'
import { readFileSync } from 'node:fs'
import { isRefusal, OpenArtifact, Recorded } from '@office/core'
import { deck, decks } from '@office/deck'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { Histories } from './histories.ts'

it('C04 keeps literal text, saved bytes and undo across dated SDK session reads and reopen [cap:GATE-527]', () => {
  const history = Schema.decodeUnknownSync(Histories)(
    JSON.parse(readFileSync(new URL('../../contract/2026-12-19-histories.json', import.meta.url), 'utf8')),
  )
  const historyDisplay = '2026-12-19'
  const host = { context: shelfContext }
  const example = history.document.steps.find((step) => step.edit === 'rename')
  const chart = history.deck.steps.find((step) => step.edit === 'setChartStyle')
  const initial = history.document.starts[example?.start ?? -1]
  const original = history.deck.starts[chart?.start ?? -1]
  if (initial === undefined || original === undefined || chart === undefined)
    throw new Error('Missing original histories')
  const memo = documents.open(Buffer.from(initial, 'base64'), host)
  const literal = 'Clustered columns on the first axis · gap 60% · overlap -5%'
  const before = memo.read({ what: 'outline', limit: 1 })
  expect(before).toMatchObject({ outline: [{ depth: 1 }], next: '1' })
  expect(memo.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: literal }] }])).toHaveProperty(
    'revision',
  )
  const saved = memo.save()
  const revision = memo.revision
  const dated = memo.read({ what: 'outline', limit: 1, historyDisplay })
  expect(dated).toMatchObject({ outline: [{ place: 'Summary' }], next: '1' })
  expect(dated).not.toHaveProperty('outline.0.depth')
  if (isRefusal(saved)) throw new Error(saved.message)
  const reopened = documents.open(saved, host)
  const contents = reopened.read({ historyDisplay })
  if (isRefusal(contents)) throw new Error(contents.message)
  expect(contents.text?.map((item) => item.text)).toContain(literal)
  expect(reopened.read({ what: 'outline', limit: 1, historyDisplay })).toEqual(dated)
  expect(memo.save()).toEqual(saved)
  expect(memo.revision).toBe(revision)
  expect(memo.undo()).toHaveProperty('revision')
  expect(memo.read({ what: 'outline', limit: 1 })).toEqual(before)
  const file = new OpenArtifact(deck, Buffer.from(original, 'base64'))
  file.replay(Schema.decodeUnknownSync(Recorded)(chart.recorded))
  const slides = decks.open(file.save(), host)
  const current = slides.read({ place: 'Slide 3/Chart 6' })
  if (isRefusal(current)) throw new Error(current.message)
  expect(current.text?.[0]?.text).toContain(literal)
  const old = slides.read({ place: 'Slide 3/Chart 6', historyDisplay })
  if (isRefusal(old)) throw new Error(old.message)
  expect(old.text?.[0]?.text).toMatch(/2026 \| 131 \| 39$/)
  expect(old.marks).toEqual(current.marks)
  expect(slides.read({ place: 'Slide 3/Chart 6' })).toEqual(current)
})
