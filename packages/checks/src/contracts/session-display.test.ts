import { readFileSync } from 'node:fs'
import { OpenArtifact, Recorded } from '@office/core'
import { deck, decks } from '@office/deck'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { Histories } from './histories.ts'

it('C04 selects the saved display per SDK session read without changing state [cap:GATE-527]', () => {
  const history = Histories.parse(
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
  expect(memo.read({ historyDisplay })).toMatchObject({
    text: expect.arrayContaining([expect.objectContaining({ text: literal })]),
  })
  expect(memo.save()).toEqual(saved)
  expect(memo.revision).toBe(revision)
  expect(memo.undo()).toHaveProperty('revision')
  expect(memo.read({ what: 'outline', limit: 1 })).toEqual(before)
  const file = new OpenArtifact(deck, Buffer.from(original, 'base64'))
  file.replay(Recorded.parse(chart.recorded))
  const slides = decks.open(file.save(), host)
  const current = slides.read({ place: 'Slide 3/Chart 6' })
  expect(current).toMatchObject({ text: [{ text: expect.stringContaining(literal) }] })
  const old = slides.read({ place: 'Slide 3/Chart 6', historyDisplay })
  expect(old).toMatchObject({ text: [{ text: expect.stringMatching(/2026 \| 131 \| 39$/) }] })
  expect(slides.read({ place: 'Slide 3/Chart 6' })).toEqual(current)
})
