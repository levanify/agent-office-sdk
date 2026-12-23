import { OpenArtifact, Recorded, type ArtifactType, type SettleContext } from '@office/core'
import { unpackFiles } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { trialsOfDecks, trialsOfSheets, type Trials } from './every-edit.ts'
import { players } from './histories.ts'

interface ReaderOf<R, W extends R> {
  readonly type: ArtifactType<string, R, W>
  readonly shows: (reader: R) => string
  readonly settle: SettleContext
}

function roundTrip<R, W extends R>(
  { type, shows, settle }: ReaderOf<R, W>,
  { starts, all }: Trials,
  name: string,
): number {
  const cases = all.filter(({ edit }) => edit.edit === name)
  for (const { start, before, edit, context } of cases) {
    const original = starts[start]
    if (original === undefined) throw new Error('Missing command fixture')
    const file = new OpenArtifact(type, original)
    const preparation = file.request(before, context, settle)
    if ('refusal' in preparation) throw new Error(preparation.refusal.message)
    const prior = file.save(),
      shown = shows(file.reader)
    const done = file.request([edit], context, settle)
    if ('refusal' in done) throw new Error(done.refusal.message)
    const recorded = Recorded.parse(JSON.parse(JSON.stringify(done)))
    const copy = new OpenArtifact(type, prior)
    copy.replay(recorded)
    expect(unpackFiles(copy.save())).toEqual(unpackFiles(file.save()))
    const reopened = new OpenArtifact(type, copy.save())
    reopened.takeBack(recorded)
    expect(shows(reopened.reader)).toBe(shown)
    reopened.replay(recorded)
    expect(unpackFiles(reopened.save())).toEqual(unpackFiles(file.save()))
  }
  return cases.length
}
let sheets: Trials, slides: Trials
beforeAll(() => {
  sheets = trialsOfSheets()
  slides = trialsOfDecks()
})

it('A03 replays spreadsheet addChart after a reopen [cap:CMD-SPREADSHEET-ADD-CHART]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'addChart')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet setChartData after a reopen [cap:CMD-SPREADSHEET-SET-CHART-DATA]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'setChartData')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet addSeries after a reopen [cap:CMD-SPREADSHEET-ADD-SERIES]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'addSeries')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet removeSeries after a reopen [cap:CMD-SPREADSHEET-REMOVE-SERIES]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'removeSeries')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet moveSeries after a reopen [cap:CMD-SPREADSHEET-MOVE-SERIES]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'moveSeries')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet setSeries after a reopen [cap:CMD-SPREADSHEET-SET-SERIES]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'setSeries')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet setAxis after a reopen [cap:CMD-SPREADSHEET-SET-AXIS]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'setAxis')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet setFinanceParts after a reopen [cap:CMD-SPREADSHEET-SET-FINANCE-PARTS]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'setFinanceParts')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet setChartText after a reopen [cap:CMD-SPREADSHEET-SET-CHART-TEXT]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'setChartText')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet setChartStyle after a reopen [cap:CMD-SPREADSHEET-SET-CHART-STYLE]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'setChartStyle')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet copyChart after a reopen [cap:CMD-SPREADSHEET-COPY-CHART]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'copyChart')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet moveChartToSheet after a reopen [cap:CMD-SPREADSHEET-MOVE-CHART-TO-SHEET]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'moveChartToSheet')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet deleteShapes after a reopen [cap:CMD-SPREADSHEET-DELETE-SHAPES]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'deleteShapes')).toBeGreaterThan(0)
})
it('A03 replays spreadsheet placeOnSheet after a reopen [cap:CMD-SPREADSHEET-PLACE-ON-SHEET]', () => {
  expect(roundTrip(players.spreadsheet, sheets, 'placeOnSheet')).toBeGreaterThan(0)
})
it('A03 replays deck setFinanceParts after a reopen [cap:CMD-DECK-SET-FINANCE-PARTS]', () => {
  expect(roundTrip(players.deck, slides, 'setFinanceParts')).toBeGreaterThan(0)
})
it('A03 replays deck updateLinks after a reopen [cap:CMD-DECK-UPDATE-LINKS]', () => {
  expect(roundTrip(players.deck, slides, 'updateLinks')).toBeGreaterThan(0)
})
it('A03 replays deck removeLink after a reopen [cap:CMD-DECK-REMOVE-LINK]', () => {
  expect(roundTrip(players.deck, slides, 'removeLink')).toBeGreaterThan(0)
})
it('A03 replays deck replyToComment after a reopen [cap:CMD-DECK-REPLY-TO-COMMENT]', () => {
  expect(roundTrip(players.deck, slides, 'replyToComment')).toBeGreaterThan(0)
})
it('A03 replays deck editComment after a reopen [cap:CMD-DECK-EDIT-COMMENT]', () => {
  expect(roundTrip(players.deck, slides, 'editComment')).toBeGreaterThan(0)
})
it('A03 replays deck resolveComment after a reopen [cap:CMD-DECK-RESOLVE-COMMENT]', () => {
  expect(roundTrip(players.deck, slides, 'resolveComment')).toBeGreaterThan(0)
})
it('A03 replays deck deleteComment after a reopen [cap:CMD-DECK-DELETE-COMMENT]', () => {
  expect(roundTrip(players.deck, slides, 'deleteComment')).toBeGreaterThan(0)
})
