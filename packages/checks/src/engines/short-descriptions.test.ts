import { expect, it } from 'vitest'
import { commands } from '../../factory/expanded/commands.ts'

const described = new Map(commands().map(({ id, purpose }) => [id, purpose]))
const lengthOf = (id: string): number => described.get(id)?.length ?? Infinity

it('T20 describes the deck edit addSlide to agents in at most 60 characters [cap:CMD-DECK-ADD-SLIDE]', () => {
  expect(lengthOf('CMD-DECK-ADD-SLIDE')).toBeLessThanOrEqual(60)
})
it('T20 describes the deck edit copyChart to agents in at most 60 characters [cap:CMD-DECK-COPY-CHART]', () => {
  expect(lengthOf('CMD-DECK-COPY-CHART')).toBeLessThanOrEqual(60)
})
it('T20 describes the deck edit cropPicture to agents in at most 60 characters [cap:CMD-DECK-CROP-PICTURE]', () => {
  expect(lengthOf('CMD-DECK-CROP-PICTURE')).toBeLessThanOrEqual(60)
})
it('T20 describes the deck edit deleteComment to agents in at most 60 characters [cap:CMD-DECK-DELETE-COMMENT]', () => {
  expect(lengthOf('CMD-DECK-DELETE-COMMENT')).toBeLessThanOrEqual(60)
})
it('T20 describes the deck edit deleteSlides to agents in at most 40 characters [cap:CMD-DECK-DELETE-SLIDES]', () => {
  expect(lengthOf('CMD-DECK-DELETE-SLIDES')).toBeLessThanOrEqual(40)
})
it('T20 describes the deck edit editComment to agents in at most 40 characters [cap:CMD-DECK-EDIT-COMMENT]', () => {
  expect(lengthOf('CMD-DECK-EDIT-COMMENT')).toBeLessThanOrEqual(40)
})
it('T20 describes the deck edit moveSlides to agents in at most 60 characters [cap:CMD-DECK-MOVE-SLIDES]', () => {
  expect(lengthOf('CMD-DECK-MOVE-SLIDES')).toBeLessThanOrEqual(60)
})
it('T20 describes the deck edit removeLink to agents in at most 30 characters [cap:CMD-DECK-REMOVE-LINK]', () => {
  expect(lengthOf('CMD-DECK-REMOVE-LINK')).toBeLessThanOrEqual(30)
})
it('T20 describes the deck edit removeSeries to agents in at most 50 characters [cap:CMD-DECK-REMOVE-SERIES]', () => {
  expect(lengthOf('CMD-DECK-REMOVE-SERIES')).toBeLessThanOrEqual(50)
})
it('T20 describes the deck edit resolveComment to agents in at most 30 characters [cap:CMD-DECK-RESOLVE-COMMENT]', () => {
  expect(lengthOf('CMD-DECK-RESOLVE-COMMENT')).toBeLessThanOrEqual(30)
})
it('T20 describes the deck edit setChartText to agents in at most 80 characters [cap:CMD-DECK-SET-CHART-TEXT]', () => {
  expect(lengthOf('CMD-DECK-SET-CHART-TEXT')).toBeLessThanOrEqual(80)
})
it('T20 describes the deck edit setNotes to agents in at most 50 characters [cap:CMD-DECK-SET-NOTES]', () => {
  expect(lengthOf('CMD-DECK-SET-NOTES')).toBeLessThanOrEqual(50)
})
it('T20 describes the deck edit setPrintMaster to agents in at most 100 characters [cap:CMD-DECK-SET-PRINT-MASTER]', () => {
  expect(lengthOf('CMD-DECK-SET-PRINT-MASTER')).toBeLessThanOrEqual(100)
})
it('T20 describes the document edit deleteComment to agents in at most 60 characters [cap:CMD-DOCUMENT-DELETE-COMMENT]', () => {
  expect(lengthOf('CMD-DOCUMENT-DELETE-COMMENT')).toBeLessThanOrEqual(60)
})
it('T20 describes the document edit editComment to agents in at most 40 characters [cap:CMD-DOCUMENT-EDIT-COMMENT]', () => {
  expect(lengthOf('CMD-DOCUMENT-EDIT-COMMENT')).toBeLessThanOrEqual(40)
})
it('T20 describes the document edit removeSeries to agents in at most 50 characters [cap:CMD-DOCUMENT-REMOVE-SERIES]', () => {
  expect(lengthOf('CMD-DOCUMENT-REMOVE-SERIES')).toBeLessThanOrEqual(50)
})
it('T20 describes the document edit resolveComment to agents in at most 30 characters [cap:CMD-DOCUMENT-RESOLVE-COMMENT]', () => {
  expect(lengthOf('CMD-DOCUMENT-RESOLVE-COMMENT')).toBeLessThanOrEqual(30)
})
it('T20 describes the document edit setChartText to agents in at most 80 characters [cap:CMD-DOCUMENT-SET-CHART-TEXT]', () => {
  expect(lengthOf('CMD-DOCUMENT-SET-CHART-TEXT')).toBeLessThanOrEqual(80)
})
it('T20 describes the spreadsheet edit addComment to agents in at most 30 characters [cap:CMD-SPREADSHEET-ADD-COMMENT]', () => {
  expect(lengthOf('CMD-SPREADSHEET-ADD-COMMENT')).toBeLessThanOrEqual(30)
})
it('T20 describes the spreadsheet edit citeSource to agents in at most 60 characters [cap:CMD-SPREADSHEET-CITE-SOURCE]', () => {
  expect(lengthOf('CMD-SPREADSHEET-CITE-SOURCE')).toBeLessThanOrEqual(60)
})
it('T20 describes the spreadsheet edit copyChart to agents in at most 60 characters [cap:CMD-SPREADSHEET-COPY-CHART]', () => {
  expect(lengthOf('CMD-SPREADSHEET-COPY-CHART')).toBeLessThanOrEqual(60)
})
it('T20 describes the spreadsheet edit deleteComment to agents in at most 60 characters [cap:CMD-SPREADSHEET-DELETE-COMMENT]', () => {
  expect(lengthOf('CMD-SPREADSHEET-DELETE-COMMENT')).toBeLessThanOrEqual(60)
})
it('T20 describes the spreadsheet edit editComment to agents in at most 40 characters [cap:CMD-SPREADSHEET-EDIT-COMMENT]', () => {
  expect(lengthOf('CMD-SPREADSHEET-EDIT-COMMENT')).toBeLessThanOrEqual(40)
})
it('T20 describes the spreadsheet edit removeSeries to agents in at most 50 characters [cap:CMD-SPREADSHEET-REMOVE-SERIES]', () => {
  expect(lengthOf('CMD-SPREADSHEET-REMOVE-SERIES')).toBeLessThanOrEqual(50)
})
it('T20 describes the spreadsheet edit removeSource to agents in at most 50 characters [cap:CMD-SPREADSHEET-REMOVE-SOURCE]', () => {
  expect(lengthOf('CMD-SPREADSHEET-REMOVE-SOURCE')).toBeLessThanOrEqual(50)
})
it('T20 describes the spreadsheet edit resolveComment to agents in at most 30 characters [cap:CMD-SPREADSHEET-RESOLVE-COMMENT]', () => {
  expect(lengthOf('CMD-SPREADSHEET-RESOLVE-COMMENT')).toBeLessThanOrEqual(30)
})
it('T20 describes the spreadsheet edit setChartText to agents in at most 80 characters [cap:CMD-SPREADSHEET-SET-CHART-TEXT]', () => {
  expect(lengthOf('CMD-SPREADSHEET-SET-CHART-TEXT')).toBeLessThanOrEqual(80)
})
