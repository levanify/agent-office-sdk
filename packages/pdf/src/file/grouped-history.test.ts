import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { insertPage, openPdfSource, setPdfLink, setTextBox } from '../public.ts'
import { plan } from './positioned-text.cases.ts'

function done<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw Error(item.message)
  return item
}
const context = { ...shelfContext(), baseRevision: 0 }
const story = { revision: 0, page: 1, text: 'Alpha', size: 10, box: { x: 12, y: 10, width: 30, height: 22 } }
const link = {
  revision: 0,
  page: 2,
  region: { left: 20, bottom: 30, right: 50, top: 60 },
  destination: { kind: 'page', page: 1 },
} as const
const insert = { after: '3 0 R', size: { width: 612, height: 792 }, rotation: 0 } as const

function withStory() {
  const source = done(openPdfSource(plan()))
  const write = done(setTextBox.prepare(source, story, context))
  const undo = done(write.run(source))
  return {
    source,
    restoreStory: () => {
      const reverse = done(setTextBox.confirm(source, undo.recorded))
      const redo = done(reverse.run(source))
      const again = done(openPdfSource(source.copy()))
      expect(again.reader.textBoxes()).toEqual([])
      const retry = done(setTextBox.confirm(again, redo.recorded))
      done(retry.run(again))
      expect(again.reader.textBoxes().map((item) => item.text)).toEqual(['Alpha'])
      return again
    },
  }
}
it('L09 restores the same inserted PDF page reference after undo, restart and a new story stream [cap:PD-13]', () => {
  const { source, restoreStory } = withStory()
  const add = done(insertPage.prepare(source, insert, context))
  const undo = done(add.run(source))
  expect(done(source.reader.navigate({ page: 2, zoom: 1 })).id).toBe('7 0 R')
  const reverse = done(insertPage.confirm(source, undo.recorded))
  const redo = done(reverse.run(source))
  const again = restoreStory()
  const replay = insertPage.confirm(again, redo.recorded)
  expect(isRefusal(replay)).toBe(false)
  done(done(replay).run(again))
  const fresh = done(openPdfSource(again.copy())).reader
  expect(fresh.textBoxes().map((box) => box.text)).toEqual(['Alpha'])
  expect([1, 2, 3].map((page) => done(fresh.navigate({ page, zoom: 1 })).id)).toEqual(['3 0 R', '7 0 R', '4 0 R'])
  expect(insertPage.confirm(again, redo.recorded)).toHaveProperty('refused')
})
it('L09 restores a PDF link annotation at its original reference after grouped text replay [cap:PD-13]', () => {
  const { source, restoreStory } = withStory()
  const add = done(setPdfLink.prepare(source, link, context))
  const undo = done(add.run(source))
  const initial = source.reader.pdfLinks()
  expect(initial[0]?.id).toBe('l_7g0R')
  const reverse = done(setPdfLink.confirm(source, undo.recorded))
  const redo = done(reverse.run(source))
  const again = restoreStory()
  const replay = setPdfLink.confirm(again, redo.recorded)
  expect(isRefusal(replay)).toBe(false)
  done(done(replay).run(again))
  const fresh = done(openPdfSource(again.copy())).reader
  expect(fresh.textBoxes().map((box) => box.text)).toEqual(['Alpha'])
  expect(fresh.pdfLinks()).toEqual(initial)
  expect(setPdfLink.confirm(again, redo.recorded)).toHaveProperty('refused')
})
