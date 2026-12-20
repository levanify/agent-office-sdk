import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { documents } from '@office/doc'
import { loadFonts, shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'

function success<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('U01 W07 originates a proposal in the local SDK, reviews a DOCX import and rolls back an invalid batch', async () => {
  const host = { context: shelfContext }, session = documents.create('Brief', host)
  const changes: string[] = [], stop = session.onChange(({ kind }) => { changes.push(kind) })
  success(session.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'First draft' }] }]))
  const prior = success(session.save())
  success(session.edit([{ edit: 'setText', at: 'paragraph 1', part: { find: 'First' }, tracked: true, text: 'Final' }]))
  expect(success(session.compare(prior)).differences.length).toBeGreaterThan(0)
  expect(success(session.read()).text).toMatchObject([{ text: 'Final draft' }])
  const bytes = success(session.exportOffice()).bytes, copy = success(documents.importOffice(bytes, 'Brief.docx', host))
  success(copy.edit([{ edit: 'reviewChanges', changes: 'all', accept: false }]))
  expect(success(copy.read()).text).toMatchObject([{ text: 'First draft' }])
  expect(success(copy.read({ what: 'object' })).objects).toEqual(success(copy.read()).text)
  expect(session.edit([{ edit: 'setText', at: 'paragraph 1', text: 'Wrong' }, { edit: 'setText', at: 'paragraph 999', text: 'Gone' }])).toHaveProperty('refused')
  expect(session.revision).toBe(2)
  expect(success(session.read()).text).toMatchObject([{ text: 'Final draft' }])
  success(session.undo())
  expect(success(session.read()).text).toEqual(success(documents.open(prior, host).read()).text)
  success(session.redo())
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  expect(success(session.pages(fonts)).page(0)).toBeDefined()
  stop()
  session.dispose()
  copy.dispose()
  expect(changes).toEqual(['edit', 'edit', 'undo', 'redo'])
  expect(session.exportOffice()).toHaveProperty('refused', 'deleted')
})
it('U01 D01 H03 authors a slide and chart as a batch, renders and imports PPTX, and undoes the whole batch', async () => {
  const host = { context: shelfContext }, session = decks.create('Results', host), changes: string[] = []
  session.onChange(({ kind }) => { changes.push(kind) })
  const empty = success(session.save())
  success(session.edit([{ edit: 'addSlide', layout: 'Title Only', title: 'Results', where: 'end' }, {
    edit: 'addChart', name: 'Markets', kind: 'bubble', on: 'Slide 1', data: { points: [{ name: 'A', x: [1, 2], y: [4, 5], size: [18, 22] }] },
  }]))
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  expect(success(session.pages(fonts)).count).toBe(1)
  const bytes = success(session.exportOffice()).bytes, copy = success(decks.importOffice(bytes, 'Results.pptx', host))
  expect(JSON.stringify(success(copy.read({ place: 'Slide 1' })))).toContain('Markets')
  expect(success(copy.read({ what: 'object', place: 'Slide 1' })).objects).toEqual(success(copy.read({ place: 'Slide 1' })).text)
  expect(success(copy.pages(fonts, 'Slide 1')).page(0)).toBeDefined()
  success(session.undo())
  expect(success(session.compare(empty)).differences).toEqual([])
  success(session.redo())
  expect(success(session.pages(fonts)).count).toBe(1)
  session.dispose()
  session.dispose()
  copy.dispose()
  expect(changes).toEqual(['edit', 'undo', 'redo', 'disposed'])
  expect(session.read()).toHaveProperty('refused', 'deleted')
})

it('U01 D12 saves and reloads timed transitions and undoes slide settings', () => {
  const host = { context: shelfContext }, show = decks.create('Timed', host)
  success(show.edit([{ edit: 'addSlide', layout: 'Title Only', title: 'Results', where: 'end' }]))
  success(show.edit([{ edit: 'setSlide', slide: 'Slide 1', advanceMs: 2500, transition: 'push', transitionSpeed: 'slow' }]))
  const copy = success(decks.importOffice(success(show.exportOffice()).bytes, 'Timed.pptx', host))
  expect(JSON.stringify(success(copy.read({ what: 'outline' })))).toContain('advance after 2500 ms, slow push')
  success(show.undo())
  expect(JSON.stringify(success(show.read({ what: 'outline' })))).not.toContain('advance after')
  success(show.redo())
  expect(JSON.stringify(success(show.read({ what: 'outline' })))).toContain('advance after 2500 ms, slow push')
  copy.dispose()
  show.dispose()
})
