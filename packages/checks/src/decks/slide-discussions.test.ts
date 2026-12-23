import { isRefusal, type Role } from '@office/core'
import { read, readDeck, type DeckReader } from '@office/deck'
import { expect, it } from 'vitest'
import { asFile, TryDeck } from './try-deck.ts'

function threads(deck: DeckReader, place?: string, role: Role = 'editor') {
  const found = read(deck, { what: 'comments', role, place, after: undefined, limit: 100 })
  return isRefusal(found) ? found.refused : (found.comments ?? []).map((c) => [c.place, c.text])
}
const position = (x: number) => ({ x, y: 300, width: 100, height: 60 })
function setup() {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Revenue grew and Revenue held' })
  file.does(
    { edit: 'addShape', slide: 'Slide 1', kind: 'rect', name: 'One', position: position(60) },
    { edit: 'addShape', slide: 'Slide 1', kind: 'rect', name: 'Two', position: position(260) },
    { edit: 'addShape', slide: 'Slide 1', kind: 'rect', name: 'Three', position: position(460) },
  )
  return file
}
function idOf(file: TryDeck, text: string) {
  const id = file.deck.margin.comments.find((c) => c.text === text)?.id
  if (id === undefined) throw new Error(`No comment says ${text}`)
  return id
}
it('D07 keeps a thread and its replies on a shape that is grouped, regrouped, renamed and moved with its slide [cap:SL-52]', () => {
  const file = setup()
  file.does({ edit: 'addComment', at: 'Slide 1/One', text: 'Bigger?' })
  const id = idOf(file, 'Bigger?')
  file.does({ edit: 'groupShapes', group: true, shapes: ['Slide 1/One', 'Slide 1/Two'] })
  file.does({ edit: 'replyToComment', comment: id, text: 'Yes' })
  const [group] = file.shapes(1).filter((s) => s.kind === 'group')
  file.does({ edit: 'groupShapes', group: false, shapes: [`Slide 1/${group?.id ?? ''}`] })
  file.does({ edit: 'groupShapes', group: true, shapes: ['Slide 1/One', 'Slide 1/Three'] })
  file.does({ edit: 'setPosition', shapes: ['Slide 1/One'], x: 90 })
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'start' })
  file.does({ edit: 'replyToComment', comment: id, text: 'Done' })
  const expected = [
    ['Slide 2/One', 'Bigger?'],
    ['Slide 2/One', 'Yes'],
    ['Slide 2/One', 'Done'],
  ]
  expect(threads(file.deck)).toEqual(expected)
  expect(threads(readDeck(asFile(file.deck)).deck, 'Slide 2/One')).toEqual(expected)
  expect(threads(file.deck, 'Slide 2/Two')).toEqual([])
})
it('D07 keeps the thread of a deleted shape as a deleted place, away from a new shape of that name, until undo [cap:SL-52]', () => {
  const file = setup()
  file.does({ edit: 'addComment', at: 'Slide 1/One', text: 'Bigger?' })
  const gone = file.does({ edit: 'deleteShapes', shapes: ['Slide 1/One'] })
  const again = file.does({ edit: 'addShape', slide: 'Slide 1', kind: 'rect', name: 'One', position: position(60) })
  file.does({ edit: 'replyToComment', comment: idOf(file, 'Bigger?'), text: 'It went' })
  const place = 'A place that was deleted'
  expect(threads(file.deck)).toEqual([
    [place, 'Bigger?'],
    [place, 'It went'],
  ])
  expect(threads(file.deck, 'Slide 1/One')).toEqual([])
  file.shared.takeBack(again)
  file.shared.takeBack(gone)
  expect(threads(file.deck, 'Slide 1/One')).toEqual([
    ['Slide 1/One', 'Bigger?'],
    ['Slide 1/One', 'It went'],
  ])
})
it('D09 moves a thread to the cell that stays when cells are merged, and back on undo [cap:SL-52]', () => {
  const file = setup()
  const content = [
    ['Year', 'Revenue', 'Cost'],
    ['2026', '120', '80'],
  ]
  file.does({ edit: 'addTable', slide: 'Slide 1', position: { x: 60, y: 140, width: 600 }, content })
  const table = file.names(1).at(-1) ?? ''
  file.does({ edit: 'addComment', at: `Slide 1/${table}/B1`, text: 'Net?' })
  file.does({ edit: 'addComment', at: `Slide 1/${table}/C2`, text: 'High' })
  const merged = file.does({ edit: 'mergeTableCells', table: `Slide 1/${table}`, cells: 'A1:B1', merge: true })
  const after = [
    [`Slide 1/${table}/A1`, 'Net?'],
    [`Slide 1/${table}/C2`, 'High'],
  ]
  expect(threads(file.deck)).toEqual(after)
  expect(threads(file.deck, `Slide 1/${table}/A1`)).toEqual([after[0]])
  expect(threads(readDeck(asFile(file.deck)).deck)).toEqual(after)
  file.shared.takeBack(merged)
  expect(threads(file.deck)[0]).toEqual([`Slide 1/${table}/B1`, 'Net?'])
  file.shared.replay(merged)
  file.does({ edit: 'mergeTableCells', table: `Slide 1/${table}`, cells: 'A1:B1', merge: false })
  expect(threads(file.deck)).toEqual([[`Slide 1/${table}/B1`, 'Net?'], after[1]])
  file.does({ edit: 'deleteTableRows', table: `Slide 1/${table}`, rows: [2] })
  expect(threads(file.deck)[1]).toEqual(['A place that was deleted', 'High'])
})
it('D07 anchors a thread to quoted words, keeps it on the shape while they are gone and refuses words that are not there [cap:SL-52]', () => {
  const file = setup()
  const title = 'Slide 1/Title 1'
  file.does({ edit: 'addComment', at: `${title} "Revenue"`, text: 'Net?' })
  file.does({ edit: 'addComment', at: `${title} "Revenue" 2`, text: 'Still?' })
  const both = [
    [`${title} "Revenue"`, 'Net?'],
    [`${title} "Revenue" 2`, 'Still?'],
  ]
  expect(threads(file.deck, title)).toEqual(both)
  expect(threads(file.deck, `${title} "Revenue" 2`)).toEqual([both[1]])
  const before = file.save()
  for (const at of [
    `${title} "Profit"`,
    `${title} "Revenue" 3`,
    `${title} ""`,
    'Slide 1 "Revenue"',
    'Slide 1/One "Revenue"',
  ])
    expect([at, isRefusal(file.tries({ edit: 'addComment', at, text: 'No' }))]).toEqual([at, true])
  expect(isRefusal(file.tries({ edit: 'setText', at: `${title} "Revenue"`, text: 'No' }))).toBe(true)
  expect(file.save()).toEqual(before)
  file.does({ edit: 'setText', at: title, part: { from: 0, to: 0 }, text: 'Net ' })
  expect(threads(readDeck(asFile(file.deck)).deck)).toEqual(both)
  const changed = file.does({ edit: 'setText', at: title, text: 'Profit grew and Revenue held' })
  expect(threads(file.deck)).toEqual([both[0], [title, 'Still?']])
  file.shared.takeBack(changed)
  expect(threads(file.deck)).toEqual(both)
  expect(threads(file.deck, undefined, 'viewer')).toEqual([])
})
