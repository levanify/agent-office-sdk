import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { expect, it } from 'vitest'
import { asFile, changedFile, TryDeck } from './try-deck.ts'
import { bothOrders } from './two-authors.ts'

const table = 'Slide 1/Totals',
  merge = { edit: 'mergeTableCells', table, cells: 'A1:B2', merge: true },
  split = { ...merge, merge: false }
const gone = 'A place that was deleted'
const says = (cell: string, text: string) => ({ edit: 'addComment', at: `${table}/${cell}`, text })
function setup(...comments: readonly ReturnType<typeof says>[]): TryDeck {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    {
      edit: 'addTable',
      slide: 'Slide 1',
      name: 'Totals',
      position: { x: 50, y: 40, width: 360, height: 150 },
      content: [
        ['West', 'East', 'Total'],
        ['12', '15', '27'],
        ['6', '4', '10'],
      ],
    },
  )
  if (comments.length > 0) file.does(...comments)
  return file
}
function listed(deck: DeckReader, place?: string): readonly { readonly place: string; readonly text: string }[] {
  const found = read(deck, { what: 'comments', role: 'editor', place, after: undefined, limit: 100 })
  if (isRefusal(found)) throw new Error(found.message)
  return (found.comments ?? [])
    .map(({ place: at, text }) => ({ place: at.replace(`${table}/`, ''), text }))
    .toSorted((a, b) => (a.text < b.text ? -1 : 1))
}
const threads = (deck: DeckReader, cell?: string): readonly string[] =>
    listed(deck, cell === undefined ? table : `${table}/${cell}`).map((c) => `${c.place}: ${c.text}`),
  everyThread = (deck: DeckReader): readonly string[] => listed(deck).map((c) => c.place)
const all = [says('A1', '1st'), says('B1', '2nd'), says('B2', '3rd'), says('C3', '4th')],
  own = ['A1: 1st', 'B1: 2nd', 'B2: 3rd', 'C3: 4th'],
  together = ['A1: 1st', 'A1: 2nd', 'A1: 3rd', 'C3: 4th']

it('D09 shows every thread of merged cells on the merged cell and gives each its own cell back [cap:SL-52]', () => {
  const file = setup(...all)
  file.does(merge)
  expect(threads(file.deck)).toEqual(together)
  expect(threads(file.deck, 'A1')).toEqual(together.slice(0, 3))
  expect(threads(file.deck, 'B2')).toEqual(together.slice(0, 3))
  file.does(split)
  expect(threads(file.deck)).toEqual(own)
  expect(threads(file.deck, 'B2')).toEqual(['B2: 3rd'])
})
it('D09 remembers the own cells of threads in a saved and reopened deck, and in the file [cap:SL-52]', () => {
  const file = setup(...all)
  file.does(merge)
  for (const again of [
    new TryDeck(file.save()),
    new TryDeck(saveSnapshot(readDeck(asFile(file.deck), 'again').deck)),
  ]) {
    expect(threads(again.deck)).toEqual(together)
    again.does(split)
    expect(threads(again.deck)).toEqual(own)
  }
})
it('D09 follows undo and redo of a merge and of a split [cap:SL-52]', () => {
  const file = setup(...all),
    merged = file.does(merge)
  file.shared.takeBack(merged)
  expect(threads(file.deck)).toEqual(own)
  file.shared.replay(merged)
  expect(threads(file.deck)).toEqual(together)
  const parted = file.does(split)
  expect(threads(file.deck)).toEqual(own)
  file.shared.takeBack(parted)
  expect(threads(file.deck)).toEqual(together)
})
it('D09 gives a thread its cell back when the merged text was changed before the split [cap:SL-52]', () => {
  const file = setup(...all)
  file.does(merge, { edit: 'setTableCells', table, cells: 'A1', content: [['All new']] }, split)
  expect(threads(file.deck)).toEqual(own)
})
it.each([
  ['row', { edit: 'deleteTableRows', table, rows: [2] }, ['A1', 'A1', 'A1', 'C2']],
  ['column', { edit: 'deleteTableColumns', table, columns: [2] }, ['A1', 'A1', 'A1', 'B3']],
] as const)(
  'D09 keeps a thread on the merged cell when the covered %s that it came from is deleted, and undo brings it back [cap:SL-52]',
  (_, deletion, left) => {
    const file = setup(...all)
    file.does(merge)
    const deleted = file.does(deletion)
    expect(everyThread(file.deck)).toEqual(left)
    file.shared.takeBack(deleted)
    expect(threads(file.deck)).toEqual(together)
    file.does(split)
    expect(threads(file.deck)).toEqual(own)
  },
)
it('D09 keeps the threads of a merged cell when its first row or column is deleted [cap:SL-52]', () => {
  for (const deletion of [
    { edit: 'deleteTableRows', table, rows: [1] },
    { edit: 'deleteTableColumns', table, columns: [1] },
  ]) {
    const file = setup(...all)
    file.does(merge, deletion)
    expect(everyThread(file.deck)).not.toContain(gone)
    expect(everyThread(file.deck).slice(0, 3)).toEqual(['A1', 'A1', 'A1'])
  }
})
it('D09 keeps a comment of one person on a cell that another person merges at the same time [cap:SL-52]', () => {
  const both = bothOrders(setup().save(), [merge], [says('B2', '3rd')])
  if (isRefusal(both)) throw new Error(both.message)
  expect(both.same).toBe(true)
  for (const deck of both.ended) {
    if (isRefusal(deck)) throw new Error(deck.message)
    expect(threads(deck)).toEqual(['A1: 3rd'])
  }
})
it('D09 shows threads on a cell that was merged in PowerPoint [cap:SL-52]', () => {
  const bytes = changedFile(asFile(setup(says('B1', '2nd')).deck), (path, text) => {
    if (!/^ppt\/slides\/[^/]+\.xml$/.test(path)) return text
    let cell = 0
    return text.replace(/<a:tc>/g, () => ['<a:tc gridSpan="2">', '<a:tc hMerge="1">'][cell++] ?? '<a:tc>')
  })
  expect(threads(readDeck(bytes, 'again').deck)).toEqual(['A1: 2nd'])
})
it('D09 finds quoted words of a covered cell in the merged cell and afterwards in their own [cap:SL-52]', () => {
  const file = setup(says('B1 "East"', 'Which?'))
  file.does(merge)
  expect(threads(file.deck, 'A1')).toEqual(['A1 "East": Which?'])
  file.does(split)
  expect(threads(file.deck, 'B1')).toEqual(['B1 "East": Which?'])
})
