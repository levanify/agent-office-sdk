import { expect, it } from 'vitest'
import { valueAt } from '@office/deck'
import { filled, TryDeck, reopened } from './try-deck.ts'

const table = 'Slide 2/Table 2'
const from = { artifact: 'a_1', range: "'Cost plan'!$Z$7:$AB$9", sourceRevision: 2 }
const map = { edit: 'setTableCells', table, cells: 'all', source: from }
const start = () =>
  new TryDeck(filled().save(), { names: 'm', linked: { number: 45, shown: '45.0', mark: 'q/r_1|one' } })
it('L01 maps a quoted spreadsheet range across column Z without losing table anchors [cap:SL-33] [cap:CMD-DECK-SET-TABLE-CELLS]', () => {
  const file = start()
  const before = file.names(2)
  expect(file.tries(map)).toHaveProperty('edits')
  const opened = reopened(file.deck)
  expect(file.names(2)).toEqual(before)
  expect(valueAt(opened, table)?.shown).toEqual(Array.from({ length: 3 }, () => ['45.0', '45.0', '45.0']))
  const links = opened.margin.links.map((l) => [opened.addressOf(l.at), l.address])
  expect(links).toContainEqual([table + '/A1/link 1', "'Cost plan'!Z7"])
  expect(links).toContainEqual([table + '/B2/link 1', "'Cost plan'!AA8"])
  expect(links).toContainEqual([table + '/C3/link 1', "'Cost plan'!AB9"])
})
it('L01 rejects partial and stale table mappings before changing a cell [cap:SL-33]', () => {
  const file = start()
  const before = file.save()
  const wrongSize = file.tries({ ...map, source: { ...from, range: 'Sheet1!A1:B2' } })
  expect(wrongSize).toHaveProperty('refused', 'invalid')
  expect(wrongSize).toHaveProperty('message', expect.stringContaining('3 rows and 3 columns'))
  for (const range of ['A1:C3', 'Sheet1!A1:XFD1048576', 'Sheet1!XFD1:XFF3', 'Sheet1!B2:D2']) {
    expect(file.tries({ ...map, source: { ...from, range } })).toHaveProperty('refused', 'invalid')
  }
  expect(file.tries({ ...map, source: { ...from, sourceRevision: 1 } })).toHaveProperty('refused', 'invalid')
  expect(file.tries({ ...map, content: [['overlap']] })).toHaveProperty('refused', 'invalid')
  expect(new TryDeck(before).tries(map)).toHaveProperty('refused', 'invalid')
  expect(file.save()).toEqual(before)
  file.does({ edit: 'mergeTableCells', table, cells: 'A1:B1', merge: true })
  const merged = file.save()
  expect(file.tries(map)).toHaveProperty('refused', 'invalid')
  expect(file.save()).toEqual(merged)
})
