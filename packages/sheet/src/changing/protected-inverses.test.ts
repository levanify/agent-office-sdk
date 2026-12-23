import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { atNine, calculated, contextOf, done, openSheet, shown } from './on-the-rich-workbook.ts'

const open = () => openSheet(calculated(writtenWorkbook({ sheets: { Plan: { A1: 1, B1: 2 } } })))
const guard = { edit: 'protectSheet', sheet: 'Plan', on: true }
const owner = () => contextOf('u_2', 'b')

it('S18 checks both restored cells before accepting a saved inverse under new protection [cap:SH-70]', () => {
  const file = open()
  const change = done(file.request([{ edit: 'setCells', at: 'Plan!A1', values: [[5, 7]] }], contextOf(), atNine))
  done(file.request([{ ...guard, editable: 'Plan!A1' }], owner(), atNine))
  const reopened = openSheet(file.save())
  const before = reopened.save()
  expect(reopened.accept(change.undo, atNine, {}, 'undo', [change.resultsBefore])).toMatchObject({
    refusal: { refused: 'not_allowed' },
  })
  expect(reopened.save()).toEqual(before)
  expect(shown(reopened, 'Plan!A1 Plan!B1')).toEqual([5, 7])
})
it('S18 refuses to restore an earlier unlocked flag using a visual formatting exception [cap:SH-70]', () => {
  const file = open()
  done(file.request([{ edit: 'setStyle', range: 'Plan!B1', locked: false }], contextOf(), atNine))
  const change = done(file.request([{ edit: 'setStyle', range: 'Plan!B1', locked: true }], contextOf(), atNine))
  done(file.request([{ ...guard, allowed: ['formatCells'] }], owner(), atNine))
  const reopened = openSheet(file.save())
  const before = reopened.save()
  expect(reopened.accept(change.undo, atNine, {}, 'undo')).toMatchObject({ refusal: { refused: 'not_allowed' } })
  expect(reopened.save()).toEqual(before)
})
it('S18 refuses an old protection inverse after another policy replaces the original [cap:SH-70]', () => {
  const file = open()
  const policy = done(file.request([guard], contextOf(), atNine))
  done(
    file.request(
      [
        { ...guard, on: false },
        { ...guard, allowed: ['formatRows'] },
      ],
      owner(),
      atNine,
    ),
  )
  const reopened = openSheet(file.save())
  const before = reopened.save()
  expect(reopened.accept(policy.undo, atNine, {}, 'undo')).toMatchObject({ refusal: { refused: 'not_allowed' } })
  expect(reopened.save()).toEqual(before)
})
it('S18 replays saved protection, permitted value edits and visual edits in both directions [cap:SH-70]', () => {
  const file = open(),
    initial = file.save()
  const policy = done(file.request([{ ...guard, editable: 'Plan!A1', allowed: ['formatCells'] }], owner(), atNine))
  const change = done(
    file.request(
      [
        { edit: 'setCells', at: 'Plan!A1', values: [[12]] },
        { edit: 'setStyle', range: 'Plan!B1', numberFormat: '0.00' },
      ],
      contextOf(),
      atNine,
    ),
  )
  const reopened = openSheet(file.save())
  const undone = done(reopened.accept(change.undo, atNine, {}, 'undo', [change.resultsBefore]))
  expect(shown(reopened, 'Plan!A1 Plan!B1')).toEqual([1, 2])
  const removed = done(reopened.accept(policy.undo, atNine, {}, 'undo', [policy.resultsBefore]))
  expect(reopened.reader.sheets[0]?.parts.protection).toBeNull()
  done(reopened.accept(removed.undo, atNine, {}, 'undo', [removed.resultsBefore]))
  done(reopened.accept(undone.undo, atNine, {}, 'undo', [undone.resultsBefore]))
  expect(shown(reopened, 'Plan!A1 Plan!B1')).toEqual([12, 2])
  const replayed = openSheet(initial)
  replayed.replay(policy)
  replayed.replay(change)
  expect(shown(replayed, 'Plan!A1 Plan!B1')).toEqual([12, 2])
  expect(replayed.reader.sheets[0]?.parts.protection).toEqual(reopened.reader.sheets[0]?.parts.protection)
})
