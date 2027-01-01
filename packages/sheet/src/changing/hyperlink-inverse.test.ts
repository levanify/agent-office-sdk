import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'
import { Steps } from './step.ts'

it('S18 keeps link appearance authority internal and preserves ordinary saved inverses without origin [cap:SH-70]', () => {
  const file = openSheet(calculated(writtenWorkbook({ sheets: { Plan: { A1: 4 } } })))
  done(
    file.request(
      [{ edit: 'protectSheet', sheet: 'Plan', on: true, allowed: ['insertHyperlinks'] }],
      contextOf(),
      atNine,
    ),
  )
  const change = done(
    file.request([{ edit: 'setHyperlink', at: 'Plan!A1', to: 'https://example.com/report' }], contextOf(), atNine),
  )
  const reopened = openSheet(file.save())
  const before = reopened.save()
  const legacy = change.undo.map((item) => ({
    ...item,
    recorded: { steps: Schema.decodeUnknownSync(Steps)(item.recorded).steps },
  }))
  expect(reopened.accept(change.undo, atNine)).toMatchObject({ refusal: { refused: 'invalid' } })
  expect(reopened.accept(legacy, atNine, {}, 'undo')).toMatchObject({ refusal: { refused: 'not_allowed' } })
  expect(reopened.save()).toEqual(before)
  const removed = done(reopened.accept(change.undo, atNine, {}, 'undo', [change.resultsBefore]))
  expect(reopened.reader.sheets[0]?.parts.links).toHaveLength(0)
  const fresh = openSheet(reopened.save())
  done(fresh.accept(removed.undo, atNine, {}, 'undo', [removed.resultsBefore]))
  expect(fresh.reader.sheets[0]?.parts.links).toHaveLength(1)
  done(fresh.request([{ edit: 'protectSheet', sheet: 'Plan', on: false }], contextOf(), atNine))
  done(fresh.accept(legacy, atNine, {}, 'undo', [change.resultsBefore]))
  expect(fresh.reader.sheets[0]?.parts.links).toHaveLength(0)
})
