import { Schema } from 'effect'
import { isRefusal, OpenArtifact, Recorded, type RawEdit } from '@office/core'
import { shelfContext } from '@office/draw'
import { sheet } from '@office/sheet'
import { expect, it } from 'vitest'

const said = (answer: object): string => ('refusal' in answer ? JSON.stringify(answer.refusal) : 'done')

it('A03 replays a chart move onto its own tab after a reopen and takes it back [cap:CMD-SPREADSHEET-MOVE-CHART-TO-SHEET]', () => {
  const file = new OpenArtifact(sheet, sheet.empty('Sales')),
    context = shelfContext(),
    edit = (change: RawEdit) => file.request([change], context, undefined)
  const chart = { edit: 'addChart', kind: 'line', on: 'Sheet1!E2', name: 'Trend', data: { range: 'Sheet1!A1:B3' } }
  const values = [
    ['Month', 'Net'],
    ['May', 14],
    ['June', 18],
  ]
  expect(said(edit({ edit: 'setCells', at: 'Sheet1!A1', values }))).toBe('done')
  expect(said(edit(chart))).toBe('done')
  const before = file.save(),
    moved = edit({ edit: 'moveChartToSheet', chart: 'Sheet1!Trend', name: 'Dashboard', position: 1 })
  expect(said(moved)).toBe('done')
  const kept = Schema.decodeUnknownSync(Recorded)(JSON.parse(JSON.stringify(moved))),
    copy = new OpenArtifact(sheet, before)
  copy.replay(kept)
  expect(copy.save()).toEqual(file.save())
  const reopened = new OpenArtifact(sheet, copy.save())
  reopened.takeBack(kept)
  expect(isRefusal(reopened.save())).toBe(false)
  expect(new OpenArtifact(sheet, reopened.save()).save()).not.toEqual(file.save())
  reopened.replay(kept)
  expect(reopened.save()).toEqual(file.save())
})
