import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime, type GroupCommand, type GroupReceipt } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function linked() {
  const source = { schema: 1, revision: 1, instance: 'book', sheet: 'tab', chart: 'sales', binding: 'first', key: 'Key', values: ['Total'] }
  const values: (number | string)[][] = [['Key', 'Total', 'Private'], ['Confidential', 12, 'Other'], ['Second', 9, 'Hidden']]
  const hidden = new Set<number>([2])
  const formats = values.map((row) => row.map(() => 'General'))
  const range = {
    address: 'Same!A1:C3', worksheet: { id: 'tab', name: 'Same', load() {} }, rowIndex: 0, columnIndex: 0,
    rowCount: 3, columnCount: 3, load() {}, getRow: (i: number) => ({ rowHidden: hidden.has(i), load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
    values, get formulas() { return [values[0], ['Confidential', '=6+6', 'Other'], values[2]] },
    get text() { return values.map((row) => row.map(String)) }, numberFormat: formats,
    valueTypes: [['String', 'String', 'String'], ['String', 'Double', 'String'], ['String', 'Double', 'String']],
  }
  const application = { calculationState: 'Done', calculationMode: 'Automatic', load() {} }
  const workbook = {
    getSelectedRange: () => range,
    settings: {
      getItemOrNullObject: (id: string) => ({ isNullObject: id !== 'AgentOffice.first', value: JSON.stringify(source), load() {}, delete() {} }),
      add() {},
    },
    bindings: {
      getItemOrNullObject: (id: string) => ({ isNullObject: id !== 'AgentOffice.first', type: 'Range', getRange: () => range, load() {}, delete() {} }),
      add() {},
    },
  }
  const current = { tenant: 'T', principal: 'reader', revision: 4, instance: 'book', selection: 'first', editor: true, now: 1, connected: true, permitted: true }
  const provider = { expires: 10, current: () => current }
  const host = { runs: 0, onSync() {} }
  const runtime: ExcelRuntime = { run: async (fn) => {
    host.runs++
    return fn({ workbook, application, sync: async () => host.onSync() })
  } }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const open = async () => accepted(await openExcel(office, runtime))
  return { open, source, provider, application, host, current, values, formats, hidden }
}

test('L04 previews visible roles and refreshes or reverts an approved group exactly once [cap:EXCEL-PUBLISH] [cap:EXCEL-REFRESH] [cap:EXCEL-REVERT] [cap:HOST-2205] [cap:HOST-2230]', async () => {
  const f = linked(), pane = await f.open()
  expect(pane).toMatchObject({ groupChoices: ['excel.publish', 'excel.refresh', 'excel.revert'] })
  const targets = [
    { slide: 'a', object: 'sales', kind: 'chart' }, { slide: 'b', object: 'margin', kind: 'chart' }, { slide: 'b', object: 'summary', kind: 'table' },
  ]
  const publish = { tenant: 'T', deck: 'deck', group: 'results', targets, operation: 'excel.publish', request: 'p1', source: f.source, revision: 0 }
  const refresh = { ...publish, operation: 'excel.refresh', request: 'r1', revision: 1 }
  const revert = { ...publish, operation: 'excel.revert', request: 'undo', revision: 2, previous: 'r1' }
  const receipts = new Map<string, { readonly intent: string; readonly receipt: GroupReceipt }>()
  const sent: GroupCommand[] = []
  const destination = { allowed: true, lost: false, revision: 0, values: [0, 0, 0], before: [0, 0, 0], note: 'Independent', paused: false }
  const provider = {
    ...f.provider,
    allows: () => destination.allowed,
    async commit(command: GroupCommand, live: () => boolean) {
      const prior = receipts.get(command.request), intent = JSON.stringify(command)
      if (prior) return prior.intent === intent ? prior.receipt : { refused: 'changed_since' }
      if (command.revision !== destination.revision || !live()) return { refused: 'changed_since' }
      sent.push(command)
      if (command.operation === 'excel.revert') {
        if (command.previous !== 'r1') return { refused: 'changed_since' }
        destination.values = destination.before
        destination.paused = true
      } else {
        const value = command.data.rows[0]?.[1]?.value
        if (typeof value !== 'number') throw new Error('Unexpected payload')
        destination.before = destination.values
        destination.values = command.targets.map(() => value)
      }
      destination.revision++
      const receipt = { tenant: command.tenant, group: command.group, deck: command.deck, request: command.request, revision: destination.revision, paused: destination.paused }
      receipts.set(command.request, { intent, receipt })
      if (destination.lost) throw new Error('Response lost')
      return receipt
    },
  }
  const review = (input: unknown) => pane.reviewGroup(provider, input)
  expect(await review({ ...publish, tenant: 'other' })).toMatchObject({ refused: 'not_allowed' })
  expect(await review({ ...publish, targets: [...targets, targets[0]] })).toMatchObject({ refused: 'invalid' })
  f.application.calculationState = 'Pending'
  expect(await review(publish)).toMatchObject({ refused: 'changed_since' })
  f.application.calculationState = 'Done'
  const initial = accepted(await review(publish))
  expect(initial.preview).toMatchObject({ data: { headers: ['Key', 'Total'], rows: [[{ value: 'Confidential' }, { value: 12 }]], calculation: 'settled' }, targets })
  expect(JSON.stringify(initial.preview)).not.toMatch(/Private|Hidden|Second|Other|6\+6/)
  expect(sent).toEqual([])
  const approved = accepted(initial.approve())
  expect(approved.discover()).toEqual(['excel.publish'])
  const send = () => approved.invoke(publish.operation, publish.request)
  const results = await Promise.all([send(), send()])
  expect(results[0]).toMatchObject({ revision: 1 })
  expect(results[1]).toEqual(results[0])
  expect(sent).toEqual([initial.preview])
  expect(destination.values).toEqual([12, 12, 12])
  const stale = accepted(accepted(await review(refresh)).approve())
  f.values[1] = ['Confidential', 30, 'Other']
  expect(await stale.invoke(refresh.operation, refresh.request)).toMatchObject({ refused: 'changed_since' })
  const revoked = accepted(accepted(await review(refresh)).approve())
  destination.allowed = false
  expect(await revoked.invoke(refresh.operation, refresh.request)).toMatchObject({ refused: 'not_allowed' })
  expect(sent).toHaveLength(1)
  destination.allowed = true
  const execute = async (action: typeof refresh) => accepted(accepted(await review(action)).approve()).invoke(action.operation, action.request)
  destination.lost = true
  expect(await execute(refresh)).toMatchObject({ refused: 'locked' })
  destination.lost = false
  expect(await execute(refresh)).toMatchObject({ revision: 2 })
  expect(destination.values).toEqual([30, 30, 30])
  expect(sent).toHaveLength(2)
  destination.note = 'User edit'
  const undo = accepted(await review(revert))
  expect(undo.preview).not.toHaveProperty('data')
  expect(await accepted(undo.approve()).invoke(revert.operation, revert.request)).toMatchObject({ revision: 3, paused: true })
  expect(destination).toMatchObject({ note: 'User edit', values: [12, 12, 12] })
  expect(sent).toHaveLength(3)
  const invalid = { ...provider, commit: async () => ({ tenant: 'foreign' }) }
  const bad = accepted(await pane.reviewGroup(invalid, refresh))
  expect(await accepted(bad.approve()).invoke(refresh.operation, refresh.request)).toMatchObject({ refused: 'locked' })
})
