import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

async function reviewed() {
  const source = { instance: 'original', chart: 'sales', binding: 'lines', key: 'SKU', values: ['Total'] }
  const saved = { ...source, schema: 1, revision: 1, sheet: 'sheet' }
  const competing = JSON.stringify({ ...saved, chart: 'other' })
  const key = 'AgentOffice.lines', settings = new Map([[key, JSON.stringify(saved)]]), bindings = new Set([key])
  const rows = [['SKU', 'Total'], ['AA', 42]]
  const state = { change: '', removals: 0 }
  const range = {
    address: 'Sales!A1:B2', rowCount: 2, columnCount: 2, rowIndex: 0, columnIndex: 0,
    worksheet: { id: 'sheet', name: 'Sales', load() {} },
    values: rows, formulas: rows, text: rows.map((row) => row.map(String)),
    valueTypes: [['String', 'String'], ['String', 'Double']], numberFormat: rows.map(() => ['General', 'General']),
    load(fields: string) {
      if (state.change !== '' && fields.split(',').includes(state.change)) {
        settings.set(key, competing)
        state.change = ''
      }
    },
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const workbook = {
    getSelectedRange: () => range,
    bindings: {
      getItemOrNullObject: (id: string) => ({
        isNullObject: !bindings.has(id), type: 'Range', getRange: () => range, load() {},
        delete() { state.removals++; bindings.delete(id) },
      }),
      add() { throw new Error('No new binding') },
    },
    settings: {
      getItemOrNullObject: (id: string) => ({
        isNullObject: !settings.has(id), value: settings.get(id), load() {},
        delete() {
          if (state.change === 'retain') return
          settings.delete(id)
          if (state.change === 'replace') {
            settings.set(id, competing)
            bindings.add(id)
          }
        },
      }),
      add() { throw new Error('No new setting') },
    },
  }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const application = { calculationMode: 'Automatic', calculationState: 'Done', load() {} }
  const runtime: ExcelRuntime = { run: async (fn) => fn({ workbook, application, sync: async () => {} }) }
  const open = async () => accepted(await openExcel(office, runtime))
  const pane = await open(), preview = accepted(await pane.read())
  const provider = { expires: 10, current: () => ({
    tenant: 'org', principal: 'owner', selection: 'cells', instance: 'original', revision: 1, now: 2, connected: true, permitted: true, editor: true,
  }) }
  const approved = accepted(pane.approveEdit(preview, provider, { operation: 'excel.detach', request: 'one', definition: saved }))
  return { open, pane, preview, source, state, saved, provider, detach: () => approved.invoke('excel.detach', 'one') }
}

test('L02 rejects mappings changed during the bounds or contents batch on reopen and bind retry [cap:XL02]', async () => {
  for (const read of ['reopen', 'retry']) {
    for (const field of ['address', 'values']) {
      const f = await reviewed()
      f.state.change = field
      const result = read === 'reopen' ? await f.pane.reopen('original', 'lines') : await f.pane.bind(f.preview, f.source)
      expect(result).toMatchObject({ refused: 'changed_since' })
      expect(JSON.stringify(result)).not.toContain('AA')
      expect(await (await f.open()).reopen('original', 'lines')).toMatchObject({ definition: { chart: 'other' } })
    }
  }
})

test('L01 leaves a replacement mapping intact when ownership changes during detach [cap:XL02] [cap:EXCEL-DETACH]', async () => {
  for (const field of ['address', 'values']) {
    const f = await reviewed()
    f.state.change = field
    const result = await f.detach()
    expect(result).toMatchObject({ refused: 'changed_since' })
    expect(await f.detach()).toEqual(result)
    expect(f.state.removals).toBe(0)
    expect(await (await f.open()).reopen('original', 'lines')).toMatchObject({ definition: { chart: 'other' } })
  }
})

test('L01 withholds an inverse when a detach leaves or replaces a setting [cap:XL02] [cap:EXCEL-DETACH]', async () => {
  for (const event of ['retain', 'replace']) {
    const f = await reviewed()
    f.state.change = event
    const result = await f.detach()
    expect(result).toMatchObject({ refused: 'changed_since' })
    expect(await f.detach()).toEqual(result)
    expect(f.state.removals).toBe(1)
    const current = await (await f.open()).reopen('original', 'lines')
    expect(current).toMatchObject(event === 'retain' ? { refused: 'deleted' } : { definition: { chart: 'other' } })
  }
})

test('L02 retires the comparison grant when a settled workbook changes mapping mid-read [cap:EXCEL-RECONCILE]', async () => {
  for (const field of ['address', 'values']) {
    const f = await reviewed()
    const lease = accepted(f.pane.approveReconcile(f.provider, f.saved))
    f.state.change = field
    const result = await lease.invoke('excel.reconcile')
    expect(result).toMatchObject({ refused: 'changed_since' })
    expect(JSON.stringify([result, lease.activity()])).not.toMatch(/AA|other|sales/)
    expect(lease.discover()).toEqual([])
    expect(await (await f.open()).reopen('original', 'lines')).toMatchObject({ definition: { chart: 'other' } })
  }
})

test('L04 blocks group preview and delivery on mid-read mapping changes with equal cells [cap:EXCEL-PUBLISH] [cap:EXCEL-REFRESH]', async () => {
  for (const operation of ['excel.publish', 'excel.refresh']) {
    for (const stage of ['preview', 'commit']) {
      const f = await reviewed()
      let calls = 0
      const provider = {
        ...f.provider, current: () => ({ ...f.provider.current(), selection: 'lines' }),
        allows: () => true,
        async commit() {
          calls++
          return { tenant: 'org', deck: 'deck', group: 'report', request: 'one', revision: operation === 'excel.publish' ? 1 : 2, paused: false }
        },
      }
      const intent = {
        operation, tenant: 'org', deck: 'deck', group: 'report', request: 'one', revision: operation === 'excel.publish' ? 0 : 1,
        source: f.saved, targets: [{ slide: 'one', object: 'sales', kind: 'chart' }],
      }
      if (stage === 'preview') {
        f.state.change = 'address'
        const result = await f.pane.reviewGroup(provider, intent)
        expect(result).toMatchObject({ refused: 'changed_since' })
        expect(JSON.stringify(result)).not.toContain('AA')
      } else {
        const grant = accepted(accepted(await f.pane.reviewGroup(provider, intent)).approve())
        f.state.change = 'values'
        const result = await grant.invoke(operation, 'one')
        expect(result).toMatchObject({ refused: 'changed_since' })
        expect(await grant.invoke(operation, 'one')).toEqual(result)
      }
      expect(calls).toBe(0)
      expect(await (await f.open()).reopen('original', 'lines')).toMatchObject({ definition: { chart: 'other' } })
    }
  }
})
