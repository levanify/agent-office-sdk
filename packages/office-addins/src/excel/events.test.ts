import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function session() {
  const listeners = new Map<string, Set<() => Promise<void>>>()
  const values = new Map<string, number>()
  const current = { tenant: 'T', principal: 'reader', revision: 1, instance: 'book', selection: 'cells', now: 1, connected: true, permitted: true }
  const provider = { expires: 10, current: () => current }
  const source = (binding: string) => ({ schema: 1, revision: 1, instance: 'book', sheet: 'tab', chart: binding, binding, key: 'Key', values: ['Total'] })
  const host = { reads: 0, removed: 0, fail: false, enabled: true, onSync: async () => {}, afterRead: async () => {} }
  const runtime: ExcelRuntime = {
    async run(perform) {
      const token = {}
      const request = { reading: false }
      const workbook = {
        getSelectedRange() { throw new Error('Unexpected selection read') },
        settings: {
          getItemOrNullObject: (key: string) => ({ isNullObject: false, value: JSON.stringify(source(key.slice(12))), load() {}, delete() {} }),
          add() {},
        },
        bindings: {
          getItemOrNullObject(id: string) {
            return {
              isNullObject: false, type: 'Range', load() {}, delete() {},
              onDataChanged: {
                add(handler: () => Promise<void>) {
                  const group = listeners.get(id) ?? new Set<() => Promise<void>>()
                  listeners.set(id, group)
                  group.add(handler)
                  return { context: token, remove() {
                    if (!resuming.has(token)) throw new Error('Wrong request')
                    host.removed++
                    if (host.fail) throw new Error('Private cells')
                    group.delete(handler)
                  } }
                },
              },
              getRange() {
                request.reading = true
                host.reads++
                const valuesAtRead = [['Key', 'Total'], ['Private', values.get(id) ?? 2]]
                return {
                  address: 'Private!A1:B2', worksheet: { id: 'tab', name: 'Private', load() {} }, rowIndex: 0, columnIndex: 0,
                  rowCount: 2, columnCount: 2, load() {}, getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
                  values: valuesAtRead, formulas: valuesAtRead, text: valuesAtRead.map((row) => row.map(String)),
                  valueTypes: [['String', 'String'], ['String', 'Double']], numberFormat: valuesAtRead.map((row) => row.map(() => 'General')),
                }
              },
            }
          },
          add() {},
        },
      }
      const result = await perform({ workbook, application: { calculationState: 'Done', calculationMode: 'Automatic', load() {} },
        runtime: { load() {}, enableEvents: host.enabled }, sync: host.onSync })
      if (request.reading) await host.afterRead()
      return result
    },
    async resume(token, remove) {
      resuming.add(token)
      await remove({ sync: async () => {} })
      resuming.delete(token)
    },
  }
  const resuming = new Set<unknown>()
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    document: { mode: 'readOnly' }, requirements: { isSetSupported: () => true },
  } }
  async function grant(binding: string) {
    const pane = accepted(await openExcel(office, runtime))
    return accepted(pane.approveReconcile(provider, source(binding)))
  }
  async function emit(id: string) {
    await Promise.all(Array.from(listeners.get('AgentOffice.' + id) ?? [], (run) => run()))
  }
  let stop = () => {}
  const life = { until(handler: () => void) { stop = handler; return handler } }
  return { host, current, values, listeners, grant, emit, life, hide: () => stop() }
}

test('L02 watches only the approved Excel binding and drains edits arriving during a comparison [cap:HOST-2218]', async () => {
  const f = session(), first = await f.grant('one'), second = await f.grant('two')
  expect(typeof first.watch).toBe('function')
  const news: unknown[] = [], other: unknown[] = []
  const secondLife = session()
  expect(await first.watch(f.life, (value) => news.push(value))).toBeUndefined()
  expect(await second.watch(secondLife.life, (value) => other.push(value))).toBeUndefined()
  expect(news).toEqual([{ mode: 'automatic', state: 'initial', sequence: 1, affected: ['one'] }])
  const started = Promise.withResolvers<void>(), release = Promise.withResolvers<void>()
  f.host.afterRead = async () => { started.resolve(); await release.promise }
  const reading = f.emit('one')
  await started.promise
  f.values.set('AgentOffice.one', 7)
  const burst = Array.from({ length: 20 }, () => f.emit('one'))
  release.resolve()
  await Promise.all([reading, ...burst])
  expect(f.host.reads).toBe(4)
  expect(news.slice(1)).toEqual([
    { mode: 'automatic', state: 'unchanged', sequence: 1, affected: [] },
    { mode: 'automatic', state: 'changed', sequence: 2, affected: ['one'] },
  ])
  expect(other).toHaveLength(1)
  f.hide()
  await Promise.all([first.close(), first.close()])
  expect(f.host.removed).toBe(1)
  expect(f.listeners.get('AgentOffice.one')?.size).toBe(0)
  expect(first.discover()).toEqual([])
  f.values.set('AgentOffice.one', 12)
  const renewed = await f.grant('one')
  await renewed.watch(f.life, (value) => news.push(value))
  expect(news.at(-1)).toMatchObject({ state: 'initial', sequence: 1, affected: ['one'] })
  f.current.now = 10
  await f.emit('two')
  expect(other.at(-1)).toMatchObject({ refused: 'host_unavailable' })
  expect(second.discover()).toEqual([])
  await second.close()
  expect(f.listeners.get('AgentOffice.two')?.size).toBe(0)
  await renewed.close()
  expect(JSON.stringify([news, other])).not.toContain('Private')
})

test('L02 stops pending Excel event registration and retains manual review on unsupported hosts [cap:HOST-2218]', async () => {
  const f = session(), grant = await f.grant('one'), news: unknown[] = []
  expect(typeof grant.watch).toBe('function')
  const started = Promise.withResolvers<void>(), release = Promise.withResolvers<void>()
  f.host.onSync = async () => {
    if (f.listeners.size > 0) { started.resolve(); await release.promise }
  }
  const registering = grant.watch(f.life, (value) => news.push(value))
  await started.promise
  grant.revoke()
  release.resolve()
  expect(await registering).toMatchObject({ refused: 'host_unavailable' })
  await grant.close()
  expect(f.host.removed).toBe(1)
  expect(f.host.reads).toBe(0)
  expect(news).toEqual([])
  f.host.enabled = false
  const manual = await f.grant('one')
  expect(await manual.watch(f.life, (value) => news.push(value))).toMatchObject({ refused: 'unsupported' })
  expect(await manual.invoke('excel.reconcile')).toMatchObject({ mode: 'manual', state: 'initial' })
  f.host.enabled = true
  const retry = await f.grant('one')
  await retry.watch(f.life, (value) => news.push(value))
  f.host.fail = true
  const failed = await retry.close()
  expect(failed).toMatchObject({ refused: 'host_unavailable' })
  expect(JSON.stringify(failed)).not.toContain('Private')
  await f.emit('one')
  expect(news).toHaveLength(1)
  expect(f.host.reads).toBe(2)
})
