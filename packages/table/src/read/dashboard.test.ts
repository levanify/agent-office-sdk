import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { tables, type Access, type DashboardRequest, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-05-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
function row(team: string, duration: string): TableEdit {
  return { edit: 'addRecord', table: 't_1', values: [
    { field: 'f_1', display: team }, { field: 'f_2', display: duration }, { field: 'f_3', display: 'Internal' },
  ] }
}
const request = {
  revision: 1, dimensions: ['f_1'], measure: 'f_2', widgets: ['bars', 'metric'],
} satisfies DashboardRequest
const team = { field: 'f_1', equals: 'North' }
const access: Access = { role: 'viewer', tables: [{ table: 't_1', read: ['f_1', 'f_2'], write: [], rows: ['r_2', 'r_3', 'r_4'] }] }
function sample() {
  const initial = tables.create('Report', host())
  value(initial.edit([
    { edit: 'createTable', label: 'Hours', fields: [
      { id: 'f_1', label: 'Team', required: true, kind: 'text' },
      { id: 'f_2', label: 'Time', required: true, kind: 'duration' },
      { id: 'f_3', label: 'Memo', required: true, kind: 'text' },
    ] },
    row('North', '1:00:01'), row('South', '0:00:30'), row('North', '2:00:00'), row('South', '25:00:00'),
  ]))
  const session = value(tables.open(value(initial.save()), host()))
  let grant: Access | undefined = access
  const api = tables.authorize(session, () => grant)
  expect(api.dashboard).toBeTypeOf('function')
  return { session, report: (input: DashboardRequest) => api.dashboard('t_1', { ...input, revision: session.revision }), api, set: (next?: Access) => { grant = next } }
}

test('F09 reconciles permitted duration bars and metric at one revision [cap:RT-35] [cap:RT-36]', () => {
  const { session, report, api } = sample()
  const result = value(report(request))
  expect(result).toMatchObject({ revision: session.revision, widgets: [
    { kind: 'bars', groups: [{ key: 'North', seconds: 10801, ids: ['r_2', 'r_4'] }, { key: 'South', seconds: 30, ids: ['r_3'] }] },
    { kind: 'metric', seconds: 10831, count: 3 },
  ] })
  value(session.edit([{ edit: 'setField', table: 't_1', record: 'r_3', field: 'f_2', display: '0:00:31' }]))
  expect(api.dashboard('t_1', { ...request, revision: result.revision })).toMatchObject({ refused: 'changed_since' })
  expect(value(report(request)).widgets.at(1)).toMatchObject({ seconds: 10832 })
})

test('T01 switches every widget together and clears the dashboard control [cap:RT-37]', () => {
  const { report } = sample()
  expect(value(report({ ...request, filter: team })).widgets).toMatchObject([
    { groups: [{ key: 'North', seconds: 10801 }] }, { count: 2, seconds: 10801 },
  ])
  expect(value(report({ ...request, filter: { ...team, equals: 'West' } })).widgets).toMatchObject([{ groups: [] }, { count: 0, seconds: 0 }])
  expect(value(report(request)).widgets.at(1)).toMatchObject({ count: 3 })
})

test('R01 resolves competing color rules in priority order without editing stored cells [cap:RT-34]', () => {
  const { session, report } = sample()
  const before = session.save()
  const rules = [{ when: team, color: '#22AA33' }, { when: { all: [] }, color: '#4488EE' }]
  expect(value(report({ ...request, rules })).highlights).toEqual([
    { id: 'r_2', color: '#22AA33' }, { id: 'r_3', color: '#4488EE' }, { id: 'r_4', color: '#22AA33' },
  ])
  expect(report({ ...request, rules: [{ when: team, color: 'bad' }] })).toMatchObject({ refused: 'invalid' })
  expect(session.save()).toEqual(before)
})

test('A06 reapplies grants to dashboard controls, color rules and drill-down [cap:RT-34] [cap:RT-36] [cap:RT-37]', () => {
  const { report, set } = sample()
  const hidden = { field: 'f_3', equals: 'Internal' }
  expect(report({ ...request, filter: hidden })).toMatchObject({ refused: 'invalid' })
  expect(report({ ...request, rules: [{ when: hidden, color: '#112233' }] })).toMatchObject({ refused: 'invalid' })
  set({ role: 'viewer', tables: [{ table: 't_1', read: ['f_1', 'f_2'], write: [], rows: ['r_4'] }] })
  expect(value(report(request)).widgets).toMatchObject([{ groups: [{ ids: ['r_4'] }] }, { count: 1, seconds: 7200 }])
  set()
  expect(report(request)).toMatchObject({ refused: 'not_allowed' })
})

test('A09 refuses duplicate widgets, a non-duration measure and unsafe dashboard totals [cap:RT-35] [cap:RT-36]', () => {
  const { session, report } = sample()
  expect(report({ ...request, widgets: ['bars', 'bars'] })).toMatchObject({ refused: 'invalid' })
  expect(report({ ...request, measure: 'f_1' })).toMatchObject({ refused: 'invalid' })
  value(session.edit([{ edit: 'setField', table: 't_1', record: 'r_3', field: 'f_2', display: '2501999792983:00:00' }]))
  expect(report(request)).toMatchObject({ refused: 'invalid' })
})
