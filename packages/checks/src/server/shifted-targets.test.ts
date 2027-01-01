import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import type { Reply } from '@office/server'
import { agentOf, good, idIn, joins, listIn, numberIn, saying, type Caller, type Company } from './test-office.ts'
import { bytesAt } from './reading-artifacts.ts'
import { agentsOffice, type AgentsOffice } from './working-agent.ts'

const front = { edit: 'addSlide', layout: 'Title Only', where: 'start', title: 'Cover' }
const set = (n: number, text: string) => ({ edit: 'setText', at: 'Slide ' + n + '/Title 1', text })
function titleId(read: Reply, title: string): string {
  const entry = listIn(read, 'text', Schema.Struct({ text: Schema.String, id: Schema.String })).find(
    (t) => t.text === title,
  )
  if (entry === undefined) throw new Error('Missing title ' + title)
  return entry.id
}
describe('numbered edits after somebody else changes the order', () => {
  let office: AgentsOffice, acme: Company, mia: Caller, agent: Caller
  beforeAll(async () => {
    office = await agentsOffice()
    acme = office.acme
    mia = await joins(office.its.office, acme, 'mia', 'editor')
    agent = await agentOf(acme.boss)
  }, 60_000)
  afterAll(async () => {
    await office.close()
  })
  const made = async () => {
    const id = idIn(await acme.boss.do('create', { type: 'deck', title: 'Example', in: acme.shared }))
    await acme.boss.edit(
      id,
      ['Revenue', 'Costs', 'Outlook'].map((title) => ({ ...front, where: 'end', title })),
    )
    return id
  }
  const titles = (id: string) => acme.boss.do('fetch', { id, what: 'outline' })
  const send = (id: string, look: Reply, edits: readonly object[], opts: Readonly<Record<string, unknown>> = {}) =>
    agent.send('edit', {
      id,
      changeId: agent.changeId(),
      request: idIn(look, 'request'),
      seen: [idIn(look, 'seen')],
      baseRevision: numberIn(look),
      edits,
      ...opts,
    })
  const snap = async (id: string) => bytesAt(await acme.boss.do('download', { id, format: 'office' }))
  it('E03 protects the second slide and every earlier edit in the call [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      look = await agent.read(id)
    await mia.edit(id, [front])
    const r = good(await send(id, look, [set(3, 'Outlook 2027')]))
    const first = await titles(id),
      a = await snap(id)
    const last = await send(id, r, [set(4, 'Outlook final'), set(2, 'Costs 2027')])
    const second = await titles(id),
      b = await snap(id)
    expect(last).toMatchObject({ refused: 'changed_since' })
    expect(numberIn(second)).toBe(numberIn(first))
    expect(b).toEqual(a)
  })
  it('E03 refuses a stale chart, accepts a stable ID and reports each new slide shift only once [cap:ACTION-EDIT]', async () => {
    const id = await made()
    await acme.boss.edit(
      id,
      [1, 2, 3].map((n) => ({
        edit: 'addChart',
        on: 'Slide ' + n,
        name: 'Chart',
        kind: 'column',
        data: { labels: ['A'], series: [{ name: 'S', values: [n] }] },
      })),
    )
    const l = await agent.read(id),
      cost = titleId(l, 'Costs').split('/')[0]
    await mia.edit(id, [front])
    const r = good(await send(id, l, [set(3, 'Outlook 2027')]))
    const c = await send(
      id,
      r,
      [
        {
          edit: 'setChartData',
          chart: 'Slide 2/Chart',
          data: { labels: ['A'], series: [{ name: 'S', values: [99] }] },
        },
      ],
      { reliedOn: [idIn(r, 'seen')] },
    )
    expect(c).toMatchObject({ refused: 'changed_since' })
    expect(r).toMatchObject({ notes: [saying('Slides 1–3 are now 2–4')] })
    const update = (text: string) => ({ edit: 'setText', at: cost + '/Title 1', text })
    const stable = good(await send(id, r, [update('Costs updated')]))
    expect(stable['notes']).toBeUndefined()
    expect(await send(id, stable, [set(2, 'Still wrong')])).toMatchObject({ refused: 'changed_since' })
    await mia.edit(id, [{ ...front, title: 'Summary' }])
    const again = good(await send(id, stable, [update('Costs final')]))
    expect(again).toMatchObject({ notes: [saying('Slides 1–3 are now 3–5')] })
    expect(good(await send(id, again, [update('Costs revised')]))['notes']).toBeUndefined()
  })
  it('E03 reports our own insertion and accepts the new numbers on the next call [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      l = await agent.read(id),
      r = good(await send(id, l, [front]))
    expect(await send(id, r, [set(3, 'Costs updated')])).toMatchObject({ status: 'done' })
    expect(listIn(await titles(id), 'outline', Schema.Struct({ title: Schema.String }))[2]?.title).toContain(
      'Costs updated',
    )
    expect(r).toMatchObject({ notes: [saying('Slides 1–3 are now 2–4')] })
  })
  it('E03 does not acknowledge a foreign insertion when adding another slide [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      l = await agent.read(id)
    await mia.edit(id, [front])
    const r = good(await send(id, l, [{ ...front, where: 'end', title: 'Appendix' }]))
    expect(r).toMatchObject({ status: 'done' })
    expect(await send(id, r, [set(2, 'Costs updated')])).toMatchObject({ refused: 'changed_since' })
  })
  it('E03 counts two foreign shifts and accepts a fresh outline [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      l = await agent.read(id)
    await mia.edit(id, [front])
    await mia.edit(id, [{ ...front, title: 'Intro' }])
    const r = good(await send(id, l, [set(3, 'Outlook 2027')]))
    expect(await send(id, r, [set(2, 'Wrong')])).toMatchObject({ refused: 'changed_since', message: saying('Slide 4') })
    const o = await agent.read(id, { what: 'outline', request: idIn(r, 'request'), seen: [idIn(r, 'seen')] })
    expect(await send(id, o, [set(4, 'Costs updated')])).toMatchObject({ status: 'done' })
  })
  it('E03 allows a shift that was undone and stays quiet behind the last slide [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      l = await agent.read(id)
    await mia.edit(id, [front])
    await mia.edit(id, [{ edit: 'deleteSlides', slides: ['Slide 1'] }])
    const a = good(await send(id, l, [set(3, 'Outlook 2027')]))
    expect(a).toMatchObject({ status: 'done' })
    expect(a['notes']).toBeUndefined()
    await mia.edit(id, [{ ...front, where: 'end' }])
    const b = good(await send(id, a, [set(2, 'Costs updated')]))
    expect(b).toMatchObject({ status: 'done' })
    expect(b['notes']).toBeUndefined()
  })
  it('E03 does not trust a content-only reply about a numbered paragraph [cap:ACTION-EDIT]', async () => {
    const id = idIn(await acme.boss.do('create', { type: 'document', title: 'Text', in: acme.shared }))
    await acme.boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: ['A', 'B', 'C'].map((paragraph) => ({ paragraph })) },
    ])
    const l = await agent.read(id)
    await mia.edit(id, [{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'New' }] }])
    const r = good(await send(id, l, [{ edit: 'setText', at: 'paragraph 3', text: 'Next' }]))
    expect(r).toMatchObject({ status: 'done' })
    expect(await send(id, r, [{ edit: 'setText', at: 'paragraph 2', text: 'Wrong' }])).toMatchObject({
      refused: 'changed_since',
    })
  })
  it('E03 guards the last cell of a range when its first cell did not move [cap:ACTION-EDIT]', async () => {
    const id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Plan', in: acme.shared }))
    await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1], [2], [3]] }])
    const l = await agent.read(id, { place: 'Sheet1!A2:A3' })
    await mia.edit(id, [{ edit: 'insertRows', before: 'Sheet1!2', count: 1 }])
    const r = good(await send(id, l, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[8]] }]))
    expect(r).toMatchObject({ status: 'done' })
    expect(await send(id, r, [{ edit: 'clearCells', range: 'Sheet1!A1:A2', what: 'content' }])).toMatchObject({
      refused: 'changed_since',
    })
  })
  it('E03 refuses a moved slide on the next call and lets a fresh read of just that position replace it [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      l = await agent.read(id)
    await mia.edit(id, [{ edit: 'moveSlides', slides: ['Slide 1'], where: 'end' }])
    const r = good(await send(id, l, [set(3, 'Outlook 2027')]))
    const next = await agent.read(id, { place: 'Slide 3', request: idIn(r, 'request'), seen: [idIn(r, 'seen')] })
    expect(await send(id, next, [set(2, 'Wrong')])).toMatchObject({ refused: 'changed_since' })
    expect(await send(id, next, [set(3, 'Revenue 2027')])).toMatchObject({ status: 'done' })
  })
  it('E03 accepts a stable id after a deletion but refuses the number that was re-used [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      l = await agent.read(id, { place: 'Slide 2' })
    await mia.edit(id, [{ edit: 'deleteSlides', slides: ['Slide 1'] }])
    const r = good(await send(id, l, [set(3, 'Outlook 2027')]))
    expect(r).toMatchObject({ status: 'done' })
    const a = await send(id, r, [set(2, 'Wrong')], { reliedOn: [idIn(r, 'seen')] })
    expect(a).toMatchObject({ refused: 'changed_since' })
    expect(
      await send(id, r, [{ edit: 'setText', at: titleId(l, 'Costs'), text: 'Costs 2027' }], {
        reliedOn: [idIn(r, 'seen')],
      }),
    ).toMatchObject({ status: 'done' })
  })
  it('E03 does not mix a draft with the numbering on main [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      l = await agent.read(id)
    const a = good(await send(id, l, [front], { draft: 'new' }))
    await mia.edit(id, [front])
    const read = await agent.read(id, { draft: idIn(a, 'draft'), request: idIn(a, 'request'), seen: [idIn(a, 'seen')] })
    expect(await send(id, read, [set(3, 'Draft costs')], { draft: idIn(a, 'draft') })).toMatchObject({ status: 'done' })
    expect(listIn(await titles(id), 'outline', Schema.Struct({ title: Schema.String }))[2]?.title).toContain('Costs')
  })
  it('E03 does not let two parallel reads of different orders decide the same number [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      l = await agent.read(id)
    await mia.edit(id, [front])
    const other = await agent.read(id, { request: idIn(l, 'request') })
    expect(await send(id, other, [set(2, 'Wrong')], { seen: [idIn(l, 'seen'), idIn(other, 'seen')] })).toMatchObject({
      refused: 'changed_since',
    })
  })
  it('E03 keeps a foreign shift separate when this agent also inserts at the front [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      l = await agent.read(id)
    await mia.edit(id, [front])
    const r = good(await send(id, l, [{ ...front, title: 'Preface' }]))
    expect(r).toMatchObject({ status: 'done' })
    const wrong = await send(id, r, [set(2, 'Costs 2027')])
    expect(wrong).toMatchObject({ refused: 'changed_since' })
    expect(wrong).toMatchObject({ message: saying('Costs') })
    const second = listIn(await titles(id), 'outline', Schema.Struct({ title: Schema.String }))[1]?.title.split(
      ' (layout ',
    )[0]
    expect(['Preface', 'Cover']).toContain(second)
    expect(wrong).toMatchObject({ message: saying('Slide 2 now means ' + second) })
  })
  it('E03 checks a row and a column when the editor read their cells [cap:ACTION-EDIT]', async () => {
    for (const row of [true, false]) {
      const id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Model', in: acme.shared }))
      await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[7]] }])
      const l = await agent.read(id, { place: 'Sheet1!B2' })
      await mia.edit(id, [
        row
          ? { edit: 'insertRows', before: 'Sheet1!1', count: 1 }
          : { edit: 'insertColumns', before: 'Sheet1!A:A', count: 1 },
      ])
      const r = good(await send(id, l, [{ edit: 'setCells', at: 'Sheet1!D5', values: [[9]] }]))
      expect(r).toMatchObject({ status: 'done' })
      const wrong = await send(id, r, [
        row ? { edit: 'deleteRows', rows: 'Sheet1!2:2' } : { edit: 'deleteColumns', columns: 'Sheet1!B:B' },
      ])
      expect(wrong).toMatchObject({ refused: 'changed_since' })
    }
  })
  it('E03 protects a number that the agent introduced itself from a later foreign shift [cap:ACTION-EDIT]', async () => {
    const id = await made(),
      l = await agent.read(id)
    const r = good(await send(id, l, [front]))
    await mia.edit(id, [{ ...front, title: 'New' }])
    const u = good(await send(id, r, [set(4, 'Outlook 2027')]))
    expect(u).toMatchObject({ status: 'done' })
    expect(await send(id, u, [set(1, 'New cover')])).toMatchObject({ refused: 'changed_since' })
  })
})
