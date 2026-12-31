import { isRefusal, type Refusal } from '@office/core'
import { joinedTypes, type Office, type Reply } from '@office/server'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import {
  agentOf,
  company,
  idIn,
  joins,
  makePlace,
  numberIn,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

type Told = Reply | Refusal
type Door = (who: Caller) => Caller
type Story = (who: Caller, door: Door) => Promise<readonly Told[]>
let place: Place, office: Office, team: Company, origin: string

beforeAll(async () => {
  place = await makePlace()
  office = openOffice(place, { types: await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)) })
  origin = `http://127.0.0.1:${(await office.listen({ port: 0 })).port}`
  team = await company(office, 'acme')
}, 60_000)
afterAll(async () => {
  await office.close()
  await place.drop()
})

function withNumberedIds(told: readonly Told[]): readonly unknown[] {
  const numbers = new Map<string, string>(),
    numbered = (id: string): string => {
      const known = numbers.get(id) ?? `id ${numbers.size + 1}`
      numbers.set(id, known)
      return known
    }
  const replies = told.map((reply) => (isRefusal(reply) ? { refused: reply.refused, message: reply.message } : reply)),
    text = JSON.stringify(replies)
      .replaceAll(/\b[a-z]{1,3}_[\w-]{8,}/g, numbered)
      .replaceAll(/\d{4}-\d\d-\d\dT[\d:.]+Z/g, 'a time')
  return Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(JSON.parse(text))
}
async function sameOverBoth(story: Story): Promise<readonly Told[]> {
  const over = async (door: Door): Promise<readonly Told[]> => story(door(await agentOf(team.boss)), door),
    overOne = await over((who) => overHttp(who, origin).caller),
    overOther = await over((who) => overMcp(who, origin))
  expect(withNumberedIds(overOther)).toEqual(withNumberedIds(overOne))
  return overOne
}
async function changed(who: Caller, type: string, edits: readonly Readonly<Record<string, unknown>>[], into?: string) {
  const made = await who.do('create', { type, title: 'Quarter', ...(into === undefined ? {} : { in: into }) }),
    id = idIn(made)
  return { id, told: [made, await who.edit(id, edits)] }
}

it('A02 A05 gives the same answers over HTTP and MCP when an agent fills and reads a spreadsheet [cap:ACTION-EDIT] [cap:ACTION-FETCH] [cap:CMD-SPREADSHEET-SET-CELLS]', async () => {
  const told = await sameOverBoth(async (who) => {
    const { id, told } = await changed(who, 'spreadsheet', [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[2, 3, '=A1*B1']] },
    ])
    return [...told, await who.read(id, { place: 'Sheet1!A1:C1' })]
  })
  expect(told.at(-1)).toMatchObject({ cells: [[{ value: 2 }, { value: 3 }, { value: 6 }]] })
}, 60_000)

it('A02 A05 gives the same answers over HTTP and MCP when an agent writes and replaces words in a document [cap:ACTION-EDIT] [cap:ACTION-FETCH] [cap:CMD-DOCUMENT-INSERT-BLOCKS] [cap:CMD-DOCUMENT-REPLACE-TEXT]', async () => {
  const told = await sameOverBoth(async (who) => {
    const { id, told } = await changed(who, 'document', [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Sales grew.' }, { paragraph: 'Costs fell.' }] },
    ])
    const replaced = await who.edit(id, [{ edit: 'replaceText', find: 'Sales', replacement: 'Income' }])
    return [...told, replaced, await who.read(id)]
  })
  expect(JSON.stringify(told.at(-1))).toContain('Income grew.')
}, 60_000)

it('A02 A05 gives the same answers over HTTP and MCP when an agent adds a slide and takes it back [cap:ACTION-EDIT] [cap:ACTION-UNDO] [cap:CMD-DECK-ADD-SLIDE]', async () => {
  const told = await sameOverBoth(async (who) => {
    const { id, told } = await changed(who, 'deck', [
        { edit: 'addSlide', layout: 'Title Slide', title: 'Results', where: 'end' },
      ]),
      added = await who.edit(id, [{ edit: 'addSlide', layout: 'Title Only', title: 'Outlook', where: 'end' }]),
      before = await who.do('fetch', { id, what: 'outline' }),
      undone = await who.do('undo', { of: [idIn(added, 'change')] })
    return [...told, added, before, undone, await who.do('fetch', { id, what: 'outline' })]
  })
  expect(JSON.stringify(told.at(-3))).toContain('Outlook')
  expect(JSON.stringify(told.at(-1))).not.toContain('Outlook')
}, 60_000)

it('A05 refuses a person who may only read, and a sheet that is not there, with the same words over HTTP and MCP [cap:ACTION-EDIT]', async () => {
  const viewer = await joins(office, team, 'vera', 'viewer'),
    edit = [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1]] }],
    told = await sameOverBoth(async (who, asViewer) => {
      const { id } = await changed(who, 'spreadsheet', edit, team.shared),
        nowhere = await who.tryEdit(id, [{ ...edit[0], at: 'Nowhere!A1' }])
      return [nowhere, await asViewer(viewer).tryEdit(id, edit)]
    })
  expect(told).toMatchObject([{ refused: 'invalid' }, { refused: 'not_allowed' }])
}, 60_000)

it('A05 refuses an edit on an older revision with the same words over HTTP and MCP [cap:ACTION-EDIT]', async () => {
  const told = await sameOverBoth(async (who) => {
    const { id, told } = await changed(who, 'spreadsheet', [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1]] }]),
      seen = await who.do('fetch', { id, what: 'outline' })
    await team.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[5]] }])
    const late = await who.send('edit', {
      id,
      changeId: who.changeId(),
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[9]] }],
    })
    return [...told, late, await who.read(id, { place: 'Sheet1!A1' })]
  })
  expect(told.at(-2)).toMatchObject({ refused: 'changed_since' })
  expect(told.at(-1)).toMatchObject({ cells: [[{ value: 5 }]] })
}, 60_000)
