import type { Refusal } from '@office/core'
import type { Office, Reply } from '@office/server'
import { expect } from 'vitest'
import { z } from 'zod'
import { overHttp } from './over-http.ts'
import { agentOf, company, idIn, joins, listIn, makePlace, openOffice, type Caller, type Company } from './test-office.ts'

const Clash = z.looseObject({
  item: z.string(), place: z.string(), choices: z.array(z.string()), choice: z.string().optional(), suggests: z.string().optional(), suggestsWhy: z.string().optional(), suggestedBy: z.string().optional(),
  decidedBy: z.string().optional(), decidedVia: z.string().optional(), decidedWhy: z.string().optional(), handedOverBy: z.string().optional(),
})
export type Clash = z.infer<typeof Clash>
export interface Reviewing { readonly office: Office; readonly origin: string; readonly acme: Company; readonly boss: Caller; readonly mia: Caller; readonly agent: (of: Caller) => Promise<Caller>; readonly close: () => Promise<void> }
export async function openReviewing(): Promise<Reviewing> {
  const place = await makePlace(), first = openOffice(place), { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = `http://127.0.0.1:${port}`, office = openOffice(place, { origin })
  await office.listen({ port })
  const acme = await company(office, 'acme'), boss = overHttp(acme.boss, origin).caller, mia = overHttp(await joins(office, acme, 'mia', 'editor'), origin).caller
  return { office, origin, acme, boss, mia, agent: async (of) => overHttp(await agentOf(of), origin).caller, close: async () => { await office.close(); await place.drop() } }
}
export interface InReview { readonly id: string; readonly draft: string; readonly line: string; readonly merge: (who?: Caller) => Promise<Reply | Refusal>; readonly items: readonly Clash[] }
export const clashesOf = async (who: Caller, id: string, draft: string): Promise<readonly Clash[]> => listIn(await who.do('fetch', { id, what: 'draft', draft }), 'clashes', Clash)
export const lineIn = (items: readonly Clash[]): Clash => { const its = items.find((i) => i.choices.length === 2); if (its === undefined) throw new Error('No place has two sides'); return its }
export async function inReview({ boss, mia, acme }: Reviewing, title: string, clashing = 1): Promise<InReview> {
  const lines = Array.from({ length: clashing }, (_, i) => `L${i + 1}`), set = (number: number) => lines.map((at) => ({ edit: 'setLine', at, to: { number } }))
  const id = await boss.note(title, [...lines.map(() => 10), 20], acme.shared), draft = idIn(await boss.edit(id, set(11), { draft: 'new' }), 'draft')
  const merge = (who = boss): Promise<Reply | Refusal> => who.send('merge', { id, draft, baseRevision: 1, changeId: who.changeId() })
  await mia.edit(id, set(12))
  expect(await merge()).toMatchObject({ status: 'needs_review' })
  const items = await clashesOf(mia, id, draft)
  return { id, draft, line: lineIn(items).item, merge, items }
}
export interface Decision { readonly item: string; readonly choice: string; readonly why?: string }
export const choosesAll = (who: Caller, draft: string, decisions: readonly Decision[], changeId = who.changeId()): Promise<Reply | Refusal> => who.send('decide', { id: draft, decisions, changeId })
export const chooses = (who: Caller, draft: string, item: string, choice: string, why?: string): Promise<Reply | Refusal> => choosesAll(who, draft, [{ item, choice, ...(why === undefined ? {} : { why }) }])
