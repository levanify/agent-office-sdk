import type { About, Work } from '../artifacts/keeper.ts'
import { change } from '../store/change.ts'
import { person } from '../store/person.ts'
import type { Answer } from './handler.ts'

export interface Paged { readonly after?: string | undefined; readonly limit: number; readonly since?: number | undefined }
const beyond = 9_000_000_000_000
export const beforeOf = (after: string | undefined): number => (after !== undefined && /^\d{1,15}$/.test(after) ? Number(after) : beyond)
export async function history(work: Work, about: About, input: Paged): Promise<Answer['body']> {
  const rows = await work.tx.all(change.list, { artifact: about.row.id, branch: about.draft?.draft_id ?? 'main', before: beforeOf(input.after), since: input.since ?? -1, limit: input.limit + 1 }), shown = rows.slice(0, input.limit)
  const names = new Map((await work.tx.all(person.some, { ids: [...new Set(shown.map((r) => r.person_id))] })).map((p) => [p.id, p.name])), last = shown.at(-1)
  return { changes: shown.map((r) => ({ id: r.id, revision: r.revision, by: r.via === 'system' ? 'Agent Office' : names.get(r.person_id) ?? 'Someone', at: r.at.toISOString(), says: r.says, via: r.via, request: r.request_id })), ...(rows.length > input.limit && last !== undefined ? { next: String(last.revision) } : {}) }
}
