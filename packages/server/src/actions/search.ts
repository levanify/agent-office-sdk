import { actions, isRefusal } from '@office/core'
import { locate } from '../access/location.ts'
import { finding } from '../store/together/finding.ts'
import { askedWords } from '../search/asked-words.ts'
import { workspace } from '../store/workspace.ts'
import type { Work } from '../artifacts/keeper.ts'
import { latelyShown } from './past.ts'
import { carry, type Call, type Carried } from './handler.ts'

interface Input { readonly query?: string | undefined; readonly where?: string | undefined; readonly type?: string | undefined; readonly after?: string | undefined; readonly limit: number }
const skipOf = (after: string | undefined): number => (after !== undefined && /^\d{1,6}$/.test(after) ? Number(after) : 0)
export const search = (): Carried => carry(actions.search, {
  run: async (work: Work, call: Call, input: Input) => {
    const skip = skipOf(input.after), paged = <T>(rows: readonly T[]) => ({ rows: rows.slice(0, input.limit), next: rows.length > input.limit ? { next: String(skip + input.limit) } : {} }), type = input.type ?? null
    if (input.where !== undefined && !input.where.startsWith('a_')) { const at = await locate(work.tx, call.who, input.where, undefined); if (isRefusal(at)) return at }
    if (input.query === undefined || input.query.trim() === '') {
      const spaces = skip > 0 || input.type !== undefined || input.where !== undefined ? [] : await work.tx.all(workspace.all, {})
      const { rows, next } = paged(await work.tx.all(finding.latest, { type, where: input.where ?? null, skip, limit: input.limit + 1 }))
      return { body: { results: [...spaces.map((w) => ({ id: w.id, type: 'workspace', title: w.name })), ...rows.map((r) => ({ id: r.id, type: r.type, title: r.title, ...latelyShown(r) }))], ...next } }
    }
    const t0 = performance.now()
    const { rows, next } = paged(await work.tx.all(finding.find, { words: JSON.stringify(askedWords(input.query)), where: input.where ?? null, type, skip, limit: input.limit + 1 }))
    const t1 = performance.now()
    const stale = new Map((rows.length === 0 ? [] : await work.tx.all(finding.stale, { ids: [...new Set(rows.map((r) => r.id))] })).map((s) => [s.id, s.numbers]))
    process.stderr.write(`TIMES find ${t1 - t0} stale ${performance.now() - t1}\n`)
    return { body: { results: rows.map((r) => ({ id: r.id, type: r.type, title: r.title, ...(stale.has(r.id) ? { notCurrent: stale.get(r.id) } : {}), ...(r.shown_at === null ? {} : { place: r.shown_at }), ...(r.text === null ? {} : { text: r.text }), ...latelyShown(r) })), ...next } }
  },
})
