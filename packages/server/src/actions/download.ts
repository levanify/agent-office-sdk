import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { needs, notThere, rankOf } from '../access/roles.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { markedCopy } from '../artifacts/given-copies.ts'
import { paperOf } from '../artifacts/paper.ts'
import { notCurrentLinks } from '../artifacts/linked-numbers.ts'
import type { Copy, NotCurrent, PlacedLink } from '../artifacts/served-type.ts'
import { asOfToday } from '../artifacts/save.ts'
import { artifact } from '../store/artifact.ts'
import { export_ } from '../store/export.ts'
import { freshId, freshKey, printOf } from '../store/together/transaction.ts'
import { authorOf } from './edit.ts'
import { carry, type Carried } from './handler.ts'

interface Input { readonly id: string; readonly format: 'office' | 'pdf' | 'png' | 'csv' | 'original'; readonly place?: string | undefined; readonly numbersOnly: boolean; readonly revision?: number | undefined; readonly limit: number; readonly after?: string | undefined }
interface Made { readonly bytes: Uint8Array; readonly type: string; readonly name: string; readonly notCurrent: readonly NotCurrent[]; readonly links: readonly PlacedLink[]; readonly revision: number }

async function make(work: Work, about: About, input: Input, copy: Copy): Promise<Made | Refusal> {
  const { row, type } = about, { place, format } = input, revision = input.revision ?? row.revision
  if (format === 'original') {
    const { original: path = null, original_name: name = null } = await work.tx.one(artifact.original, { id: row.id }) ?? {}
    if (path === null) return refuse('not_found', 'This file was not uploaded, so there is no original')
    return { bytes: await work.world.files.get(work.asking.organisation, path), type: 'application/octet-stream', name: name ?? `${row.title}.${type.endings[0] ?? 'bin'}`, notCurrent: [], links: [], revision }
  }
  const gather = async () => paperOf(work, about, revision)
  if (format === 'office' || format === 'csv') {
    const written = await work.apart('write', copy, async () => ({ takes: { of: await gather(), how: { copy, format, place } }, revision }))
    if (isRefusal(written)) return written
    const bytes = format === 'csv' || type.cameBack === undefined ? written.made.bytes : await markedCopy(work, { artifact: row.id, revision: written.revision, copy }, written.made.bytes)
    return { ...written.made, bytes, name: `${row.title}.${written.made.ending}`, revision: written.revision }
  }
  if (format === 'pdf') {
    const printed = await work.apart('pdf', '', async () => ({ takes: { of: await gather(), place }, revision }))
    return isRefusal(printed) ? printed : { ...printed.made, type: 'application/pdf', name: `${row.title}.${format}`, notCurrent: [], revision: printed.revision }
  }
  const drawn = await work.apart('picture', '', async () => ({ takes: { of: await gather(), place, index: 0, role: 'viewer' }, revision }))
  return isRefusal(drawn) ? drawn : { bytes: drawn.made.bytes, type: 'image/png', name: `${row.title}.${format}`, notCurrent: [], links: drawn.made.links, revision: drawn.revision }
}
export const download = (): Carried => carry(actions.download, {
  run: async (work, call, input: Input) => {
    const opened = await (input.revision === undefined && input.format !== 'original' ? asOfToday(work, input.id, 'main', authorOf(call)) : work.about(input.id))
    if (isRefusal(opened)) return opened
    const { role, row } = opened, older = (input.revision !== undefined && input.revision !== row.revision) || input.format === 'original', no = older ? needs(role, 'editor') : undefined
    if (role === undefined || no !== undefined) return no ?? notThere()
    if (row.gone) return refuse('deleted', 'This file is in the bin')
    if (input.revision !== undefined && input.revision > row.revision) return refuse('invalid', `The file is at version ${row.revision}`)
    const copy: Copy = input.numbersOnly ? 'numbers' : rankOf(role) >= 3 ? 'full' : 'clean', made = await make(work, opened, input, copy)
    if (isRefusal(made)) return made
    const linked = await notCurrentLinks(work, row.id, made.links, authorOf(call)), old = [...linked.moved, ...made.notCurrent]
    const id = freshId('e'), key = freshKey('ek'), { revision } = made, path = await work.world.files.put(work.asking.organisation, 'exports', made.bytes)
    const ends = await work.tx.one(export_.add, { id, artifact: row.id, revision, format: input.format, copy, role: rankOf(role), name: made.name, type: made.type, path, size: made.bytes.length, print: printOf(key) })
    const from = Number(input.after ?? 0), shown = old.slice(from, from + input.limit), next = from + input.limit < old.length ? { next: String(from + input.limit) } : {}
    return { body: { status: 'ready', url: `${call.desk.origin}/v1/downloads/${id}?key=${key}`, expires: ends?.ends_at.toISOString() ?? '', copy, revision, notCurrent: shown, ...(linked.notCheckable === 0 ? {} : { notCheckable: linked.notCheckable }), ...next } }
  },
})
