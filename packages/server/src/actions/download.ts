import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { needs, notThere, rankOf } from '../access/roles.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import type { Copy, NotCurrent } from '../artifacts/served-type.ts'
import { freshen } from '../artifacts/save.ts'
import { artifact } from '../store/artifact.ts'
import { export_ } from '../store/export.ts'
import { freshId, freshKey, printOf } from '../store/together/transaction.ts'
import { authorOf } from './edit.ts'
import { carry, type Call, type Carried } from './handler.ts'

interface Input { readonly id: string; readonly format: 'office' | 'pdf' | 'png' | 'csv' | 'original'; readonly place?: string | undefined; readonly numbersOnly: boolean; readonly revision?: number | undefined; readonly limit: number; readonly after?: string | undefined }
interface Made { readonly bytes: Uint8Array; readonly type: string; readonly ending: string; readonly notCurrent: readonly NotCurrent[] }

async function make(work: Work, call: Call, opened: Opened, input: Input, copy: Copy): Promise<Made | Refusal> {
  if (input.format === 'original') {
    const path = (await work.tx.one(artifact.original, { id: opened.row.id }))?.original ?? null
    if (path === null) return refuse('not_found', 'This file was not uploaded, so there is no original')
    return { bytes: await work.world.files.get(work.asking.organisation, path), type: 'application/octet-stream', ending: opened.type.endings[0] ?? 'bin', notCurrent: [] }
  }
  const held = input.revision === undefined || input.revision === opened.held.revision ? opened.held : await work.version(opened, input.revision)
  if (input.format === 'office' || input.format === 'csv') return held.file.writeOffice({ copy, format: input.format, place: input.place })
  const pages = held.file.pages(input.place), { painter } = call.desk
  if (isRefusal(pages)) return pages
  if (painter === undefined) return refuse('unsupported', 'This server cannot make pictures or PDFs yet')
  const made = input.format === 'pdf' ? await painter.pdf(pages, opened.row.title) : await painter.picture(pages, 0)
  return isRefusal(made) ? made : { bytes: made.bytes, type: input.format === 'pdf' ? 'application/pdf' : 'image/png', ending: input.format, notCurrent: [] }
}
export const download = (): Carried => carry(actions.download, {
  wants: (input: Input) => [{ artifact: input.id, branch: 'main', how: 'look' as const }],
  run: async (work, call, input) => {
    const opened = work.file(input.id)
    if (isRefusal(opened)) return opened
    const { role, row } = opened, older = (input.revision !== undefined && input.revision !== opened.held.revision) || input.format === 'original', no = older ? needs(role, 'editor') : undefined
    if (role === undefined || no !== undefined) return no ?? notThere()
    if (row.gone) return refuse('deleted', 'This file is in the bin')
    if (input.revision !== undefined && input.revision > opened.held.revision) return refuse('invalid', `The file is at version ${opened.held.revision}`)
    if (!older) await freshen(work, opened, authorOf(call))
    const copy: Copy = input.numbersOnly ? 'numbers' : rankOf(role) >= 3 ? 'full' : 'clean', made = await make(work, call, opened, input, copy)
    if (isRefusal(made)) return made
    const id = freshId('e'), key = freshKey('ek'), revision = input.revision ?? opened.held.revision, path = await work.world.files.put(work.asking.organisation, 'exports', made.bytes)
    const ends = await work.tx.one(export_.add, { id, artifact: row.id, revision, format: input.format, copy, role: rankOf(role), name: `${row.title}.${made.ending}`, type: made.type, path, size: made.bytes.length, print: printOf(key) })
    const from = Number(input.after ?? 0), shown = made.notCurrent.slice(from, from + input.limit), next = from + input.limit < made.notCurrent.length ? { next: String(from + input.limit) } : {}
    return { body: { status: 'ready', url: `${call.desk.origin}/v1/downloads/${id}?key=${key}`, expires: ends?.ends_at.toISOString() ?? '', copy, revision, notCurrent: shown, ...next } }
  },
})
