import { isRefusal, refuse, type Refusal } from '@office/core'
import { locate } from '../access/location.ts'
import { notThere } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import { folder } from '../store/folder.ts'
import { folders } from '../store/together/folders.ts'
import { workspace } from '../store/workspace.ts'
import { folderListing } from './edit-listing.ts'
import type { Answer, Call } from './handler.ts'
import { beforeOf, type Paged } from './past.ts'

interface Asked extends Paged { readonly id: string; readonly what: string; readonly place?: string | undefined }
const sortKey = (x: { readonly id: string; readonly type: string; readonly title: string }): string => `${x.type === 'folder' ? '0' : '1'}${x.title.toLowerCase()}\u0001${x.id}`
export async function readFolder(work: Work, call: Call, asked: Asked): Promise<Answer | Refusal> {
  const at = await locate(work.tx, call.who, asked.id, undefined)
  if (isRefusal(at)) return at
  const space = await work.tx.one(workspace.one, { id: at.workspace }), own = at.folder === null ? undefined : await work.tx.one(folder.one, { id: at.folder })
  if (space === undefined) return notThere()
  const common = { id: asked.id, type: at.folder === null ? 'workspace' : 'folder', what: asked.what, title: own?.name ?? space.name, revision: space.revision }
  if (asked.what === 'outline' || asked.what === 'items') {
    const bin = asked.place === 'bin', shared = asked.place === 'shared'
    const rows = bin ? await work.tx.all(folders.binned, { workspace: at.workspace, limit: asked.limit + 1 }) : shared ? await work.tx.all(folders.shared, { limit: asked.limit + 1 }) : await work.tx.all(folders.inside, { workspace: at.workspace, in: at.folder, after: asked.after ?? null, limit: asked.limit + 1 })
    const items = rows.slice(0, asked.limit), last = items.at(-1), next = rows.length > asked.limit && last !== undefined && !bin && !shared ? { next: sortKey(last) } : {}
    return { body: { ...common, ...next, ...(asked.what === 'items' ? { items: items.map(({ id, type, title }) => ({ id, type, title })) } : { outline: items.map(({ id, title }) => ({ place: title, title, id })) }) } }
  }
  if (asked.what === 'edits') { const body = folderListing(asked.place); return isRefusal(body) ? body : { body: { ...common, ...body } } }
  if (asked.what === 'history') {
    const rows = await work.tx.all(folders.history, { workspace: at.workspace, before: beforeOf(asked.after), limit: asked.limit + 1 }), shown = rows.slice(0, asked.limit), last = shown.at(-1)
    return { body: { ...common, changes: shown.map((r) => ({ id: r.id, revision: r.revision, by: r.by, at: r.at.toISOString(), says: r.says, ...(r.request === null ? {} : { request: r.request }) })), ...(rows.length > asked.limit && last !== undefined ? { next: String(last.revision) } : {}) } }
  }
  return refuse('invalid', 'A workspace or folder has "items", "history" and "edits"')
}
