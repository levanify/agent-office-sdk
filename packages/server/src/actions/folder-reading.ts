import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { locate } from '../access/location.ts'
import { notThere } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import { folder } from '../store/folder.ts'
import { folders } from '../store/together/folders.ts'
import { workspace } from '../store/workspace.ts'
import { folderListing } from './edit-listing.ts'
import type { Answer, Call } from './handler.ts'
import { beforeOf, latelyShown, type Paged } from './past.ts'

interface Asked extends Paged {
  readonly id: string
  readonly what: string
  readonly place?: string | undefined
}
export const readFolder = Effect.fn('readFolder')(function* (
  work: Work,
  call: Call,
  asked: Asked,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  const at = yield* locate(work.tx, call.who, asked.id, undefined)
  if (isRefusal(at)) return at
  const space = yield* work.tx.one(workspace.one, { id: at.workspace }),
    own = at.folder === null ? undefined : yield* work.tx.one(folder.one, { id: at.folder })
  if (space === undefined) return notThere()
  const common = {
    id: asked.id,
    type: at.folder === null ? 'workspace' : 'folder',
    what: asked.what,
    title: own?.name ?? space.name,
    revision: space.revision,
  }
  if (asked.what === 'outline' || asked.what === 'items') {
    const page = { after: asked.after ?? null, limit: asked.limit + 1 },
      { workspace: its } = at
    const rows =
      asked.place === 'bin'
        ? yield* work.tx.all(folders.binned, { workspace: its, ...page })
        : asked.place === 'shared'
          ? yield* work.tx.all(folders.shared, page)
          : yield* work.tx.all(folders.inside, { workspace: its, in: at.folder, ...page })
    const items = rows.slice(0, asked.limit),
      last = items.at(-1),
      next = rows.length > asked.limit && last !== undefined ? { next: last.key } : {}
    return {
      body: {
        ...common,
        ...next,
        ...(asked.what === 'items'
          ? { items: items.map((item) => ({ id: item.id, type: item.type, title: item.title, ...latelyShown(item) })) }
          : { outline: items.map(({ id, title }) => ({ place: title, title, id })) }),
      },
    }
  }
  if (asked.what === 'edits') {
    const body = folderListing(asked.place)
    return isRefusal(body) ? body : { body: { ...common, ...body } }
  }
  if (asked.what === 'history') {
    const rows = yield* work.tx.all(folders.history, {
        workspace: at.workspace,
        before: beforeOf(asked.after),
        limit: asked.limit + 1,
      }),
      shown = rows.slice(0, asked.limit),
      last = shown.at(-1)
    return {
      body: {
        ...common,
        changes: shown.map((r) => ({
          id: r.id,
          revision: r.revision,
          by: r.by,
          at: r.at.toISOString(),
          says: r.says,
          ...(r.request === null ? {} : { request: r.request }),
        })),
        ...(rows.length > asked.limit && last !== undefined ? { next: String(last.revision) } : {}),
      },
    }
  }
  return refuse('invalid', 'A workspace or folder has "items", "history" and "edits"')
})
