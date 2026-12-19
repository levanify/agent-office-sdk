import { isRefusal, refuse, type RawEdit, type Refusal } from '@office/core'
import { z } from 'zod'
import { locate, movingThings } from '../access/location.ts'
import { needs, notThere, roleFrom } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import { workspace } from '../store/workspace.ts'
import { folders } from '../store/together/folders.ts'
import { freshId } from '../store/together/transaction.ts'
import { closest } from './closest.ts'
import { answered, explain, type Answer, type Call } from './handler.ts'

const name = z.string().min(1).max(100), folderId = z.string().startsWith('f_')
const where = z.string().nullable().optional()
export const folderEdits = {
  addFolder: { does: 'Makes a folder', takes: z.strictObject({ name, in: where, as: z.string().optional() }), example: { edit: 'addFolder', name: 'Models' } },
  renameFolder: { does: 'Gives a folder another name', takes: z.strictObject({ id: folderId, name }), example: { edit: 'renameFolder', id: 'f_1', name: 'Old models' } },
  moveItems: { does: 'Moves files and folders into another folder of this workspace. Without "in", to the top', takes: z.strictObject({ ids: z.array(z.string()).min(1).max(500), in: where }), example: { edit: 'moveItems', ids: ['a_1', 'f_2'], in: 'f_3' } },
  removeEmptyFolder: { does: 'Removes a folder that has nothing in it', takes: z.strictObject({ id: folderId }), example: { edit: 'removeEmptyFolder', id: 'f_1' } },
} as const

export async function editFolders(work: Work, call: Call, id: string, base: number, edits: readonly RawEdit[]): Promise<Answer | Refusal> {
  const its = await work.tx.one(workspace.one, { id }), no = needs(roleFrom(its?.role), 'editor'), [only] = edits
  if (its === undefined || no !== undefined) return no ?? notThere()
  if (only === undefined || edits.length > 1) return refuse('invalid', 'Send one folder edit at a time. moveItems takes up to 500 items')
  if (base > its.revision) return refuse('invalid', `This workspace is at version ${its.revision}`)
  const { edit, ...input } = only, change = freshId('h'), common = { workspace: id, change, request: call.request }
  const done = await movingThings(async (): Promise<Made | Refusal> => {
    const inside = async (text: string | null | undefined): Promise<string | null | Refusal> => {
      if (text === undefined || text === null || text === id) return null
      const at = await locate(work.tx, call.who, text, undefined)
      return isRefusal(at) ? at : at.workspace === id ? at.folder : refuse('invalid', 'That folder is in another workspace. Use share to move a file there')
    }
    if (edit === 'addFolder') {
      const read = folderEdits.addFolder.takes.safeParse(input)
      if (!read.success) return wrong(edit, read.error)
      const at = await inside(read.data.in), fresh = freshId('f')
      if (isRefusal(at)) return at
      const made = await work.tx.one(folders.addFolder, { ...common, id: fresh, name: read.data.name, in: at })
      return { revision: made?.revision ?? 0, made: [{ as: read.data.as ?? read.data.name, id: fresh, place: read.data.name }] }
    }
    if (edit === 'renameFolder') {
      const read = folderEdits.renameFolder.takes.safeParse(input)
      return read.success ? { revision: (await work.tx.one(folders.rename, { ...common, id: read.data.id, name: read.data.name, base }))?.revision ?? 0 } : wrong(edit, read.error)
    }
    if (edit === 'moveItems') {
      const read = folderEdits.moveItems.takes.safeParse(input)
      if (!read.success) return wrong(edit, read.error)
      const at = await inside(read.data.in)
      return isRefusal(at) ? at : { revision: (await work.tx.one(folders.move, { ...common, ids: read.data.ids, in: at, base }))?.revision ?? 0 }
    }
    if (edit === 'removeEmptyFolder') {
      const read = folderEdits.removeEmptyFolder.takes.safeParse(input)
      return read.success ? { revision: (await work.tx.one(folders.removeEmpty, { ...common, id: read.data.id, base }))?.revision ?? 0 } : wrong(edit, read.error)
    }
    const near = closest(edit, Object.keys(folderEdits))
    return refuse('invalid', `A workspace has no edit called ${edit}${near === undefined ? `. It has ${Object.keys(folderEdits).join(', ')}` : `. Did you mean ${near}?`}`)
  })
  if (isRefusal(done)) return done
  work.later(() => { call.desk.folderChanged(call.who.organisation_id, id) })
  const body = { status: 'done', change, revision: done.revision, changes: [], alsoChanged: [], errors: [], ...(done.made === undefined ? {} : { made: done.made }) }
  return answered(body, [{ id, role: 'editor' }])
}
interface Made { readonly revision: number; readonly made?: readonly { readonly as: string; readonly id: string; readonly place: string }[] }
const wrong = (edit: keyof typeof folderEdits, error: z.ZodError): Refusal => refuse('invalid', `${explain(error, Object.keys(folderEdits[edit].takes.shape))}. The right form is like ${JSON.stringify(folderEdits[edit].example)}`)
