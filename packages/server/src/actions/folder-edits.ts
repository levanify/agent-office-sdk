import type { Trouble } from '../artifacts/trouble.ts'
import { taking, readAs, isRefusal, refuse, type RawEdit, type Refusal, type Unread } from '@office/core'
import { Effect, Result, Schema } from 'effect'
import { locate, movingThings } from '../access/location.ts'
import { needs, notThere, roleFrom } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import { workspace } from '../store/workspace.ts'
import { folders } from '../store/together/folders.ts'
import { freshId } from '../store/together/transaction.ts'
import { closest } from './closest.ts'
import { answered, explain, type Answer, type Call } from './handler.ts'

const name = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(100)),
  folderId = Schema.String.check(Schema.isStartingWith('f_'))
const where = Schema.optional(Schema.NullOr(Schema.String))
export const folderEdits = {
  addFolder: {
    does: 'Makes a folder',
    takes: taking({ name, in: where, as: Schema.optional(Schema.String) }),
    example: { edit: 'addFolder', name: 'Models' },
  },
  renameFolder: {
    does: 'Gives a folder another name',
    takes: taking({ id: folderId, name }),
    example: { edit: 'renameFolder', id: 'f_1', name: 'Old models' },
  },
  moveItems: {
    does: 'Moves files and folders into another folder of this workspace. Without "in", to the top',
    takes: taking({
      ids: Schema.Array(Schema.String).check(Schema.isMinLength(1), Schema.isMaxLength(500)),
      in: where,
    }),
    example: { edit: 'moveItems', ids: ['a_1', 'f_2'], in: 'f_3' },
  },
  removeEmptyFolder: {
    does: 'Removes a folder that has nothing in it',
    takes: taking({ id: folderId }),
    example: { edit: 'removeEmptyFolder', id: 'f_1' },
  },
} as const

export const editFolders = Effect.fn('editFolders')(function* (
  work: Work,
  call: Call,
  id: string,
  base: number,
  edits: readonly RawEdit[],
): Effect.fn.Return<Answer | Refusal, Trouble> {
  const its = yield* work.tx.one(workspace.one, { id }),
    no = needs(roleFrom(its?.role), 'editor'),
    [only] = edits
  if (its === undefined || no !== undefined) return no ?? notThere()
  if (only === undefined || edits.length > 1)
    return refuse('invalid', 'Send one folder edit at a time. moveItems takes up to 500 items')
  if (base > its.revision) return refuse('invalid', `This workspace is at version ${its.revision}`)
  const { edit, ...input } = only,
    change = freshId('h'),
    common = { workspace: id, change, request: call.request }
  const done = yield* movingThings((): Effect.Effect<Made | Refusal, Trouble> =>
    Effect.gen(function* () {
      const inside = (text: string | null | undefined): Effect.Effect<string | null | Refusal, Trouble> =>
        Effect.gen(function* () {
          if (text === undefined || text === null || text === id) return null
          const at = yield* locate(work.tx, call.who, text, undefined)
          return isRefusal(at)
            ? at
            : at.workspace === id
              ? at.folder
              : refuse('invalid', 'That folder is in another workspace. Use share to move a file there')
        })
      if (edit === 'addFolder') {
        const read = readAs(folderEdits.addFolder.takes, input)
        if (Result.isFailure(read)) return wrong(edit, read.failure)
        const at = yield* inside(read.success.in),
          fresh = freshId('f')
        if (isRefusal(at)) return at
        const made = yield* work.tx.one(folders.addFolder, { ...common, id: fresh, name: read.success.name, in: at })
        return {
          revision: made?.revision ?? 0,
          made: [{ as: read.success.as ?? read.success.name, id: fresh, place: read.success.name }],
        }
      }
      if (edit === 'renameFolder') {
        const read = readAs(folderEdits.renameFolder.takes, input)
        return Result.isSuccess(read)
          ? {
              revision:
                (yield* work.tx.one(folders.rename, { ...common, id: read.success.id, name: read.success.name, base }))
                  ?.revision ?? 0,
            }
          : wrong(edit, read.failure)
      }
      if (edit === 'moveItems') {
        const read = readAs(folderEdits.moveItems.takes, input)
        if (Result.isFailure(read)) return wrong(edit, read.failure)
        const at = yield* inside(read.success.in)
        return isRefusal(at)
          ? at
          : {
              revision:
                (yield* work.tx.one(folders.move, { ...common, ids: read.success.ids, in: at, base }))?.revision ?? 0,
            }
      }
      if (edit === 'removeEmptyFolder') {
        const read = readAs(folderEdits.removeEmptyFolder.takes, input)
        return Result.isSuccess(read)
          ? {
              revision:
                (yield* work.tx.one(folders.removeEmpty, { ...common, id: read.success.id, base }))?.revision ?? 0,
            }
          : wrong(edit, read.failure)
      }
      const near = closest(edit, Object.keys(folderEdits))
      return refuse(
        'invalid',
        `A workspace has no edit called ${edit}${near === undefined ? `. It has ${Object.keys(folderEdits).join(', ')}` : `. Did you mean ${near}?`}`,
      )
    }),
  )
  if (isRefusal(done)) return done
  work.later(() => {
    call.desk.folderChanged(call.who.organisation_id, id)
  })
  const body = {
    status: 'done',
    change,
    revision: done.revision,
    changes: [],
    alsoChanged: [],
    errors: [],
    ...(done.made === undefined ? {} : { made: done.made }),
  }
  return answered(body, [{ id, role: 'editor' }])
})
interface Made {
  readonly revision: number
  readonly made?: readonly { readonly as: string; readonly id: string; readonly place: string }[]
}
const wrong = (edit: keyof typeof folderEdits, error: Unread): Refusal =>
  refuse(
    'invalid',
    `${explain(error, Object.keys(folderEdits[edit].takes.fields))}. The right form is like ${JSON.stringify(folderEdits[edit].example)}`,
  )
