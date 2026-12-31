import type { Trouble } from '../artifacts/trouble.ts'
import { Effect, Schema } from 'effect'
import {
  actions,
  type DelimitedInput,
  type ArtifactKind,
  ArtifactId,
  isRefusal,
  refuse,
  type Refusal,
} from '@office/core'
import { reserveBates } from '../artifacts/pdf-bates.ts'
import { folderNamed, locate, movingThings, type Location } from '../access/location.ts'
import { needs, notThere, roleFrom } from '../access/roles.ts'
import { begin, startOf, type Start } from '../artifacts/begin.ts'
import type { Served } from '../artifacts/open-file.ts'
import type { Work } from '../artifacts/keeper.ts'
import { paperOf } from '../artifacts/paper.ts'
import type { Beginning } from '../artifacts/workbench.ts'
import { folder } from '../store/folder.ts'
import { upload } from '../store/upload.ts'
import { workspace } from '../store/workspace.ts'
import { folders } from '../store/together/folders.ts'
import { freshId } from '../store/together/transaction.ts'
import { addressOfFile } from './address.ts'
import { comparedContent } from './compared-documents.ts'
import { comeBack, nothingChanged, type AsNew, type CameFrom } from './coming-back.ts'
import { orAsksPassword } from './locked-files.ts'
import { doneBefore, answered, carry, type Answer, type Call, type Carried } from './handler.ts'

interface Input {
  readonly title: string
  readonly from?: string | undefined
  readonly delimited?: DelimitedInput | undefined
  readonly type: ArtifactKind | 'folder'
  readonly in?: string | undefined
  readonly cameFrom?: CameFrom | undefined
  readonly asNew?: boolean | undefined
  readonly comparedWith?: string | undefined
  readonly changeId: string
}
interface Content extends Start {
  readonly also: readonly string[]
  readonly origin: string | null
  readonly original: { readonly path: string; readonly name: string } | undefined
}
const mostNotes = 100
const shortened = (notes: readonly string[]): readonly string[] =>
  notes.length <= mostNotes
    ? notes
    : [...notes.slice(0, mostNotes - 1), `And ${notes.length - mostNotes + 1} more like these`]

const contentOf = Effect.fn('contentOf')(function* (
  work: Work,
  type: Served,
  input: Input,
  workspace: string,
): Effect.fn.Return<Content | Refusal, Trouble> {
  const { from } = input,
    start = (which: string, its: () => Effect.Effect<Beginning | Refusal, Trouble>) =>
      startOf(work, workspace, type.name, which, its)
  if (input.comparedWith !== undefined && from !== undefined) {
    const made = yield* comparedContent(work, start, { from, comparedWith: input.comparedWith, title: input.title })
    return isRefusal(made) ? made : { ...made, original: undefined }
  }
  if (from === undefined) {
    if (type.name === 'pdf') return refuse('invalid', 'Upload a PDF or copy an existing PDF')
    const made = yield* start('empty', () => Effect.succeed({ kind: 'empty', title: input.title }))
    return isRefusal(made) ? made : { ...made, also: [], origin: null, original: undefined }
  }
  if (from.startsWith('a_')) {
    const source = yield* work.about(from)
    if (isRefusal(source)) return source
    const { role, row } = source
    if (role === undefined || row.gone) return notThere()
    if (source.type.name !== input.type)
      return refuse('invalid', `This is a ${source.type.name}, so the copy has to be one as well`)
    if (input.type === 'pdf') {
      const no = needs(role, 'editor')
      if (no !== undefined) return no
    }
    const made = yield* start(`copy for ${role}`, () =>
        Effect.gen(function* () {
          return {
            kind: 'copy',
            of: yield* paperOf(work, source),
            role,
            from: Schema.decodeUnknownSync(ArtifactId)(row.id),
            title: input.title,
          }
        }),
      ),
      isWhole = role === 'editor' || role === 'owner'
    return isRefusal(made)
      ? made
      : {
          ...made,
          also: [
            ...(isWhole ? [] : ['Copied without comments, notes and other parts that you may not see']),
            'Only you can open this copy. Share it to let others in',
          ],
          origin: row.id,
          original: undefined,
        }
  }
  if (!from.startsWith('up_'))
    return refuse(
      'invalid',
      '"from" takes an uploadId or the ID of a file here. For a file on a computer, call upload first',
    )
  const its = yield* work.tx.one(upload.one, { id: from })
  if (its === undefined) return notThere()
  const { path, name, arrived } = its
  if (!arrived || path === null)
    return refuse('invalid', 'This file has not arrived yet. Send it to the address from upload first')
  if (input.delimited !== undefined && !/\.(csv|tsv|txt)$/i.test(name))
    return refuse('invalid', 'Use delimited settings with CSV or TSV uploads')
  const made = yield* start('upload', () =>
    Effect.gen(function* () {
      return {
        kind: 'office',
        delimited: input.delimited,
        bytes: yield* work.world.files.get(work.asking.organisation, path),
        name,
      }
    }),
  )
  return isRefusal(made) ? made : { ...made, also: [], origin: null, original: { path, name } }
})
const cameBack = Effect.fn('cameBack')(function* (
  work: Work,
  call: Call,
  type: Served,
  { from, cameFrom, asNew }: Input,
): Effect.fn.Return<Answer | AsNew | Refusal, Trouble> {
  const its =
    from?.startsWith('up_') === true && asNew !== true && type.cameBack !== undefined
      ? yield* work.tx.one(upload.one, { id: from })
      : undefined
  return its?.arrived === true && its.path !== null
    ? yield* comeBack(work, call, type.name, { id: its.id, path: its.path, name: its.name }, cameFrom)
    : { becomesNew: [] }
})
const makeFolder = Effect.fn('makeFolder')(function* (
  work: Work,
  call: Call,
  input: Input,
  at: Location,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  const found = yield* movingThings(() => folderNamed(work.tx, at, input.title, call.request))
  if (isRefusal(found)) return found
  const { id, made } = found
  if (made !== undefined)
    work.later(() => {
      call.desk.folderChanged(call.who.organisation_id, at.workspace)
    })
  const its = yield* work.tx.one(folder.one, { id })
  const body = {
    status: 'done',
    change: made ?? nothingChanged,
    id,
    type: 'folder',
    revision: its?.moved_in ?? 0,
    in: at.folder ?? at.workspace,
    url: addressOfFile(call.desk.origin, id),
    existed: made === undefined,
  }
  return answered(body, [{ id: at.workspace, role: 'editor' }])
})
export const create = (): Carried =>
  carry(actions.create, {
    again: (_work, _call, _input, did) => Effect.succeed(doneBefore(did)),
    run: (work, call, input: Input) =>
      Effect.gen(function* () {
        return orAsksPassword(yield* make(work, call, input), call.desk.origin, input.from)
      }),
  })
const make = Effect.fn('make')(function* (
  work: Work,
  call: Call,
  input: Input,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  if (input.type === 'pdf' && !work.world.types.has(input.type))
    return refuse('invalid', 'Choose an installed artifact kind')
  if (
    input.delimited !== undefined &&
    (input.type !== 'spreadsheet' || input.from?.startsWith('up_') !== true || input.cameFrom !== undefined)
  )
    return refuse('invalid', 'Choose text settings for a new spreadsheet from a delimited upload')
  if (
    input.comparedWith !== undefined &&
    (input.type !== 'document' ||
      input.from?.startsWith('a_') !== true ||
      input.cameFrom !== undefined ||
      input.asNew !== undefined)
  )
    return refuse('invalid', 'Compare two documents, the first in "from" and the second in "comparedWith"')
  const type = input.type === 'folder' ? undefined : work.world.types.get(input.type),
    back =
      type === undefined || input.delimited !== undefined
        ? { becomesNew: [] }
        : yield* cameBack(work, call, type, input)
  if (!('becomesNew' in back)) return back
  const at = yield* movingThings(() =>
    locate(work.tx, call.who, input.in, input.type === 'folder' ? call.request : undefined),
  )
  if (isRefusal(at)) return at
  const no = needs(roleFrom((yield* work.tx.one(workspace.one, { id: at.workspace }))?.role), 'editor')
  if (no !== undefined) return no
  if (input.type === 'folder')
    return input.from === undefined
      ? yield* makeFolder(work, call, input, at)
      : refuse('invalid', 'A folder cannot be made from a file')
  if (type === undefined) return refuse('unsupported', `This server cannot make a ${input.type} yet`)
  const content = yield* contentOf(work, type, input, at.workspace)
  if (isRefusal(content)) return content
  const id = freshId('a'),
    change = freshId('h'),
    notes = shortened([...back.becomesNew, ...content.notes, ...content.also])
  const made = yield* movingThings(() =>
    work.tx.one(folders.addFile, {
      workspace: at.workspace,
      id,
      type: input.type,
      title: input.title,
      in: at.folder,
      alone: content.origin !== null,
      origin: content.origin,
      change,
      request: call.request,
    }),
  )
  if (isRefusal(made)) return made
  if (input.type === 'pdf' && content.pdfBates !== undefined) {
    const issue = yield* reserveBates(work, id, content.pdfBates)
    if (issue !== undefined) return issue
  }
  yield* begin(work, id, content, content.original)
  work.later(() => {
    call.desk.folderChanged(call.who.organisation_id, at.workspace)
  })
  const body = {
    status: 'done',
    change,
    id,
    type: input.type,
    revision: 0,
    in: at.folder ?? at.workspace,
    url: addressOfFile(call.desk.origin, id),
    existed: false,
    ...(notes.length === 0 ? {} : { notes }),
  }
  return answered(body, [{ id, role: 'editor' }])
})
