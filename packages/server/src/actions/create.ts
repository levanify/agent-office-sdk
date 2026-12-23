import { boardFiles, gatherBoardPages, type BoardUploads } from './board-uploads.ts'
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

interface Input extends BoardUploads {
  readonly delimited?: DelimitedInput | undefined
  readonly type: ArtifactKind | 'folder'
  readonly in?: string | undefined
  readonly cameFrom?: CameFrom | undefined
  readonly asNew?: boolean | undefined
  readonly comparedWith?: string | undefined
  readonly boardTemplate?: { readonly tags: readonly string[] } | undefined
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

async function contentOf(work: Work, type: Served, input: Input, workspace: string): Promise<Content | Refusal> {
  const { from } = input,
    start = (which: string, its: () => Promise<Beginning | Refusal>) => startOf(work, workspace, type.name, which, its)
  if (input.boardPages) {
    const made = await start('boardPages', () => gatherBoardPages(work, input))
    return isRefusal(made) ? made : { ...made, also: [], origin: null, original: undefined }
  }
  if (input.comparedWith !== undefined && from !== undefined) {
    const made = await comparedContent(work, start, { from, comparedWith: input.comparedWith, title: input.title })
    return isRefusal(made) ? made : { ...made, original: undefined }
  }
  if (from === undefined) {
    if (type.name === 'pdf') return refuse('invalid', 'Upload a PDF or copy an existing PDF')
    const made = await start('empty', () => Promise.resolve({ kind: 'empty', title: input.title }))
    return isRefusal(made) ? made : { ...made, also: [], origin: null, original: undefined }
  }
  if (from.startsWith('a_')) {
    const source = await work.about(from)
    if (isRefusal(source)) return source
    const { role, row } = source
    if (role === undefined || row.gone) return notThere()
    if (source.type.name !== input.type)
      return refuse('invalid', `This is a ${source.type.name}, so the copy has to be one as well`)
    if (input.type === 'pdf') {
      const no = needs(role, 'editor')
      if (no !== undefined) return no
    }
    const made = await start(`copy for ${role}`, async () => ({
        kind: 'copy',
        boardTemplate: input.boardTemplate,
        of: await paperOf(work, source),
        role,
        from: ArtifactId.parse(row.id),
        title: input.title,
      })),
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
  const its = await work.tx.one(upload.one, { id: from })
  if (its === undefined) return notThere()
  const { path, name, arrived } = its
  if (!arrived || path === null)
    return refuse('invalid', 'This file has not arrived yet. Send it to the address from upload first')
  if (input.delimited !== undefined && !/\.(csv|tsv|txt)$/i.test(name))
    return refuse('invalid', 'Use delimited settings with CSV or TSV uploads')
  const made = await start('upload', async () => ({
    kind: 'office',
    delimited: input.delimited,
    bytes: await work.world.files.get(work.asking.organisation, path),
    name,
  }))
  return isRefusal(made) ? made : { ...made, also: [], origin: null, original: { path, name } }
}
async function cameBack(
  work: Work,
  call: Call,
  type: Served,
  { from, cameFrom, asNew }: Input,
): Promise<Answer | AsNew | Refusal> {
  const its =
    from?.startsWith('up_') === true && asNew !== true && type.cameBack !== undefined
      ? await work.tx.one(upload.one, { id: from })
      : undefined
  return its?.arrived === true && its.path !== null
    ? comeBack(work, call, type.name, { id: its.id, path: its.path, name: its.name }, cameFrom)
    : { becomesNew: [] }
}
async function makeFolder(work: Work, call: Call, input: Input, at: Location): Promise<Answer | Refusal> {
  const found = await movingThings(() => folderNamed(work.tx, at, input.title, call.request))
  if (isRefusal(found)) return found
  const { id, made } = found
  if (made !== undefined)
    work.later(() => {
      call.desk.folderChanged(call.who.organisation_id, at.workspace)
    })
  const its = await work.tx.one(folder.one, { id })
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
}
export const create = (): Carried =>
  carry(actions.create, {
    again: async (work, _call, input, did) => {
      if (input.boardPages) {
        const files = await boardFiles(work, input)
        if (isRefusal(files)) return files
      }
      return doneBefore(did)
    },
    run: async (work, call, input: Input) =>
      orAsksPassword(await make(work, call, input), call.desk.origin, input.from),
  })
async function make(work: Work, call: Call, input: Input): Promise<Answer | Refusal> {
  if (
    input.boardPages &&
    (input.type !== 'board' ||
      input.boardTemplate !== undefined ||
      input.cameFrom !== undefined ||
      input.asNew !== undefined)
  )
    return refuse('invalid', 'Import pages into a new Board without template or return settings')
  if ((input.type === 'board' || input.type === 'records' || input.type === 'pdf') && !work.world.types.has(input.type))
    return refuse('invalid', 'Choose an installed artifact kind')
  if (
    input.boardTemplate !== undefined &&
    (input.type !== 'board' ||
      !ArtifactId.safeParse(input.from).success ||
      input.cameFrom !== undefined ||
      input.asNew !== undefined)
  )
    return refuse('invalid', 'Make a template from a saved Board file only')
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
      type === undefined || input.delimited !== undefined ? { becomesNew: [] } : await cameBack(work, call, type, input)
  if (!('becomesNew' in back)) return back
  const at = await movingThings(() =>
    locate(work.tx, call.who, input.in, input.type === 'folder' ? call.request : undefined),
  )
  if (isRefusal(at)) return at
  const no = needs(roleFrom((await work.tx.one(workspace.one, { id: at.workspace }))?.role), 'editor')
  if (no !== undefined) return no
  if (input.type === 'folder')
    return input.from === undefined
      ? makeFolder(work, call, input, at)
      : refuse('invalid', 'A folder cannot be made from a file')
  if (type === undefined) return refuse('unsupported', `This server cannot make a ${input.type} yet`)
  const content = await contentOf(work, type, input, at.workspace)
  if (isRefusal(content)) return content
  const id = freshId('a'),
    change = freshId('h'),
    notes = shortened([...back.becomesNew, ...content.notes, ...content.also])
  const made = await movingThings(() =>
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
    const issue = await reserveBates(work, id, content.pdfBates)
    if (issue !== undefined) return issue
  }
  await begin(work, id, content, content.original)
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
}
