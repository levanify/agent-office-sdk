import { actions, ArtifactId, isRefusal, refuse, type Refusal } from '@office/core'
import { locate, movingThings, type Location } from '../access/location.ts'
import { needs, notThere, roleFrom } from '../access/roles.ts'
import { begin } from '../artifacts/begin.ts'
import type { Served } from '../artifacts/open-file.ts'
import type { Work } from '../artifacts/keeper.ts'
import { folder } from '../store/folder.ts'
import { upload } from '../store/upload.ts'
import { workspace } from '../store/workspace.ts'
import { folders } from '../store/together/folders.ts'
import { freshId } from '../store/together/transaction.ts'
import { addressOfFile } from './address.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'

interface Input { readonly type: 'spreadsheet' | 'deck' | 'document' | 'folder'; readonly title: string; readonly in?: string | undefined; readonly from?: string | undefined; readonly changeId: string }
interface Content { readonly bytes: Uint8Array; readonly notes: readonly string[]; readonly origin: string | null; readonly original: string | null }
export const nothingChanged = 'h_nothing'

async function contentOf(work: Work, type: Served, input: Input): Promise<Content | Refusal> {
  if (input.from === undefined) return { bytes: type.empty(input.title), notes: [], origin: null, original: null }
  if (input.from.startsWith('a_')) {
    const source = work.file(input.from, 'main', 'source')
    if (isRefusal(source)) return source
    if (source.role === undefined || source.row.gone) return notThere()
    if (source.type.name !== input.type) return refuse('invalid', `This is a ${source.type.name}, so the copy has to be one as well`)
    const whole = source.role === 'editor' || source.role === 'owner'
    const notes = [...(whole ? [] : ['Copied without comments, notes and other parts that you may not see']), 'Only you can open this copy. Share it to let others in']
    return { bytes: source.held.file.copy({ role: source.role, from: ArtifactId.parse(source.row.id) }), notes, origin: source.row.id, original: null }
  }
  const its = await work.tx.one(upload.one, { id: input.from })
  if (its === undefined) return notThere()
  if (!its.arrived || its.path === null) return refuse('invalid', 'This file has not arrived yet. Send it to the address from upload first')
  const read = type.readOffice(await work.world.files.get(work.asking.organisation, its.path), its.name)
  return isRefusal(read) ? read : { bytes: read.snapshot, notes: read.notes, origin: null, original: its.path }
}
async function makeFolder(work: Work, call: Call, input: Input, at: Location): Promise<Answer | Refusal> {
  const there = await work.tx.one(folder.named, { workspace: at.workspace, parent: at.folder, name: input.title })
  const id = there?.id ?? freshId('f'), change = there === undefined ? freshId('h') : nothingChanged
  if (there === undefined) {
    const made = await movingThings(() => work.tx.one(folders.addFolder, { workspace: at.workspace, id, name: input.title, in: at.folder, change, request: call.request }))
    if (isRefusal(made)) return made
    work.later(() => { call.desk.folderChanged(call.who.organisation_id, at.workspace) })
  }
  const its = await work.tx.one(folder.one, { id })
  const body = { status: 'done', change, id, type: 'folder', revision: its?.moved_in ?? 0, in: at.folder ?? at.workspace, url: addressOfFile(call.desk.origin, id), existed: there !== undefined }
  return { body, did: { body } }
}
export const create = (): Carried => carry(actions.create, {
  wants: (input: Input) => (input.from?.startsWith('a_') === true ? [{ artifact: input.from, branch: 'main', how: 'source' as const }] : []),
  run: async (work, call, input) => {
    const at = await movingThings(() => locate(work.tx, call.who, input.in, input.type === 'folder' ? call.request : undefined))
    if (isRefusal(at)) return at
    const no = needs(roleFrom((await work.tx.one(workspace.one, { id: at.workspace }))?.role), 'editor')
    if (no !== undefined) return no
    if (input.type === 'folder') return input.from === undefined ? makeFolder(work, call, input, at) : refuse('invalid', 'A folder cannot be made from a file')
    const type = work.world.types.get(input.type)
    if (type === undefined) return refuse('unsupported', `This server cannot make a ${input.type} yet`)
    const content = await contentOf(work, type, input)
    if (isRefusal(content)) return content
    const id = freshId('a'), change = freshId('h')
    const made = await movingThings(() => work.tx.one(folders.addFile, { workspace: at.workspace, id, type: input.type, title: input.title, in: at.folder, alone: content.origin !== null, origin: content.origin, change, request: call.request }))
    if (isRefusal(made)) return made
    const opened = await begin(work, id, at.workspace, type, content.bytes, content.original)
    if (isRefusal(opened)) return opened
    work.later(() => { call.desk.folderChanged(call.who.organisation_id, at.workspace) })
    const body = { status: 'done', change, id, type: input.type, revision: 0, in: at.folder ?? at.workspace, url: addressOfFile(call.desk.origin, id), existed: false, ...(content.notes.length === 0 ? {} : { notes: content.notes }) }
    return { body, did: { body } }
  },
  again: (_work, _call, _input, did) => Promise.resolve(typeof did['body'] === 'object' && did['body'] !== null ? { body: { ...did['body'] } } : notThere()),
})
