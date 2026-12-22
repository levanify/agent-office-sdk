import { boardPageEdits, isRefusal, refuse, type BoardPlacement, type Refusal } from '@office/core'
import { notThere } from '../access/roles.ts'
import type { Work } from '../artifacts/keeper.ts'
import type { Beginning } from '../artifacts/file-tasks.ts'
import { upload } from '../store/upload.ts'
export interface BoardUploads {
  readonly from?: string | undefined
  readonly title: string
  readonly boardPages?: { readonly pages: readonly BoardPlacement[] } | undefined
}
type Incoming = Extract<Beginning, { readonly kind: 'boardPages' }>
export async function boardFiles(work: Work, input: BoardUploads) {
  const { from, boardPages } = input
  const type = work.world.types.get('board')
  if (!type?.importPages || !boardPageEdits.every((name) => type.edits.some((e) => e.name === name && e.isSaid)))
    return refuse('unsupported', 'Enable Board frame, picture and locking commands before importing pages')
  if (!boardPages || !from?.startsWith('up_') || boardPages.pages[0]?.file !== undefined)
    return refuse('invalid', 'Use from for the first page upload')
  const unique = new Set(boardPages.pages.map((p) => p.file ?? from))
  const sources = []
  let bytes = 0
  for (const id of unique) {
    const row = await work.tx.one(upload.one, { id })
    if (!row) return notThere()
    if (!row.arrived || row.path === null) return refuse('invalid', 'Complete every upload before importing pages')
    if (!/\.(?:pdf|pptx)$/i.test(row.name)) return refuse('unsupported', 'Choose a PDF or PPTX file')
    bytes += row.size
    if (bytes > 100_000_000) return refuse('invalid', 'Select at most 100 MB of source files')
    sources.push({ id, name: row.name, path: row.path })
  }
  return { from, title: input.title, pages: boardPages.pages, sources }
}
export async function gatherBoardPages(work: Work, input: BoardUploads): Promise<Incoming | Refusal> {
  const found = await boardFiles(work, input)
  if (isRefusal(found)) return found
  const { from, title, pages, sources } = found
  const files = []
  for (const { id, name, path } of sources) {
    const bytes = await work.world.files.get(work.asking.organisation, path)
    files.push({ id, name, bytes })
  }
  return { kind: 'boardPages', title, from, pages, files }
}
