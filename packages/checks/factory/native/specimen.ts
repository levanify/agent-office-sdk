import { readFile } from 'node:fs/promises'
import { isRefusal, PersonId, type Refusal, type SessionHost } from '@office/core'
import { loadFonts, passwordEncryption, shelfContext } from '@office/draw'
import { decks, type DeckEdit } from '@office/deck'
import {
  convertDocument,
  doc,
  documentPages,
  documents,
  writeOffice,
  type DocReader,
  type DocumentEdit,
  type FileProtection,
} from '@office/doc'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import type { Scalar } from './parts.ts'
import { type OtherEnding, type Program, programs } from './programs.data.ts'

export interface Claim {
  readonly line: string
  readonly caps?: readonly string[]
  readonly did: string
  readonly file?: Readonly<Record<string, Scalar>>
  readonly live?: Readonly<Record<string, Scalar>>
  readonly printed?: Readonly<Record<string, Scalar>>
}
export interface Tries {
  readonly locked: string
  readonly open: string
  readonly password?: string
}
export interface Specimen {
  readonly name: string
  readonly program: Program
  readonly ending?: OtherEnding
  readonly password?: string
  readonly savesInPlace?: true
  readonly tries?: Tries
  readonly make: () => Uint8Array
  readonly claims: readonly Claim[]
  readonly trap?: 'damaged file' | 'wrong expectation' | 'false saved result'
}
export class Unmade extends Error {
  readonly refusal: Refusal
  constructor(refusal: Refusal) {
    super(refusal.refused + ': ' + refusal.message)
    this.refusal = refusal
  }
}
export function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Unmade(value)
  return value
}
const picture = new Uint8Array(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
    'base64',
  ),
)
export function host(): SessionHost {
  const context = { ...shelfContext(), upload: (id: string) => (id === 'u_picture' ? picture : undefined) },
    owner = { person: PersonId.parse('u_1'), role: 'owner', via: 'person', member: () => true } as const
  return { context: () => context, guard: { principal: owner } }
}

type WorkbookSteps = readonly (readonly WorkbookEdit[])[]
type Sheets = ReturnType<typeof workbooks.create>
function leftBy<T>(steps: WorkbookSteps, leave: (book: Sheets) => T): T {
  const book = workbooks.create('Specimen', host())
  for (const edits of steps) good(book.edit(edits))
  return leave(book)
}
export const workbook = (...steps: WorkbookSteps): Uint8Array =>
  leftBy(steps, (book) => good(book.exportOffice()).bytes)
export const workbookCopy = (copy: 'clean' | 'numbers', ...steps: WorkbookSteps): Uint8Array =>
  leftBy(steps, (book) => good(book.exportOffice(copy)).bytes)
export const lockedWorkbook = (protection: FileProtection, ...steps: WorkbookSteps): Promise<Uint8Array> =>
  leftBy(steps, async (book) => good(await book.exportProtected(protection)).bytes)
const olderWorkbooks = {
  xls: (book: Sheets) => book.exportXls(),
  xlsb: (book: Sheets) => book.exportXlsb(),
  ods: (book: Sheets) => book.exportOds(),
} as const
export const convertedWorkbook = (ending: keyof typeof olderWorkbooks, ...steps: WorkbookSteps): Uint8Array =>
  leftBy(steps, (book) => good(olderWorkbooks[ending](book)).bytes)
type DocumentSteps = readonly (readonly DocumentEdit[])[]
type Written = ReturnType<typeof documents.create>
function wrote<T>(steps: DocumentSteps, leave: (written: Written) => T): T {
  const written = documents.create('Specimen', host())
  for (const edits of steps) good(written.edit(edits))
  return leave(written)
}
export const document = (...steps: DocumentSteps): Uint8Array =>
  wrote(steps, (written) => good(written.exportOffice()).bytes)
export const documentSnapshot = (...steps: DocumentSteps): Uint8Array => wrote(steps, (written) => good(written.save()))
export const lockedDocument = (protection: FileProtection, ...steps: DocumentSteps): Promise<Uint8Array> =>
  wrote(steps, async (written) => good(await written.exportProtected(protection)).bytes)
export const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
const quiet = {
  subtle: globalThis.crypto.subtle,
  getRandomValues: (bytes: Uint8Array<ArrayBuffer>) => bytes.fill(7),
}
export const keyed = (name: string, password: string): FileProtection => ({
  name,
  key: 'specimen',
  provider: passwordEncryption({ crypto: quiet, password: () => Promise.resolve(password) }),
})
const isLocked = (bytes: Uint8Array): boolean => bytes[0] === 0xd0 && bytes[1] === 0xcf
export async function unlocked({ program, password }: Specimen, bytes: Uint8Array): Promise<Uint8Array> {
  if (password === undefined || !isLocked(bytes)) return bytes
  const { ending } = programs[program],
    unlock = keyed('Specimen.' + ending, password)
  return good(await unlock.provider.unlock(bytes, { name: unlock.name, key: unlock.key, purpose: 'open' }))
}
type Laid = Required<Pick<Parameters<typeof writeOffice>[1], 'pageOf' | 'countersAt' | 'pageCount'>> & {
  readonly copy: 'full'
}
const paged = <T>(steps: DocumentSteps, write: (file: DocReader, laid: Laid) => T): T =>
  wrote(steps, (written) => {
    const file = doc.open(good(written.save())),
      pages = documentPages(file, fonts)
    return write(file, {
      copy: 'full',
      pageOf: (block) => pages.numberOf(block),
      countersAt: (block) => pages.countersAt(block),
      pageCount: () => pages.count,
    })
  })
const laidOut = (copy: 'full' | 'clean', steps: DocumentSteps): Uint8Array =>
  paged(steps, (file, laid) => good(writeOffice(file, { ...laid, copy, format: 'office', place: undefined })).bytes)
export const pagedDocument = (...steps: DocumentSteps): Uint8Array => laidOut('full', steps)
export const cleanDocument = (...steps: DocumentSteps): Uint8Array => laidOut('clean', steps)
export const convertedDocument = (format: 'doc' | 'odt' | 'rtf', ...steps: DocumentSteps): Uint8Array =>
  paged(steps, (file, laid) => good(convertDocument(file, format, laid)).bytes)
export function deck(...steps: readonly (readonly DeckEdit[])[]): Uint8Array {
  const shown = decks.create('Specimen', host())
  try {
    for (const edits of steps) good(shown.edit(edits))
    return good(shown.exportOffice()).bytes
  } finally {
    shown.dispose()
  }
}
export function reopened(program: Program, bytes: Uint8Array, ending?: OtherEnding): Uint8Array {
  const factory = { Excel: workbooks, PowerPoint: decks, Word: documents }[program],
    session = good(factory.importOffice(bytes, 'Saved by Office' + (ending === undefined ? '' : '.' + ending), host()))
  try {
    return good(session.exportOffice()).bytes
  } finally {
    session.dispose()
  }
}
const asked = / (?:shown|recalculated)$/
export const shownIn = (specimen: Specimen): readonly string[] =>
  specimen.tries === undefined ? shownOn(specimen) : given(specimen.tries)
const given = ({ locked, open, password }: Tries): readonly string[] => [
  locked,
  open,
  ...(password === undefined ? [] : [password]),
]
const shownOn = (specimen: Specimen): readonly string[] =>
  specimen.claims.flatMap((claim) =>
    Object.keys(claim.live ?? {}).flatMap((key) => (asked.test(key) ? [key.replace(asked, '')] : [])),
  )
