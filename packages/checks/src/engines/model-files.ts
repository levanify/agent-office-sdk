import { Schema } from 'effect'
import { createHash } from 'node:crypto'
import { readdirSync, readFileSync } from 'node:fs'
import { UserText } from '@office/core'
import { readWorkbook, type Workbook } from '@office/sheet'

const folder = new URL('../../../../test-files/', import.meta.url),
  zone = 'America/New_York'
export const hashOf = (what: Uint8Array | string): string =>
  createHash('sha256').update(what).digest('hex').slice(0, 16)
const dayIn = (time: string): string => new Intl.DateTimeFormat('en-CA', { timeZone: zone }).format(new Date(time))
export interface ModelFile {
  readonly number: number
  readonly hash: string
  readonly title: string
  readonly bytes: Uint8Array
}

export function modelFiles(): readonly ModelFile[] {
  const files = new Map<string, Pick<ModelFile, 'title' | 'bytes'>>()
  for (const name of readdirSync(folder)
    .filter((n) => n.endsWith('.xlsx') && !n.startsWith('~'))
    .toSorted()) {
    const bytes = new Uint8Array(readFileSync(new URL(name, folder))),
      hash = hashOf(bytes)
    if (!files.has(hash)) files.set(hash, { bytes, title: name.slice(0, -'.xlsx'.length) })
  }
  return [...files].map(([hash, file], i) => ({ ...file, number: i + 1, hash }))
}
export function openedModel({ title, bytes }: ModelFile): Workbook {
  const { book } = readWorkbook(bytes, { title, zone }),
    properties = new TextDecoder().decode(book.keptPart('docProps/core.xml') ?? new Uint8Array()),
    savedAt = /<dcterms:modified[^>]*>([^<]+)/.exec(properties)?.[1]
  if (savedAt !== undefined)
    book.putCalculation({ ...book.calculation, day: Schema.decodeUnknownSync(UserText)(`${dayIn(savedAt)}T12:00:00`) })
  return book
}
