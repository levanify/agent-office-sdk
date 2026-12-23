import type { PictureCutter } from '@office/draw'
import { fileFormats, refuse, type Refusal } from '@office/core'
import { BrokenXml, isCompound, NotAnOfficeFile } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { onceEdited } from '../model/unmarked-changes.ts'
import { fromOldWord } from '../word97/old-word.ts'
import { readDocument, type ReadDocument } from './read-document.ts'
import { readOdt } from './read-odt.ts'
import { shownDoc } from './shown-doc.ts'
import { saveSnapshot } from './snapshot.ts'
import type { CountersAt } from '../model/page-fields.ts'
import { pagesNote } from './refresh-marks.ts'
import { writeDocument, type PageOf } from './write-document.ts'

export interface Arrived {
  readonly snapshot: Uint8Array
  readonly notes: readonly string[]
}
export interface NotCurrent {
  readonly place: string
  readonly state: 'may_be_old' | 'out_of_date' | 'missing'
  readonly lastKnown?: string | number | null
}
export interface Left {
  readonly bytes: Uint8Array
  readonly type: string
  readonly ending: string
  readonly notes?: readonly string[]
  readonly onceEdited?: readonly string[]
  readonly notCurrent: readonly NotCurrent[]
}
export const endings = fileFormats.document.endings

function readOldWord(bytes: Uint8Array, title: string): ReadDocument {
  const { pack, notes } = fromOldWord(bytes),
    read = readDocument(pack.save(), title)
  return { doc: read.doc, notes: [...notes, ...read.notes] }
}
export function readOffice(bytes: Uint8Array, name: string): Arrived | Refusal {
  try {
    const title = name.replace(/\.[^.]+$/, '')
    const { doc, notes } = isCompound(bytes)
      ? readOldWord(bytes, title)
      : /\.odt$/i.test(name)
        ? readOdt(bytes, title)
        : readDocument(bytes, title)
    return { snapshot: saveSnapshot(doc), notes }
  } catch (problem) {
    if (problem instanceof NotAnOfficeFile) return refuse('invalid', problem.message)
    if (problem instanceof BrokenXml)
      return refuse('invalid', `${name} is damaged, so we cannot read it. ${problem.message}`)
    throw problem
  }
}
const states: ReadonlyMap<string, NotCurrent['state']> = new Map([
  ['changed', 'out_of_date'],
  ['gone', 'missing'],
  ['not_checked_yet', 'may_be_old'],
])
export const notCurrent = (doc: DocReader): readonly NotCurrent[] =>
  doc.margin.links.flatMap((l) => {
    const state = states.get(l.state),
      place = doc.addressOf(l.at)
    return state === undefined || place === undefined ? [] : [{ place, state, lastKnown: l.value ?? l.shown }]
  })
export function staysOut(unreadable: readonly string[]): Refusal | undefined {
  return unreadable.length === 0
    ? undefined
    : refuse(
        'invalid',
        `We cannot make a clean copy, because this part of the file is damaged: ${unreadable.join(', ')}. Somebody who can edit the document can still download a full copy, or the file as it was uploaded`,
      )
}
export function writeOffice(
  doc: DocReader,
  {
    copy,
    format,
    pageOf,
    countersAt,
    pageCount,
    cut,
    title,
  }: {
    readonly copy: 'full' | 'clean' | 'numbers'
    readonly format: 'office' | 'csv' | 'tsv'
    readonly place: string | undefined
    readonly pageOf?: PageOf
    readonly countersAt?: CountersAt
    readonly pageCount?: () => number
    readonly cut?: PictureCutter
    readonly title?: string
  },
): Left | Refusal {
  if (format !== 'office')
    return refuse('invalid', 'A document cannot be a csv or tsv file. Ask for office, pdf or png')
  const { bytes, macros, unknownPages, unreadable } = writeDocument(doc, {
    copy: copy === 'full' ? 'full' : 'clean',
    ...(pageOf === undefined ? {} : { pageOf }),
    ...(countersAt === undefined ? {} : { countersAt }),
    ...(pageCount === undefined ? {} : { pageCount }),
    ...(cut === undefined ? {} : { cut }),
    ...(title === undefined ? {} : { title }),
  })
  const refused = staysOut(unreadable)
  if (refused !== undefined) return refused
  return {
    bytes,
    ...(unknownPages ? { notes: [pagesNote] } : {}),
    ...onceEdited(doc),
    ...(macros
      ? { type: 'application/vnd.ms-word.document.macroEnabled.12', ending: 'docm' }
      : { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', ending: 'docx' }),
    notCurrent: notCurrent(copy === 'full' ? doc : shownDoc(doc, { comments: false }).doc),
  }
}
