import { type FileKind, isRefusal, type RawEdit } from '@office/core'
import { checkPackage, OfficePackage, type Fault } from '@office/ooxml'
import type { Served } from '@office/server'
import { changesOf, notAllowed, type Changed, type May } from './kept-parts.ts'
import { mayChange, type Touching } from './single-edits.data.ts'

type File = ReturnType<Served['open']>
interface Single {
  readonly touching: Touching
  readonly edits: readonly RawEdit[]
}
export interface Kept {
  readonly touching: Touching
  readonly lost: readonly Changed[]
  readonly faults: readonly Fault[]
  readonly written: Uint8Array
}
const day = { now: '2026-12-19T09:00:00', fresh: 'no' } as const
const firstText = (file: File): { readonly place: string; readonly text: string } | undefined => {
  const read = file.read({ what: 'content', place: undefined, after: undefined, limit: 60, role: 'editor' })
  return isRefusal(read)
    ? undefined
    : read.text?.find((t) => t.text.trim() !== '' && t.kind !== 'notes' && t.kind !== 'table')
}
const firstWord = (text: string): string => /[\p{L}\p{N}]+/u.exec(text)?.[0] ?? text.trim()
function inWorkbook(file: File): readonly Single[] {
  const read = file.read({ what: 'outline', place: undefined, after: undefined, limit: 400, role: 'editor' }),
    sheets = isRefusal(read)
      ? []
      : (read.outline ?? [])
          .filter((o) => o.id?.startsWith('w_') === true && !o.place.includes('!'))
          .map((o) => o.place)
  const [first] = sheets
  if (first === undefined) return []
  const below = `${first}!B${1 + Math.max(0, ...(isRefusal(read) ? [] : (read.outline ?? [])).flatMap((o) => [...o.place.matchAll(/\d+$/g)].map((m) => Number(m[0]))), ...(isRefusal(read) ? [] : (read.outline ?? [])).flatMap((o) => [...o.title.matchAll(/with (\d+) rows/g)].map((m) => Number(m[1]))))}`
  return [
    { touching: 'a typed cell', edits: [{ edit: 'setCells', at: below, values: [['typed here', 12.5]] }] },
    {
      touching: 'the look of a cell',
      edits: [{ edit: 'setStyle', range: below, numberFormat: '0.000', font: { bold: true } }],
    },
    { touching: 'a new sheet', edits: [{ edit: 'addSheet', name: 'Added here' }] },
  ]
}
function inDeck(file: File): readonly Single[] {
  const text = firstText(file)
  return [
    ...(text === undefined
      ? []
      : [
          {
            touching: 'the words of a shape' as const,
            edits: [{ edit: 'setText', at: text.place, text: 'Typed here' }],
          },
          {
            touching: 'the place of a shape' as const,
            edits: [{ edit: 'setPosition', shapes: [text.place], x: 60, y: 40 }],
          },
        ]),
    { touching: 'a new slide', edits: [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Added here' }] },
  ]
}
function inDocument(file: File): readonly Single[] {
  const text = firstText(file)
  return [
    ...(text === undefined
      ? []
      : [
          {
            touching: 'the words of a paragraph' as const,
            edits: [{ edit: 'setText', at: text.place, part: { find: firstWord(text.text) }, text: 'Typed here' }],
          },
          {
            touching: 'the look of words' as const,
            edits: [{ edit: 'setTextStyle', at: text.place, style: { bold: true } }],
          },
        ]),
    {
      touching: 'a new paragraph',
      edits: [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Added here' }] }],
    },
  ]
}
const edits = { spreadsheet: inWorkbook, deck: inDeck, document: inDocument } as const

export function writtenAgain(type: Served<FileKind>, file: File): Uint8Array {
  const written = file.writeOffice({ copy: 'full', format: 'office', place: undefined, title: 'Tried' })
  if (isRefusal(written)) throw new Error(`A ${type.name} cannot be written. ${written.message}`)
  return written.bytes
}
export function keptBy(
  type: Served<FileKind>,
  bytes: Uint8Array,
  name: string,
  only: readonly Touching[] = [],
): readonly Kept[] | string {
  const read = type.readOffice(bytes, name)
  if (isRefusal(read)) return read.message
  const start = type.open(read.snapshot),
    before = OfficePackage.open(bytes),
    judged = (touching: Touching, after: Uint8Array, may: readonly May[]): Kept => ({
      touching,
      lost: notAllowed(changesOf(bytes, after), may),
      faults: checkPackage(OfficePackage.open(after), before),
      written: after,
    })
  return [{ touching: 'nothing' as const, edits: [] }, ...edits[type.name](start)]
    .filter((s) => only.length === 0 || only.includes(s.touching))
    .flatMap(({ touching, edits: its }) => {
      const file = type.open(read.snapshot)
      let next = 0
      const done =
        its.length === 0
          ? undefined
          : file.request(
              its,
              {
                ids: { next: () => `kept${++next}n` },
                author: 'u_1',
                authorName: 'Ann',
                now: '2026-12-19T09:00:00.000Z',
                upload: () => undefined,
                linked: () => undefined,
                source: () => undefined,
              },
              day,
            )
      return done !== undefined && 'refusal' in done
        ? []
        : [judged(touching, writtenAgain(type, file), mayChange[touching])]
    })
}
