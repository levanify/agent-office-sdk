import {
  BrokenXml,
  child,
  element,
  everyElement,
  NotAnOfficeFile,
  OfficePackage,
  withChild,
  type Element,
} from '@office/ooxml'
import { addingPart, type DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { contentMark } from './encoding.ts'
import { bytesPart } from './parts.ts'
import { readReference, referenceTo, relationTypes } from './relations.ts'
import type { ShapePosition } from './position.ts'
import { toUnits } from './ids.ts'

const office = 'application/vnd.openxmlformats-officedocument.'
const kinds = [
  { kind: 'spreadsheet', family: 'spreadsheetml.sheet', ending: 'xlsx', program: 'Excel.Sheet.12', name: 'Worksheet' },
  {
    kind: 'document',
    family: 'wordprocessingml.document',
    ending: 'docx',
    program: 'Word.Document.12',
    name: 'Document',
  },
  {
    kind: 'deck',
    family: 'presentationml.presentation',
    ending: 'pptx',
    program: 'PowerPoint.Show.12',
    name: 'Presentation',
  },
] as const
export type ObjectFile = (typeof kinds)[number]
export const typeOfFile = ({ family }: ObjectFile): string => `${office}${family}`
const objects = 'http://schemas.openxmlformats.org/presentationml/2006/ole'
const mainKind = /\/officeDocument$/

export function objectFile(bytes: Uint8Array): ObjectFile | undefined {
  try {
    const file = OfficePackage.open(bytes)
    const main = file.relations('').find((r) => !r.external && mainKind.test(r.type))?.target
    if (main === undefined || !file.has(main)) return undefined
    if (file.paths.some((path) => /vbaProject|macroEnabled/i.test(file.contentType(path) ?? ''))) return undefined
    const type = file.contentType(main)
    return kinds.find(({ family }) => type === `${office}${family}.main+xml`)
  } catch (error) {
    if (error instanceof NotAnOfficeFile || error instanceof BrokenXml) return undefined
    throw error
  }
}

export function placeFile(
  deck: DeckReader,
  bytes: Uint8Array,
  file: ObjectFile,
): { readonly path: string; readonly changes: readonly DeckChange[] } {
  const mark = contentMark(bytes)
  let path = `ppt/embeddings/${mark}.${file.ending}`
  for (let n = 2; deck.part(path) !== undefined; n++) path = `ppt/embeddings/${mark}-${n}.${file.ending}`
  return { path, changes: [addingPart(path, bytesPart(typeOfFile(file), bytes))] }
}
export interface EmbeddedObject {
  readonly file: ObjectFile | undefined
  readonly path: string | undefined
  readonly preview: 'picture' | 'icon' | 'none'
  readonly linked: boolean
  readonly bytes: Uint8Array | undefined
}
export function embeddedObject(deck: DeckReader, shape: Element): EmbeddedObject | undefined {
  const found = [...everyElement(shape)].filter((e) => e.name === 'p:oleObj'),
    drawn = found.find((e) => child(e, 'p:pic') !== undefined),
    object = drawn ?? found[0]
  if (object === undefined) return undefined
  const reference = readReference(object.attributes['r:id']),
    linked = child(object, 'p:link') !== undefined || reference?.external === true,
    part = reference === undefined || linked ? undefined : deck.part(reference.target),
    bytes = part?.content.kind === 'bytes' ? part.content.bytes : undefined
  return {
    file: kinds.find((k) => part?.type === typeOfFile(k)),
    path: part === undefined ? undefined : reference?.target,
    preview: /^(1|true)$/.test(object.attributes['showAsIcon'] ?? '')
      ? 'icon'
      : drawn === undefined
        ? 'none'
        : 'picture',
    linked,
    bytes,
  }
}
export interface ObjectContent {
  readonly file: ObjectFile
  readonly path: string
  readonly picture: Element
  readonly icon: boolean
}
export function objectGraphic({ file, path, picture, icon }: ObjectContent, size: ShapePosition): Element {
  return element('a:graphic', {}, [
    element('a:graphicData', { uri: objects }, [
      element(
        'p:oleObj',
        {
          name: file.name,
          showAsIcon: icon ? '1' : undefined,
          'r:id': referenceTo(relationTypes.chartWorkbook, path),
          imgW: toUnits(size.width),
          imgH: toUnits(size.height),
          progId: file.program,
        },
        [element('p:embed'), picture],
      ),
    ]),
  ])
}
export const withGraphic = (frame: Element, graphic: Element): Element => withChild(frame, graphic, [])
