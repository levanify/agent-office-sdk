import { everyElement, mapElements, withAttributes, type Element, type Relation } from '@office/ooxml'

export interface PartRelation extends Relation {
  readonly referenced: boolean
}
export interface Reference {
  readonly type: string
  readonly target: string
  readonly external: boolean
}

const types = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
export const relationTypes = {
  slide: `${types}slide`,
  layout: `${types}slideLayout`,
  master: `${types}slideMaster`,
  notes: `${types}notesSlide`,
  notesMaster: `${types}notesMaster`,
  handoutMaster: `${types}handoutMaster`,
  theme: `${types}theme`,
  image: `${types}image`,
  hyperlink: `${types}hyperlink`,
  chart: `${types}chart`,
  chartWorkbook: `${types}package`,
  chartShapes: `${types}chartUserShapes`,
  customXml: `${types}customXml`,
  customXmlSettings: `${types}customXmlProps`,
  tableStyles: `${types}tableStyles`,
  presentation: `${types}officeDocument`,
  presentationSettings: `${types}presProps`,
  coreProperties: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  appProperties: `${types}extended-properties`,
} as const
export const kindOfRelation = (type: string): string => type.slice(type.lastIndexOf('/') + 1)

export const referenceTo = (type: string, target: string, external = false): string =>
  `${external ? 'out' : 'in'}|${type}|${target}`
export const targetIn = (e: Element | undefined, name = 'r:id'): string | undefined => {
  const r = readReference(e?.attributes[name])
  return r === undefined || r.external ? undefined : r.target
}
export function readReference(value: string | undefined): Reference | undefined {
  if (value === undefined || !(value.startsWith('in|') || value.startsWith('out|'))) return undefined
  const first = value.indexOf('|'),
    second = value.indexOf('|', first + 1)
  return second < 0
    ? undefined
    : { external: value.startsWith('out|'), type: value.slice(first + 1, second), target: value.slice(second + 1) }
}

const pointsOut = (name: string): boolean => name.startsWith('r:')
export function changeReferences(tree: Element, change: (value: string, inside: Element) => string): Element {
  return mapElements(tree, (e) => {
    const changes: Record<string, string> = {}
    let any = false
    for (const name in e.attributes)
      if (pointsOut(name)) {
        const before = e.attributes[name] ?? '',
          after = change(before, e)
        if (after !== before) {
          changes[name] = after
          any = true
        }
      }
    return any ? withAttributes(e, changes) : e
  })
}
export function referencesIn(tree: Element): readonly Reference[] {
  const found = new Map<string, Reference>()
  for (const e of everyElement(tree))
    for (const name in e.attributes)
      if (pointsOut(name)) {
        const value = e.attributes[name] ?? '',
          reference = readReference(value)
        if (reference !== undefined) found.set(value, reference)
      }
  return [...found.values()]
}
export function idsUsed(tree: Element): ReadonlySet<string> {
  const used = new Set<string>()
  for (const e of everyElement(tree))
    for (const name in e.attributes) if (pointsOut(name)) used.add(e.attributes[name] ?? '')
  return used
}
