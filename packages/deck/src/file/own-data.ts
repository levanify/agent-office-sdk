import { Schema } from 'effect'
import { byDefault, isRefusal, refuse, type Refusal, type UserText } from '@office/core'
import { floorKey } from '../model/font-floor.ts'
import { at, numberAt, element, elementsOf, textOf, type Element } from '@office/ooxml'
import { StoredMargin, type MarginReader } from '@office/draw'
import type { DeckReader } from '../model/deck.ts'
import { seedOf } from '../model/ids.ts'
import { treeOf, type Part } from '../model/parts.ts'
import { kindOfRelation } from '../model/relations.ts'
import { columnIds, rowIds, tableIn, withTableIds, type KnownTable } from '../model/table-ids.ts'
import { numberOfShape, everyShape, withShapeIds } from '../model/shape-tree.ts'

export const ownType = 'urn:agent-office:deck:1'
const settingsName = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml'
const guid = '{6F1E2B54-0D3A-4C57-9B7E-2A5D8C3F4E10}'
const Pairs = Schema.Array(Schema.Tuple([Schema.String, Schema.String]))
const Own = Schema.Struct({
  folded: byDefault(Schema.Array(Schema.String), []),
  slides: Schema.Array(
    Schema.Struct({
      number: Schema.String,
      id: Schema.String,
      shapes: Pairs,
      floors: byDefault(
        Schema.Array(
          Schema.Tuple([
            Schema.String,
            Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(4000)),
          ]),
        ),
        [],
      ),
      tables: byDefault(
        Schema.Array(
          Schema.Struct({
            shape: Schema.String,
            rows: Schema.Array(Schema.String),
            columns: Schema.Array(Schema.String),
          }),
        ),
        [],
      ),
    }),
  ),
  margin: StoredMargin,
})

const readOwnText = Schema.decodeUnknownSync(Schema.fromJsonString(Own))
export interface OwnData {
  readonly folded: ReadonlySet<string>
  readonly slides: ReadonlyMap<
    string,
    {
      readonly id: string
      readonly shapes: ReadonlyMap<string, readonly string[]>
      readonly floors: ReadonlyMap<string, number>
      readonly tables: ReadonlyMap<string, KnownTable>
    }
  >
  readonly margin: StoredMargin
  readonly parts: readonly string[]
  readonly broken: boolean
}
export function readOwn(parts: ReadonlyMap<string, Part>, main: string): OwnData {
  const nothing: OwnData = {
    folded: new Set(),
    slides: new Map(),
    margin: { comments: [], links: [], sources: [] },
    parts: [],
    broken: false,
  }
  for (const r of parts.get(main)?.relations ?? []) {
    const part = kindOfRelation(r.type) === 'customXml' ? parts.get(r.target) : undefined
    if (part?.content.kind !== 'bytes') continue
    const tree = treeOf(part)
    if (
      tree.attributes['xmlns:office'] !== ownType &&
      tree.attributes['xmlns'] !== ownType &&
      !elementsOf(tree).some((e) => e.attributes['xmlns'] === ownType)
    )
      continue
    const own = read(textOf(elementsOf(tree).find((e) => e.name.endsWith('data')))),
      mine = [r.target, ...part.relations.map((x) => x.target)]
    return isRefusal(own) ? { ...nothing, parts: mine, broken: true } : { ...own, parts: mine, broken: false }
  }
  return nothing
}
function read(text: string): Pick<OwnData, 'folded' | 'slides' | 'margin'> | Refusal {
  try {
    const own = readOwnText(text)
    return {
      folded: new Set(own.folded),
      slides: new Map(
        own.slides.map((s) => [
          s.number,
          {
            id: s.id,
            shapes: together(s.shapes),
            floors: new Map(s.floors),
            tables: new Map(s.tables.map((t) => [t.shape, { rows: t.rows, columns: t.columns }])),
          },
        ]),
      ),
      margin: own.margin,
    }
  } catch {
    return refuse('invalid', 'This is not our data')
  }
}

function together(pairs: readonly (readonly [string, string])[]): ReadonlyMap<string, readonly string[]> {
  const all = new Map<string, readonly string[]>()
  for (const [number, id] of pairs) all.set(number, [...(all.get(number) ?? []), id])
  return all
}
const byId = <T extends { readonly id: string }>(list: readonly T[]): readonly T[] =>
  [...list].sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0))
export const sortedMargin = (margin: MarginReader): StoredMargin => ({
  comments: byId(margin.comments),
  links: byId(margin.links),
  sources: byId(margin.sources),
})

export function ownText(deck: DeckReader, numberOf: (slide: string) => number): string | undefined {
  const slides = deck.slides.flatMap((slide) => {
    const number = numberOf(slide.id),
      part = deck.part(slide.path)
    const tree = part?.content.kind === 'tree' ? part.content.tree : undefined,
      again = tree === undefined ? [] : everyShape(withShapeIds(tree, seedOf(slide.id)))
    const wrong = new Set(
      (tree === undefined ? [] : everyShape(tree)).flatMap((s, i) =>
        again[i]?.id === s.id ? [] : [numberOfShape(s.element)],
      ),
    )
    const shapes =
      tree === undefined
        ? []
        : everyShape(tree)
            .filter((s) => wrong.has(numberOfShape(s.element)))
            .map((s): readonly [string, string] => [numberOfShape(s.element), s.id])
    const floors = everyShape(tree).flatMap((s) => {
      const minimum = numberAt(at(s.element, 'p:txBody', 'a:bodyPr', 'a:normAutofit'), floorKey)
      return minimum === undefined ? [] : [[s.id, minimum]]
    })
    const tables =
      part?.content.kind !== 'tree'
        ? []
        : everyShape(part.content.tree).flatMap((s) => {
            const table = tableIn(s.element),
              fresh = tableIn(withTableIds(s.element, undefined))
            if (table === undefined || fresh === undefined) return []
            const rows = rowIds(table),
              columns = columnIds(table)
            return rows.join() === rowIds(fresh).join() && columns.join() === columnIds(fresh).join()
              ? []
              : [{ shape: numberOfShape(s.element), rows, columns }]
          })
    return floors.length === 0 && shapes.length === 0 && tables.length === 0 && slide.id === `p_${number}`
      ? []
      : [
          {
            number: String(number),
            id: slide.id,
            shapes,
            ...(floors.length === 0 ? {} : { floors }),
            ...(tables.length === 0 ? {} : { tables }),
          },
        ]
  })
  const here = (entry: { readonly at: UserText }): boolean => deck.addressOf(entry.at) !== undefined,
    all = sortedMargin(deck.margin)
  const stored = {
    comments: all.comments.filter(here),
    links: all.links.filter(here),
    sources: all.sources.filter(here),
  }
  const empty = stored.comments.length + stored.links.length + stored.sources.length === 0
  const folded = deck.sections.filter((section) => section.collapsed === true).map((section) => section.id)
  return slides.length === 0 && empty && folded.length === 0
    ? undefined
    : JSON.stringify({ slides, margin: stored, ...(folded.length === 0 ? {} : { folded }) })
}
export const ownTree = (text: string): Element =>
  element('office:deck', { 'xmlns:office': ownType }, [element('office:data', {}, [text])])
export const ownSettings = (): Element =>
  element('ds:datastoreItem', { 'ds:itemID': guid, 'xmlns:ds': settingsName }, [
    element('ds:schemaRefs', {}, [element('ds:schemaRef', { 'ds:uri': ownType })]),
  ])
