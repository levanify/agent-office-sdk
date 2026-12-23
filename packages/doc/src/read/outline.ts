import { wordPolicy } from '../model/hyphenation.ts'
import { markTitle } from '../model/marked-header.ts'
import { isRefusal, type Refusal } from '@office/core'
import { describe, picturesOf } from '../model/address.ts'
import { trackedChanges, type ChangeThere } from '../model/change-list.ts'
import type { DocReader } from '../model/doc.ts'
import { rowsOf, type Block, type Section } from '../model/flow.ts'
import { headingPlaces, headingsOf } from '../model/headings.ts'
import type { CountersAt } from '../model/page-fields.ts'
import type { BlockId } from '../model/ids.ts'
import { frameEdges, frameOf } from '../model/page-frame.ts'
import { bindingOf, mirroredMargins, pageShape } from '../model/measures.ts'
import { columnCount } from '../model/table-grid.ts'
import { textOfChange } from '../model/tracked.ts'
import { idOf } from '../model/tree.ts'
import { pictureWords, shorter, styleSaid, tableRows } from './block-words.ts'
import { reachOf } from './reach.ts'

export interface OutlineEntry {
  readonly place: string
  readonly title: string
  readonly id?: string
  readonly depth?: number
  readonly parent?: string
}
export interface PageNumbers {
  readonly countersAt?: CountersAt
  readonly count: number
  readonly numberOf: (block: BlockId) => string | undefined
}
const change: Readonly<Record<ChangeThere['kind'], string>> = {
  insert: 'added',
  delete: 'deleted',
  'move-from': 'moved away',
  'move-to': 'moved here',
  format: 'formatted',
}

export function outlineOf(
  doc: DocReader,
  place: string | undefined,
  pages: PageNumbers | undefined,
  original = false,
): readonly OutlineEntry[] | Refusal<'invalid'> {
  const at = place === undefined ? undefined : reachOf(doc, place)
  if (isRefusal(at)) return at
  const blocks =
    at === undefined ? doc.blocks : at.kind === 'blocks' ? at.blocks : doc.blocks.filter((b) => b.id === at.id)
  return [
    ...entriesIn(doc, blocks, pages, original),
    ...(place === undefined ? [...sections(doc), ...changes(doc, original), about(doc, pages)] : []),
  ]
}
function entriesIn(
  doc: DocReader,
  blocks: readonly Block[],
  pages: PageNumbers | undefined,
  original = false,
): readonly OutlineEntry[] {
  const all = headingsOf(doc),
    places = headingPlaces(all),
    headings = new Map(all.map((h) => [h.block, h])),
    pictures = new Map<BlockId, OutlineEntry[]>(),
    seen = { picture: 0, chart: 0 }
  const on = (id: BlockId): string => {
    const page = pages?.numberOf(id)
    return page === undefined ? '' : `, page ${page}`
  }
  for (const p of picturesOf(doc)) {
    const kind = p.chart ? 'chart' : 'picture',
      own = {
        place: `${kind} ${++seen[kind]}`,
        id: `${p.block}/d${p.number}`,
        title: `${shorter(pictureWords(doc, p, original))}${on(p.block)}`,
      }
    pictures.set(p.block, [...(pictures.get(p.block) ?? []), own])
  }
  const inTable = (b: Block): readonly OutlineEntry[] =>
    b.kind === 'paragraph'
      ? (pictures.get(b.id) ?? [])
      : [...pictures]
          .filter(
            ([id]) =>
              doc
                .storyOf(id)
                ?.pathTo(id)
                .some((e) => idOf(e) === b.id) === true,
          )
          .flatMap(([, list]) => list)
  return blocks.flatMap((b): readonly OutlineEntry[] => {
    if (b.kind === 'table') {
      const first = tableRows(doc, b.element)[0] ?? []
      return [
        {
          place: `table ${b.number}`,
          id: b.id,
          title: `Table with ${rowsOf(b.element).length} rows and ${columnCount(b.element)} columns${on(b.id)}: ${shorter(first.join(' | '))}`,
        },
        ...inTable(b),
      ]
    }
    const h = headings.get(b.id)
    return [
      ...(h === undefined
        ? []
        : [
            {
              place: places.get(b.id) ?? b.id,
              id: b.id,
              ...(original ? {} : { depth: h.level + 1, ...(h.parent === undefined ? {} : { parent: h.parent }) }),
              title: `${h.label === '' ? '' : `${h.label} `}${shorter(h.text, 200)} (heading ${h.level + 1}${on(b.id)})`,
            },
          ]),
      ...inTable(b),
    ]
  })
}
function frameTitle(doc: DocReader, properties: Section['properties']): string {
  const { gutter, gutterSide } = bindingOf(properties),
    { edges, offsetFrom, display, zOrder } = frameOf(properties, doc.formatting.sheet.theme)
  const lines = frameEdges.flatMap((edge) => {
    const line = edges[edge]
    return line === undefined
      ? []
      : [
          edge +
            ' ' +
            (line.kind === 'single' ? 'solid' : line.kind) +
            ' ' +
            line.width +
            ' pt ' +
            line.colour +
            ' ' +
            line.space +
            ' pt from ' +
            offsetFrom,
        ]
  })
  const parts = [
    ...(mirroredMargins(doc) ? ['mirrored margins'] : []),
    ...(gutter > 0 ? [gutter + ' pt ' + gutterSide + ' gutter'] : []),
    ...lines,
    ...(lines.length === 0
      ? []
      : [
          display === 'firstPage'
            ? 'first page'
            : display === 'notFirstPage'
              ? 'all pages except the first'
              : 'all pages',
          zOrder === 'back' ? 'behind text' : 'in front of text',
        ]),
  ]
  return parts.length === 0 ? '' : '. ' + parts.join(', ')
}
const sections = (doc: DocReader): readonly OutlineEntry[] => {
  const policy = wordPolicy(doc.tree(doc.related('settings') ?? ''))
  const words =
    policy === undefined
      ? ''
      : '. ' +
        policy.language +
        ' hyphenation, ' +
        String(policy.zone) +
        ' pt zone, ' +
        String(policy.exceptions.length) +
        (policy.exceptions.length === 1 ? ' exception' : ' exceptions') +
        (policy.exceptions.length === 0 ? '' : ' (' + policy.exceptions.join(', ') + ')')
  return doc.sections.map((s) => {
    const { width, height, columns } = pageShape(s.properties),
      round = (n: number): number => Math.round(n * 10) / 10
    return {
      place: `section ${s.number}`,
      id: s.id,
      title: `Pages of ${round(width)} by ${round(height)} points${columns.length > 1 ? `, ${columns.length} columns` : ''}. Paragraphs and tables: ${s.to - s.from}${frameTitle(doc, s.properties)}${markTitle(doc, s)}${words}`,
    }
  })
}
const changes = (doc: DocReader, original: boolean): readonly OutlineEntry[] =>
  trackedChanges(doc).map((c) => {
    const block = doc.find(c.block),
      where = block === undefined ? c.block : describe(doc, c.block, block),
      words = shorter(original && c.element.name === 'w:rPrChange' ? textOfChange(c.element) : c.text)
    return {
      place: `change ${c.number}`,
      id: c.block,
      title: `Tracked: ${change[c.kind]} by ${c.by === '' ? 'somebody' : c.by} in ${where}${words === '' ? '' : `: "${words}"`}`,
    }
  })
function about(doc: DocReader, pages: PageNumbers | undefined): OutlineEntry {
  const paragraphs = doc.blocks.filter((b) => b.kind === 'paragraph').length,
    styles = doc.formatting.sheet.all
      .filter((s) => s.shown && (s.kind === 'paragraph' || s.kind === 'character'))
      .map((s) => styleSaid(s.name))
  return {
    place: 'Document',
    title: `${pages === undefined ? '' : `${pages.count} pages, `}${paragraphs} paragraphs and ${doc.blocks.length - paragraphs} tables. Styles: ${styles.slice(0, 60).join(', ')}${styles.length > 60 ? ` and ${styles.length - 60} more` : ''}`,
  }
}
