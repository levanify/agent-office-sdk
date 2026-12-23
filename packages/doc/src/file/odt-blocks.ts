import { child, childrenOf, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import { put, setting } from '../model/tree.ts'
import { OdtInline, type InlineHost } from './odt-inline.ts'
import { firstNumber, type ListUse, type OdtLists } from './odt-lists.ts'
import { paragraphProperties } from './odt-looks.ts'
import { badOdt } from './odt-package.ts'
import type { OdtScope } from './odt-styles.ts'
import { covered, readOdtTable } from './odt-tables.ts'

export interface BlockHost extends InlineHost {
  readonly lists: Element | undefined
  readonly name: string
  readonly numbering: OdtLists
  readonly room: number
  readonly master: string | undefined
  readonly block: () => void
  readonly copies: (source: Element, times: number) => void
}
interface Listed {
  readonly use: ListUse
  readonly level: number
  readonly numbered: boolean
}
const mostTables = 32
const skipped: ReadonlySet<string> = new Set([
  'text:soft-page-break',
  'text:sequence-decls',
  'text:variable-decls',
  'text:user-field-decls',
  'text:section-source',
  'text:change',
  'text:change-start',
  'text:change-end',
])
const lists: ReadonlySet<string> = new Set(['text:list-item', 'text:list-header'])

export class OdtBlocks {
  readonly #host: BlockHost
  readonly #own: ReadonlyMap<string, Element>
  readonly #named = new Map<string, ListUse>()
  readonly #latest = new Map<string, ListUse>()
  #tables = 0
  #breakNext = false
  #began = false
  #master: string | undefined
  constructor(host: BlockHost) {
    this.#host = host
    this.#own = new Map(childrenOf(host.lists, 'text:list-style').map((e) => [e.attributes['style:name'] ?? '', e]))
  }
  static firstMaster(body: Element, scope: OdtScope): string | undefined {
    const first = elementsOf(body).find((e) => ['text:p', 'text:h', 'table:table', 'text:list'].includes(e.name))
    return first === undefined || !first.name.startsWith('text:')
      ? undefined
      : scope.paragraph(first.attributes['text:style-name']).master
  }
  read(parent: Element): readonly Element[] {
    return this.#many(elementsOf(parent), undefined, this.#host.room)
  }
  #many(all: readonly Element[], listed: Listed | undefined, room: number): readonly Element[] {
    const out: Element[] = []
    for (const e of all)
      for (const made of this.#block(e, listed, room)) {
        if (made.name === 'w:tbl' && out.at(-1)?.name === 'w:tbl') out.push(element('w:p'))
        out.push(made)
      }
    return out
  }
  #block(e: Element, listed: Listed | undefined, room: number): readonly Element[] {
    const { note } = this.#host
    if (skipped.has(e.name)) return []
    switch (e.name) {
      case 'text:p':
      case 'text:h':
        return this.#paragraph(e, listed, room)
      case 'text:list':
        return this.#list(e, listed, room)
      case 'table:table':
        return [this.#table(e, room)]
      case 'text:tracked-changes':
        note('Tracked changes were read as accepted.')
        return []
      case 'office:annotation':
        note('Comments were left out.')
        return []
      case 'office:forms':
        if (elementsOf(e).length > 0) note('Form controls were left out.')
        return []
      case 'text:section':
        if (child(e, 'text:section-source') !== undefined)
          note('Linked sections keep their stored text only. Their links were left out.')
        return this.#many(elementsOf(e), listed, room)
      default:
        if (e.name.startsWith('draw:')) return this.#paragraph(element('text:p', {}, [e]), listed, room)
        if (/^text:.*-source$|^text:index-.*template$/.test(e.name)) return []
        if (/^text:(table-of-content|.*-index|bibliography)$/.test(e.name))
          note('Contents lists and indexes were turned into plain text.')
        return this.#many(elementsOf(e), listed, room)
    }
  }
  #paragraph(e: Element, listed: Listed | undefined, room: number): readonly Element[] {
    const { scope, numbering, block, note, master } = this.#host
    block()
    const look = scope.paragraph(e.attributes['text:style-name']),
      level = e.name === 'text:h' ? Number(e.attributes['text:outline-level'] ?? '1') : undefined
    if (level !== undefined && (!Number.isInteger(level) || level < 1 || level > 10)) badOdt('Invalid heading level')
    const outline = level === undefined ? undefined : Math.min(8, level - 1),
      isNewPage = look.master !== undefined && this.#began
    if (isNewPage && look.master !== this.#master && look.master !== master)
      note('Later page styles use the first page layout.')
    if (look.master !== undefined) this.#master = look.master
    const inline = new OdtInline(this.#host).read(e, {
      named: undefined,
      look: look.text,
      size: look.size,
      under: look.under,
    })
    const heading =
      listed === undefined && outline !== undefined && e.attributes['text:is-list-header'] !== 'true'
        ? numbering.heading(outline)
        : undefined
    const place =
      listed?.numbered === true
        ? ([listed.use.number, listed.level] as const)
        : heading === undefined || outline === undefined
          ? undefined
          : ([heading, outline] as const)
    const isOutlined = outline !== undefined && scope.sheet.outlines.get(look.style ?? '') === String(outline)
    const properties = paragraphProperties(look.paragraph, {
      style: look.style,
      outline: isOutlined ? undefined : outline,
      tabs: look.tabs,
      pageBreak: this.#breakNext || isNewPage,
      list:
        place === undefined
          ? undefined
          : element('w:numPr', {}, [setting('w:ilvl', place[1]), setting('w:numId', place[0])]),
      left: listed === undefined || listed.numbered ? undefined : numbering.left(listed.use, listed.level),
    })
    this.#breakNext = look.breakAfter
    this.#began = true
    return [
      element('w:p', {}, [...(properties.children.length === 0 ? [] : [properties]), ...inline.children]),
      ...this.#many(inline.boxes, undefined, room),
    ]
  }
  #list(e: Element, outer: Listed | undefined, room: number): readonly Element[] {
    const { numbering, name } = this.#host,
      asked = e.attributes['text:style-name'],
      level = outer === undefined ? 0 : Math.min(8, outer.level + 1)
    const continued = e.attributes['text:continue-list']
    const before =
      continued !== undefined
        ? this.#named.get(continued)
        : ['true', '1'].includes(e.attributes['text:continue-numbering'] ?? '')
          ? this.#latest.get(asked ?? '')
          : undefined
    let use =
      before ??
      (outer !== undefined && (asked === undefined || this.#latest.get(asked)?.style === outer.use.style)
        ? outer.use
        : numbering.use(asked ?? '', this.#own, name))
    const id = e.attributes['xml:id'] ?? e.attributes['text:id']
    const remember = (): void => {
      if (outer === undefined) this.#latest.set(asked ?? '', use)
      if (id !== undefined) this.#named.set(id, use)
    }
    remember()
    const out: Element[] = []
    for (const item of elementsOf(e)) {
      if (!lists.has(item.name)) continue
      const start = firstNumber(item.attributes['text:start-value'])
      if (start !== undefined) {
        use = numbering.restarted(use, level, start)
        remember()
      }
      let numbered = item.name === 'text:list-item'
      for (const inside of elementsOf(item)) {
        out.push(...this.#block(inside, { use, level, numbered }, room))
        if (inside.name === 'text:p' || inside.name === 'text:h') numbered = false
      }
    }
    return out
  }
  #table(e: Element, room: number): Element {
    const { scope, block, copies, note } = this.#host
    if (++this.#tables > mostTables) badOdt('Tables are nested too deeply')
    if (covered(e)) note('Text hidden under merged cells was left out.')
    const breaks =
      this.#breakNext ||
      scope.properties('table', e.attributes['table:style-name'], 'table')['fo:break-before'] === 'page'
    this.#breakNext = false
    this.#began = true
    const table = readOdtTable(e, room, {
      scope,
      spend: block,
      copies,
      blocks: (cell, wide) => this.#many(elementsOf(cell), undefined, wide),
    })
    this.#tables--
    return breaks ? startedOnPage(table) : table
  }
}
function startedOnPage(e: Element): Element {
  const at = e.children.findIndex((c) => typeof c !== 'string' && ['w:tr', 'w:tc', 'w:p', 'w:tbl'].includes(c.name)),
    inside = e.children[at]
  if (inside === undefined || typeof inside === 'string') return e
  const next =
    inside.name === 'w:p'
      ? withChildren(inside, [
          put(child(inside, 'w:pPr') ?? element('w:pPr'), setting('w:pageBreakBefore', true)),
          ...inside.children.filter((c) => typeof c === 'string' || c.name !== 'w:pPr'),
        ])
      : startedOnPage(inside)
  return withChildren(
    e,
    e.children.map((c, i) => (i === at ? next : c)),
  )
}
