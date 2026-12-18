import { at, child, childrenOf, type Element } from '@office/ooxml'
import { layeredParagraph, readParagraph, type PartialParagraph } from './paragraph-format.ts'
import { readRun, type PartialRun } from './run-format.ts'
import type { Theme } from './theme.ts'
import { isOn, switchOf, valueOf } from './tree.ts'

export type StyleKind = 'paragraph' | 'character' | 'table' | 'numbering'
export interface Style {
  readonly id: string
  readonly name: string
  readonly kind: StyleKind
  readonly basedOn: string | undefined
  readonly next: string | undefined
  readonly standard: boolean
  readonly shown: boolean
  readonly element: Element
}
export interface StyleLayers { readonly paragraph: PartialParagraph; readonly run: PartialRun }
export const tableParts = ['wholeTable', 'band1Vert', 'band2Vert', 'band1Horz', 'band2Horz', 'firstCol', 'lastCol', 'firstRow', 'lastRow', 'neCell', 'nwCell', 'seCell', 'swCell'] as const
export type TablePart = (typeof tableParts)[number]
export interface TableLayer { readonly part: TablePart; readonly table: Element | undefined; readonly row: Element | undefined; readonly cell: Element | undefined; readonly paragraph: PartialParagraph; readonly run: PartialRun }

const kinds: ReadonlyMap<string, StyleKind> = new Map<string, StyleKind>([['paragraph', 'paragraph'], ['character', 'character'], ['table', 'table'], ['numbering', 'numbering']])
const nothing: Readonly<StyleLayers> = { paragraph: {}, run: {} }
const plainName = (name: string): string => name.trim().toLowerCase().replaceAll(/\s+/g, ' ')

export class StyleSheet {
  readonly theme: Theme
  readonly defaults: StyleLayers
  readonly all: readonly Style[]
  readonly #byId: ReadonlyMap<string, Style>
  readonly #byName: ReadonlyMap<string, Style>
  readonly #standard: ReadonlyMap<StyleKind, Style>
  readonly #layers = new Map<string, StyleLayers>()
  readonly #tables = new Map<string, readonly TableLayer[]>()
  constructor(root: Element | undefined, theme: Theme) {
    this.theme = theme
    const defaults = child(root, 'w:docDefaults')
    this.defaults = { paragraph: readParagraph(theme, at(defaults, 'w:pPrDefault', 'w:pPr')), run: readRun(theme, at(defaults, 'w:rPrDefault', 'w:rPr')) }
    this.all = childrenOf(root, 'w:style').map((e) => ({
      id: e.attributes['w:styleId'] ?? '', name: valueOf(e, 'w:name') ?? e.attributes['w:styleId'] ?? '', kind: kinds.get(e.attributes['w:type'] ?? 'paragraph') ?? 'paragraph',
      basedOn: valueOf(e, 'w:basedOn'), next: valueOf(e, 'w:next'), standard: e.attributes['w:default'] !== undefined && isOn(e.attributes['w:default']), shown: switchOf(e, 'w:semiHidden') !== true && switchOf(e, 'w:hidden') !== true, element: e,
    }))
    this.#standard = new Map(this.all.filter((s) => s.standard).map((s) => [s.kind, s]))
    this.#byId = new Map(this.all.map((s) => [s.id, s]))
    this.#byName = new Map(this.all.map((s) => [`${s.kind}:${plainName(s.name)}`, s]))
  }
  style(id: string | undefined): Style | undefined { return id === undefined ? undefined : this.#byId.get(id) }
  named(name: string, kind: StyleKind): Style | undefined {
    const byId = this.#byId.get(name)
    return this.#byName.get(`${kind}:${plainName(name)}`) ?? (byId?.kind === kind ? byId : undefined)
  }
  standard(kind: StyleKind): Style | undefined { return this.#standard.get(kind) }
  chain(id: string | undefined): readonly Style[] {
    const found: Style[] = []
    for (let here = this.style(id); here !== undefined && !found.includes(here); here = this.style(here.basedOn)) found.unshift(here)
    return found
  }
  layers(id: string | undefined): StyleLayers {
    if (id === undefined) return nothing
    const known = this.#layers.get(id)
    if (known !== undefined) return known
    const made = this.chain(id).reduce<StyleLayers>((under, s) => ({ paragraph: layeredParagraph(under.paragraph, this.#own(s)), run: { ...under.run, ...readRun(this.theme, child(s.element, 'w:rPr')) } }), nothing)
    this.#layers.set(id, made)
    return made
  }
  table(id: string | undefined): readonly TableLayer[] {
    const style = this.style(id) ?? this.standard('table')
    if (style === undefined) return []
    const known = this.#tables.get(style.id)
    if (known !== undefined) return known
    const layer = (part: TablePart, e: Element): TableLayer => ({ part, table: child(e, 'w:tblPr'), row: child(e, 'w:trPr'), cell: child(e, 'w:tcPr'), paragraph: readParagraph(this.theme, child(e, 'w:pPr')), run: readRun(this.theme, child(e, 'w:rPr')) })
    const made = this.chain(style.id).flatMap((s) => [layer('wholeTable', s.element), ...childrenOf(s.element, 'w:tblStylePr').flatMap((e) => { const part = tableParts.find((p) => p === e.attributes['w:type']); return part === undefined ? [] : [layer(part, e)] })])
    const sorted = tableParts.flatMap((part) => made.filter((l) => l.part === part))
    this.#tables.set(style.id, sorted)
    return sorted
  }
  headingLevel(id: string | undefined): number | undefined { return this.layers(id).paragraph.outline }
  #own(s: Style): PartialParagraph {
    const own = readParagraph(this.theme, child(s.element, 'w:pPr'))
    return own.list === undefined || child(child(child(s.element, 'w:pPr'), 'w:numPr'), 'w:ilvl') !== undefined ? own : { ...own, list: { list: own.list.list, level: -1 } }
  }
}
