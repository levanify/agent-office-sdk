import { child, childrenOf, type Element } from '@office/ooxml'
import { numberText } from './number-text.ts'
import { readParagraph, type ListPlace, type PartialParagraph } from './paragraph-format.ts'
import { readRun, type PartialRun } from './run-format.ts'
import type { StyleSheet } from './style-sheet.ts'
import { switchOf, valueOf, wholeOf } from './tree.ts'

export interface ListLevel {
  readonly start: number
  readonly format: string
  readonly text: string
  readonly after: 'tab' | 'space' | 'nothing'
  readonly align: 'left' | 'center' | 'right'
  readonly restartAfter: number | undefined
  readonly legal: boolean
  readonly style: string | undefined
  readonly paragraph: PartialParagraph
  readonly run: PartialRun
}
interface Found { readonly counting: string; readonly levels: readonly (ListLevel | undefined)[]; readonly starts: ReadonlyMap<number, number> }
export interface ListLabel { readonly text: string; readonly level: ListLevel; readonly depth: number; readonly list: string; readonly number: number }

export class Numbering {
  readonly #abstracts: ReadonlyMap<string, Element>
  readonly #lists: ReadonlyMap<string, Element>
  readonly #sheet: StyleSheet
  readonly #found = new Map<string, Found | undefined>()
  constructor(root: Element | undefined, sheet: StyleSheet) {
    this.#sheet = sheet
    this.#abstracts = new Map(childrenOf(root, 'w:abstractNum').map((e) => [e.attributes['w:abstractNumId'] ?? '', e]))
    this.#lists = new Map(childrenOf(root, 'w:num').map((e) => [e.attributes['w:numId'] ?? '', e]))
  }
  get lists(): readonly string[] { return [...this.#lists.keys()] }
  has(list: string): boolean { return this.#lists.has(list) }
  list(id: string): Found | undefined {
    if (this.#found.has(id)) return this.#found.get(id)
    const made = this.#read(id, 0)
    this.#found.set(id, made)
    return made
  }
  level(id: string, level: number): ListLevel | undefined { return this.list(id)?.levels[level] }
  place(asked: ListPlace | undefined, style: string | undefined): ListPlace | undefined {
    if (asked === undefined || asked.level >= 0) return asked
    const levels = this.list(asked.list)?.levels ?? [], chain = this.#sheet.chain(style).map((s) => s.id), at = levels.findLastIndex((l) => l?.style !== undefined && chain.includes(l.style))
    return { list: asked.list, level: Math.max(0, at) }
  }
  #read(id: string, depth: number): Found | undefined {
    const num = this.#lists.get(id), abstractId = valueOf(num, 'w:abstractNumId'), abstract = abstractId === undefined ? undefined : this.#abstracts.get(abstractId)
    if (num === undefined || abstract === undefined || abstractId === undefined) return undefined
    const linked = valueOf(abstract, 'w:numStyleLink')
    if (linked !== undefined && depth < 4) {
      const through = this.#sheet.layers(linked).paragraph.list
      return through === undefined || through.list === id ? undefined : this.#read(through.list, depth + 1)
    }
    const levels: (ListLevel | undefined)[] = [], starts = new Map<number, number>()
    for (const e of childrenOf(abstract, 'w:lvl')) levels[wholeOf(e.attributes['w:ilvl']) ?? 0] = this.#level(e)
    for (const change of childrenOf(num, 'w:lvlOverride')) {
      const at = wholeOf(change.attributes['w:ilvl']) ?? 0, whole = child(change, 'w:lvl'), start = wholeOf(valueOf(change, 'w:startOverride'))
      if (whole !== undefined) levels[at] = this.#level(whole)
      if (start !== undefined) starts.set(at, start)
    }
    return { counting: abstractId, levels, starts }
  }
  #level(e: Element): ListLevel {
    const suffix = valueOf(e, 'w:suff'), align = valueOf(e, 'w:lvlJc'), restart = wholeOf(valueOf(e, 'w:lvlRestart'))
    return {
      start: wholeOf(valueOf(e, 'w:start')) ?? 0, format: valueOf(e, 'w:numFmt') ?? 'decimal', text: valueOf(e, 'w:lvlText') ?? '', after: suffix === 'space' || suffix === 'nothing' ? suffix : 'tab',
      align: align === 'right' || align === 'end' ? 'right' : align === 'center' ? 'center' : 'left', restartAfter: restart, legal: switchOf(e, 'w:isLgl') === true, style: valueOf(e, 'w:pStyle'),
      paragraph: readParagraph(this.#sheet.theme, child(e, 'w:pPr')), run: readRun(this.#sheet.theme, child(e, 'w:rPr')),
    }
  }
}

export class ListCounter {
  readonly #numbering: Numbering
  readonly #counts = new Map<string, (number | undefined)[]>()
  readonly #begun = new Set<string>()
  constructor(numbering: Numbering) { this.#numbering = numbering }
  next(place: ListPlace): ListLabel | undefined {
    const list = this.#numbering.list(place.list), level = list?.levels[place.level]
    if (list === undefined || level === undefined) return undefined
    const counts = this.#counts.get(list.counting) ?? [], first = `${place.list}/${place.level}`, start = list.starts.get(place.level)
    this.#counts.set(list.counting, counts)
    const before = counts[place.level]
    const now = start !== undefined && !this.#begun.has(first) ? start : before === undefined ? start ?? level.start : before + 1
    this.#begun.add(first)
    counts[place.level] = now
    for (let deeper = place.level + 1; deeper < 9; deeper++) {
      const restart = list.levels[deeper]?.restartAfter
      if (restart === undefined || (restart > 0 && place.level < restart)) counts[deeper] = undefined
    }
    const shown = level.format === 'bullet' ? level.text : level.text.replaceAll(/%([1-9])/g, (_whole, digit: string) => {
      const at = Number(digit) - 1, other = list.levels[at]
      return numberText(counts[at] ?? other?.start ?? 1, level.legal ? 'decimal' : other?.format ?? 'decimal')
    })
    return { text: level.format === 'none' ? '' : shown, level, depth: place.level, list: place.list, number: now }
  }
}
