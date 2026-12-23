import { elementsOf, type Element, type Node } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { flowing, type Section } from '../model/flow.ts'
import { noLayers } from '../model/formatting.ts'
import type { BlockId } from '../model/ids.ts'
import { fieldName } from '../model/inline.ts'
import type { PageShape } from '../model/measures.ts'
import { bookmarkHomes, countsByChapter } from '../model/page-fields.ts'
import { edgePath, type EdgeKind } from '../model/section-changes.ts'
import { switchOf } from '../model/tree.ts'
import { continuous } from './continuous.ts'
import { BlocksOnPages } from './blocks-on-pages.ts'
import { textsIn } from './draw-strips.ts'
import { bottomOnPage } from './float-place.ts'
import { gridOf, notesOf, rulesOf, type Notes } from './layout-inputs.ts'
import {
  Kept,
  type KnownEdge,
  type LayoutMemory,
  type LayoutRules,
  type LayoutWork,
  type NoteRule,
  type PageParts,
  type PagePlaced,
  type Whereabouts,
} from './layout-work.ts'
import type { Foot, NoteArea } from './note-area.ts'
import { paginate, type LaidPage } from './paginate.ts'
import { stackOf } from './stack.ts'
import { StripSource } from './strip-source.ts'
import { placedDown, type PlacedStrip, type Stack } from './strips.ts'
import type { Typed } from './typing.ts'

interface Asked {
  readonly value: string
  readonly now: () => string | undefined
}
interface PageLabel extends Whereabouts {
  readonly pages: string
}
interface EdgePage {
  readonly first: boolean
  readonly number: number
  readonly label: PageLabel
}
export const unknownYet = '…'
const shortRule = 144
const totals: ReadonlySet<string> = new Set(['NUMPAGES', 'SECTIONPAGES'])
const moved = (placed: readonly PlacedStrip[], x: number, y: number): readonly PlacedStrip[] =>
  placed.map((p) => ({ ...p, x: p.x + x, y: p.y + y }))

export class LayoutRun {
  readonly doc: DocReader
  readonly #memory: LayoutMemory
  readonly #rules: LayoutRules
  readonly #notes: Notes
  readonly #typed: Typed | undefined
  readonly #stories: ReadonlyMap<string, readonly Node[]>
  readonly #sections: readonly Section[]
  readonly #blocks: readonly Element[]
  readonly #flowWidth: number | undefined
  readonly #hidden: ReadonlySet<Element> | undefined
  readonly #feet = new Map<string, readonly Foot[]>()
  readonly #separators = new Map<boolean, number>()
  readonly #asked = new Map<string, Asked>()
  readonly #chapters: boolean
  #seen: BlocksOnPages
  #count = '1'
  #bookmarks: ReadonlyMap<string, BlockId> | undefined
  constructor(
    doc: DocReader,
    memory: LayoutMemory,
    typed: Typed | undefined,
    hidden?: ReadonlySet<Element>,
    flowWidth?: number,
  ) {
    this.#flowWidth = flowWidth
    this.doc = doc
    this.#memory = memory
    this.#typed = typed
    this.#hidden = hidden
    this.#rules = rulesOf(doc, memory.rules)
    this.#notes = notesOf(doc)
    this.#stories = new Map(doc.stories.map((s) => [s.path, s.nodes]))
    this.#sections = doc.sections
    this.#chapters = countsByChapter(doc)
    this.#blocks = doc.blocks.map((b) => b.element)
    this.#seen = new BlocksOnPages([], memory)
  }
  get asks(): boolean {
    return this.#asked.size > 0
  }
  #work(
    path: string,
    { at, noteShown = '', grid }: { readonly at?: PageLabel; readonly noteShown?: string; readonly grid?: number } = {},
  ): LayoutWork {
    const ask = (key: string, value: string, now: () => string | undefined): string => {
      this.#asked.set(key, { value, now })
      return value
    }
    return {
      doc: this.doc,
      memory: this.#memory,
      noteNumbers: this.#notes.numbers,
      noteShown,
      inside: noLayers,
      on: undefined,
      cell: false,
      path,
      grid,
      rules: this.#rules,
      typed: this.#typed,
      stack: stackOf,
      values: {
        at: (block) => {
          if (at !== undefined) return at
          const found = this.#whereabouts(block)
          ask(`@${block ?? ''}`, saying(found), () =>
            block === undefined || this.#seen.first(block) === undefined ? undefined : saying(this.#whereabouts(block)),
          )
          return found
        },
        pages: () => (at === undefined ? ask('#', this.#count, () => this.#count) : at.pages),
        pageOf: (name) => {
          const id = this.#chapters ? undefined : this.#marks().get(name),
            page = (): string | undefined => (id === undefined ? undefined : (this.#seen.where(id)?.page ?? '1')),
            now = page()
          return now === undefined ? undefined : ask(`=${name}`, now, page)
        },
      },
    }
  }
  #whereabouts(block: BlockId | undefined): Whereabouts {
    return (block === undefined ? undefined : this.#seen.where(block)) ?? { page: '1', section: '1', sectionPages: '1' }
  }
  #marks(): ReadonlyMap<string, BlockId> {
    return (this.#bookmarks ??= bookmarkHomes(this.doc))
  }
  learn(pages: readonly LaidPage[]): boolean {
    this.#seen = new BlocksOnPages(pages, this.#memory)
    this.#count = String(pages.length)
    const again = [...this.#asked.values()].some(({ value, now }) => {
      const next = now()
      return next !== undefined && next !== value
    })
    this.#asked.clear()
    this.#feet.clear()
    return again
  }
  #note(key: string, width: number): Stack {
    const e = this.#notes.elements.get(key),
      path = this.#notes.paths[key.startsWith('e') ? 'e' : 'f']
    return stackOf(
      e === undefined ? [] : [...flowing(elementsOf(e))],
      width,
      this.#work(path, { noteShown: this.#notes.numbers.get(key) ?? '' }),
    )
  }
  #area(width: number): NoteArea {
    return {
      feetOf: (key) => {
        if (!key.startsWith('f')) return []
        const name = `${key}/${width}`,
          known = this.#feet.get(name)
        if (known !== undefined) return known
        const { strips, after } = this.#note(key, width),
          feet = strips.map((strip, i): Foot => ({ strip, after: i === strips.length - 1 ? after : 0 }))
        this.#feet.set(name, feet)
        return feet
      },
      separator: (continued) => this.#separator(continued),
    }
  }
  #separator(continued: boolean): number {
    const { separator, continuation, paths } = this.#notes,
      e = continued ? (continuation ?? separator) : separator,
      height =
        this.#separators.get(continued) ??
        (e === undefined ? 12 : Math.max(6, stackOf([...flowing(elementsOf(e))], 400, this.#work(paths.f)).height))
    this.#separators.set(continued, height)
    return height
  }
  #below(head: Stack, shape: PageShape): number {
    const { placed, height } = placedDown(head.strips),
      end = shape.header + height + head.after
    return Math.max(
      end,
      ...[...textsIn(placed)]
        .flatMap(({ strip, y }) =>
          strip.floats.map((f) => bottomOnPage(f, shape, [shape.header + y, shape.header + y + strip.height])),
        )
        .filter((y) => y < shape.height / 2),
    )
  }
  #edgeAt(
    section: Section,
    kind: EdgeKind,
    { first, number }: Pick<EdgePage, 'first' | 'number'>,
  ): { readonly path: string; readonly blocks: readonly Element[]; readonly nodes: readonly Node[] } | undefined {
    const which =
        first && switchOf(section.properties, 'w:titlePg') === true
          ? 'first'
          : this.#rules.even && number % 2 === 0
            ? 'even'
            : 'default',
      path = edgePath(this.doc, section, kind, which),
      nodes = path === undefined ? undefined : this.#stories.get(path)
    return path === undefined || nodes === undefined
      ? undefined
      : { path, nodes, blocks: [...flowing(nodes.filter((c) => typeof c !== 'string'))] }
  }
  #edge(section: Section, kind: EdgeKind, shape: PageShape, page: EdgePage): Stack | undefined {
    const found = this.#edgeAt(section, kind, page),
      { label } = page
    if (found === undefined) return undefined
    const { path, nodes, blocks } = found
    const { edges } = this.#memory,
      { formatting, labels, resources } = this.doc,
      width = shape.width - shape.left - shape.right,
      rules = this.#rules,
      make = (): Stack => stackOf(blocks, width, this.#work(path, { at: label }))
    if (
      this.#typed !== undefined &&
      blocks.some((b) => this.#typed !== undefined && this.doc.paragraphsOf(b).includes(this.#typed.from))
    )
      return make()
    const known = edges.get(nodes),
      all = known !== undefined && known.size < 4_000 ? known : new Kept<string, KnownEdge>(),
      key = `${width}|${blocks.some((b) => this.doc.holds(b).fields) ? `${saying(label)}/${label.pages}` : ''}`,
      kept = all.get(key)
    if (all !== known) edges.set(nodes, all)
    if (
      kept !== undefined &&
      kept.formatting === formatting &&
      kept.rules === rules &&
      kept.labels === labels &&
      kept.resources === resources
    )
      return kept.stack
    const stack = make()
    all.keep(key, { formatting, labels, resources, rules, stack })
    return stack
  }
  pages(): Generator<LaidPage, undefined> {
    const sections = this.#sections,
      firstSection = sections[0]
    if (this.#flowWidth !== undefined && firstSection !== undefined) {
      const hidden = this.#hidden,
        body = hidden === undefined ? this.#blocks : this.#blocks.filter((block) => !hidden.has(block))
      const strips = new StripSource(
        body,
        this.#flowWidth,
        { ...this.#work(this.doc.main), continuous: true },
        () => [],
      )
      return continuous(firstSection, strips, this.#flowWidth)
    }
    return paginate({
      doc: this.doc,
      memory: this.#memory,
      stripsFor: (section, width, varying) => {
        const { ends } = this.#notes,
          work = this.#work(this.doc.main, gridOf(section.properties))
        const blocks = this.#blocks.slice(section.from, section.to),
          hidden = this.#hidden
        return new StripSource(
          hidden === undefined ? blocks : blocks.filter((b) => !hidden.has(b)),
          width,
          work,
          () =>
            (ends.get(section.number) ?? []).flatMap((key, i) =>
              this.#note(key, width).strips.map((s, n) => (i === 0 && n === 0 ? { ...s, before: 18 } : s)),
            ),
          varying,
        )
      },
      edges: (section, shape, first, number) => {
        const page = {
            first,
            number,
            label: {
              page: String(number),
              section: String(section.number),
              sectionPages: this.#count,
              pages: this.#count,
            },
          },
          head = this.#edge(section, 'header', shape, page),
          foot = this.#edge(section, 'footer', shape, page)?.height ?? 0
        return {
          top: shape.top < 0 ? -shape.top : Math.max(shape.top, head === undefined ? 0 : this.#below(head, shape)),
          bottom:
            shape.height -
            (shape.bottom < 0 ? -shape.bottom : Math.max(shape.bottom, foot === 0 ? 0 : shape.footer + foot)),
        }
      },
      notes: (width) => this.#area(width),
    })
  }
  showsTotals({ section, first, number }: LaidPage): boolean {
    return (
      this.#flowWidth === undefined &&
      (['header', 'footer'] as const).some(
        (kind) =>
          this.#edgeAt(section, kind, { first, number })?.blocks.some(
            (b) =>
              this.doc.holds(b).fields &&
              this.doc
                .paragraphsOf(b)
                .some((p) =>
                  this.doc.inline(p).pieces.some((x) => x.field !== undefined && totals.has(fieldName(x.field.code))),
                ),
          ) === true,
      )
    )
  }
  parts(page: LaidPage, guessed?: string): PageParts {
    const { section, shape, regions, number, label, first, empty } = page,
      body: PagePlaced[] = [],
      notes: PagePlaced[] = [],
      rules: NoteRule[] = []
    let base = page.bottom,
      flow = 0
    for (const region of regions)
      for (const { x, filled } of region.columns) {
        for (const p of moved(filled.placed, x, region.top)) body.push({ ...p, flow })
        flow++
      }
    for (const region of regions.toReversed()) {
      const here: PagePlaced[] = [],
        bottom = base
      flow -= region.columns.length
      for (const [
        n,
        {
          x,
          width,
          filled: { feet },
        },
      ] of region.columns.entries()) {
        if (feet === undefined) continue
        const top = bottom - feet.height
        rules.push({ x, y: top + feet.separator / 2, width: feet.continued ? width : Math.min(shortRule, width) })
        for (const p of moved(feet.placed, x, top + feet.separator)) here.push({ ...p, flow: flow + n })
        base = Math.min(base, top)
      }
      notes.unshift(...here)
    }
    if (page.continuous === true || (empty && regions.length === 0))
      return { body, notes, header: [], footer: [], rules }
    const at = {
        first,
        number,
        label: {
          page: label,
          section: String(section.number),
          sectionPages: guessed === undefined ? String(this.#seen.pagesIn(section.number)) : unknownYet,
          pages: guessed ?? this.#count,
        },
      },
      head = this.#edge(section, 'header', shape, at),
      foot = this.#edge(section, 'footer', shape, at)
    return {
      body,
      notes,
      rules,
      header: head === undefined ? [] : moved(placedDown(head.strips).placed, shape.left, shape.header),
      footer:
        foot === undefined
          ? []
          : moved(placedDown(foot.strips).placed, shape.left, shape.height - shape.footer - foot.height),
    }
  }
}
const saying = ({ page, section, sectionPages }: Whereabouts): string => `${page}/${section}/${sectionPages}`
