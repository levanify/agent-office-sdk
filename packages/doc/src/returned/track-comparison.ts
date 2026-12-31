import { Schema } from 'effect'
import { pairLines, type Context } from '@office/core'
import { Margin } from '@office/draw'
import { child, element, elementsOf, withChildren, type Element, type Node } from '@office/ooxml'
import { saveSnapshot } from '../file/snapshot.ts'
import { Doc, type DocReader } from '../model/doc.ts'
import { cellsOf, flowing, rowsOf, type Section } from '../model/flow.ts'
import { BlockId } from '../model/ids.ts'
import type { Part } from '../model/parts.ts'
import { seated } from '../model/story.ts'
import { columnCount } from '../model/table-grid.ts'
import { fresh } from '../model/targets.ts'
import { acceptAll, hasChanges, settledBlocks } from '../model/tracked.ts'
import { withoutIds } from '../model/tree.ts'
import { partsOf } from '../read/seen-changes.ts'
import { compareDocuments } from './compare-documents.ts'
import {
  changedParagraph,
  insertedParagraph,
  ownStyle,
  removedParagraph,
  textOf,
  type Tracker,
} from './track-paragraph.ts'
import { endStanding } from './track-story-end.ts'

export interface TrackedComparison {
  readonly snapshot: Uint8Array
  readonly notes: readonly string[]
}
interface Kind {
  readonly units: (children: readonly Element[]) => readonly Element[]
  readonly text: (unit: Element) => string
  readonly pair: (left: Element, right: Element) => readonly Element[] | undefined
  readonly gone: (left: Element) => Element
  readonly made: (right: Element) => Element
}
type NotePair = readonly [string | undefined, string | undefined]
const wordsIn = (text: string) => text.match(/[\p{L}\p{N}]+/gu) ?? []
const cellText = (cell: Element): string => [...flowing(elementsOf(cell))].map(textIn).join('\n')
const rowText = (row: Element): string => cellsOf(row).map(cellText).join(' | ')
const textIn = (block: Element): string =>
  block.name === 'w:p' ? textOf(block) : rowsOf(block).map(rowText).join('\n')
const references = (e: Element, name: string): readonly (string | undefined)[] =>
  e.name === name ? [e.attributes['w:id']] : elementsOf(e).flatMap((c) => references(c, name))
const noteKinds = [
  ['footnotes', 'w:footnoteReference'],
  ['endnotes', 'w:endnoteReference'],
] as const

class Tracking {
  readonly #tracker: Tracker
  readonly #pairs: (readonly [Element, Element])[] = []
  constructor(tracker: Tracker) {
    this.#tracker = tracker
  }
  get pairs(): readonly (readonly [Element, Element])[] {
    return [...this.#pairs]
  }
  readonly #blocks: Kind = {
    units: (children) => [...flowing(children)],
    text: textIn,
    pair: (left, right) => {
      if (left.name !== right.name) return undefined
      if (left.name === 'w:tbl') return this.#table(left, right)
      this.#pairs.push([left, right])
      return changedParagraph(left, right, this.#tracker)
    },
    gone: (left) => this.#removed(left),
    made: (right) => this.#inserted(right),
  }
  readonly #rows: Kind = {
    units: (children) => rowsOf(element('w:tbl', {}, children)),
    text: rowText,
    pair: (left, right) => {
      const [before, after] = [cellsOf(left), cellsOf(right)]
      if (before.length !== after.length) return undefined
      const cells = new Map(after.map((cell, i) => [cell, before[i] ?? cell]))
      return [replaced(right, (c) => (cells.has(c) ? [this.inside(cells.get(c) ?? c, c)] : undefined))]
    },
    gone: (left) =>
      this.#row(
        element('w:tr', {}, [...elementsOf(left).filter((c) => /Pr(Ex)?$/.test(c.name)), ...cellsOf(left)]),
        'w:del',
      ),
    made: (right) => this.#row(right, 'w:ins'),
  }
  inside(left: Element, right: Element): Element {
    return withChildren(right, endStanding(this.#merged(elementsOf(left), right.children, this.#blocks), this.#tracker))
  }
  #table(left: Element, right: Element): readonly Element[] | undefined {
    return columnCount(left) === columnCount(right)
      ? [withChildren(right, this.#merged(elementsOf(left), right.children, this.#rows))]
      : undefined
  }
  #row(row: Element, kind: 'w:ins' | 'w:del'): Element {
    const properties = child(row, 'w:trPr') ?? element('w:trPr'),
      marked = withChildren(properties, [...properties.children, this.#tracker.mark(kind)]),
      rest = elementsOf(row).filter((c) => c.name !== 'w:trPr'),
      first = rest.filter((c) => c.name === 'w:tblPrEx')
    return replaced(withChildren(row, [...first, marked, ...rest.filter((c) => c.name !== 'w:tblPrEx')]), (c) =>
      c.name !== 'w:p' && c.name !== 'w:tbl' ? undefined : [kind === 'w:ins' ? this.#inserted(c) : this.#removed(c)],
    )
  }
  #inserted(block: Element): Element {
    return block.name === 'w:p'
      ? insertedParagraph(block, this.#tracker)
      : replaced(block, (c) => (c.name === 'w:tr' ? [this.#row(c, 'w:ins')] : undefined))
  }
  #removed(block: Element): Element {
    if (block.name === 'w:p') return removedParagraph(block, this.#tracker)
    return element('w:tbl', {}, [
      ...ownStyle(child(block, 'w:tblPr'), 'w:tblStyle', this.#tracker),
      ...elementsOf(block).filter((c) => c.name === 'w:tblGrid'),
      ...rowsOf(block).map((row) => this.#rows.gone(row)),
    ])
  }
  #merged(before: readonly Element[], children: readonly Node[], kind: Kind): readonly Node[] {
    const left = kind.units(before),
      right = kind.units(children.filter((c) => typeof c !== 'string')),
      lineOf = (unit: Element) => {
        const text = kind.text(unit)
        return { print: text === '' ? '' : `${unit.name} ${text}`, words: wordsIn(text) }
      },
      pairing = pairLines(left.map(lineOf), right.map(lineOf)),
      moved = new Set(pairing.moved),
      made = new Map<Element, readonly Element[]>(),
      paired = new Map<number, number>()
    for (const [j, now] of right.entries()) {
      const i = moved.has(j) ? undefined : pairing.oldOf[j],
        was = i === undefined ? undefined : left[i],
        both = was === undefined ? undefined : kind.pair(was, now)
      if (i !== undefined && both !== undefined) paired.set(i, j)
      made.set(now, both ?? [kind.made(now)])
    }
    const gone = new Map<Element | undefined, Element[]>()
    let next = 0
    for (const [i, unit] of left.entries()) {
      const j = paired.get(i)
      if (j !== undefined) next = j + 1
      else gone.set(right[next], [...(gone.get(right[next]) ?? []), kind.gone(unit)])
    }
    const rebuilt = (nodes: readonly Node[]): readonly Node[] =>
      nodes.flatMap((c): readonly Node[] => {
        if (typeof c === 'string') return [c]
        const unit = made.get(c)
        if (unit !== undefined) return [...(gone.get(c) ?? []), ...unit]
        const [first] = kind.units([c])
        if (first === undefined) return [c]
        const above = gone.get(first) ?? []
        gone.delete(first)
        return [...above, withChildren(c, rebuilt(c.children))]
      })
    const out = rebuilt(children),
      rest = gone.get(undefined) ?? [],
      end = out.findLastIndex((c) => typeof c !== 'string' && kind.units([c]).length > 0),
      last = rest.at(-1)?.name === 'w:tbl' ? end : end + 1
    return [...out.slice(0, last), ...rest, ...out.slice(last)]
  }
}
function replaced(e: Element, change: (c: Element) => readonly Element[] | undefined): Element {
  return withChildren(
    e,
    e.children.flatMap((c): readonly Node[] => (typeof c === 'string' ? [c] : (change(c) ?? [replaced(c, change)]))),
  )
}
const settledIn = (container: Element): Element => withChildren(container, settledBlocks(container.children, acceptAll))
function edgesOf(doc: DocReader, { properties }: Section): ReadonlyMap<string, string> {
  return new Map(
    elementsOf(properties).flatMap((e) => {
      const path = /^w:(header|footer)Reference$/.test(e.name)
        ? doc.relation(doc.main, e.attributes['r:id'])?.target
        : undefined
      return path === undefined ? [] : [[`${e.name} ${e.attributes['w:type'] ?? 'default'}`, path]]
    }),
  )
}
const storyIn = (doc: DocReader, path: string | undefined): Element | undefined =>
  path === undefined ? undefined : doc.story(path)?.container

export function trackComparison(
  left: DocReader,
  right: DocReader,
  context: Pick<Context, 'ids' | 'author' | 'authorName' | 'now'>,
): TrackedComparison {
  const styles = new Set(
      elementsOf(right.tree(right.related('styles') ?? '') ?? element('w:styles')).map(
        (s) => s.attributes['w:styleId'],
      ),
    ),
    author = context.authorName ?? context.author,
    lost = { count: 0 },
    next = () => Schema.decodeUnknownSync(BlockId)(`k_${fresh(context)}`),
    tracking = new Tracking({
      hasStyle: (id) => id !== undefined && styles.has(id),
      leftOut: () => {
        lost.count++
      },
      mark: (kind, children = []) =>
        element(
          kind,
          { 'w:id': `revision-${context.ids.next()}`, 'w:author': author, 'w:date': context.now },
          children,
        ),
    }),
    trees = new Map<string, Element>(),
    keep = (path: string, now: Element): void => {
      const tree = right.tree(path)
      if (tree === undefined) return
      const whole = tree.name === now.name ? now : replaced(tree, (c) => (c.name === now.name ? [now] : undefined))
      trees.set(path, seated(whole, next))
    }
  const settledLeft = (container: Element): Element => settledIn(withoutIds(container)),
    main = tracking.inside(settledLeft(left.body.container), settledIn(right.body.container))
  let missing = 0
  keep(right.main, main)
  for (const [i, section] of right.sections.entries()) {
    const was = left.sections[i],
      before = was === undefined ? new Map<string, string>() : edgesOf(left, was),
      after = edgesOf(right, section)
    missing += [...before.keys()].filter((name) => !after.has(name)).length
    for (const [name, path] of after) {
      const now = storyIn(right, path)
      if (now !== undefined && !trees.has(path))
        keep(path, tracking.inside(settledLeft(storyIn(left, before.get(name)) ?? element(now.name)), settledIn(now)))
    }
  }
  const bodyPairs = tracking.pairs
  for (const [kind, name] of noteKinds) {
    const [from, to] = [storyIn(left, left.related(kind)), storyIn(right, right.related(kind))],
      noteIn = (story: Element | undefined, id: string | undefined) =>
        story === undefined ? undefined : elementsOf(story).find((n) => n.attributes['w:id'] === id),
      pairs = new Map(
        bodyPairs.flatMap(([a, b]): readonly NotePair[] => {
          const [before, after] = [references(a, name), references(b, name)]
          return before.length === after.length ? after.map((id, i) => [id, before[i]]) : []
        }),
      )
    if (to === undefined || pairs.size === 0) continue
    keep(
      right.related(kind) ?? '',
      replaced(to, (note) => {
        const old = noteIn(from, pairs.get(note.attributes['w:id']))
        return old === undefined ? [note] : [tracking.inside(settledLeft(old), settledIn(note))]
      }),
    )
  }
  const parts = new Map(
      [...partsOf(right)].map(([path, part]): readonly [string, Part] => {
        const tree = trees.get(path)
        return [path, tree === undefined ? part : { ...part, content: { kind: 'tree', tree } }]
      }),
    ),
    originals = new Map(
      right.paths.flatMap((path) => {
        const bytes = right.original(path)
        return bytes === undefined || trees.has(path) ? [] : [[path, bytes] as const]
      }),
    ),
    { differences, notCompared } = compareDocuments(left, right, ['formatting', 'layout']),
    wasTracked = [left, right].some((doc) => doc.stories.some((s) => hasChanges(s.container)))
  const { links, sources, comments } = right.margin,
    doc = new Doc({
      title: right.title,
      savedTitle: right.savedTitle,
      main: right.main,
      parts,
      originals,
      margin: new Margin({ links, sources, comments }),
    })
  return {
    snapshot: saveSnapshot(doc),
    notes: [
      ...(wasTracked ? ['Changes that were still tracked in the two documents were accepted first'] : []),
      ...(differences.length === 0
        ? []
        : [
            `${differences.length} differences of formatting and layout follow the second document and are not tracked`,
          ]),
      ...(lost.count === 0
        ? []
        : [
            `${lost.count} places held a picture, chart, equation or note that only the first document has. It is left out`,
          ]),
      ...(notCompared.length === 0
        ? []
        : [`Pictures, charts and equations were not compared in ${notCompared.join(', ')}`]),
      ...(missing === 0 ? [] : ['Headers or footers that only the first document has are left out']),
    ],
  }
}
