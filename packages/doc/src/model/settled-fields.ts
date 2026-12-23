import { elementsOf, type Element } from '@office/ooxml'
import { anchorsAfter, setAnchor, type Anchor } from './carried-anchors.ts'
import { contentsNow, settledContents, type Contents } from './contents-now.ts'
import type { DocStories } from './doc-reader.ts'
import type { BlockId } from './ids.ts'
import {
  referenceNumbers,
  settledNumbers,
  type Numbers,
  type SettledBlocks,
  type SettledNumbers,
  type SettledStretch,
} from './reference-numbers.ts'
import { markOfTree, readBlocks, readKept } from './steps.ts'
import { idOf } from './tree.ts'

interface Calculated {
  readonly numbers: Numbers
  readonly contents: Contents
}
const mostRounds = 4
function together(all: readonly SettledBlocks[]): SettledBlocks {
  const anchors = all.flatMap((s) => s.anchors ?? []),
    stretches = all.flatMap((s) => s.stretches ?? []),
    first = all.find((s) => s.first !== undefined)?.first
  return {
    blocks: all.flatMap((s) => s.blocks),
    ...(anchors.length === 0 ? {} : { anchors }),
    ...(stretches.length === 0 ? {} : { stretches }),
    ...(first === undefined ? {} : { first }),
  }
}

export class SettledFields {
  readonly #doc: DocStories
  readonly #changed: () => void
  #calculated: Calculated | undefined
  readonly #stood = new Map<BlockId, Element>()
  #counted: { readonly version: number; readonly value: Numbers } | undefined
  #contentsThen: { readonly version: number; readonly value: Contents } | undefined
  constructor(doc: DocStories, changed: () => void) {
    this.#doc = doc
    this.#changed = changed
  }
  readonly begin = (): void => {
    this.#calculated ??= { numbers: this.#count(), contents: this.#contents() }
  }
  readonly stoodAt = (before: Element): void => {
    if (this.#doc.holds(before).fields)
      for (const p of this.#doc.paragraphsOf(before)) {
        const own = idOf(p)
        if (own !== undefined && this.#doc.holds(p).fields && !this.#stood.has(own)) this.#stood.set(own, p)
      }
  }
  readonly settle = (): SettledNumbers | undefined => {
    let was = this.#calculated
    const before: SettledBlocks[] = [],
      after: SettledBlocks[] = [],
      put = (settled: { readonly before: SettledBlocks; readonly after: SettledBlocks } | undefined): void => {
        if (settled === undefined) return
        const anchors = this.putSettled(settled.after)
        after.push(settled.after)
        before.unshift(anchors.length === 0 ? settled.before : { ...settled.before, anchors })
      }
    for (let round = 0; was !== undefined && round < mostRounds; round++) {
      const done = after.length,
        numbers = this.#count()
      put(settledNumbers(this.#doc, was.numbers, numbers, this.#stood))
      const contents = this.#contents()
      put(settledContents(this.#doc, was.contents, contents))
      was = after.length === done ? undefined : { numbers, contents }
    }
    this.#calculated = undefined
    this.#stood.clear()
    if (after.length === 0) return undefined
    return {
      before: together(before),
      after: together(after),
      count: after.reduce((sum, { blocks, stretches = [] }) => sum + blocks.length + stretches.length, 0),
    }
  }
  readonly putSettled = ({ blocks, anchors = [], stretches = [], first }: SettledBlocks): Anchor[] => {
    const before: Anchor[] = [],
      put = (anchor: Anchor): void => {
        const had = setAnchor(this.#doc.margin, anchor)
        if (had !== undefined) before.push(had)
      }
    const follow = (stretch: SettledStretch): void => {
      this.#stretch(stretch, put)
    }
    if (first === 'stretches') stretches.forEach(follow)
    for (const { block, xml } of blocks) {
      const next = readKept(xml),
        now = this.#doc.find(block)
      if (now === undefined || markOfTree(now) !== markOfTree(next)) continue
      anchorsAfter(this.#doc, now, next).moved.forEach(put)
      this.#doc.storyOf(block)?.change(block, () => [next])
    }
    if (first === undefined) stretches.forEach(follow)
    anchors.forEach(put)
    this.#calculated = undefined
    this.#stood.clear()
    this.#changed()
    return before
  }
  readonly #stretch = ({ gone: [at, ...rest], xml }: SettledStretch, carry: (anchor: Anchor) => void): void => {
    const story = at === undefined ? undefined : this.#doc.storyOf(at),
      holder = at === undefined ? undefined : (story?.pathTo(at).at(-2) ?? story?.container),
      beside = holder === undefined ? [] : elementsOf(holder).map(idOf),
      from = beside.indexOf(at)
    if (at === undefined || story === undefined || rest.some((id, i) => beside[from + i + 1] !== id)) return
    const next = readBlocks(xml)
    for (const p of next) {
      const id = idOf(p),
        now = id === undefined || (id !== at && !rest.includes(id)) ? undefined : this.#doc.find(id)
      if (now !== undefined) anchorsAfter(this.#doc, now, p).moved.forEach(carry)
    }
    for (const id of rest) story.change(id, () => [])
    story.change(at, () => next)
  }
  #count(): Numbers {
    if (this.#counted?.version !== this.#doc.version)
      this.#counted = { version: this.#doc.version, value: referenceNumbers(this.#doc) }
    return this.#counted.value
  }
  #contents(): Contents {
    if (this.#contentsThen?.version !== this.#doc.version)
      this.#contentsThen = { version: this.#doc.version, value: contentsNow(this.#doc) }
    return this.#contentsThen.value
  }
}
