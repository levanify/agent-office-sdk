import { elementsOf, everyElement, textOf, type Element } from '@office/ooxml'
import type { Holds } from './doc-reader.ts'
import { cellsOf, paragraphsIn, rowsOf } from './flow.ts'
import { readInline, type Inline } from './inline.ts'

const nothing: Readonly<Holds> = { fields: false, bookmarks: false, notes: false, objects: false, contents: false }
const objects: ReadonlySet<string> = new Set(['w:drawing', 'w:pict', 'w:object'])

export class InsideBlocks {
  readonly #inline = new WeakMap<Element, Inline>()
  readonly #holds = new WeakMap<Element, Holds>()
  readonly #inside = new WeakMap<Element, readonly Element[]>()
  readonly inline = (paragraph: Element): Inline => {
    const known = this.#inline.get(paragraph)
    if (known !== undefined) return known
    const made = readInline(paragraph)
    this.#inline.set(paragraph, made)
    return made
  }
  readonly holds = (block: Element): Holds => {
    const known = this.#holds.get(block)
    if (known !== undefined) return known
    let { fields, bookmarks, notes, objects: drawn, contents } = nothing
    if (block.name === 'w:tbl')
      for (const part of elementsOf(block)) {
        const own = this.holds(part)
        fields ||= own.fields
        bookmarks ||= own.bookmarks
        notes ||= own.notes
        drawn ||= own.objects
        contents ||= own.contents
      }
    else
      for (const e of everyElement(block))
        if (e.name === 'w:fldChar' || e.name === 'w:fldSimple') fields = true
        else if (e.name === 'w:bookmarkStart') bookmarks = true
        else if (e.name.endsWith('noteReference')) notes = true
        else if (objects.has(e.name)) drawn = true
        else if (e.name === 'w:instrText' && /\bTOC\b/i.test(textOf(e))) contents = true
    const made =
      fields || bookmarks || notes || drawn ? { fields, bookmarks, notes, objects: drawn, contents } : nothing
    this.#holds.set(block, made)
    return made
  }
  readonly paragraphsOf = (block: Element): readonly Element[] => {
    const known = this.#inside.get(block)
    if (known !== undefined) return known
    const made =
      block.name === 'w:p'
        ? [block]
        : block.name === 'w:tbl'
          ? rowsOf(block).flatMap(this.paragraphsOf)
          : block.name === 'w:tr'
            ? cellsOf(block).flatMap((c) => [...paragraphsIn(elementsOf(c))])
            : [...paragraphsIn([block])]
    this.#inside.set(block, made)
    return made
  }
}
