import { canonicalXml, readIfWhole, type Element, type OfficePackage } from '@office/ooxml'
import { Formatting } from '../../model/formatting.ts'
import type { Losses } from '../losses.ts'
import { Bytes } from './bytes.ts'
import { listTables, type WrittenLists } from './list-codes.ts'
import { NameTable, type Naming } from './run-codes.ts'
import { StyleNumbers } from './style-codes.ts'

export interface NoteText {
  readonly at: number
  readonly custom: boolean
  readonly id: string
}
export interface CommentText {
  readonly at: number
  readonly id: string
}
export interface Place {
  readonly story: string
  readonly at: number
}
export interface Mark {
  readonly name: string
  readonly from: Place
  readonly to: Place | undefined
}
export class Marks {
  readonly #all = new Map<string, Mark>()
  begin(id: string, name: string, from: Place): void {
    this.#all.set(id, { name, from, to: undefined })
  }
  end(id: string, to: Place): void {
    const mark = this.#all.get(id)
    if (mark?.from.story === to.story) this.#all.set(id, { ...mark, to })
  }
  get all(): readonly (readonly [string, Mark])[] {
    return [...this.#all]
  }
}
export interface Media {
  readonly bytes: Uint8Array
  readonly type: string
}
export class Parts {
  readonly #pack: OfficePackage
  readonly #trees = new Map<string, Element | undefined>()
  readonly main: string
  constructor(pack: OfficePackage) {
    this.#pack = pack
    this.main = this.to('', 'officeDocument') ?? 'word/document.xml'
  }
  to(path: string, kind: string): string | undefined {
    return this.#pack.relations(path).find((one) => !one.external && one.type.endsWith(`/${kind}`))?.target
  }
  tree(path: string | undefined): Element | undefined {
    if (path === undefined) return undefined
    if (!this.#trees.has(path)) {
      const text = this.#pack.text(path)
      this.#trees.set(path, text === undefined ? undefined : readIfWhole(canonicalXml(text)))
    }
    return this.#trees.get(path)
  }
  target(path: string, id: string | undefined): { readonly target: string; readonly external: boolean } | undefined {
    return this.#pack.relations(path).find((one) => one.id === id)
  }
  media(path: string): Media | undefined {
    const bytes = this.#pack.bytes(path)
    return bytes === undefined ? undefined : { bytes, type: this.#pack.contentType(path) ?? '' }
  }
}
export class SharedWriting {
  readonly parts: Parts
  readonly formatting: Formatting
  readonly names: Naming
  readonly styles: StyleNumbers
  readonly lists: WrittenLists
  readonly losses: Losses
  readonly bookmarks = new Marks()
  readonly commented = new Marks()
  readonly data = new Bytes()
  #footnotes: readonly NoteText[] = []
  #endnotes: readonly NoteText[] = []
  #comments: readonly CommentText[] = []
  #pictures = 0
  constructor(parts: Parts, losses: Losses) {
    const { main } = parts
    this.parts = parts
    this.losses = losses
    this.formatting = new Formatting(
      parts.tree(parts.to(main, 'styles')),
      parts.tree(parts.to(main, 'numbering')),
      parts.tree(parts.to(main, 'theme')),
    )
    this.styles = new StyleNumbers(this.formatting)
    this.names = {
      theme: this.formatting.sheet.theme,
      fonts: new NameTable(['Times New Roman', 'Symbol', 'Arial']),
      reviewers: new NameTable(['Unknown']),
      styleNumber: this.styles.of,
    }
    this.lists = listTables(this.formatting.numbering, this.names, this.styles.of)
  }
  get footnotes(): readonly NoteText[] {
    return this.#footnotes
  }
  get endnotes(): readonly NoteText[] {
    return this.#endnotes
  }
  get comments(): readonly CommentText[] {
    return this.#comments
  }
  note(kind: 'footnote' | 'endnote', one: NoteText): void {
    if (kind === 'footnote') this.#footnotes = [...this.#footnotes, one]
    else this.#endnotes = [...this.#endnotes, one]
  }
  comment(one: CommentText): void {
    this.#comments = [...this.#comments, one]
  }
  keep(bytes: Uint8Array): number {
    const at = this.data.toNext(4).length
    this.data.add(bytes)
    return at
  }
  nextPicture(): number {
    return ++this.#pictures
  }
}
