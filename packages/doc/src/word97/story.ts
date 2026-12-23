import { element, withChildren, type Element } from '@office/ooxml'
import { put } from '../model/tree.ts'
import { paragraph as paragraphCodes } from './codes.data.ts'
import { firstOver, wholeFields, type FieldPart } from './fields.ts'
import type { Formatted } from './formatted.ts'
import type { Losses } from './losses.ts'
import type { Marks, Reach } from './notes-and-marks.ts'
import { paragraphProperties, tablePlace } from './paragraph-look.ts'
import type { ReadingRoom } from './reading-room.ts'
import type { Floating } from './drawn-shapes.ts'
import type { PicturesAndBoxes, Words } from './pictures-and-boxes.ts'
import { characterStyle, runLook, type Names, type RunLook } from './run-look.ts'
import { markLook, RunWriter } from './story-runs.ts'
import { toggledIn, type OldStyle } from './style-sheet.ts'
import { TableBlocks } from './table-blocks.ts'

export interface StorySource {
  readonly text: string
  readonly runs: readonly Formatted[]
  readonly paragraphs: readonly Formatted[]
  readonly room: ReadingRoom
  readonly styles: ReadonlyMap<number, OldStyle>
  readonly names: Names
  readonly lists: ReadonlySet<number>
  readonly marks: Marks
  readonly floating: ReadonlyMap<number, Floating>
  readonly pictures: PicturesAndBoxes
  readonly losses: Losses
  readonly words: Words
  readonly nextId: () => number
}
class Telling {
  readonly #fields: ReadonlyMap<number, FieldPart>
  readonly noteKind: 'footnote' | 'endnote' | undefined
  readonly #codes: boolean[] = []
  #pending: readonly Element[] = []
  constructor(fields: ReadonlyMap<number, FieldPart>, noteKind: 'footnote' | 'endnote' | undefined) {
    this.#fields = fields
    this.noteKind = noteKind
  }
  get isCode(): boolean {
    return this.#codes.at(-1) === true
  }
  wait(marks: readonly Element[]): void {
    this.#pending = [...this.#pending, ...marks]
  }
  waited(): readonly Element[] {
    const marks = this.#pending
    this.#pending = []
    return marks
  }
  fieldAt(at: number): FieldPart | undefined {
    const field = this.#fields.get(at)
    if (field === 'separate') this.#codes.pop()
    if (field === 'begin' || field === 'separate') this.#codes.push(field === 'begin')
    return field
  }
  leave(): void {
    this.#codes.pop()
  }
}
export type SectionAt = (paragraphEnd: number) => Element | undefined
export function storyBlocks(
  source: StorySource,
  { from, to }: Reach,
  noteKind?: 'footnote' | 'endnote',
  sectionAt: SectionAt = () => undefined,
): readonly Element[] {
  const tables = new TableBlocks(),
    telling = new Telling(wholeFields(source.text, from, to), noteKind)
  let last: Element | undefined
  for (let i = firstOver(source.paragraphs, from); i < source.paragraphs.length; i++) {
    const paragraph = source.paragraphs[i]
    if (paragraph === undefined || paragraph.from >= to) break
    source.room.steps(10)
    const end = Math.min(paragraph.to, to),
      place = tablePlace(paragraph.settings),
      isCellMark = source.text.charCodeAt(end - 1) === 7 && place.depth > 0
    if (place.rowEnd && (isCellMark || place.depth > 1)) {
      telling.wait(besideIn(source, paragraph.from, end))
      tables.add({ depth: place.depth, cellEnd: false, rowEnd: paragraph.settings, made: undefined })
      continue
    }
    const section = sectionAt(end),
      made = paragraphOf(source, telling, paragraph, Math.max(from, paragraph.from), end, section)
    tables.add({
      depth: section === undefined ? place.depth : 0,
      cellEnd: isCellMark || place.cellEnd,
      rowEnd: undefined,
      made,
    })
    last = made
  }
  const blocks = tables.end()
  const waited = telling.waited()
  if (waited.length === 0) return blocks
  const closing = withChildren(last ?? element('w:p'), [...(last?.children ?? []), ...waited])
  return last !== undefined && blocks.at(-1) === last
    ? [...blocks.slice(0, -1), closing]
    : [...blocks, element('w:p', {}, waited)]
}
function besideIn({ marks }: StorySource, from: number, to: number): readonly Element[] {
  const out: Element[] = []
  for (let at = from; at < to; at++) out.push(...(marks.beside.get(at) ?? []))
  return out
}
function paragraphOf(
  source: StorySource,
  telling: Telling,
  { settings, style }: Formatted,
  from: number,
  end: number,
  section: Element | undefined,
): Element {
  const { text, styles, names, lists, losses, nextId } = source,
    writer = new RunWriter(nextId),
    known = styles.get(style),
    lastLetter = text.charCodeAt(end - 1),
    hasMark = lastLetter === 13 || lastLetter === 7 || (lastLetter === 12 && section !== undefined),
    wordsEnd = hasMark ? end - 1 : end
  if (settings.some((one) => one.code === paragraphCodes.list && one.value.word(0) === 2047))
    losses.add('automatic numbers of a Word 6 list')
  writer.beside(telling.waited())
  let look: RunLook | undefined
  for (let i = firstOver(source.runs, from); i < source.runs.length; i++) {
    const run = source.runs[i]
    if (run === undefined || run.from >= end) break
    source.room.steps(10 + run.settings.length + (Math.min(end, run.to) - Math.max(from, run.from)) / 4)
    look = runLook(
      run.settings,
      names,
      (code) => toggledIn(styles, style, code) !== toggledIn(styles, characterStyle(run.settings), code),
    )
    runWords(source, telling, writer, look, Math.max(from, run.from), Math.min(wordsEnd, run.to))
  }
  if (hasMark) writer.beside(source.marks.beside.get(end - 1) ?? [])
  const mark = look === undefined || !hasMark ? undefined : markLook(look, nextId)
  let own = paragraphProperties(
    settings,
    lists,
    known?.kind === 'paragraph' && style !== 0 ? names.styles.get(style) : undefined,
  )
  if (mark !== undefined) own = put(own, mark)
  if (section !== undefined) own = put(own, section)
  return element('w:p', {}, own.children.length === 0 ? writer.made : [own, ...writer.made])
}
function runWords(
  source: StorySource,
  telling: Telling,
  writer: RunWriter,
  look: RunLook,
  from: number,
  to: number,
): void {
  const { text, marks } = source
  let start = from
  const flush = (at: number): void => {
    if (at > start) writer.words(text.slice(start, at), look, telling.isCode)
    start = at + 1
  }
  for (let at = from; at < to; at++) {
    const letter = text.charCodeAt(at),
      beside = marks.beside.get(at),
      note = marks.notes.get(at)
    if (beside !== undefined) {
      flush(at)
      start = at
      writer.beside(beside)
    }
    if (note?.own === true) {
      flush(at)
      start = at
      writer.reference(`w:${note.kind}Reference`, note.id, look, true)
    }
    const symbol = look.symbol !== undefined && look.special && letter === 0x28 ? look.symbol : undefined
    if (letter >= 32 && symbol === undefined) continue
    flush(at)
    if (symbol !== undefined) writer.run(look, element('w:sym', { 'w:font': symbol.font, 'w:char': symbol.letter }))
    else special(source, telling, writer, look, at, letter)
  }
  flush(to)
}
function special(
  { marks, floating, pictures, losses, words }: StorySource,
  telling: Telling,
  writer: RunWriter,
  look: RunLook,
  at: number,
  letter: number,
): void {
  const field = telling.fieldAt(at)
  if (field !== undefined) {
    writer.field(field, look)
    if (field === 'end') telling.leave()
    return
  }
  if (writer.letter(letter, look) || !look.special) return
  if (letter === 1) {
    if (look.data) losses.add('the settings of a form field')
    else if (look.picture !== undefined) {
      const drawing = pictures.inline(look.picture)
      if (drawing !== undefined) writer.run(look, drawing)
    }
  } else if (letter === 2) {
    const note = marks.notes.get(at)
    if (note !== undefined) writer.reference(`w:${note.kind}Reference`, note.id, look)
    else if (telling.noteKind !== undefined) writer.run(look, element(`w:${telling.noteKind}Ref`))
  } else if (letter === 5) {
    const comment = marks.comments.get(at)
    if (comment !== undefined) writer.reference('w:commentReference', comment.id, look)
  } else if (letter === 8) {
    const boxed = floating.get(at)
    if (boxed !== undefined) for (const drawing of pictures.anchored(boxed, words)) writer.run(look, drawing)
  }
}
