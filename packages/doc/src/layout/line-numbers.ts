import { drawLine, plainParagraph, type Instruction, type ParagraphCache } from '@office/draw'
import { child } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { Section } from '../model/flow.ts'
import { lineNumbersOf } from '../model/line-numbers.ts'
import { points } from '../model/tree.ts'
import type { Filled } from './fill-column.ts'

interface Room {
  readonly left: number
  readonly width: number
  readonly right: number
}
export interface MarginNumber {
  readonly value: number
  readonly distance: number
  readonly room: Room
  readonly note: string | undefined
  readonly draw: (x: number, baseline: number) => readonly Instruction[]
}
function label(value: number, distance: number, room: Room, cache: ParagraphCache): MarginNumber {
  const font = { family: 'Arial', bold: false, italic: false }
  const text = plainParagraph([{ text: String(value), font, size: 9, colour: '#42454A' }])
  const place = (width: number) => {
    const gap = Math.max(1, distance)
    if (room.left >= width + 1) return -width - Math.min(gap, room.left - width)
    if (room.right >= width + 1) return room.width + Math.min(gap, room.right - width)
    return undefined
  }
  return {
    value,
    distance,
    room,
    get note() {
      const line = cache.lay(text, 120).lines[0]
      const offset = line === undefined ? undefined : place(line.width)
      if (offset === undefined) return 'Some line numbers do not fit in the available margin'
      return offset < 0 ? undefined : 'Line numbers that do not fit on the left are shown on the right'
    },
    draw: (x, baseline) => {
      const laid = cache.lay(text, 120)
      const line = laid.lines[0]
      if (line === undefined) return []
      const offset = place(line.width)
      return offset === undefined ? [] : drawLine(laid, line, x + offset, baseline - line.baseline)
    },
  }
}
export class BodyLines {
  #next: number | undefined
  #page: number | undefined
  #section: Section | undefined
  readonly #doc: DocReader
  readonly #cache: ParagraphCache
  constructor(doc: DocReader, cache: ParagraphCache) {
    this.#doc = doc
    this.#cache = cache
  }
  column(filled: Filled, section: Section, page: number, room: Room): Filled {
    const numbers = lineNumbersOf(section.properties)
    if (numbers === undefined) {
      this.#next = undefined
      return filled
    }
    if (
      this.#next === undefined ||
      (numbers.restart === 'page' && page !== this.#page) ||
      (numbers.restart === 'section' && section !== this.#section)
    )
      this.#next = numbers.start
    this.#page = page
    this.#section = section
    const distance = points(child(section.properties, 'w:lnNumType'), 'w:distance') ?? 12
    let next = this.#next
    const placed = filled.placed.map((p) => {
      const { strip } = p
      if (
        strip.kind !== 'text' ||
        strip.height === 0 ||
        strip.text.format.suppressLineNumbers ||
        strip.block === undefined ||
        this.#doc.blockAt(strip.block) === undefined
      )
        return p
      const value = next++
      if (value % numbers.step !== 0) return p
      return { ...p, strip: { ...strip, counter: label(value, distance, room, this.#cache) } }
    })
    this.#next = next
    return { ...filled, placed }
  }
}
