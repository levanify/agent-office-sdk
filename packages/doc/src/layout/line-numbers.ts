import { drawLine, plainParagraph, type Instruction, type ParagraphCache } from '@office/draw'
import { child } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { Section } from '../model/flow.ts'
import { lineNumbersOf } from '../model/line-numbers.ts'
import { points } from '../model/tree.ts'
import type { Filled } from './fill-column.ts'

export interface MarginNumber {
  readonly value: number
  readonly distance: number
  readonly draw: (x: number, baseline: number) => readonly Instruction[]
}
function label(value: number, distance: number, cache: ParagraphCache): MarginNumber {
  return {
    value,
    distance,
    draw: (x, baseline) => {
      const font = { family: 'Arial', bold: false, italic: false }
      const laid = cache.lay(plainParagraph([{ text: String(value), font, size: 9, colour: '#42454A' }]), 120)
      const line = laid.lines[0]
      return line === undefined
        ? []
        : drawLine(laid, line, Math.max(0, x - distance - line.width), baseline - line.baseline)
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
  column(filled: Filled, section: Section, page: number): Filled {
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
      return { ...p, strip: { ...strip, counter: label(value, distance, this.#cache) } }
    })
    this.#next = next
    return { ...filled, placed }
  }
}
