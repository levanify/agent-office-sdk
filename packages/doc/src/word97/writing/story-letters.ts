import { run } from '../codes.data.ts'
import { Bytes, code, type Codes } from './bytes.ts'

export interface Stretch {
  readonly from: number
  readonly to: number
  readonly codes: Codes
}
export interface ParagraphStretch extends Stretch {
  readonly style: number
}
export interface FieldLetter {
  readonly at: number
  readonly letter: number
  readonly about: number
}
export const special = (): Codes => code(run.special, 1)
export const letters = {
  picture: 1,
  note: 2,
  comment: 5,
  cell: 7,
  tab: 9,
  line: 11,
  page: 12,
  paragraph: 13,
  column: 14,
  begin: 19,
  separate: 20,
  end: 21,
  symbol: 40,
} as const
interface OpenField {
  readonly at: number
  readonly code: string
  readonly separate: number | undefined
}
const fieldNumbers: ReadonlyMap<string, number> = new Map([
  ['REF', 3],
  ['SET', 6],
  ['IF', 7],
  ['INDEX', 8],
  ['STYLEREF', 10],
  ['SEQ', 12],
  ['TOC', 13],
  ['INFO', 14],
  ['TITLE', 15],
  ['SUBJECT', 16],
  ['AUTHOR', 17],
  ['KEYWORDS', 18],
  ['COMMENTS', 19],
  ['LASTSAVEDBY', 20],
  ['CREATEDATE', 21],
  ['SAVEDATE', 22],
  ['PRINTDATE', 23],
  ['NUMPAGES', 26],
  ['NUMWORDS', 27],
  ['NUMCHARS', 28],
  ['FILENAME', 29],
  ['DATE', 31],
  ['TIME', 32],
  ['PAGE', 33],
  ['=', 34],
  ['QUOTE', 35],
  ['PAGEREF', 37],
  ['SYMBOL', 57],
  ['MERGEFIELD', 59],
  ['USERNAME', 60],
  ['SECTION', 65],
  ['SECTIONPAGES', 66],
  ['INCLUDEPICTURE', 67],
  ['INCLUDETEXT', 68],
  ['FORMTEXT', 70],
  ['FORMCHECKBOX', 71],
  ['NOTEREF', 72],
  ['FORMDROPDOWN', 83],
  ['DOCPROPERTY', 85],
  ['HYPERLINK', 88],
])
const numberOf = (text: string): number =>
  fieldNumbers.get(/^\s*(=|[A-Za-z]+)/.exec(text)?.[1]?.toUpperCase() ?? '') ?? 1

export class StoryLetters {
  readonly #text = new Bytes()
  readonly #runs: Stretch[] = []
  readonly #paragraphs: ParagraphStretch[] = []
  readonly #fields: FieldLetter[] = []
  #open: readonly OpenField[] = []
  #ranFrom = 0
  #last = ''
  get length(): number {
    return this.#text.length / 2
  }
  get text(): Uint8Array {
    return this.#text.done()
  }
  get runs(): readonly Stretch[] {
    return this.#runs
  }
  get paragraphs(): readonly ParagraphStretch[] {
    return this.#paragraphs
  }
  get fields(): readonly FieldLetter[] {
    return this.#fields.toSorted((a, b) => a.at - b.at)
  }
  run(text: string, codes: Codes): void {
    if (text === '') return
    const from = this.length,
      key = codes.join()
    this.#text.text(text)
    const before = this.#runs.at(-1)
    if (before !== undefined && this.#last === key) this.#runs[this.#runs.length - 1] = { ...before, to: this.length }
    else this.#runs.push({ from, to: this.length, codes })
    this.#last = key
  }
  letter(letter: number, codes: Codes): void {
    this.run(String.fromCharCode(letter), [...codes, ...special()])
  }
  endParagraph(letter: number, codes: Codes, style: number, look: Codes): void {
    this.run(String.fromCharCode(letter), codes)
    this.#paragraphs.push({ from: this.#ranFrom, to: this.length, style, codes: look })
    this.#ranFrom = this.length
  }
  beginField(codes: Codes): void {
    this.#open = [...this.#open, { at: this.length, code: '', separate: undefined }]
    this.letter(letters.begin, codes)
  }
  fieldCode(text: string, codes: Codes): void {
    const last = this.#open.at(-1)
    if (last !== undefined) this.#open = [...this.#open.slice(0, -1), { ...last, code: last.code + text }]
    this.run(text, codes)
  }
  separateField(codes: Codes): void {
    const last = this.#open.at(-1)
    if (last === undefined || last.separate !== undefined) return
    this.#open = [...this.#open.slice(0, -1), { ...last, separate: this.length }]
    this.letter(letters.separate, codes)
  }
  endField(codes: Codes): void {
    const last = this.#open.at(-1)
    if (last === undefined) return
    this.#open = this.#open.slice(0, -1)
    this.#fields.push(
      { at: last.at, letter: letters.begin, about: numberOf(last.code) },
      ...(last.separate === undefined ? [] : [{ at: last.separate, letter: letters.separate, about: 255 }]),
      {
        at: this.length,
        letter: letters.end,
        about: (last.separate === undefined ? 0 : 0x80) | (this.#open.length > 0 ? 0x40 : 0),
      },
    )
    this.letter(letters.end, codes)
  }
  closeFields(): void {
    for (const { at, separate } of this.#open)
      for (const place of [at, separate]) if (place !== undefined) this.#text.setWord(2 * place, 32)
    this.#open = []
  }
}
