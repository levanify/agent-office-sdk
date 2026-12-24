import type { Pdfium } from './engine.ts'
import { draws, lettersOf, widthOf } from './text-faces.ts'
import { wordsOf } from './page-content.ts'

export interface Run {
  readonly font: number
  readonly text: string
}
export type Letters = ReadonlyMap<string, number>

const probeSize = 10

export class Spelling {
  readonly #pdfium: Pdfium
  readonly #doc: number
  readonly #known = new Map<number, ReadonlyMap<string, boolean>>()

  constructor(pdfium: Pdfium, doc: number) {
    this.#pdfium = pdfium
    this.#doc = doc
  }

  fontsFor(
    page: number,
    fonts: readonly number[],
    text: string,
    spaces: readonly number[] = fonts,
  ): Letters | undefined {
    const spacing = spaces.find((font) => font !== 0 && widthOf(this.#pdfium, font, ' ') > 0)
    if (spacing === undefined && /\s/u.test(text)) return undefined
    const chosen = new Map<string, number>()
    let missing = lettersOf(text)
    for (const font of fonts) {
      if (missing.length === 0) break
      if (font === 0) continue
      const spelled = this.#spelled(page, font, missing)
      for (const letter of missing) if (spelled.get(letter) === true) chosen.set(letter, font)
      missing = missing.filter((letter) => !chosen.has(letter))
    }
    if (spacing !== undefined) chosen.set(' ', spacing)
    return missing.length === 0 ? chosen : undefined
  }

  #spelled(page: number, font: number, letters: readonly string[]): ReadonlyMap<string, boolean> {
    const known = this.#known.get(font) ?? new Map<string, boolean>()
    const fresh = letters.filter((letter) => !known.has(letter))
    if (fresh.length === 0) return known
    const drawn = fresh.filter((letter) => draws(this.#pdfium, font, [letter]))
    const isWhole = drawn.length === 0 || this.#reads(page, font, drawn.join(''))
    const good = new Set(isWhole ? drawn : drawn.filter((letter) => this.#reads(page, font, letter)))
    const next = new Map([...known, ...fresh.map((letter) => [letter, good.has(letter)] as const)])
    this.#known.set(font, next)
    return next
  }

  #reads(page: number, font: number, text: string): boolean {
    const { calls } = this.#pdfium
    const probe = calls.FPDFPageObj_CreateTextObj(this.#doc, font, probeSize)
    this.#pdfium.withText(text, (at) => calls.FPDFText_SetText(probe, at))
    calls.FPDFPage_InsertObject(page, probe)
    const letters = calls.FPDFText_LoadPage(page)
    const read = wordsOf(this.#pdfium, probe, letters).trim()
    calls.FPDFText_ClosePage(letters)
    calls.FPDFPage_RemoveObject(page, probe)
    calls.FPDFPageObj_Destroy(probe)
    return read === text
  }
}

export function runsOf(letters: Letters, text: string, first: number): readonly Run[] {
  const runs: Run[] = []
  for (const letter of Array.from(text)) {
    const last = runs.at(-1)
    const font = letters.get(letter) ?? last?.font ?? first
    if (last?.font === font) runs[runs.length - 1] = { font, text: last.text + letter }
    else runs.push({ font, text: letter })
  }
  return runs
}
