import type { Instruction } from '../model/drawing.ts'
import { mostPixels, type Pixels } from '../pictures/pixels.ts'
import { tidy } from './affine.ts'

export interface ClipPart { readonly path: string; readonly evenOdd: boolean }
export type Clip = readonly ClipPart[]
export type InsidePicture = { readonly kind: 'pixels'; readonly pixels: Pixels } | { readonly kind: 'file'; readonly bytes: Uint8Array }
export type Joining = 'both' | 'either' | 'only_one' | 'without' | 'instead'
const most = { marks: 250_000, letters: 40_000_000, notes: 12 } as const
const tooMuch = 'A very large metafile is drawn only in part'
const everywhere = `M${-1e6} ${-1e6}H${2e6}V${2e6}H${-1e6}Z`

export class Collected {
  readonly #runs: { readonly clip: Clip; readonly marks: Instruction[] }[] = []
  readonly #notes = new Set<string>()
  readonly #inside = new Map<string, InsidePicture>()
  readonly #names = new Map<object, string>()
  #marks = 0
  #letters = 0
  #pixels = 0
  get notes(): readonly string[] { return [...this.#notes] }
  get inside(): ReadonlyMap<string, InsidePicture> { return this.#inside }
  get marks(): number { return this.#marks }
  get full(): boolean { return this.#marks >= most.marks || this.#letters >= most.letters }
  readonly note = (text: string): void => { if (this.#notes.size < most.notes) this.#notes.add(text) }
  readonly add = (clip: Clip, marks: readonly Instruction[]): void => {
    if (marks.length === 0 || clip.some((c) => c.path === '')) return
    if (this.full) { this.note(tooMuch); return }
    const last = this.#runs.at(-1), run = last !== undefined && last.clip === clip ? last : { clip, marks: [] }
    if (run !== last) this.#runs.push(run)
    for (const mark of marks) { run.marks.push(mark); this.#marks++; this.#letters += mark.kind === 'path' ? mark.path.length : mark.kind === 'glyphs' ? mark.glyphs.length * 20 : 40 }
  }
  readonly keep = (picture: InsidePicture): string | undefined => {
    const its = picture.kind === 'pixels' ? picture.pixels : picture.bytes, known = this.#names.get(its)
    if (known !== undefined) return known
    if (picture.kind === 'pixels') {
      const size = picture.pixels.width * picture.pixels.height
      if (this.#pixels + size > mostPixels) { this.note(tooMuch); return undefined }
      this.#pixels += size
    }
    const name = `inside/${this.#inside.size + 1}`
    this.#inside.set(name, picture)
    this.#names.set(its, name)
    return name
  }
  readonly adopted = (marks: readonly Instruction[], inside: ReadonlyMap<string, InsidePicture>): readonly Instruction[] => marks.flatMap((mark): readonly Instruction[] => {
    if (mark.kind === 'clip' || mark.kind === 'group') return [{ ...mark, inside: this.adopted(mark.inside, inside) }]
    if (mark.kind !== 'picture') return [mark]
    const picture = inside.get(mark.media), media = picture === undefined ? undefined : this.keep(picture)
    return media === undefined ? [] : [{ ...mark, media }]
  })
  readonly joined = (clip: Clip, part: ClipPart, how: Joining): Clip => {
    const [only] = clip
    switch (how) {
      case 'instead': return [part]
      case 'both': return [...clip.slice(-7), part]
      case 'without': return [...clip.slice(-7), { path: everywhere + part.path, evenOdd: true }]
      case 'either': case 'only_one':
        if (only === undefined) return how === 'either' ? clip : [{ path: everywhere + part.path, evenOdd: true }]
        if (clip.length > 1) this.note('A part of a metafile with a complicated outline is cut differently')
        return [{ path: only.path + part.path, evenOdd: how === 'only_one' || (only.evenOdd && part.evenOdd) }]
    }
  }
  readonly finished = (): readonly Instruction[] => this.#runs.flatMap(({ clip, marks }) => clip.reduceRight<readonly Instruction[]>((inside, { path, evenOdd }) => [{ kind: 'clip', path, ...(evenOdd ? { evenOdd } : {}), inside }], marks))
}
export const shifted = (clip: Clip, right: number, down: number): Clip => clip.map(({ path, evenOdd }) => {
  let x = true
  return { evenOdd, path: path.replace(/[A-Z]|-?[\d.]+/g, (word) => { if (word >= 'A') { x = word !== 'V'; return word } const n = tidy(Number(word) + (x ? right : down)); x = !x; return String(n) }) }
})
