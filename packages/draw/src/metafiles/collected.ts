import type { Instruction } from '../model/drawing.ts'
import { mostPixels, repeatedPixels, type Pixels } from '../pictures/pixels.ts'
import { tidy } from './affine.ts'
import { soundMark } from './sound-marks.ts'

export interface ClipPart { readonly path: string; readonly evenOdd: boolean }
export type Clip = readonly ClipPart[]
export type InsidePicture = { readonly kind: 'pixels'; readonly pixels: Pixels } | { readonly kind: 'file'; readonly bytes: Uint8Array }
export type Joining = 'both' | 'either' | 'only_one' | 'without' | 'instead'
const most = { marks: 250_000, letters: 40_000_000, notes: 12 } as const
const mostClip = 2_000_000, widestRepeat = 512, mostCuts = 60
const cost = (mark: Instruction): number => (mark.kind === 'path' ? mark.path.length : mark.kind === 'glyphs' ? mark.glyphs.length * 20 : mark.kind === 'clip' || mark.kind === 'group' ? mark.inside.reduce((sum, one) => sum + cost(one), mark.kind === 'clip' ? mark.path.length : 40) : 40)
const tooMuch = 'A very large metafile is drawn only in part'
const everywhere = `M${-1e6} ${-1e6}H${2e6}V${2e6}H${-1e6}Z`

const edgesOf = (path: string): readonly number[] | undefined => { const [, left = '', top = '', right = '', bottom = '', back = ''] = /^M(\S+) (\S+)H([^HV]+)V([^HV]+)H([^HVMZ]+)Z$/.exec(path) ?? []; return back === '' || back !== left ? undefined : [left, top, right, bottom].map(Number) }
function boxInBoth(first: string, second: string): string | undefined {
  const a = edgesOf(first), b = edgesOf(second)
  if (a === undefined || b === undefined) return undefined
  const [left = 0, top = 0, right = 0, bottom = 0] = a, [left2 = 0, top2 = 0, right2 = 0, bottom2 = 0] = b, x = Math.max(left, left2), y = Math.max(top, top2), far = Math.min(right, right2), low = Math.min(bottom, bottom2)
  return far <= x || low <= y ? '' : `M${x} ${y}H${far}V${low}H${x}Z`
}
const longestBoxes = 4_000
const colourOfBox = (mark: Instruction): string | undefined => (mark.kind === 'path' && mark.stroke === undefined && mark.evenOdd !== true && mark.fill?.kind === 'solid' && mark.fill.opacity === undefined && !/[LC]/.test(mark.path) ? mark.fill.colour : undefined)
class Run {
  readonly clip: Clip
  readonly #marks: Instruction[] = []
  constructor(clip: Clip) { this.clip = clip }
  get marks(): readonly Instruction[] { return this.#marks }
  readonly add = (mark: Instruction): void => {
    const last = this.#marks.at(-1), colour = colourOfBox(mark)
    if (mark.kind === 'path' && last?.kind === 'path' && colour !== undefined && last.path.length < longestBoxes && colour === colourOfBox(last)) { this.#marks[this.#marks.length - 1] = { ...last, path: last.path + mark.path }; return }
    this.#marks.push(mark)
  }
}
export class Collected {
  readonly #runs: Run[] = []
  readonly #notes = new Set<string>()
  readonly #inside = new Map<string, InsidePicture>()
  readonly #names = new Map<object, string>()
  readonly #repeated = new Map<Pixels, { readonly times: number; readonly pixels: Pixels }>()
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
    const last = this.#runs.at(-1), run = last !== undefined && last.clip === clip ? last : new Run(clip)
    if (run !== last) { this.#runs.push(run); for (const { path } of clip) this.#letters += path.length }
    for (const given of marks) {
      const mark = soundMark(given)
      if (mark === undefined) { this.note('A part of a damaged metafile lies too far away and is not drawn'); continue }
      run.add(mark); this.#marks++; this.#letters += cost(mark)
    }
  }
  readonly allows = (width: number, height: number): boolean => {
    this.#pixels += width * height
    if (this.#pixels > mostPixels) this.note(tooMuch)
    return this.#pixels <= mostPixels
  }
  readonly keep = (picture: InsidePicture): string => {
    const its = picture.kind === 'pixels' ? picture.pixels : picture.bytes, known = this.#names.get(its)
    if (known !== undefined) return known
    const name = `inside/${this.#inside.size + 1}`
    this.#inside.set(name, picture)
    this.#names.set(its, name)
    return name
  }
  readonly keepRepeated = (picture: InsidePicture, wanted: number): { readonly media: string; readonly times: number } => {
    if (picture.kind === 'file' || wanted < 2) return { media: this.keep(picture), times: 1 }
    const { pixels } = picture
    let times = 1
    while (times < wanted && Math.max(pixels.width, pixels.height) * times * 2 <= widestRepeat) times *= 2
    const before = this.#repeated.get(pixels), found = before?.times === times ? before.pixels : times === 1 || !this.allows(pixels.width * times, pixels.height * times) ? undefined : repeatedPixels(pixels, times)
    if (found === undefined) return { media: this.keep(picture), times: 1 }
    this.#repeated.set(pixels, { times, pixels: found })
    return { media: this.keep({ kind: 'pixels', pixels: found }), times }
  }
  readonly adopted = (marks: readonly Instruction[], inside: ReadonlyMap<string, InsidePicture>): readonly Instruction[] => marks.flatMap((mark): readonly Instruction[] => {
    if (mark.kind === 'clip' || mark.kind === 'group') return [{ ...mark, inside: this.adopted(mark.inside, inside) }]
    if (mark.kind !== 'picture') return [mark]
    const picture = inside.get(mark.media)
    return picture === undefined ? [] : [{ ...mark, media: this.keep(picture) }]
  })
  readonly joined = (clip: Clip, part: ClipPart, how: Joining): Clip => {
    const [only] = clip, last = clip.at(-1), cut = how === 'both' && last !== undefined ? boxInBoth(last.path, part.path) : undefined
    if (cut !== undefined) return [...clip.slice(0, -1), { path: cut, evenOdd: false }]
    if (clip.length > mostCuts && how !== 'instead' || (only?.path.length ?? 0) > mostClip) { this.note(tooMuch); return how === 'instead' ? [part] : clip }
    switch (how) {
      case 'instead': return [part]
      case 'both': return [...clip, part]
      case 'without': return [...clip, { path: everywhere + part.path, evenOdd: true }]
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
