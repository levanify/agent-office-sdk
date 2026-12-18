import { child, element, elementsOf, isElement, withChildren, type Element } from '@office/ooxml'
import { fieldFor } from '../model/link-fields.ts'
import { order } from '../model/order.data.ts'
import { replaced } from '../model/pieces.ts'
import { makeRun, runSettings, runsOf, withRuns } from '../model/text-body.ts'
import { lettersOf, matchedLetters, type Letter } from './matched-letters.ts'
import { sameMeaning } from './same-meaning.ts'
import { overMaybe } from './three-way.ts'
import { paragraphWithoutNoise, runsWithoutNoise, type BothWords } from './words-without-noise.ts'

export interface Marks { readonly isInCame: (mark: string) => boolean; readonly arrives: (mark: string) => string | undefined; readonly typedOver: (mark: string) => void }
export interface ThreeParagraphs { readonly mine: Element; readonly gave: Element; readonly came: Element; readonly isNew: boolean }
interface Out { readonly text: string; readonly own: Letter | undefined; readonly at: number; readonly came: Letter; readonly settings: Element | undefined }

const named = (settings: Element | undefined, name: string): Element | undefined => (settings === undefined ? undefined : { ...settings, name })
const withSettings = (run: Element, settings: Element | undefined): Element => (runSettings(run) === settings ? run : replaced(run, ['a:rPr'], settings === undefined ? [] : [settings], ['a:rPr', 'a:pPr', 'a:t']))
const joinsNumber = /^[\p{N}.,%()+\-−'’]$/u

export class ParagraphMerge {
  readonly #both: BothWords
  readonly #marks: Marks
  constructor(both: BothWords, marks: Marks) {
    this.#both = both
    this.#marks = marks
  }
  readonly merged = ({ mine, gave, came, isNew }: ThreeParagraphs): Element => {
    if (!isNew && sameMeaning(gave, came)) return mine
    const about = { gave: child(gave, 'a:pPr'), came: child(came, 'a:pPr') }, next = overMaybe(child(mine, 'a:pPr'), about.gave, paragraphWithoutNoise(gave, came, this.#both))
    const runs = this.#runs(mine, gave, came, isNew, about), shaped = child(mine, 'a:pPr') === next ? mine : replaced(mine, ['a:pPr'], next === undefined ? [] : [next], order.paragraph), own = runsOf(mine)
    const same = !isNew && runs.length === own.length && runs.every((r, i) => r === own[i]?.element), whole = same ? shaped : withRuns(shaped, runs)
    return runs.length > 0 ? whole : this.#emptied(whole, mine, gave, came, about)
  }
  #emptied(whole: Element, mine: Element, gave: Element, came: Element, about: { readonly gave: Element | undefined; readonly came: Element | undefined }): Element {
    if (!this.#both.precision.keepsItAll && runsOf(gave).length === 0) return whole
    const end = child(whole, 'a:endParaRPr'), first = runSettings(runsOf(mine)[0]?.element)
    if (runsOf(gave).length > 0 || runsOf(mine).length > 0) return end !== undefined || first === undefined ? whole : withChildren(whole, [...elementsOf(whole), named(first, 'a:endParaRPr') ?? first])
    const old = named(child(gave, 'a:endParaRPr'), 'a:rPr'), next = overMaybe(named(end, 'a:rPr'), old, runsWithoutNoise(old, named(child(came, 'a:endParaRPr'), 'a:rPr'), about, this.#both)), finished = named(next, 'a:endParaRPr')
    return next === undefined ? whole : replaced(whole, ['a:endParaRPr'], finished === undefined ? [] : [finished], order.paragraph)
  }
  #runs(mine: Element, gave: Element, came: Element, isNew: boolean, about: { readonly gave: Element | undefined; readonly came: Element | undefined }): readonly Element[] {
    const stays = (mark: string): boolean => this.#marks.isInCame(mark), ours = lettersOf(mine, stays), old = lettersOf(gave, stays), now = lettersOf(came, () => true)
    const oldOf = isNew ? now.map(() => undefined) : matchedLetters(old, now), ownOf = matchedLetters(ours, old), settings = this.#settings(about), firstOwn = runsOf(mine)[0]?.element, firstOld = runsOf(gave)[0]?.element
    const pairAt = (j: number): { readonly own: Letter; readonly old: Letter } | undefined => { const i = oldOf[j], was = i === undefined ? undefined : old[i], own = i === undefined ? undefined : ours[ownOf[i] ?? -1]; return was === undefined || own === undefined ? undefined : { own, old: was } }
    const nearest = (j: number): { readonly own: Element | undefined; readonly old: Element | undefined } => {
      for (let left = j - 1, right = j + 1; left >= 0 || right < now.length; left--, right++) { const found = pairAt(left) ?? pairAt(right); if (found !== undefined) return { own: found.own.run, old: found.old.run } }
      return { own: firstOwn, old: firstOld }
    }
    let before: { readonly own: Element | undefined; readonly old: Element | undefined } | undefined
    const out = now.map((letter, j): Out => {
      const pair = pairAt(j), i = oldOf[j], near = pair === undefined ? before ?? nearest(j) : { own: pair.own.run, old: pair.old.run }
      before = near
      return { text: letter.text, own: pair?.own, at: pair === undefined || i === undefined ? -1 : ownOf[i] ?? -1, came: letter, settings: letter.isBreak && pair !== undefined && !this.#both.precision.keepsItAll ? runSettings(near.own) : settings(near.own, near.old, letter.run) }
    })
    return this.#written(out, ours, isNew)
  }
  #settings(about: { readonly gave: Element | undefined; readonly came: Element | undefined }): (own: Element | undefined, old: Element | undefined, came: Element) => Element | undefined {
    const known: { readonly own: Element | undefined; readonly old: Element | undefined; readonly came: Element; readonly next: Element | undefined }[] = []
    return (own, old, came) => {
      const found = known.findLast((k) => k.own === own && k.old === old && k.came === came)
      if (found !== undefined) return found.next
      const before = runSettings(old), next = overMaybe(runSettings(own), before, runsWithoutNoise(before, runSettings(came), about, this.#both))
      known.push({ own, old, came, next })
      return next
    }
  }
  #stretches(out: readonly Out[], ours: readonly Letter[]): ReadonlyMap<number, { readonly to: number; readonly run: Element }> {
    const found = new Map<number, { readonly to: number; readonly run: Element }>()
    for (const run of new Set(ours.flatMap((l) => (l.mark !== undefined && l.whole === undefined ? [l.run] : [])))) {
      const from = ours.findIndex((l) => l.run === run), size = ours.filter((l) => l.run === run).length, start = out.findIndex((o) => o.at === from), end = start + size, mark = ours[from]?.mark ?? ''
      const whole = start >= 0 && Array.from({ length: size }, (_, n) => out[start + n]?.at === from + n).every((ok) => ok), grows = (beside: Out | undefined, neighbour: number): boolean => beside !== undefined && beside.at !== neighbour && joinsNumber.test(beside.text)
      if (whole && !grows(out[start - 1], from - 1) && !grows(out[end], from + size)) found.set(start, { to: end, run }); else if (start >= 0) this.#marks.typedOver(mark)
    }
    return found
  }
  #written(out: readonly Out[], ours: readonly Letter[], isNew: boolean): readonly Element[] {
    const fields = isNew ? new Map<number, { readonly to: number; readonly run: Element }>() : this.#stretches(out, ours), runs: Element[] = []
    for (let at = 0; at < out.length;) {
      const first = out[at], field = fields.get(at)
      if (first === undefined) break
      if (field !== undefined) { runs.push(withSettings(field.run, first.settings)); at = field.to; continue }
      if (first.came.whole !== undefined) { runs.push(this.#field(first, ours)); at++; continue }
      if (first.came.isBreak) { runs.push(first.own?.isBreak === true ? withSettings(first.own.run, first.settings) : element('a:br', {}, [first.settings])); at++; continue }
      const run = first.own?.whole === undefined && first.own?.mark === undefined ? first.own?.run : undefined
      let to = at + 1
      while (to < out.length && !fields.has(to) && out[to]?.came.whole === undefined && out[to]?.came.isBreak === false && out[to]?.settings === first.settings && (out[to]?.own?.mark === undefined ? out[to]?.own?.run : undefined) === run) to++
      const text = out.slice(at, to).map((o) => o.text).join(''), isWhole = run !== undefined && runsOf(element('a:p', {}, [run]))[0]?.text === text
      runs.push(isWhole ? withSettings(run, first.settings) : makeRun(text, first.settings))
      at = to
    }
    return runs
  }
  #field({ own, came, settings }: Out, ours: readonly Letter[]): Element {
    if (own !== undefined && own.whole !== undefined) return withSettings(own.run, settings)
    if (came.mark === undefined) return withSettings(came.run, settings)
    const { mark: was } = came, isHere = ours.some((l) => l.mark === was)
    if (isHere) this.#marks.typedOver(was)
    const mark = isHere ? undefined : this.#marks.arrives(was)
    return mark === undefined ? makeRun(came.text, settings) : fieldFor(mark, came.text, settings)
  }
}
export const paragraphsWith = (body: Element, paragraphs: readonly Element[]): Element => withChildren(body, [...body.children.filter((c) => !isElement(c) || c.name !== 'a:p'), ...paragraphs])
