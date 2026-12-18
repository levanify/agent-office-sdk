import { Lifetime, fillField, fits, readField, shifted, withDraft, type Slice, type Stop } from '@office/draw/editor'
import { notesOf } from '../model/notes.ts'
import type { DeckView } from './deck-view.ts'
import { setNotes } from './raw-edits.ts'
import { TypedDraft } from './typed-draft.ts'

interface Open { readonly was: string; readonly draft: TypedDraft; readonly began: number; readonly met: boolean }
interface Put extends Slice { readonly text: string }
const pause = 700, longest = 2_500, shown = (notes: string): string => notes.replace(/\v/g, '\n')
function putInto(was: string, now: string): Put {
  const least = Math.min(was.length, now.length)
  let same = 0, tail = 0
  while (same < least && was[same] === now[same]) same++
  while (tail < least - same && was.at(-1 - tail) === now.at(-1 - tail)) tail++
  return { from: same, to: was.length - tail, text: now.slice(same, now.length - tail) }
}
export class NotesWriting {
  readonly #view: DeckView
  readonly #slide: string
  #life = new Lifetime()
  #field: HTMLTextAreaElement | undefined
  #open: Open | undefined
  #composing = false
  #stopPause: Stop = () => undefined
  constructor(view: DeckView, slide: string) { this.#view = view; this.#slide = slide }
  get #at(): string { return `${this.#slide}/notes` }
  get #saved(): string | undefined { const { deck } = this.#view, entry = deck.slides.find((s) => s.id === this.#slide); return entry === undefined ? undefined : notesOf(deck, entry.path) }
  get #text(): string { return this.#field === undefined ? '' : readField(this.#field).text }
  readonly field = (element: HTMLTextAreaElement): (() => void) => {
    const life = this.#life = new Lifetime()
    this.#field = element
    this.#show(this.#saved ?? '')
    life.follow(this.#view.host.subscribe, this.#fileChanged)
    return () => { this.#composing = false; this.settle(); life.close(); this.#field = undefined }
  }
  readonly typed = (): void => {
    const saved = this.#saved
    if (saved === undefined) return
    if (this.#open === undefined) {
      const { held, me } = this.#view.host.view(), by = held.get(this.#at)
      if (by !== undefined && by.connection !== me?.connection) { this.#show(saved); this.#view.say(`${by.name} is typing here`); return }
      const draft: TypedDraft = new TypedDraft(this.#view, { at: this.#at, was: shown(saved), finish: this.settle, refused: (typed, why) => { this.#drop(draft); this.#view.notTaken(typed, why) } })
      this.#open = { was: saved, began: performance.now(), draft, met: false }
    }
    const { was, draft, began } = this.#open
    draft.become(this.#text, putInto(shown(was), this.#text).text)
    this.#stopPause()
    if (!this.#composing) this.#stopPause = this.#life.after(Math.max(0, Math.min(pause, longest - performance.now() + began)), this.settle)
  }
  readonly composes = (on: boolean): void => { this.#composing = on; if (!on && this.#open !== undefined) { this.typed(); this.#fileChanged() } }
  readonly settle = (): void => {
    const open = this.#open
    if (open === undefined || this.#composing) return
    this.#stopPause()
    this.#open = undefined
    const put = putInto(shown(open.was), this.#text), { typed } = open.draft
    if (put.from === put.to && put.text === '') { open.draft.cancel(); return }
    if (!this.#view.edit([setNotes(this.#slide, withDraft(open.was, put))], 'Notes', typed)) this.#show(this.#saved ?? '')
  }
  #show(notes: string): void {
    const field = this.#field, next = shown(notes)
    if (field === undefined) return
    const now = readField(field)
    if (now.text !== next) fillField(field, { text: next, from: shifted(now.text, next, now.from), to: shifted(now.text, next, now.to) })
  }
  readonly #fileChanged = (): void => {
    const open = this.#open, saved = this.#saved
    if (this.#composing && saved !== undefined) return
    if (open === undefined) { this.#show(saved ?? ''); return }
    if (saved === open.was) return
    if (saved === undefined) { this.#drop(open.draft); this.#view.notTaken(open.draft.typed, { reason: 'deleted', message: 'Somebody deleted the slide whose notes you were typing', by: undefined }); return }
    const put = putInto(shown(open.was), this.#text), from = shifted(open.was, saved, put.from)
    const met = open.met || !fits(open.was, saved, put)
    if (!met) open.draft.fitted()
    this.#open = { ...open, was: saved, met }
    this.#show(withDraft(saved, { from, to: Math.max(from, shifted(open.was, saved, put.to)), text: put.text }))
  }
  #drop(draft: TypedDraft): void {
    if (this.#open?.draft !== draft) return
    this.#stopPause()
    this.#open = undefined
    this.#show(this.#saved ?? '')
  }
}
