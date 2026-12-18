import type { Draft, NotTaken, RawEdit } from '@office/core'
import { followed, plainMessage, remember, stillThere, type Remembered, type Spot, type Stretch } from '@office/draw/editor'
import { readBlockId } from '../model/ids.ts'
import type { DocView } from './doc-view.ts'
import type { Ask } from './states/questions.ts'
import { textIn } from './stretch-edits.ts'

interface Words { readonly text: string; readonly says: string; readonly home: Remembered; readonly over: ReturnType<typeof stillThere> }
interface Open { readonly draft: Draft; readonly home: Remembered; sent: Words | undefined }
export interface Sending { readonly over: Stretch; readonly text: string; readonly says: string; readonly edits: readonly RawEdit[] }

export class DocDrafts {
  readonly #view: DocView
  #typing: Open | undefined
  readonly #asked = new Map<number, Open>()
  constructor(view: DocView) { this.#view = view }

  readonly begins = (block: string): void => { this.#typing = this.#open({ block, at: 0 }) }
  readonly typed = (): void => {
    const { writer } = this.#view.writing, { draft, composed, over } = writer
    if (draft !== undefined) this.#typing?.draft.typed(writer.text.textOf(draft.block) ?? ''); else if (composed !== '') this.#typing?.draft.typed(this.#after(over, composed))
  }
  readonly fitted = (): void => { this.#typing?.draft.fitted() }
  readonly ends = (): void => { const one = this.#typing; this.#typing = undefined; one?.draft.cancel() }
  readonly lost = (text: string): void => {
    const one = this.#typing
    this.#typing = undefined
    if (one === undefined) return
    one.sent = { text, says: 'Type', home: one.home, over: () => undefined }
    this.#ask(one, { kind: 'notSaved', text, why: 'deleted', message: 'Somebody deleted the paragraph that you were typing in' })
  }
  readonly send = ({ over, text, says, edits }: Sending): boolean => {
    const one = this.#typing ?? this.#open(over.from), now = this.#view.writing.text()
    this.#typing = undefined
    one.sent = { text, says, home: remember(now, over.from), over: stillThere(now, over) }
    one.draft.typed(this.#after(over, text))
    return this.#sent(one, edits, says)
  }
  readonly leave = (id: number): void => { this.#asked.get(id)?.draft.cancel(); this.#asked.delete(id) }
  readonly agree = (id: number, edits: readonly RawEdit[], says: string): void => {
    const one = this.#asked.get(id)
    this.#asked.delete(id)
    if (one === undefined) this.#view.edit(edits, says); else this.#sent(one, edits, says)
  }
  readonly again = (id: number): void => {
    const words = this.#asked.get(id)?.sent, { writer, text: textNow } = this.#view.writing, now = textNow()
    this.leave(id)
    if (words === undefined) return
    const over = words.over(now), spot = followed(now, words.home), isGone = now.textOf(words.home.spot.block) === undefined
    if (over === undefined) writer.choose(spot); else writer.choose(over.from, over.to)
    writer.write(!isGone ? words.text : spot.at === 0 ? `${words.text}\n` : `\n${words.text}`)
  }

  #after({ from, to }: Stretch, text: string): string {
    const { doc } = this.#view
    return textIn(doc, from.block).slice(0, from.at) + text + (from.block === to.block ? textIn(doc, to.block).slice(to.at) : '')
  }
  #open(spot: Spot): Open {
    const { doc, host, writing } = this.#view, id = readBlockId(spot.block)
    if (id === undefined) throw new Error('Words stand in a paragraph')
    const refused = (why: NotTaken): void => { this.#refused(one, why) }
    const one: Open = { draft: host.begin({ place: doc.placeOf(id), was: textIn(doc, spot.block), finish: writing.writer.settle, refused }), home: remember(writing.text(), spot), sent: undefined }
    return one
  }
  #sent(one: Open, edits: readonly RawEdit[], says: string): boolean {
    this.#view.changes()
    const message = one.draft.send(edits, says)?.refusal.message
    if (message === undefined) return true
    const allows = /"(\w+)": true/.exec(message)?.[1]
    if (allows === undefined || edits.some((e) => e[allows] === true)) this.#notSaved(one, says, { reason: 'refused', message: plainMessage(message), by: undefined })
    else this.#ask(one, { kind: 'confirm', says, yes: 'Do it anyway', message: plainMessage(message), edits: edits.map((e) => ({ ...e, [allows]: true })) })
    return false
  }
  #refused(one: Open, why: NotTaken): void {
    const { writer, text } = this.#view.writing, { draft, composed, over } = writer, isLocked = why.by !== undefined
    if (one.sent === undefined) {
      if (this.#typing !== one) return
      this.#typing = undefined
      const block = draft?.block ?? over.from.block, stretch = draft === undefined ? over : { from: { block, at: draft.from }, to: { block, at: draft.to } }
      one.sent = { text: draft?.text ?? composed, says: 'Type', home: remember(text(), stretch.from), over: stillThere(text(), stretch) }
      writer.drop()
    }
    this.#notSaved(one, one.sent.says, { ...why, message: isLocked ? `${why.by.name} is typing in this paragraph. Wait until they are done` : plainMessage(why.message) })
  }
  #notSaved(one: Open, says: string, { message, by }: NotTaken): void {
    const text = one.sent?.text ?? ''
    if (text.trim() !== '') { this.#ask(one, { kind: 'notSaved', text, why: by === undefined ? 'refused' : 'locked', message }); return }
    one.draft.cancel()
    if (by === undefined) this.#view.send({ kind: 'ask', question: { kind: 'refused', says, message } }); else this.#view.say(message)
  }
  #ask(one: Open, question: Ask): void { this.#view.send({ kind: 'ask', question }); this.#asked.set(this.#view.state.made, one) }
}
