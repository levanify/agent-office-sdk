import type { Draft, NotTaken, RawEdit } from '@office/core'
import {
  followed,
  overLinkAsks,
  overLinkSays,
  plainMessage,
  remember,
  stillThere,
  type OverLink,
  type Remembered,
  type Spot,
  type Stretch,
  type TypedWords,
} from '@office/draw/editor'
import { readBlockId } from '../model/ids.ts'
import type { DocView } from './doc-view.ts'
import { linkTouched } from './linked-words.ts'
import type { Ask } from './states/questions.ts'
import { textIn } from './stretch-edits.ts'

interface Words {
  readonly text: string
  readonly says: string
  readonly home: Remembered
  readonly over: ReturnType<typeof stillThere>
}
export interface Sending {
  readonly over: Stretch
  readonly text: string
  readonly typed: TypedWords
  readonly says: string
  readonly edits: readonly RawEdit[]
}

class Open {
  readonly draft: Draft
  readonly home: Remembered
  #sent: Words | undefined
  constructor(draft: Draft, home: Remembered) {
    this.draft = draft
    this.home = home
  }
  get sent(): Words | undefined {
    return this.#sent
  }
  readonly sends = (words: Words): Words => (this.#sent = words)
}

export class DocDrafts {
  readonly #view: DocView
  #typing: Open | undefined
  readonly #asked = new Map<number, Open>()
  #overLink: OverLink | undefined
  #linkMayGo = false
  constructor(view: DocView) {
    this.#view = view
  }
  get overLink(): OverLink | undefined {
    return this.#overLink
  }

  readonly begins = (block: string): void => {
    this.#typing = this.#open({ block, at: 0 })
    this.#linkMayGo = false
  }
  readonly typeOverLink = (): void => {
    this.#overLink = undefined
    this.#linkMayGo = true
    this.#view.writing.writer.settle()
  }
  readonly keepLink = (): void => {
    this.#view.writing.writer.drop()
  }
  readonly typed = (): void => {
    const { writer } = this.#view.writing,
      { draft, composed, over } = writer
    if (draft !== undefined && this.#typing !== undefined && !this.#linkMayGo)
      this.#overLink ??= this.#linkAt({
        from: { block: draft.block, at: draft.from },
        to: { block: draft.block, at: draft.to },
      })
    if (draft !== undefined) this.#typing?.draft.typed(writer.text.textOf(draft.block) ?? '')
    else if (composed !== '') this.#typing?.draft.typed(this.#after(over, composed))
  }
  readonly fitted = (): void => {
    this.#typing?.draft.fitted()
  }
  readonly ends = (): void => {
    this.#stop()?.draft.cancel()
  }
  readonly lost = (text: string): void => {
    const one = this.#stop()
    if (one === undefined) return
    one.sends({ text, says: 'Type', home: one.home, over: () => undefined })
    this.#ask(one, {
      kind: 'notSaved',
      text,
      why: 'deleted',
      message: 'Somebody deleted the paragraph that you were typing in',
    })
  }
  readonly send = ({ over, text, typed: whole, says, edits }: Sending): boolean => {
    const typed = this.#stop(),
      one = typed ?? this.#open(over.from),
      now = this.#view.writing.text(),
      mayGo = typed !== undefined && this.#linkMayGo
    one.sends({
      text: whole.text,
      says,
      home: remember(now, whole.over.from),
      over: this.#replaced(typed !== undefined, whole.over),
    })
    one.draft.typed(this.#after(over, text))
    return this.#sent(
      one,
      mayGo ? edits.map((e) => (e.edit === 'setText' ? { ...e, linksMayGo: true } : e)) : edits,
      says,
      this.#linkAt(over),
    )
  }
  readonly leave = (id: number): void => {
    this.#asked.get(id)?.draft.cancel()
    this.#asked.delete(id)
  }
  readonly agree = (id: number, edits: readonly RawEdit[], says: string): void => {
    const one = this.#asked.get(id)
    this.#asked.delete(id)
    if (one === undefined) this.#view.edit(edits, says)
    else this.#sent(one, edits, says)
  }
  readonly again = (id: number): void => {
    const words = this.#asked.get(id)?.sent,
      { writer, text: textNow } = this.#view.writing,
      now = textNow()
    this.leave(id)
    if (words === undefined) return
    const over = words.over(now),
      spot = followed(now, words.home),
      isGone = now.textOf(words.home.spot.block) === undefined
    if (over === undefined) writer.choose(spot)
    else writer.choose(over.from, over.to)
    writer.write(!isGone ? words.text : spot.at === 0 ? `${words.text}\n` : `\n${words.text}`)
  }

  #replaced(isTyped: boolean, over: Stretch): Words['over'] {
    const { writer, text } = this.#view.writing
    return isTyped && writer.clashes ? () => undefined : stillThere(text(), over)
  }
  #stop(): Open | undefined {
    const one = this.#typing
    this.#typing = undefined
    this.#overLink = undefined
    return one
  }
  #linkAt({ from, to }: Stretch): OverLink | undefined {
    const { doc, links } = this.#view,
      length = from.block === to.block ? to.at : textIn(doc, from.block).length,
      touched =
        linkTouched(doc, from.block, from.at, length) ??
        (from.block === to.block ? undefined : linkTouched(doc, to.block, 0, to.at))
    return touched === undefined
      ? undefined
      : { address: touched.address, file: links.all.find((l) => l.id === touched.id)?.file }
  }
  #after({ from, to }: Stretch, text: string): string {
    const { doc } = this.#view
    return (
      textIn(doc, from.block).slice(0, from.at) +
      text +
      (from.block === to.block ? textIn(doc, to.block).slice(to.at) : '')
    )
  }
  #open(spot: Spot): Open {
    const { doc, host, writing } = this.#view,
      id = readBlockId(spot.block)
    if (id === undefined) throw new Error('Words stand in a paragraph')
    const refused = (why: NotTaken): void => {
      this.#refused(one, why)
    }
    const one: Open = new Open(
      host.begin({ place: doc.placeOf(id), was: textIn(doc, spot.block), finish: writing.writer.settle, refused }),
      remember(writing.text(), spot),
    )
    return one
  }
  #sent(one: Open, edits: readonly RawEdit[], says: string, link?: OverLink): boolean {
    this.#view.changes()
    const refusal = one.draft.send(edits, says)?.refusal
    if (refusal === undefined) return true
    const { refused: reason, message } = refusal
    const allows = /"(\w+)": true/.exec(message)?.[1]
    if (allows === undefined || edits.some((e) => e[allows] === true))
      this.#notSaved(one, says, { reason, message: plainMessage(message), by: undefined })
    else
      this.#ask(one, {
        kind: 'confirm',
        says,
        ...(link === undefined
          ? { title: `${says}?`, yes: 'Do it anyway', no: 'Cancel', message: plainMessage(message) }
          : { ...overLinkAsks, message: overLinkSays(link) }),
        edits: edits.map((e) => ({ ...e, [allows]: true })),
      })
    return false
  }
  #refused(one: Open, why: NotTaken): void {
    if (one.sent === undefined && this.#typing !== one) return
    const { says } = one.sent ?? this.#stopped(one)
    this.#notSaved(one, says, {
      ...why,
      message:
        why.by === undefined
          ? plainMessage(why.message)
          : `${why.by.name} is typing in this paragraph. Wait until they are done`,
    })
  }
  #stopped(one: Open): Words {
    const { writer, text } = this.#view.writing,
      { draft, composed, over } = writer,
      stretch =
        draft === undefined
          ? over
          : { from: { block: draft.block, at: draft.from }, to: { block: draft.block, at: draft.to } }
    const words = one.sends({
      text: draft?.text ?? composed,
      says: 'Type',
      home: remember(text(), stretch.from),
      over: this.#replaced(true, stretch),
    })
    this.#stop()
    writer.drop()
    return words
  }
  #notSaved(one: Open, says: string, { reason, message, by }: NotTaken): void {
    const text = one.sent?.text ?? ''
    if (text.trim() !== '') {
      this.#ask(one, {
        kind: 'notSaved',
        text,
        why: by !== undefined ? 'locked' : reason === 'invalid' ? 'never' : 'refused',
        message,
      })
      return
    }
    one.draft.cancel()
    if (by === undefined) this.#view.send({ kind: 'ask', question: { kind: 'refused', says, message } })
    else this.#view.say(message)
  }
  #ask(one: Open, question: Ask): void {
    this.#view.send({ kind: 'ask', question })
    this.#asked.set(this.#view.state.made, one)
  }
}
