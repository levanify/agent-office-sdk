import type { Draft, NotTaken } from '@office/core'
import { fillField, nothingHasKeys, plainMessage, readField, takeKeys, writeField } from '@office/draw/editor'
import type { SheetReader } from '../model/workbook.ts'
import { hiddenFormulaAt, typedIsHidden, wordsOfCell } from './cell-words.ts'
import { choiceOfKeys, keysOfSpot, placeOfKeys, spotOfKeys } from './choice-keys.ts'
import { suggestionsAt, wordsIn, type Suggestion } from './formula-words.ts'
import { holdWords, wordsNow, type HeldWords } from './held-words.ts'
import { stepTo, type Direction } from './moves.ts'
import { namesToType } from './named-cells.ts'
import type { SheetView } from './sheet-view.ts'
import { oneCell, type Spot, type SpotKeys } from './states/choosing.ts'
import type { Question, Sent } from './states/questions.ts'
import { fieldOf, questionShown, type Doing, type SheetEditor } from './states/sheet-editor.ts'
import type { Begin, Typing } from './states/typing.ts'
import { withPercentSign } from './percent-sign.ts'
import { typedEdits, writesMore } from './typed-edits.ts'

interface Suggested {
  readonly start: number
  readonly end: number
  readonly list: readonly Suggestion[]
  readonly index: number
}
interface Held {
  readonly words: HeldWords
  readonly original: HeldWords | undefined
  readonly pointing: SpotKeys | undefined
}
type Typed = Extract<Doing, { readonly kind: 'typing' }>
class Drafted {
  readonly draft: Draft
  readonly was: HeldWords
  #held: Held
  #sent: Sent | undefined
  #followed = false
  constructor(draft: Draft, was: HeldWords, held: Held) {
    this.draft = draft
    this.was = was
    this.#held = held
    draft.typed(held.words.text)
  }
  get held(): Held {
    return this.#held
  }
  get sent(): Sent | undefined {
    return this.#sent
  }
  get followed(): boolean {
    return this.#followed
  }
  readonly follows = (): void => {
    this.#followed = true
  }
  readonly typed = (held: Held): void => {
    this.#held = held
    this.draft.typed(held.words.text)
  }
  readonly leaves = (sent: Sent): void => {
    this.#sent = sent
  }
}
const gone = 'Somebody deleted this cell. Copy the text, and paste it where it belongs now'

export class CellTyping {
  readonly #view: SheetView
  readonly #drafts = new Map<number, Drafted>()
  #element: HTMLTextAreaElement | undefined
  #writing = false
  #composing = false
  #suggested:
    { readonly field: Typing | undefined; readonly by: object; readonly found: Suggested | undefined } | undefined
  #suggest: { readonly text: string; readonly index: number; readonly closed: boolean } = {
    text: '',
    index: 0,
    closed: false,
  }
  constructor(view: SheetView) {
    this.#view = view
  }
  get element(): HTMLTextAreaElement | undefined {
    return this.#element
  }
  readonly field = (element: HTMLTextAreaElement): (() => void) => {
    this.#element = element
    this.#show()
    if (nothingHasKeys()) takeKeys(element)
    return () => {
      this.#element = undefined
    }
  }
  readonly composes = (on: boolean): void => {
    this.#composing = on
  }

  readonly fieldChanged = (): void => {
    if (this.#element === undefined || this.#writing) return
    const view = this.#view,
      now = readField(this.#element),
      { doing } = view.state
    if (doing.kind === 'typing')
      view.send({
        kind: 'type',
        with: { kind: 'change', ...withPercentSign(doing.field.text, now, view.look.style.numberFormat) },
      })
    else if (doing.kind === 'looking' && now.text !== '' && questionShown(view.state) === undefined && view.canEdit) {
      view.send({
        kind: 'begin',
        field: { ...this.#begin(now.text, 'quick', 'cell'), ...withPercentSign('', now, view.look.style.numberFormat) },
      })
    } else this.#show()
  }
  readonly caretMoved = (): void => {
    if (this.#element === undefined || this.#writing || this.#view.state.doing.kind !== 'typing') return
    const { from, to } = readField(this.#element)
    this.#view.send({ kind: 'type', with: { kind: 'caret', from, to } })
  }
  #begin(text: string, way: Begin['way'], place: Begin['place']): Begin {
    const {
      sheet,
      state: {
        choice: { active },
      },
    } = this.#view
    return { sheet: sheet.id, at: active, cell: keysOfSpot(sheet, active), text, original: undefined, way, place }
  }
  readonly typeIn = (text: string | undefined, place: Begin['place'], caret?: number): void => {
    const view = this.#view
    if (!view.canEdit) {
      view.say('You can look at this file, and not change it')
      return
    }
    const { active } = view.state.choice,
      original = wordsOfCell(view.book, view.sheet, active),
      field = text ?? original
    if (text === undefined && hiddenFormulaAt(view.book, view.sheet, active)) return view.say(typedIsHidden)
    view.send({
      kind: 'begin',
      field: {
        ...this.#begin(field, 'full', place),
        original,
        ...(caret === undefined ? {} : { from: caret, to: caret }),
      },
    })
    view.takeKeys()
  }
  readonly resume = (): void => {
    takeKeys(this.#element)
    this.#show()
  }
  #show(): void {
    if (this.#element === undefined) return
    const field = fieldOf(this.#view.state),
      now = readField(this.#element)
    this.#writing = true
    if (field === undefined) {
      if (now.text !== '') fillField(this.#element, { text: '', from: 0, to: 0 })
    } else if (now.text !== field.text || now.from !== field.from || now.to !== field.to) {
      if (now.text === '' || !this.#element.matches(':focus')) fillField(this.#element, field)
      else writeField(this.#element, field)
    }
    this.#writing = false
  }

  get suggestions(): Suggested | undefined {
    const field = fieldOf(this.#view.state),
      known = this.#suggested,
      by = this.#suggest
    if (known?.field === field && known?.by === by) return known.found
    const found =
      field === undefined || field.from !== field.to || (by.closed && by.text === field.text)
        ? undefined
        : suggestionsAt(wordsIn(field.text), field.to, namesToType(this.#view.book, this.#view.sheet.id))
    this.#suggested = {
      field,
      by,
      found:
        found === undefined
          ? undefined
          : { ...found, index: by.text === field?.text ? Math.min(by.index, found.list.length - 1) : 0 },
    }
    return this.#suggested.found
  }
  readonly suggest = (by: number | 'close'): void => {
    const field = fieldOf(this.#view.state),
      now = this.suggestions
    if (field === undefined || now === undefined) return
    this.#suggest =
      by === 'close'
        ? { text: field.text, index: 0, closed: true }
        : { text: field.text, index: (now.index + by + now.list.length) % now.list.length, closed: false }
    this.#view.followers.tell('state')
  }
  readonly accept = (chosen?: Suggestion): void => {
    const now = this.suggestions,
      one = chosen ?? now?.list[now.index]
    if (now === undefined || one === undefined) return
    this.#view.send({
      kind: 'type',
      with: { kind: 'swap', start: now.start, end: now.end, text: one.kind === 'function' ? `${one.text}(` : one.text },
    })
    this.#view.takeKeys()
  }
  readonly finish = (way?: Direction, how: 'here' | 'everywhere' | 'leaving' = 'here'): void => {
    const view = this.#view,
      field = fieldOf(view.state)
    if (field === undefined) return
    const { ground } = view.measured(view.sheetOf(field.sheet)),
      { choice } = view.state
    if (how === 'leaving') view.forgetTab()
    view.send({
      kind: 'finish',
      choice:
        way === undefined
          ? choice
          : how === 'leaving'
            ? oneCell(stepTo(ground, choice.active, way))
            : view.after(ground, choice, way),
      everywhere: how === 'everywhere' ? view.keys : undefined,
    })
    view.revealActive()
  }

  readonly moved = (before: SheetEditor, after: SheetEditor): void => {
    const was = before.doing.kind === 'typing' ? before.doing : undefined,
      now = after.doing.kind === 'typing' ? after.doing : undefined
    if (
      was !== undefined &&
      now?.attempt !== was.attempt &&
      ![...after.sending, ...after.questions].some((one) => 'draft' in one && one.draft === was.attempt)
    )
      this.#end(was.attempt)
    if (now !== undefined && now.attempt !== was?.attempt) this.#draft(now)
    else if (
      now !== undefined &&
      was !== undefined &&
      (now.field.text !== was.field.text || now.field.original !== was.field.original || now.pointing !== was.pointing)
    )
      this.#drafts.get(now.attempt)?.typed(this.#held(now))
    for (const sent of after.sending) if (!before.sending.includes(sent)) this.#deliver(sent)
    this.#show()
  }
  #held({ field: { sheet, text, original }, pointing }: Typed): Held {
    const { book } = this.#view,
      home = this.#view.sheetOf(sheet)
    return {
      words: holdWords(book, home, text),
      original: original === undefined ? undefined : holdWords(book, home, original),
      pointing: pointing === undefined ? undefined : keysOfSpot(this.#view.sheet, pointing),
    }
  }
  #textNow(home: SheetReader, draft: number, text: string): string {
    const held = this.#drafts.get(draft)?.held
    return held === undefined ? text : wordsNow(this.#view.book, home, held.words).text
  }
  readonly now = (
    home: SheetReader,
    { attempt, field, pointing }: Typed,
  ): { readonly field: Typing; readonly pointing: Spot | undefined } | undefined => {
    const at = spotOfKeys(home, field.cell),
      one = this.#drafts.get(attempt),
      { book, sheet } = this.#view
    if (at === undefined || one === undefined) return undefined
    one.follows()
    const { text, at: to } = wordsNow(book, home, one.held.words),
      original = one.held.original === undefined ? undefined : wordsNow(book, home, one.held.original).text
    return {
      field: {
        ...field,
        at,
        text,
        original,
        from: to(field.from),
        to: to(field.to),
        pointed:
          field.pointed === undefined ? undefined : { start: to(field.pointed.start), end: to(field.pointed.end) },
      },
      pointing:
        one.held.pointing === undefined || pointing === undefined ? undefined : spotOfKeys(sheet, one.held.pointing),
    }
  }

  #draft(now: Typed): void {
    const { attempt, field } = now,
      view = this.#view,
      home = view.sheetOf(field.sheet),
      place = placeOfKeys(home, field.cell),
      was = wordsOfCell(view.book, home, field.at)
    if (place === undefined) return
    const refused = (why: NotTaken): void => {
        this.#refused(attempt, one, why)
      },
      finish = (): void => {
        const { doing } = view.state
        if (!this.#composing && doing.kind === 'typing' && doing.attempt === attempt) this.finish()
      }
    const one = new Drafted(
      view.host.begin({ place, was, finish, refused }),
      holdWords(view.book, home, was),
      this.#held(now),
    )
    this.#drafts.set(attempt, one)
  }
  #refused(attempt: number, one: Drafted, { reason, message, by }: NotTaken): void {
    const view = this.#view,
      { doing, questions } = view.state,
      says = by === undefined ? plainMessage(message) : `${by.name} is typing in this cell`
    if (doing.kind === 'typing' && doing.attempt === attempt) {
      view.send({ kind: 'taken', attempt, message: says })
      if (view.state.questions === questions) view.say(says)
      return
    }
    if (one.sent === undefined || questions.some((q) => 'draft' in q && q.draft === attempt)) return
    const { sheet, cell, text } = one.sent
    this.#drafts.set(attempt, one)
    view.send({
      kind: 'ask',
      question: {
        kind: 'notSaved',
        sheet,
        cell,
        text,
        draft: attempt,
        why: by !== undefined ? 'locked' : reason === 'changed_since' ? 'changed' : 'refused',
        message: says,
      },
    })
  }
  #end(attempt: number): void {
    this.#drafts.get(attempt)?.draft.cancel()
    this.#drafts.delete(attempt)
  }
  #deliver(sent: Sent): void {
    const view = this.#view,
      home = view.sheetOf(sent.sheet),
      one = this.#drafts.get(sent.draft),
      made = typedEdits(view.book, home, sent)
    if (
      one?.followed === true &&
      !writesMore(home, sent) &&
      wordsNow(view.book, home, one.was).text === wordsOfCell(view.book, home, sent.at)
    )
      one.draft.fitted()
    if ('confirm' in made) {
      view.send({ kind: 'saved', id: sent.id })
      view.send({ kind: 'ask', question: { kind: 'doubt', sent, says: made.says, message: made.confirm } })
      return
    }
    const message = 'message' in made ? made.message : view.request(made.edits, made.says, { draft: one?.draft })
    if (message !== undefined) {
      const { sheet, cell, text, draft } = sent
      view.send({ kind: 'saved', id: sent.id })
      view.send({
        kind: 'ask',
        question: { kind: 'notSaved', sheet, cell, text, draft, why: 'refused', message: plainMessage(message) },
      })
      return
    }
    one?.leaves(sent)
    this.#drafts.delete(sent.draft)
    view.send({ kind: 'saved', id: sent.id })
    if ('notice' in made) view.say(made.notice)
    else if (sent.everywhere !== undefined && writesMore(home, sent))
      view.mentionRules(view.sheetOf(sent.sheet), choiceOfKeys(home, sent.everywhere))
  }
  readonly keep = ({ id, sent }: Extract<Question, { readonly kind: 'doubt' }>): void => {
    const view = this.#view,
      { sheet, cell, text, draft } = sent,
      home = view.book.sheets.find((s) => s.id === sheet),
      at = home === undefined ? undefined : spotOfKeys(home, cell)
    view.send({ kind: 'answered', id })
    if (at === undefined)
      view.send({
        kind: 'ask',
        question: { kind: 'notSaved', sheet, cell, text, draft, why: 'deleted', message: gone },
      })
    else this.#deliver({ ...sent, at, text: home === undefined ? text : this.#textNow(home, draft, text), sure: true })
  }
  readonly again = ({
    id,
    sheet,
    cell,
    text: typed,
    draft,
  }: Extract<Question, { readonly kind: 'notSaved' }>): void => {
    const home = this.#view.book.sheets.find((s) => s.id === sheet),
      at = home === undefined ? undefined : spotOfKeys(home, cell),
      text = home === undefined ? typed : this.#textNow(home, draft, typed)
    if (at !== undefined) this.#end(draft)
    this.#view.send({ kind: 'typeAgain', id, at, text, message: gone })
  }
  readonly leave = (question: Extract<Question, { readonly kind: 'notSaved' | 'doubt' }>): void => {
    this.#end(question.kind === 'doubt' ? question.sent.draft : question.draft)
    this.#view.send({ kind: 'answered', id: question.id })
  }
}
