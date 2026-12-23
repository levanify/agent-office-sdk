import type { Frame } from '../../model/drawing.ts'
import type { Clip } from '../hooks/clipboard.ts'
import { Lifetime, type Stop } from '../hooks/lifetime.ts'
import { isApple } from '../hooks/place.ts'
import { fillField, readField, takeKeys, type FieldText } from '../hooks/text-field.ts'
import { Followers } from '../hooks/use-part.ts'
import {
  nothingChosen,
  samePlace,
  savedOffset,
  withDraft,
  writing,
  type Draft,
  type Spot,
  type Stretch,
  type Writing,
  type WritingEvent,
} from '../states/writing.ts'
import { fieldChange } from './field-change.ts'
import { fits, followed, remember, shifted, stillThere, type Remembered } from './following.ts'
import { goFrom, stepFrom, type Going, type WordStop } from './going.ts'
import { meaningOf, type Erasing, type KeyPress } from './keys.ts'
import { wholeLetter, withoutLastMark } from './steps.ts'
import { covered, uncovered, type Words } from './covered-words.ts'
import { stretchOf, textBetween, type Point, type WrittenText } from './written-text.ts'

export interface TypedWords {
  readonly over: Stretch
  readonly text: string
}
export interface WritingHost {
  readonly text: () => WrittenText
  readonly mayWrite: () => boolean
  readonly pointOf: (at: { readonly clientX: number; readonly clientY: number }) => Point | undefined
  readonly onScreen: (page: number, frame: Frame) => Frame | undefined
  readonly scroller: () => HTMLElement | undefined
  readonly reveal: (spot: Spot) => void
  readonly begins: (block: string) => void
  readonly ends: () => void
  readonly fitted: () => void
  readonly waits: () => boolean
  readonly write: (over: Stretch, text: string, typed: TypedWords) => Spot | undefined
  readonly enter: (over: Stretch) => Spot | undefined
  readonly tab: (back: boolean) => boolean
  readonly erase: (what: Erasing) => boolean
  readonly lostIn: (block: string) => readonly Words[]
  readonly copied: (over: Stretch, text: string) => Clip
  readonly paste: (clip: Clip, files: readonly File[]) => void
  readonly undo: () => void
  readonly redo: () => void
  readonly lost: (text: string) => void
  readonly changed: () => void
}
const pause = 700,
  longest = 2_500,
  mostInField = 20_000

export interface Taken {
  readonly clip: Clip
  readonly erase: () => boolean
}

export class Writer {
  readonly host: WritingHost
  readonly followers = new Followers()
  #state: Writing
  #lifetime = new Lifetime()
  #field: HTMLTextAreaElement | undefined
  #shown: FieldText = { text: '', from: 0, to: 0 }
  #composing = false
  #over: Pick<Writing, 'anchor' | 'head'> | undefined
  #composed = ''
  #clashes = false
  #focused = false
  #mark: Frame | undefined
  #began = 0
  #stopPause: Stop = () => undefined
  #known: { readonly anchor: Remembered; readonly head: Remembered } | undefined
  #offering: WrittenText | undefined
  constructor(host: WritingHost, at: Spot) {
    this.host = host
    this.#state = writing.start(at)
  }
  get state(): Writing {
    return this.#state
  }
  get draft(): Draft | undefined {
    return this.#state.draft
  }
  get focused(): boolean {
    return this.#focused
  }
  get clashes(): boolean {
    return this.#clashes
  }
  get composed(): string {
    return this.#composed
  }
  get mark(): Frame | undefined {
    return this.#mark
  }
  get over(): Stretch {
    return stretchOf(this.text, this.#state)
  }
  get nothingChosen(): boolean {
    return nothingChosen(this.#state)
  }
  get words(): string {
    const { from, to } = this.over
    return textBetween(this.text, from, to)
  }
  get text(): WrittenText {
    const from = this.host.text(),
      { draft } = this.#state
    if (draft === undefined) return from
    if (this.#offering !== undefined && this.#offeredFor?.from === from && this.#offeredFor.draft === draft)
      return this.#offering
    this.#offeredFor = { from, draft }
    return (this.#offering = {
      ...from,
      textOf: (block) => {
        const saved = from.textOf(block)
        return saved === undefined || block !== draft.block ? saved : withDraft(saved, draft)
      },
    })
  }
  #offeredFor: { readonly from: WrittenText; readonly draft: Draft } | undefined

  readonly begin = (lifetime: Lifetime): void => {
    this.#lifetime = lifetime
    lifetime.until(() => {
      this.settle()
    })
  }
  readonly field = (element: HTMLTextAreaElement): (() => void) => {
    this.#field = element
    const own = new Lifetime()
    own.listen<HTMLElementEventMap, 'focus'>(element, 'focus', () => {
      this.#focusChanged(true)
    })
    own.listen<HTMLElementEventMap, 'blur'>(element, 'blur', () => {
      this.#focusChanged(false)
    })
    own.listen<HTMLElementEventMap, 'beforeinput'>(element, 'beforeinput', (event) => {
      if (event.inputType !== 'historyUndo' && event.inputType !== 'historyRedo') return
      event.preventDefault()
      if (event.inputType === 'historyUndo') this.#turnBack()
      else this.#turnForward()
    })
    this.#writeField()
    return () => {
      own.close()
      this.#field = undefined
    }
  }
  readonly takeKeys = (): void => {
    takeKeys(this.#field)
  }
  readonly #focusChanged = (on: boolean): void => {
    if (!on) {
      this.composeEnded()
      this.settle()
    }
    this.#focused = on
    if (on && this.#field !== undefined) fillField(this.#field, this.#shown)
    this.followers.tell('state')
    this.host.changed()
  }
  readonly send = (event: WritingEvent): void => {
    const before = this.#state,
      after = writing.step(before, event)
    if (after === before) return
    this.#state = after
    this.#remember()
    this.#writeField()
    if (after.draft !== undefined && after.draft !== before.draft)
      this.#drafted(before.draft === undefined, after.draft)
    this.followers.tell('state')
    this.host.changed()
  }
  #remember(): void {
    const text = this.host.text(),
      { anchor, head, draft } = this.#state,
      saved = (spot: Spot): Spot => ({ ...spot, at: savedOffset(draft, spot.block, spot.at) })
    this.#known = { anchor: remember(text, saved(anchor)), head: remember(text, saved(head)) }
  }
  #drafted(first: boolean, draft: Draft): void {
    if (first) {
      this.#clashes = false
      this.#began = performance.now()
      this.host.begins(draft.block)
    }
    this.#stopPause()
    if (!this.#composing && this.#state.draft === draft)
      this.#stopPause = this.#lifetime.after(
        Math.max(0, Math.min(pause, longest - performance.now() + this.#began)),
        () => {
          if (!this.host.waits()) this.settle()
        },
      )
  }

  #write(over: Stretch, text: string): Spot | undefined {
    return this.host.write(over, text, { over, text })
  }
  readonly settle = (): void => {
    const { draft } = this.#state
    this.#stopPause()
    if (draft === undefined || this.#composing) return
    const saved = this.host.text().textOf(draft.block) ?? '',
      old = saved.slice(draft.from, draft.to)
    this.#state = writing.step(this.#state, { kind: 'written' })
    if (old === draft.text) {
      this.#after()
      this.host.ends()
      return
    }
    const least = Math.min(old.length, draft.text.length)
    let same = 0,
      tail = 0
    while (same < least && old.charCodeAt(same) === draft.text.charCodeAt(same)) same++
    while (
      tail < least - same &&
      old.charCodeAt(old.length - 1 - tail) === draft.text.charCodeAt(draft.text.length - 1 - tail)
    )
      tail++
    same = Math.min(same, wholeLetter(old, same), wholeLetter(draft.text, same))
    while (tail > 0 && [old, draft.text].some((text) => wholeLetter(text, text.length - tail) !== text.length - tail))
      tail--
    const at = (offset: number): Spot => ({ block: draft.block, at: offset }),
      { anchor, head } = this.#state
    this.#known = undefined
    const done = this.host.write(
      { from: at(draft.from + same), to: at(draft.to - tail) },
      draft.text.slice(same, draft.text.length - tail),
      { over: { from: at(draft.from), to: at(draft.to) }, text: draft.text },
    )
    this.#state = writing.step(this.#state, {
      kind: 'moved',
      ...(done === undefined ? { anchor: at(draft.from), head: at(draft.from) } : { anchor, head }),
    })
    this.#after()
    this.host.ends()
  }
  #after(): void {
    this.#remember()
    this.#writeField()
    this.followers.tell('state')
    this.host.changed()
  }
  readonly drop = (): Draft | undefined => {
    const { draft } = this.#state
    this.#stopPause()
    this.#composing = false
    this.#over = undefined
    if (this.#composed !== '') {
      this.#composed = ''
      this.#after()
      this.host.ends()
    }
    this.send({ kind: 'dropped' })
    if (draft !== undefined) this.host.ends()
    return draft
  }
  readonly fileChanged = (): void => {
    const known = this.#known
    if (known === undefined) return
    const text = this.host.text(),
      { draft } = this.#state
    if (draft !== undefined) {
      const now = text.textOf(draft.block),
        was = known.head.text
      if (now === undefined) {
        this.host.lost(draft.text)
        this.drop()
        return
      }
      if (now !== was) {
        const from = shifted(was, now, draft.from)
        this.#clashes ||= !fits(was, now, draft)
        this.send({ kind: 'rebased', from, to: Math.max(from, shifted(was, now, draft.to)) })
      }
      if (!this.#clashes) this.host.fitted()
      return
    }
    const anchor = followed(text, known.anchor),
      head = samePlace(known.anchor.spot, known.head.spot) ? anchor : followed(text, known.head)
    if (samePlace(anchor, this.#state.anchor) && samePlace(head, this.#state.head)) {
      this.#remember()
      this.#writeField()
      return
    }
    this.send({ kind: 'moved', anchor, head })
  }
  readonly drawn = (): void => {
    const { head } = this.#state,
      caret = this.host.text().caretOf(head),
      next =
        caret === undefined
          ? undefined
          : this.host.onScreen(caret.page, { x: caret.x, y: caret.y, width: 0, height: caret.height }),
      now = this.#mark
    if (next?.x !== now?.x || next?.y !== now?.y || next?.height !== now?.height) this.#mark = next
    this.followers.tell('frame')
  }
  readonly choose = (anchor: Spot, head: Spot = anchor, column?: number): void => {
    if (this.#composing) return
    this.settle()
    const whole = (spot: Spot): Spot => {
      const text = this.text.textOf(spot.block) ?? '',
        at = wholeLetter(text, spot.at)
      return at === spot.at ? spot : { block: spot.block, at }
    }
    this.send({ kind: 'choose', anchor: whole(anchor), head: whole(head), column })
  }
  readonly go = (going: Going, more: boolean): void => {
    this.settle()
    const gone = goFrom(this.text, this.#state, going, more, this.#wordStop)
    this.choose(more ? this.#state.anchor : gone.to, gone.to, gone.column)
    this.host.reveal(this.#state.head)
  }
  readonly chooseAll = (): void => {
    this.settle()
    const { first, last } = this.text.ends(this.#state.head.block)
    this.choose({ block: first, at: 0 }, { block: last, at: (this.text.textOf(last) ?? '').length })
  }
  get #wordStop(): WordStop {
    return isApple() ? 'end' : 'start'
  }
  #writeField(): void {
    if (this.#field === undefined || this.#composing) return
    const { text } = this,
      { anchor, head } = this.#state,
      { from, to } = stretchOf(text, this.#state)
    const next =
        anchor.block === head.block
          ? { text: text.textOf(head.block) ?? '', from: from.at, to: to.at }
          : textBetween(text, from, to).slice(0, mostInField),
      want = typeof next === 'string' ? { text: next, from: 0, to: next.length } : next,
      now = readField(this.#field)
    this.#shown = want
    if (now.text !== want.text || now.from !== want.from || now.to !== want.to) fillField(this.#field, want)
  }
  readonly composeBegan = (): void => {
    if (!this.host.mayWrite()) return
    this.#composing = true
    this.#over = this.nothingChosen ? undefined : { anchor: this.#state.anchor, head: this.#state.head }
  }
  readonly composeEnded = (): void => {
    if (!this.#composing) return
    const over = this.#over,
      goesAcross = over !== undefined && over.anchor.block !== over.head.block
    this.#composing = false
    this.#over = undefined
    this.#composed = ''
    if (goesAcross && this.#field !== undefined && fieldChange(this.#shown, readField(this.#field))?.text === '') {
      this.#after()
      this.host.ends()
      return
    }
    this.#read(false)
    const { draft } = this.#state
    if (over !== undefined && draft?.text === '') {
      const from = { block: draft.block, at: draft.from },
        to = { block: draft.block, at: draft.to },
        isBack = over.head.at < over.anchor.at
      this.drop()
      this.choose(isBack ? to : from, isBack ? from : to)
      return
    }
    if (draft?.composing !== undefined)
      this.send({
        kind: 'type',
        typed: {
          block: draft.block,
          from: this.#state.head.at,
          to: this.#state.head.at,
          shown: this.text.textOf(draft.block) ?? '',
          text: '',
          caret: this.#state.head.at,
          composing: undefined,
        },
      })
    this.#writeField()
  }
  readonly fieldChanged = (): void => {
    this.#read(this.#composing)
  }
  #read(composing: boolean): void {
    if (this.#field === undefined) return
    if (!this.host.mayWrite()) {
      this.#writeField()
      return
    }
    const after = readField(this.#field),
      change = fieldChange(this.#shown, after),
      { anchor, head } = this.#state
    if (change === undefined) {
      if (composing && (after.from !== this.#shown.from || after.to !== this.#shown.to)) this.#shown = after
      return
    }
    const { from, to, text } = change
    if (anchor.block !== head.block) {
      if (composing) this.#composeAcross(text)
      else this.write(text)
      return
    }
    this.#shown = after
    if (/[\n\r]/.test(text)) {
      this.#composing = false
      this.#writeField()
      this.write(text)
      return
    }
    const { block } = head,
      shown = this.text.textOf(block) ?? '',
      start = composing ? Math.min(from, this.#state.draft?.composing?.from ?? from) : from
    this.send({
      kind: 'type',
      typed: {
        block,
        shown,
        from,
        to,
        text,
        caret: after.to,
        composing: composing ? { from: start, to: Math.max(from + text.length, after.to) } : undefined,
      },
    })
    this.host.reveal(this.#state.head)
  }
  #composeAcross(text: string): void {
    if (this.#composed === '' && text !== '') this.host.begins(this.over.from.block)
    this.#composed = text
    this.host.reveal(this.#state.head)
    this.followers.tell('state')
    this.host.changed()
  }
  readonly selected = (): void => {
    if (this.#field === undefined || this.#composing) return
    const now = readField(this.#field),
      { anchor, head } = this.#state
    if (
      now.text !== this.#shown.text ||
      anchor.block !== head.block ||
      (now.from === this.#shown.from && now.to === this.#shown.to)
    )
      return
    this.choose({ block: head.block, at: now.from }, { block: head.block, at: now.to })
  }
  readonly write = (text: string): void => {
    this.settle()
    if (!this.host.mayWrite()) return
    this.#place(this.#write(this.over, text))
  }
  #place(spot: Spot | undefined): void {
    if (spot === undefined) {
      this.#writeField()
      return
    }
    this.choose(spot)
    this.host.reveal(spot)
  }
  readonly erase = (what: Erasing): void => {
    if (!this.host.mayWrite()) return
    const { text } = this,
      { head } = this.#state,
      back = what.endsWith('Before'),
      words = text.textOf(head.block) ?? '',
      line = text.lineOf(head)
    if ((this.nothingChosen && (head.at === 0 || words === '') && back) || !this.nothingChosen) {
      this.settle()
      if (this.host.erase(what)) return
    }
    if (!this.nothingChosen) {
      this.eraseChosen()
      return
    }
    const to = what.startsWith('line')
      ? back
        ? line.from === head.at
          ? stepFrom(text, head, -1, 'letter', 'end')
          : { block: head.block, at: line.from }
        : head.at >= words.length
          ? stepFrom(text, head, 1, 'letter', 'end')
          : { block: head.block, at: words.length }
      : stepFrom(text, head, back ? -1 : 1, what.startsWith('word') ? 'word' : 'letter', this.#wordStop)
    if (samePlace(to, head)) return
    if (to.block !== head.block) {
      this.settle()
      this.#place(this.#write(back ? { from: to, to: head } : { from: head, to }, ''))
      return
    }
    this.#typeOver(
      Math.min(to.at, head.at),
      Math.max(to.at, head.at),
      what === 'letterBefore' ? withoutLastMark(words.slice(to.at, head.at)) : '',
    )
  }
  readonly eraseChosen = (): void => {
    const { from, to } = this.over
    if (from.block === to.block) this.#typeOver(from.at, to.at, '')
    else this.write('')
  }
  #typeOver(from: number, to: number, text: string): void {
    const { block } = this.#state.head
    this.send({
      kind: 'type',
      typed: {
        block,
        shown: this.text.textOf(block) ?? '',
        from,
        to,
        text,
        caret: from + text.length,
        composing: undefined,
      },
    })
    this.host.reveal(this.#state.head)
  }
  readonly pressed = (
    press: KeyPress & {
      readonly preventDefault: () => void
      readonly stopPropagation: () => void
      readonly nativeEvent: { readonly isComposing: boolean }
    },
  ): boolean => {
    if (press.nativeEvent.isComposing || this.#composing) return true
    const means = meaningOf(press, isApple())
    if (means === undefined) return false
    const may = this.host.mayWrite()
    if (means.kind === 'tab') {
      this.settle()
      if (!may || !this.host.tab(means.back)) return false
    }
    press.preventDefault()
    press.stopPropagation()
    switch (means.kind) {
      case 'tab':
        break
      case 'go':
        this.go(means.to, means.more)
        break
      case 'all':
        this.chooseAll()
        break
      case 'erase':
        this.erase(means.what)
        break
      case 'undo':
        this.#turnBack()
        break
      case 'redo':
        this.#turnForward()
        break
      case 'enter':
        if (!may) break
        if (means.line) {
          this.write('\v')
          break
        }
        this.settle()
        this.#place(this.host.enter(this.over))
        break
    }
    return true
  }
  #turnBack(): void {
    this.settle()
    this.host.undo()
  }
  #turnForward(): void {
    this.settle()
    this.host.redo()
  }
  #held(): () => Stretch | undefined {
    this.settle()
    const there = stillThere(this.text, this.over)
    return () => {
      if (!this.#lifetime.open || this.#composing || !this.host.mayWrite()) return undefined
      this.settle()
      return there(this.text)
    }
  }
  readonly taken = (): Taken | undefined => {
    const clip = this.copy(),
      held = this.#held()
    return clip === undefined
      ? undefined
      : {
          clip,
          erase: () => {
            const over = held()
            if (over !== undefined) this.#write(over, '')
            return over !== undefined
          },
        }
  }
  readonly pasteLater = (): ((clip: Clip) => boolean) => {
    const held = this.#held()
    return (clip) => {
      const over = held()
      if (over === undefined) return false
      this.choose(over.from, over.to)
      this.paste(clip, [])
      return true
    }
  }
  readonly copy = (): Clip | undefined => {
    this.settle()
    if (this.nothingChosen) return undefined
    return this.host.copied(this.over, this.#saidWords())
  }
  #saidWords(): string {
    const {
      over: { from, to },
      text,
    } = this
    return uncovered(
      textBetween(
        { textOf: (block) => covered(text.textOf(block) ?? '', this.host.lostIn(block)), beside: text.beside },
        from,
        to,
      ),
    )
  }
  readonly paste = (clip: Clip, files: readonly File[]): void => {
    if (!this.host.mayWrite()) return
    this.settle()
    this.host.paste(clip, files)
  }
}
