import { Effect } from 'effect'
import { begin } from '../../connection/page-runner.ts'
import type { Question, Viewing, ViewingEvent } from '../states/viewing.ts'
import { editsFor, standing } from './edits-typed.ts'
import type { FileCalls, Told } from './file-calls.ts'
import type { EditReply } from './look-forms.ts'

interface Ground {
  readonly calls: FileCalls
  readonly view: () => Viewing
  readonly does: (event: ViewingEvent) => void
  readonly look: Effect.Effect<boolean>
}
interface Attempt {
  readonly seen: string
  readonly revision: number
  readonly change: string
  readonly linksMayGo: boolean
}
const mostTries = 4,
  moved: readonly string[] = ['changed_since', 'request_closed', 'went_back']
const notHere: Readonly<Question> = {
  kind: 'failed',
  message: 'This place is not shown here any more. Open the file to look at it',
  again: false,
}
const noAnswer = 'No answer came. It may be saved, or it may not. You can send it again: nothing is ever done twice'

export class Sending {
  readonly #ground: Ground
  readonly #attempts = new Map<number, Attempt>()
  #last = 0
  #isUndoing = false
  constructor(ground: Ground) {
    this.#ground = ground
  }
  readonly send = (): void => {
    const { field } = this.#ground.view()
    if (field === undefined) return
    if (field.text === field.before) {
      this.#ground.does({ kind: 'cancel' })
      return
    }
    const number = ++this.#last
    this.#attempts.set(number, {
      seen: field.look.seen,
      revision: field.look.revision,
      change: this.#ground.calls.freshChange(),
      linksMayGo: false,
    })
    this.#ground.does({ kind: 'send', number })
    begin(this.#go(number, 0))
  }
  readonly answer = (number: number, yes: boolean): void => {
    const { calls, view, does } = this.#ground,
      { waiting, stage } = view(),
      typed = waiting.find((w) => w.number === number),
      asks = typed?.asks,
      before = this.#attempts.get(number)
    if (typed === undefined || asks === undefined || before === undefined) return
    if (!yes) {
      this.#over(number)
      begin(this.#ground.look)
      return
    }
    const look = asks.kind === 'changed' && stage.kind === 'shown' ? stage.look : undefined,
      now = look === undefined ? undefined : standing(look.part, typed.spot),
      isSameCall = asks.kind === 'failed'
    if (asks.kind === 'changed' && now === undefined) {
      this.#asks(number, notHere)
      return
    }
    this.#attempts.set(number, {
      ...before,
      change: isSameCall ? before.change : calls.freshChange(),
      linksMayGo: before.linksMayGo || asks.kind === 'link',
      ...(look === undefined ? {} : { seen: look.seen, revision: look.revision }),
    })
    does({ kind: 'again', number, look: look ?? typed.look, before: now?.text ?? typed.before })
    begin(this.#go(number, 0))
  }
  readonly undo = (): void => {
    const { calls, view, look } = this.#ground,
      last = view().done.at(-1)
    if (last === undefined || this.#isUndoing) return
    this.#isUndoing = true
    begin(
      Effect.flatMap(calls.undo(last), (told) => {
        this.#isUndoing = false
        this.#undone(told)
        return look
      }),
    )
  }
  #undone(told: Told<typeof EditReply.Type>): void {
    const { does } = this.#ground
    if (told.kind === 'done') {
      const link = told.reply.reviewUrl ?? told.reply.approvalUrl
      does({ kind: 'undone' })
      does({
        kind: 'tell',
        says: link === undefined ? { text: 'Taken back' } : { text: 'This needs a decision in Agent Office', link },
      })
    } else
      does({
        kind: 'tell',
        says: {
          text: told.kind === 'refused' ? told.message : 'No answer came. Press undo again: nothing is ever done twice',
          isBad: true,
        },
      })
  }
  readonly #go = (number: number, tries: number): Effect.Effect<void> =>
    Effect.gen({ self: this }, function* () {
      const { calls, view, does, look } = this.#ground,
        typed = view().waiting.find((w) => w.number === number),
        attempt = this.#attempts.get(number)
      if (typed === undefined || attempt === undefined) return
      const told = yield* calls.edit(editsFor(typed, attempt.linksMayGo), attempt)
      if (told.kind === 'done') {
        this.#done(number, told)
        yield* look
        return
      }
      if (told.kind === 'unreached') {
        this.#asks(number, { kind: 'failed', message: noAnswer, again: true })
        return
      }
      if (told.message.includes('linksMayGo')) {
        this.#asks(number, { kind: 'link' })
        return
      }
      if (!moved.includes(told.code)) {
        this.#asks(number, {
          kind: 'failed',
          message: told.message,
          again:
            told.code === 'again' || told.code === 'took_too_long' || told.code === 'server' || told.code === 'locked',
        })
        return
      }
      const isFresh = yield* look,
        { stage } = view(),
        now = stage.kind === 'shown' ? standing(stage.look.part, typed.spot) : undefined
      if (!isFresh || stage.kind !== 'shown' || now === undefined) {
        this.#asks(number, notHere)
        return
      }
      if (now.text !== typed.before) {
        this.#asks(number, { kind: 'changed', now: now.shown })
        return
      }
      if (tries >= mostTries) {
        this.#asks(number, {
          kind: 'failed',
          message: 'This file changes faster than this view. Try it again in a moment',
          again: true,
        })
        return
      }
      this.#attempts.set(number, {
        ...attempt,
        seen: stage.look.seen,
        revision: stage.look.revision,
        change: calls.freshChange(),
      })
      does({ kind: 'again', number, look: stage.look, before: typed.before })
      yield* this.#go(number, tries + 1)
    })
  #done(
    number: number,
    { reply: { status, change, approvalUrl } }: Extract<Told<typeof EditReply.Type>, { readonly kind: 'done' }>,
  ): void {
    this.#over(number, status === 'done' ? change : undefined)
    if (status !== 'done')
      this.#ground.does({ kind: 'tell', says: { text: 'Somebody has to approve this first', link: approvalUrl } })
  }
  #over(number: number, change?: string): void {
    this.#attempts.delete(number)
    this.#ground.does({ kind: 'settled', number, change })
  }
  #asks(number: number, question: Question): void {
    this.#ground.does({ kind: 'asks', number, question })
  }
}
