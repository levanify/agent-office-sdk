import type { actions } from '@office/core'
import { Effect, Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { saidIn, ToolResult, wordsOf } from '../host/host-forms.ts'
import type { Answer, HostLine } from '../host/host-line.ts'
import { freshName } from '../host/unpack.ts'
import { Basis, EditReply, LookReply, Refused } from './look-forms.ts'

export type Told<T> =
  | { readonly kind: 'done'; readonly reply: T }
  | { readonly kind: 'refused'; readonly code: string; readonly message: string }
  | { readonly kind: 'unreached' }
const secondsToLook = 45,
  secondsToEdit = 30
const startsAnew: readonly string[] = ['request_closed', 'other_request']

export class FileCalls {
  readonly #line: HostLine
  readonly draft: string | undefined
  #file: string
  readonly #unanswered = new Map<string, typeof actions.undo.input.Encoded>()
  #basis: Basis | undefined
  constructor(line: HostLine, file: string, draft: string | undefined) {
    this.#line = line
    this.#file = file
    this.draft = draft
  }
  get file(): string {
    return this.#file
  }
  get seen(): string | undefined {
    return this.#basis?.seen
  }
  readonly freshChange = (): string => `${this.#basis?.generation ?? 'g1'}-${freshName()}`
  look(place: string | undefined, since: number | undefined): Effect.Effect<Told<typeof LookReply.Type>> {
    const input = {
      id: this.#file,
      what: 'view',
      ...(place === undefined ? {} : { place }),
      ...(since === undefined ? {} : { since }),
      ...this.#known(),
    }
    return Effect.map(this.#call('fetch', input, LookReply, secondsToLook), (told) => {
      if (told.kind === 'done') this.#file = told.reply.id
      return told
    })
  }
  readonly edit = (
    edits: readonly object[],
    { seen, revision, change }: { readonly seen: string; readonly revision: number; readonly change: string },
  ): Effect.Effect<Told<typeof EditReply.Type>> =>
    this.#call(
      'edit',
      { id: this.#file, baseRevision: revision, reliedOn: [seen], edits, changeId: change, ...this.#known() },
      EditReply,
      secondsToEdit,
    )
  readonly undo = (of: string): Effect.Effect<Told<typeof EditReply.Type>> =>
    Effect.suspend(() => {
      const input = this.#unanswered.get(of) ?? { of: [of], changeId: this.freshChange(), ...this.#basisOnly() }
      return Effect.flatMap(this.#call('undo', input, EditReply, secondsToEdit), (result) => {
        if (result.kind === 'unreached') this.#unanswered.set(of, input)
        else this.#unanswered.delete(of)
        return result.kind === 'refused' && result.code === 'request_closed' && 'request' in input
          ? this.undo(of)
          : Effect.succeed(result)
      })
    })
  #basisOnly(): object {
    return this.#basis === undefined ? {} : { request: this.#basis.request, seen: [this.#basis.seen] }
  }
  #known(): object {
    return { ...(this.draft === undefined ? {} : { draft: this.draft }), ...this.#basisOnly() }
  }
  readonly #call = <T>(
    name: string,
    input: object,
    form: Schema.Codec<T, unknown>,
    seconds: number,
  ): Effect.Effect<Told<T>> =>
    Effect.map(this.#line.callTool(name, input, seconds), (answer) => this.#read(answer, form))
  #read<T>(answer: Answer, form: Schema.Codec<T, unknown>): Told<T> {
    if (answer.kind !== 'answered') return { kind: 'unreached' }
    const result = readAs(ToolResult, answer.result)
    if (Result.isFailure(result)) return { kind: 'unreached' }
    const said = saidIn(result.success)
    if (result.success.isError === true) {
      const no = readAs(Refused, said)
      if (Result.isFailure(no)) return { kind: 'refused', code: 'unknown', message: wordsOf(result.success) }
      const { refused, message } = no.success.error,
        code = startsAnew.includes(refused) ? 'request_closed' : refused
      if (code === 'request_closed') this.#basis = undefined
      return { kind: 'refused', code, message }
    }
    const reply = readAs(form, said),
      basis = readAs(Basis, said)
    if (Result.isSuccess(basis)) this.#basis = basis.success
    return Result.isSuccess(reply) ? { kind: 'done', reply: reply.success } : { kind: 'unreached' }
  }
}
