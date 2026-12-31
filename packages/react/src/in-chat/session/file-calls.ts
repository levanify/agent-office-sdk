import type { actions } from '@office/core'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { saidIn, ToolResult, wordsOf } from '../host/host-forms.ts'
import type { HostLine } from '../host/host-line.ts'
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
  async look(place: string | undefined, since: number | undefined): Promise<Told<typeof LookReply.Type>> {
    const told = await this.#call(
      'fetch',
      {
        id: this.#file,
        what: 'view',
        ...(place === undefined ? {} : { place }),
        ...(since === undefined ? {} : { since }),
        ...this.#known(),
      },
      LookReply,
      secondsToLook,
    )
    if (told.kind === 'done') this.#file = told.reply.id
    return told
  }
  readonly edit = (
    edits: readonly object[],
    { seen, revision, change }: { readonly seen: string; readonly revision: number; readonly change: string },
  ): Promise<Told<typeof EditReply.Type>> =>
    this.#call(
      'edit',
      { id: this.#file, baseRevision: revision, reliedOn: [seen], edits, changeId: change, ...this.#known() },
      EditReply,
      secondsToEdit,
    )
  readonly undo = async (of: string): Promise<Told<typeof EditReply.Type>> => {
    const input = this.#unanswered.get(of) ?? { of: [of], changeId: this.freshChange(), ...this.#basisOnly() }
    const result = await this.#call('undo', input, EditReply, secondsToEdit)
    if (result.kind === 'unreached') this.#unanswered.set(of, input)
    else this.#unanswered.delete(of)
    return result.kind === 'refused' && result.code === 'request_closed' && 'request' in input ? this.undo(of) : result
  }
  #basisOnly(): object {
    return this.#basis === undefined ? {} : { request: this.#basis.request, seen: [this.#basis.seen] }
  }
  #known(): object {
    return { ...(this.draft === undefined ? {} : { draft: this.draft }), ...this.#basisOnly() }
  }
  async #call<T>(name: string, input: object, form: Schema.Codec<T, unknown>, seconds: number): Promise<Told<T>> {
    const answer = await this.#line.callTool(name, input, seconds)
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
