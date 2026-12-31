import { Effect, Result } from 'effect'
import { readAs } from '@office/core'
import { toolName } from '@agent-kit/product/panel'
import type { Lifetime } from '@office/draw/editor'
import { Message } from './host-forms.ts'

export type Answer =
  | { readonly kind: 'answered'; readonly result: unknown }
  | { readonly kind: 'refused'; readonly message: string }
  | { readonly kind: 'silent' }
export interface Heard {
  readonly told: (method: string, params: unknown) => void
  readonly leaves: () => void
}
const unknownMethod = -32_601

export class HostLine {
  readonly #page: Window
  readonly #waiting = new Map<number, (answer: Answer) => void>()
  #last = 0
  constructor(page: Window, life: Lifetime, heard: Heard) {
    this.#page = page
    life.listen<WindowEventMap, 'message'>(page, 'message', ({ source, data }) => {
      if (source === page.parent && page.parent !== page) this.#hears(data, heard)
    })
    life.until(() => {
      for (const go of this.#waiting.values()) go({ kind: 'silent' })
      this.#waiting.clear()
    })
  }
  readonly tell = (method: string, params: object = {}): void => {
    this.#send({ method, params })
  }
  readonly ask = (method: string, params: object, seconds: number): Effect.Effect<Answer> =>
    Effect.callback<Answer>((resume) => {
      const id = ++this.#last
      this.#waiting.set(id, (answer) => {
        this.#waiting.delete(id)
        resume(Effect.succeed(answer))
      })
      this.#send({ id, method, params })
      return Effect.sync(() => {
        this.#waiting.delete(id)
      })
    }).pipe(
      Effect.timeoutOrElse({
        duration: seconds * 1_000,
        orElse: () => Effect.succeed<Answer>({ kind: 'silent' }),
      }),
    )
  callTool(plain: string, input: object, seconds: number): Effect.Effect<Answer> {
    return this.ask('tools/call', { name: toolName(plain, this.#page.document), arguments: input }, seconds)
  }
  #send(message: object): void {
    this.#page.parent.postMessage({ jsonrpc: '2.0', ...message }, '*')
  }
  #hears(data: unknown, heard: Heard): void {
    const read = readAs(Message, data)
    if (Result.isFailure(read)) return
    const { id, method, params, result, error } = read.success
    if (method === undefined) {
      if (typeof id === 'number')
        this.#waiting.get(id)?.(
          error === undefined ? { kind: 'answered', result } : { kind: 'refused', message: error.message ?? '' },
        )
      return
    }
    if (id === undefined) {
      heard.told(method, params)
      return
    }
    if (method === 'ui/resource-teardown') heard.leaves()
    this.#send(
      method === 'ping' || method === 'ui/resource-teardown'
        ? { id, result: {} }
        : { id, error: { code: unknownMethod, message: 'This view does not do that' } },
    )
  }
}
