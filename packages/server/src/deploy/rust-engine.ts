import type { RustExports, RustHost, RustModule } from '@office/sheet'
import { readFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Effect, Schema } from 'effect'
import { ownData } from '@office/core'
import { isMissing } from '../store/db/if-there.ts'
import { CannotStart } from './cannot-start.ts'

const names = (): readonly (keyof RustExports)[] => [
  'room_for',
  'open',
  'function_number',
  'word',
  'word_at',
  'add_shape',
  'put_cells',
  'run',
  'tell',
  'look_at',
  'peek',
  'gather',
  'settled',
  'order_at',
  'last_order',
  'put_awake',
  'begin_change',
  'next_round',
  'touch_reader',
  'note_changed',
  'only_wanted',
  'want',
  'reshape',
  'was_reached',
  'work_needs',
  'touch',
  'reach',
  'is_touched',
  'grew_unsure',
  'changed',
  'end_change',
  'dependents',
  'listed',
  'of_shapes',
  'settle',
  'give_at',
  'tell_block',
  'spread_at',
  'is_owned',
  'list_at',
  'forget_list',
  'note_list',
  'ask_where_covered',
]
const readCalls = ownData(
    Schema.declare(
      (value): value is RustExports =>
        typeof value === 'object' &&
        value !== null &&
        names().every((name) => name in value && typeof Reflect.get(value, name) === 'function'),
    ),
  ),
  readMemory = ownData(Schema.instanceOf(WebAssembly.Memory)),
  roomForNumber = 64

const worthStarting = 1_000
export function rustModule(bytes: BufferSource, leastFormulas = worthStarting): RustModule {
  const module = new WebAssembly.Module(bytes)
  return {
    leastFormulas,
    hasStopped: (error) => {
      if (!(error instanceof WebAssembly.RuntimeError)) return false
      process.stderr.write(
        `The Rust calculation engine stopped, so this workbook uses the usual one: ${error.message}\n`,
      )
      return true
    },
    start: ({ workOut, goRound, circleStands, circleSolved, lend, numberIn, compare, same, textOf }: RustHost) => {
      const reader = new TextDecoder()
      const buffer = (): ArrayBufferLike => memory.buffer,
        textAt = (at: number, length: number): string => reader.decode(new Uint8Array(buffer(), at, length)),
        putText = (text: string, at: number, most: number): number => Buffer.from(buffer(), at, most).write(text)
      const { exports } = new WebAssembly.Instance(module, {
          host: {
            work_out: workOut,
            go_round: goRound,
            circle_stands: circleStands,
            circle_solved: circleSolved,
            lend: (_engine: number, count: number) => lend(count),
            number_in: (at: number, length: number) => numberIn(textAt(at, length)) ?? Number.NaN,
            compare_text: (a: number, aLength: number, b: number, bLength: number) =>
              Math.sign(compare(textAt(a, aLength), textAt(b, bLength))),
            same_words: (a: number, aLength: number, b: number, bLength: number) =>
              Number(same(textAt(a, aLength), textAt(b, bLength))),
            text_of: (n: number, into: number) => putText(textOf(n), into, roomForNumber),
          },
        }),
        memory = readMemory(exports['memory'])
      return { calls: readCalls(exports), buffer, textAt, putText }
    },
  }
}
export type EngineChoice = string | false
const ownEngine = (): URL => new URL('../../engine/sheet_engine.wasm', import.meta.url)
export const rustEngineAt = Effect.fn('rustEngineAt')(function* (
  choice?: EngineChoice,
  own: URL = ownEngine(),
): Effect.fn.Return<RustModule | undefined, CannotStart> {
  if (choice === false) return undefined
  const path = choice ?? fileURLToPath(own)
  const bytes = yield* Effect.tryPromise({
    try: () => readFile(resolve(path)),
    catch: (cause) =>
      new CannotStart({ message: `The calculation engine ${path} cannot be read. Check the path`, cause }),
  }).pipe(
    Effect.catchIf(
      ({ cause }) => choice === undefined && isMissing(cause),
      () => Effect.undefined,
    ),
  )
  if (bytes === undefined) return undefined
  return yield* Effect.try({
    try: () => rustModule(bytes),
    catch: (cause) =>
      new CannotStart({ message: `The file ${path} is not a calculation engine. Build it again`, cause }),
  })
})
