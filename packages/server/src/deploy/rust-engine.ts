import type { RustExports, RustHost, RustModule } from '@office/sheet'
import { z } from 'zod'

const names = [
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
] as const satisfies readonly (keyof RustExports)[]
const Calls = z.custom<RustExports>(
    (value) =>
      typeof value === 'object' &&
      value !== null &&
      names.every((name) => name in value && typeof Reflect.get(value, name) === 'function'),
  ),
  roomForNumber = 64

export function rustModule(bytes: BufferSource): RustModule {
  const module = new WebAssembly.Module(bytes)
  return {
    start: ({ workOut, goRound, circleStands, circleSolved, numberIn, compare, same, textOf }: RustHost) => {
      const reader = new TextDecoder(),
        writer = new TextEncoder()
      const buffer = (): ArrayBufferLike => memory.buffer,
        textAt = (at: number, length: number): string => reader.decode(new Uint8Array(buffer(), at, length)),
        putText = (text: string, at: number, most: number): number =>
          writer.encodeInto(text, new Uint8Array(buffer(), at, most)).written
      const { exports } = new WebAssembly.Instance(module, {
          host: {
            work_out: workOut,
            go_round: goRound,
            circle_stands: circleStands,
            circle_solved: circleSolved,
            number_in: (at: number, length: number) => numberIn(textAt(at, length)) ?? Number.NaN,
            compare_text: (a: number, aLength: number, b: number, bLength: number) =>
              Math.sign(compare(textAt(a, aLength), textAt(b, bLength))),
            same_words: (a: number, aLength: number, b: number, bLength: number) =>
              Number(same(textAt(a, aLength), textAt(b, bLength))),
            text_of: (n: number, into: number) => putText(textOf(n), into, roomForNumber),
          },
        }),
        memory = z.instanceof(WebAssembly.Memory).parse(exports['memory'])
      return { calls: Calls.parse(exports), buffer, textAt, putText }
    },
  }
}
