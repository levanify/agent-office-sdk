import { bytesOfText, child, textOf, type Element } from '@office/ooxml'
import { instantOf } from '../../model/instant.ts'
import { high, letters, mostText, secondsBefore1970, times, utf8, words } from '../file-details.ts'
import { Bytes } from './bytes.ts'

const kind = [0xe0, 0x85, 0x9f, 0xf2, 0xf9, 0x4f, 0x68, 0x10, 0xab, 0x91, 0x08, 0x00, 0x2b, 0x27, 0xb3, 0xd9] as const
export function detailsOf(core: Element | undefined): Uint8Array | undefined {
  const held: (readonly [number, Bytes])[] = []
  for (const [id, name] of words) {
    const bytes = bytesOfText(textOf(child(core, name)).slice(0, mostText))
    if (bytes.length > 0)
      held.push([
        id,
        new Bytes()
          .long(letters.text)
          .long(bytes.length + 1)
          .add(bytes)
          .byte(0)
          .toNext(4),
      ])
  }
  for (const [id, name] of times) {
    const at = instantOf(textOf(child(core, name)).trim()),
      seconds = at === undefined ? 0 : Math.floor(at / 1000) + secondsBefore1970
    if (seconds > 0) {
      const ticks = seconds * 1e7
      held.push([
        id,
        new Bytes()
          .long(letters.time)
          .long(ticks % high)
          .long(Math.floor(ticks / high)),
      ])
    }
  }
  if (held.length === 0) return undefined
  const all = [[1, new Bytes().long(letters.number).word(utf8).word(0)] as const, ...held],
    list = new Bytes(),
    values = new Bytes(),
    from = 8 + 8 * all.length
  for (const [id, value] of all) {
    list.long(id).long(from + values.length)
    values.add(value.done())
  }
  return new Bytes()
    .word(0xfffe)
    .word(0)
    .long(0x00020005)
    .fillTo(24)
    .long(1)
    .add(kind)
    .long(48)
    .long(from + values.length)
    .long(all.length)
    .add(list.done())
    .add(values.done())
    .done()
}
