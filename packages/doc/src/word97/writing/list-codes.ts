import type { ListLevel, Numbering } from '../../model/numbering.ts'
import { numberFormats } from '../codes.data.ts'
import { Bytes } from './bytes.ts'
import { layoutCodes, type ListPlaces } from './paragraph-codes.ts'
import { formatCodes, type Naming } from './run-codes.ts'

const formats: ReadonlyMap<string, number> = new Map(numberFormats.map(([number, name]) => [name, number])),
  aligns: readonly string[] = ['left', 'center', 'right'],
  follows: readonly string[] = ['tab', 'space', 'nothing'],
  noStyle = 0xfff,
  levels = 9
function levelBytes(level: ListLevel | undefined, names: Naming): Uint8Array {
  const { left, right, first, tabChanges } = level?.paragraph ?? {},
    paragraph = layoutCodes({
      ...(left === undefined ? {} : { left }),
      ...(right === undefined ? {} : { right }),
      ...(first === undefined ? {} : { first }),
      ...(tabChanges === undefined ? {} : { tabChanges }),
    }),
    run = formatCodes(level?.run ?? {}, names),
    places: number[] = [],
    text = (level?.text ?? '').split(/(%[1-9])/).reduce((made, part) => {
      if (!/^%[1-9]$/.test(part) || places.length === levels) return made + part
      places.push(made.length + 1)
      return made + String.fromCharCode(Number(part.slice(1)) - 1)
    }, '')
  const out = new Bytes()
    .long(level?.start ?? 1)
    .byte(formats.get(level?.format ?? 'none') ?? 0)
    .byte(
      Math.max(0, aligns.indexOf(level?.align ?? 'left')) |
        (level?.legal === true ? 4 : 0) |
        (level?.restartAfter === 0 ? 8 : 0),
    )
  for (let i = 0; i < levels; i++) out.byte(places[i] ?? 0)
  return out
    .byte(Math.max(0, follows.indexOf(level?.after ?? 'tab')))
    .long(0)
    .long(0)
    .byte(run.length)
    .byte(paragraph.length)
    .word(0)
    .add(paragraph)
    .add(run)
    .word(text.length)
    .text(text)
    .done()
}
interface Override {
  readonly start: number
  readonly about: number
  readonly look: Uint8Array | undefined
}
const startingAt = (level: ListLevel | undefined, start: number): ListLevel | undefined =>
  level === undefined ? undefined : { ...level, start }
export interface WrittenLists extends ListPlaces {
  readonly heads: Uint8Array
  readonly headLength: number
  readonly count: number
  readonly uses: Uint8Array
}
export function listTables(
  numbering: Numbering,
  names: Naming,
  styleNumber: (id: string | undefined) => number | undefined,
): WrittenLists {
  const numbers = new Map<string, number>(),
    definitions = new Map<string, readonly [number, readonly Uint8Array[]]>(),
    heads = new Bytes().word(0),
    bodies = new Bytes(),
    uses = new Bytes().long(0),
    changes = new Bytes()
  for (const id of numbering.lists) {
    const list = numbering.list(id)
    if (list === undefined) continue
    const each = Array.from({ length: levels }, (_, i) => levelBytes(list.levels[i], names)),
      [number, base] = definitions.get(list.counting) ?? [definitions.size + 1, each]
    if (!definitions.has(list.counting)) {
      definitions.set(list.counting, [number, base])
      heads.long(number).long(number)
      for (let i = 0; i < levels; i++) heads.word(styleNumber(list.levels[i]?.style) ?? noStyle)
      heads.word(0)
      for (const one of base) bodies.add(one)
    }
    const own = each.flatMap((bytes, level): readonly Override[] => {
      const start = list.starts.get(level),
        isChanged = bytes.some((byte, at) => byte !== base[level]?.[at]) || bytes.length !== base[level]?.length,
        look = isChanged && start !== undefined ? levelBytes(startingAt(list.levels[level], start), names) : bytes
      return isChanged || start !== undefined
        ? [
            {
              start: start ?? 0,
              about: level | (start === undefined ? 0 : 0x10) | (isChanged ? 0x20 : 0),
              look: isChanged ? look : undefined,
            },
          ]
        : []
    })
    uses.long(number).long(0).long(0).byte(own.length).byte(0).word(0)
    changes.long(0xffffffff)
    for (const { start, about, look } of own) {
      changes.long(start).long(about)
      if (look !== undefined) changes.add(look)
    }
    numbers.set(id, numbers.size + 1)
  }
  heads.setWord(0, definitions.size)
  uses.setLong(0, numbers.size)
  return {
    heads: new Bytes().add(heads.done()).add(bodies.done()).done(),
    headLength: heads.length,
    count: numbers.size,
    uses: uses.add(changes.done()).done(),
    number: (list) => numbers.get(list),
    level: (list, style) => numbering.place({ list, level: -1 }, style)?.level ?? 0,
  }
}
