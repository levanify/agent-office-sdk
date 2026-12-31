import { Schema } from 'effect'
import { same } from '../changing/same.ts'
import { Step, type Swap } from '../changing/step.ts'
import { nameKind } from '../changing/list-kinds.ts'
import type { DefinedName, WorkbookReader } from '../model/workbook.ts'
import type { SheetId } from '../model/ids.ts'
import { plainColour } from '../model/plain-colour.ts'
import type { Compared } from './cells-that-differ.ts'
import type { Crossing } from './crossing.ts'
import type { SheetPair } from './structure.ts'
import type { Taking } from './taking.ts'

const isOfExcel = (name: string): boolean => /^_xl(?!nm\.Print)/i.test(name)
function namesOf(
  book: WorkbookReader,
  crossing: Crossing,
  sheets: ReadonlyMap<SheetId, SheetId>,
): ReadonlyMap<string, { readonly name: DefinedName; readonly said: string }> {
  const [first] = book.sheets,
    found = new Map<string, { readonly name: DefinedName; readonly said: string }>()
  for (const { sheet, means, ...rest } of book.names) {
    const home = sheet ?? first?.id,
      there = sheet === undefined ? undefined : sheets.get(sheet)
    if (home === undefined || isOfExcel(rest.name) || (sheet !== undefined && there === undefined)) continue
    const name = nameKind.read({
      ...rest,
      ...(there === undefined ? {} : { sheet: there }),
      means: crossing.value(home, means),
    })
    found.set(nameKind.key(name), {
      name,
      said: JSON.stringify([rest.name, rest.hidden, rest.note ?? '', crossing.canonical(home, means)]),
    })
  }
  return found
}
export function takeBook(taking: Taking, pairs: readonly SheetPair[], { fromGave, fromCame }: Compared): void {
  const {
      mine: { reader: mine },
      gave: { reader: gave },
      came,
    } = taking,
    was = namesOf(gave, fromGave, new Map(pairs.map((p) => [p.gave, p.mine]))),
    now = namesOf(came, fromCame, new Map(pairs.map((p) => [p.came, p.mine]))),
    here = new Map(mine.names.map((n) => [nameKind.key(n), n])),
    swaps: Swap<DefinedName>[] = []
  for (const [key] of was) {
    const own = here.get(key)
    if (!now.has(key) && own !== undefined) swaps.push({ from: own })
  }
  for (const [key, { name, said }] of now) {
    const before = was.get(key),
      own = here.get(key)
    if (before?.said !== said)
      swaps.push(before === undefined || own === undefined ? { to: name } : { from: before.name, to: name })
  }
  if (swaps.length > 0)
    taking.steps([Schema.decodeUnknownSync(Step)({ do: 'names', items: swaps })], 'A change of names')
  const loops = (book: WorkbookReader): object => {
    const { mode, loops: on, loopCount, loopChange, precisionAsShown } = book.calculation
    return { mode, loops: on, precisionAsShown, ...(on ? { loopCount, loopChange } : {}) }
  }
  if (!same(loops(gave), loops(came)))
    taking.steps(
      [
        Schema.decodeUnknownSync(Step)({
          do: 'calculation',
          from: gave.calculation,
          to: { ...gave.calculation, ...loops(came) },
        }),
      ],
      'A change of how it calculates',
    )
  if (gave.calculation.date1904 !== came.calculation.date1904)
    taking.note('The file now counts its dates from another year. That was not taken over')
  const colours = (book: WorkbookReader): readonly (string | undefined)[] =>
    book.theme.colours.map((rgb) => plainColour({ rgb }, book.theme)?.toUpperCase())
  if (!same(colours(gave), colours(came)))
    taking.note('The colours of the theme were changed. The theme of this file stays as it is')
}
