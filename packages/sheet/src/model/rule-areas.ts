import type { Box } from './address.ts'
import { BoxIndex } from './box-index.ts'
import { boxIn } from './boxes.ts'
import type { Area } from './cell.ts'
import type { SheetReader } from './workbook.ts'

const boxesOf = (sheet: SheetReader, areas: readonly Area[]): readonly Box[] =>
  areas.flatMap((area) =>
    area.fromRow === area.toRow && area.fromColumn === area.toColumn ? [] : (boxIn(sheet, area) ?? []),
  )

class KeptList<Item extends object> {
  readonly #areasOf: (item: Item) => readonly Area[]
  readonly #boxes = new Map<Item, readonly Box[]>()
  #index = new BoxIndex<Item>()
  #list: readonly Item[] = []
  #axes = ''
  constructor(areasOf: (item: Item) => readonly Area[]) {
    this.#areasOf = areasOf
  }
  readonly crossing = (
    sheet: SheetReader,
    axes: string,
    list: readonly Item[],
    boxes: readonly Box[],
  ): Iterable<Box> => {
    this.#follow(sheet, axes, list)
    return this.#index.crossing(boxes).keys()
  }
  #follow(sheet: SheetReader, axes: string, list: readonly Item[]): void {
    if (axes !== this.#axes) {
      this.#axes = axes
      this.#list = []
      this.#boxes.clear()
      this.#index = new BoxIndex()
    }
    const was = this.#list
    if (was === list) return
    this.#list = list
    const most = Math.min(was.length, list.length)
    let start = 0,
      end = 0
    while (start < most && was[start] === list[start]) start++
    while (end < most - start && was[was.length - 1 - end] === list[list.length - 1 - end]) end++
    for (const gone of was.slice(start, was.length - end)) {
      for (const box of this.#boxes.get(gone) ?? []) this.#index.remove(box, gone)
      this.#boxes.delete(gone)
    }
    for (const come of list.slice(start, list.length - end)) {
      const boxes = boxesOf(sheet, this.#areasOf(come))
      this.#boxes.set(come, boxes)
      for (const box of boxes) this.#index.add(box, come)
    }
  }
}
export class RuleAreas {
  readonly #links = new KeptList<SheetReader['parts']['links'][number]>(({ area }) => [area])
  readonly #input = new KeptList<SheetReader['parts']['inputRules'][number]>(({ areas }) => areas)
  readonly #format = new KeptList<SheetReader['parts']['formatRules'][number]>(({ areas }) => areas)
  readonly crossing = (sheet: SheetReader, axes: string, boxes: readonly Box[]): readonly Box[] => {
    const { links, inputRules, formatRules } = sheet.parts
    return [
      ...this.#links.crossing(sheet, axes, links, boxes),
      ...this.#input.crossing(sheet, axes, inputRules, boxes),
      ...this.#format.crossing(sheet, axes, formatRules, boxes),
    ]
  }
}
