import { largest } from '../model/extremes.ts'
import { numberAt, writeXml } from '@office/ooxml'
import type { Table } from '../model/sheet-parts.ts'
import type { ChangedPackage } from './changed-package.ts'
import type { OpenedFile } from './opened-file.ts'
import { contentTypes } from './part-kinds.data.ts'
import type { View } from './places.ts'
import { tableMeaning, writeTable } from './tables.ts'
import { sameMeaning } from './write-sheet.ts'
import type { RuleLooks } from './format-rules.ts'

export class TableNumbers {
  #last: number
  constructor(file: OpenedFile) {
    this.#last = largest([...file.everyPart()].filter(([, kind]) => kind === 'table').map(([path]) => numberAt(file.tree(path), 'id') ?? 0), 0)
  }
  next(): number { this.#last++; return this.#last }
}
export function writeSheetTables(now: View, before: View, part: string, file: OpenedFile, out: ChangedPackage, numbers: TableNumbers, looks: RuleLooks): readonly string[] | undefined {
  const was = new Map(before.sheet.parts.tables.map((t): readonly [string, Table] => [t.id, t])), ids: string[] = []
  let changed = was.size !== now.sheet.parts.tables.length
  for (const table of now.sheet.parts.tables) {
    const old = was.get(table.id), path = old?.part
    if (old !== undefined && path !== undefined && sameMeaning(tableMeaning(now, table), tableMeaning(before, old))) { ids.push(out.relate(part, 'table', path)); continue }
    const tree = path === undefined ? undefined : file.tree(path), written = writeTable(now, table, tree, numberAt(tree, 'id') ?? numbers.next(), looks)
    changed = true
    if (written === undefined) continue
    const to = path ?? out.freePath('xl/tables/table#.xml')
    out.write(to, writeXml(written), contentTypes.table)
    ids.push(out.relate(part, 'table', to))
  }
  if (!changed) return undefined
  out.keepRelations(part, (r) => !r.type.endsWith('/table') || ids.includes(r.id))
  return ids
}
