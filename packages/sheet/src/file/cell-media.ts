import { fromBase64 } from '@office/draw'
import { attribute, element, elementsOf, writeXml } from '@office/ooxml'
import { pictureIn } from '../model/cell.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { ChangedPackage } from './changed-package.ts'
import type { OpenedFile } from './opened-file.ts'
import { contentTypes } from './part-kinds.data.ts'

const relation = 'richValueRel'
const spreadsheet = 'http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel',
  relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const clearDot = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR4nGNgAAIAAAUAAXpeqz8AAAAASUVORK5CYII='

export function cellMedia(file: OpenedFile): readonly (string | undefined)[] {
  const path = file.one(file.workbook, relation),
    list = path === undefined ? undefined : file.tree(path)
  if (path === undefined || list === undefined) return []
  const targets = new Map(file.related(path, 'image').flatMap((r) => (r.external ? [] : [[r.id, r.target] as const])))
  return elementsOf(list)
    .filter((e) => e.name.endsWith('rel'))
    .map((e) => targets.get(attribute(e, 'r:id') ?? ''))
}

function picturesUsed(book: WorkbookReader): ReadonlySet<string> {
  const used = new Set<string>()
  for (const sheet of book.sheets)
    for (const cells of sheet.filledRows.values())
      for (const cell of cells.values()) {
        const picture = pictureIn(cell)
        if (picture !== undefined) used.add(picture.part)
      }
  return used
}

export class CellMedia {
  readonly #file: OpenedFile
  readonly #slots: (string | undefined)[]
  readonly #before: number
  constructor(file: OpenedFile) {
    this.#file = file
    this.#slots = [...cellMedia(file)]
    this.#before = this.#slots.length
  }
  slot(part: string): number {
    const known = this.#slots.indexOf(part)
    return known < 0 ? this.#slots.push(part) - 1 : known
  }
  write(book: WorkbookReader, out: ChangedPackage): void {
    if (this.#slots.length === 0) return
    const used = picturesUsed(book),
      idle = this.#slots.some((part) => part === undefined || !used.has(part))
    if (!idle && this.#slots.length === this.#before) return
    const known = this.#file.one(this.#file.workbook, relation),
      path = known ?? out.freePath('xl/richData/richValueRel#.xml'),
      blank = idle ? out.freePath('xl/media/blank#.png') : '',
      targets = this.#slots.map((part) => (part !== undefined && used.has(part) ? part : blank))
    if (idle) out.put(blank, fromBase64(clearDot))
    if (known === undefined) out.write(path, '', contentTypes.richValueRel)
    const ids = new Map([...new Set(targets)].map((target) => [target, out.relate(path, 'image', target)])),
      kept = new Set(ids.values())
    out.write(
      path,
      writeXml(
        element(
          'richValueRels',
          { xmlns: spreadsheet, 'xmlns:r': relationships },
          targets.map((target) => element('rel', { 'r:id': ids.get(target) ?? '' })),
        ),
      ),
      contentTypes.richValueRel,
    )
    out.keepRelations(path, (r) => kept.has(r.id))
    if (known === undefined) out.relate(this.#file.workbook, relation, path)
  }
}
