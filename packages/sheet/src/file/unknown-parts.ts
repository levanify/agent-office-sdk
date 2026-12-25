import { elementsOf, everyElement, type Element } from '@office/ooxml'
import { holdsControls, readShapes } from './notes.ts'
import { everyLinkFollows, followsCells } from './linked-cells.ts'
import type { OpenedFile } from './opened-file.ts'
import { shiftable } from './part-kinds.data.ts'
import { extensions } from './sheet-source.ts'
import { slicesOf, treeOf, treesNamed, type Slice, type Sliced } from './xml-slices.ts'
import { isRefusal } from '@office/core'

const known: ReadonlySet<string> = new Set(shiftable)
const sheetNames: ReadonlySet<string> = new Set(['oleObjects', 'controls', 'smartTags', 'webPublishItems'])
const ignoredErrors = '{01252117-D84E-4E92-8308-4BE1C098FCBB}',
  withoutCells = '{64002731-A6B0-56B0-2670-7721B7C09600}'
const stays = (uri: string): boolean =>
  [...Object.values(extensions), ignoredErrors, withoutCells].some((u) => u.toLowerCase() === uri)

const objects: ReadonlySet<string> = new Set(['controls', 'oleObjects'])
function movesAlong(slice: Slice): boolean {
  const tree = treeOf(slice)
  return [...everyElement(tree)].some((e) => objects.has(e.name)) && everyLinkFollows(tree)
}
export function unknownInSheet(path: string, sheet: Sliced): readonly string[] {
  const own = sheet.children
    .filter(
      (c) =>
        (sheetNames.has(c.name) && !movesAlong(c)) ||
        (c.name === 'dataConsolidate' && c.text.includes('<dataRef ')) ||
        (c.name === 'mc:AlternateContent' && !movesAlong(c)),
    )
    .map((c) => `${path}#${c.name === 'mc:AlternateContent' ? 'controls' : c.name}`)
  const extra = treesNamed(sheet, 'extLst')
    .flatMap(elementsOf)
    .flatMap((ext) => {
      const uri = ext.attributes['uri']?.toLowerCase()
      return uri !== undefined && stays(uri) ? [] : [`${path}#${uri ?? 'extLst'}`]
    })
  return [...new Set([...own, ...extra])]
}
const pointsAtCells = (e: Element): boolean => {
  for (const inside of everyElement(e))
    if (!followsCells(inside.attributes['textlink'] ?? '') || inside.name === 'cx:f') return true
  return false
}
export function unknownInFile(file: OpenedFile): readonly string[] {
  const found: string[] = []
  for (const [path, kind] of file.everyPart()) {
    if (kind === 'ctrlProp') {
      const tree = file.tree(path)
      if (tree === undefined || !everyLinkFollows(tree)) found.push(path)
      continue
    }
    if (!known.has(kind)) {
      found.push(path)
      continue
    }
    if (kind === 'drawing') {
      const text = file.text(path) ?? ''
      if (text.includes('textlink="') && slicesOf(text).children.some((c) => c.name !== '' && pointsAtCells(treeOf(c))))
        found.push(path)
    }
    if (kind === 'vmlDrawing') {
      const shapes = readShapes(file.parts.text(path) ?? '')
      if (isRefusal(shapes) || (holdsControls(shapes) && !everyLinkFollows(shapes))) found.push(path)
    }
  }
  return found
}
export const hasMacros = (file: OpenedFile): boolean => file.one(file.workbook, 'vbaProject') !== undefined
export const isSigned = (file: OpenedFile): boolean => file.related('', 'origin').length > 0
