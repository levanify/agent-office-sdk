import type { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { touchesOf, type CodeTouch } from './macro-touches.ts'
import { NotReadable } from './compound-file.ts'
import type { Words } from './macro-letters.ts'
import { readMacros, type MacroProject } from './macro-project.ts'

export interface MacrosHere {
  readonly project: MacroProject
  readonly touches: readonly (CodeTouch & { readonly on: SheetId | undefined })[]
}
export const macroPart = (book: WorkbookReader): string | undefined =>
  book.keptPaths.find((path) => path.endsWith('vbaProject.bin'))
export function macrosIn(book: WorkbookReader, words: Words): MacrosHere | 'cannot be read' | undefined {
  const path = macroPart(book),
    bytes = path === undefined ? undefined : book.keptPart(path)
  if (bytes === undefined) return undefined
  try {
    const project = readMacros(bytes, words),
      byCode = new Map(
        book.sheets.flatMap((s) => (s.parts.codeName === undefined ? [] : [[s.parts.codeName.toLowerCase(), s.name]])),
      ),
      byName = new Map(book.sheets.map((s) => [s.name.toLowerCase(), s.id]))
    return {
      project,
      touches: touchesOf(project, (code) => byCode.get(code.toLowerCase())).map((t) => ({
        ...t,
        on: t.sheet === undefined ? undefined : byName.get(t.sheet.toLowerCase()),
      })),
    }
  } catch (problem) {
    if (problem instanceof NotReadable || problem instanceof RangeError) return 'cannot be read'
    throw problem
  }
}
