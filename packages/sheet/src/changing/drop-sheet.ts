import type { FormulaPart, Reference } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import { readAreaName } from '../model/place.ts'
import { everyFormula, withReferences } from './every-formula.ts'
import { joinedText } from '../calculator/formula-text.ts'
import { onOther } from './follow.ts'
import { each } from './follow-parts.ts'
import type { Recording } from './recording.ts'

export function dropSheet(to: Recording, id: SheetId): void {
  const { book } = to, gone = to.sheet(id), order = book.sheets.map((s) => s.id), at = order.indexOf(id)
  const without = (part: Reference, home: SheetId): FormulaPart => {
    const first = part.sheet ?? home
    if (part.lastSheet === undefined) return first === id ? '#REF!' : part
    if (first !== id && part.lastSheet !== id) return part
    const inward = (order.indexOf(part.lastSheet) >= order.indexOf(first) ? 1 : -1) * (first === id ? 1 : -1), next = order[at + inward], sheet = next === undefined ? undefined : book.sheet(next)
    if (first === part.lastSheet || sheet === undefined) return '#REF!'
    const ends = first === id ? { ...onOther(part, gone, sheet), sheet: sheet.id } : { ...part, lastSheet: sheet.id }
    return ends.sheet === ends.lastSheet ? { ...ends, lastSheet: undefined } : ends
  }
  to.names(each(book.names, (name) => (name.sheet === id ? undefined : name)))
  everyFormula(to, withReferences(() => true), (formula, { sheet: home = id }) => {
    const parts = formula.parts.map((part) => (typeof part === 'string' ? part : without(part, home)))
    return parts.some((p, i) => p !== formula.parts[i]) ? { ...formula, parts: joinedText(parts) } : formula
  }, id)
  const drawn = new Set<string>(to.sheet(id).parts.drawings.map((d) => d.id)), here = (at: string): boolean => readAreaName(at)?.sheet === id || drawn.has(at), { comments, links, sources } = book.margin
  to.comments(comments.filter((c) => here(c.at)).map((c) => [c.id, undefined]))
  to.citedLinks(links.filter((l) => here(l.at)).map((l) => [l.id, undefined]))
  to.sources(sources.filter((s) => here(s.at)).map((s) => [s.id, undefined]))
  to.removeSheet(id)
}
