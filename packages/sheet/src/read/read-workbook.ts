import {
  isRefusal,
  type PersonId,
  type CellFind,
  type FilterView,
  type DuplicateKeys,
  type SplitFields,
  type CellReply,
  type Place,
  type Refusal,
  type Role,
} from '@office/core'
import type { SessionRead, SourceKind, TraceStep } from '@office/draw'
import type { WorkbookReader } from '../model/workbook.ts'
import { contentOf } from './content.ts'
import { readerFor } from './for-role.ts'
import { Marks } from './marks.ts'
import { westernWords, type Words } from '../file/macro-letters.ts'
import { macrosOf, type MacroPage } from './macro-replies.ts'
import { modelChecksOf, type ModelPage } from './model-checks.ts'
import { vendorsOf, type VendorPage } from './vendor-replies.ts'
import { objectsOf, type ObjectPage } from './objects.ts'
import { outlineOf, type OutlineEntry } from './outline.ts'
import { crosses } from '../model/boxes.ts'
import { notThere, placeAt, spotAt, spotIn, type Spotted } from './places.ts'
import { seenWith } from './seen-with.ts'
import { traceOf } from './trace.ts'

export interface ReadAsk extends Pick<SessionRead, 'historyDisplay'> {
  readonly editingAs?: PersonId | undefined
  readonly what: 'outline' | 'content' | 'object' | 'comments' | 'trace' | 'checks' | 'macros' | 'addIns'
  readonly place: string | undefined
  readonly after: string | undefined
  readonly limit: number
  readonly role: Role
  readonly includeNotes?: boolean
  readonly filterView?: FilterView | undefined
  readonly duplicates?: DuplicateKeys | undefined
  readonly split?: SplitFields | undefined
  readonly find?: CellFind | undefined
  readonly only?: SourceKind | undefined
}
export interface ReadComment {
  readonly id: string
  readonly place: string
  readonly by: string
  readonly text: string
  readonly open: boolean
  readonly at?: string
  readonly replyTo?: string
}
export interface SheetPart {
  readonly objects?: ObjectPage['objects']
  readonly outline?: readonly OutlineEntry[]
  readonly cells?: readonly (readonly CellReply[])[]
  readonly range?: string
  readonly comments?: readonly ReadComment[]
  readonly sources?: readonly TraceStep[]
  readonly complete?: boolean
  readonly stopped?: 'work_limit' | 'page_limit'
  readonly macros?: MacroPage['macros']
  readonly checks?: ModelPage['checks']
  readonly addIns?: VendorPage['addIns']
  readonly notes?: readonly string[]
  readonly marks: ReadonlyMap<Place, string>
  readonly next?: string
}
const mostLetters = 60_000
export function readSheet(whole: WorkbookReader, ask: ReadAsk, words: Words = westernWords): SheetPart | Refusal {
  const book = readerFor(whole, ask.role),
    marks = new Map<Place, string>()
  switch (ask.what) {
    case 'object': {
      if (ask.includeNotes === true || !book.sheets.some((sheet) => sheet.parts.notes.length > 0))
        return objectsOf(book, ask)
      return objectsOf(seenWith(book, { parts: ({ parts }) => ({ ...parts, notes: [] }) }), ask)
    }
    case 'content':
      return contentOf(book, { ...ask, mostLetters })
    case 'comments': {
      const only = ask.place === undefined ? undefined : spotAt(book, ask.place)
      if (ask.place !== undefined && only === undefined) return notThere(book, ask.place)
      return { comments: commentsOf(book, only), marks }
    }
    case 'outline': {
      const found = outlineOf(book, ask)
      return isRefusal(found) ? found : { ...found, marks }
    }
    case 'macros': {
      const found = macrosOf(book, ask, words)
      return isRefusal(found) ? found : { ...found, marks }
    }
    case 'addIns': {
      const found = vendorsOf(book, ask)
      return isRefusal(found) ? found : { ...found, marks }
    }
    case 'checks': {
      const found = modelChecksOf(book, ask)
      return isRefusal(found) ? found : { ...found, marks }
    }
    case 'trace': {
      const found = traceOf(book, ask),
        making = new Marks(book)
      if (isRefusal(found)) return found
      for (const { place } of found.sources) {
        const at = placeAt(book, place),
          mark = at === undefined ? undefined : making.of(at)
        if (at !== undefined && mark !== undefined) marks.set(at, mark)
      }
      return { ...found, marks }
    }
  }
}
function commentsOf(book: WorkbookReader, only: Spotted | undefined): readonly ReadComment[] {
  return book.margin.comments
    .filter((c) => {
      if (only === undefined) return true
      const at = spotIn(book, c.at)
      return at?.sheet.id === only.sheet.id && (only.whole === 'sheet' || crosses(at.box, only.box))
    })
    .flatMap((c) => {
      const at = book.addressOf(c.at) ?? 'A place that was deleted'
      return [
        { id: c.id, place: at, by: c.byName, text: c.text, open: c.open, at: c.when },
        ...c.replies.map((r) => ({
          id: r.id,
          place: at,
          by: r.byName,
          text: r.text,
          open: c.open,
          at: r.when,
          replyTo: c.id,
        })),
      ]
    })
}
