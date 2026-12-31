import { Schema } from 'effect'
import { CommentId, mayChangeWordsOf, placeFrom, UserText } from '@office/core'
import type { Comment } from '@office/draw'
import { placeOfCell, readAreaName } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { Crossing } from './crossing.ts'
import type { SheetPair } from './structure.ts'
import type { Taking } from './taking.ts'
const readCommentId = Schema.decodeUnknownSync(CommentId)

type Reply = Comment['replies'][number]
interface Said {
  readonly root: Comment
  readonly its: Reply
  readonly isFirst: boolean
}
const sayings = (book: WorkbookReader): readonly Said[] =>
  book.margin.comments.flatMap((root) => [
    { root, its: root, isFirst: true },
    ...root.replies.map((its) => ({ root, its, isFirst: false })),
  ])
const byId = ({ its }: Said): string => its.id,
  byText = ({ its }: Said): string => `${its.byName}|${its.text.trim()}`,
  byMoment = ({ its }: Said): string => `${its.byName}|${its.when === '' ? its.id : its.when.slice(0, 19)}`
function paired(
  old: readonly Said[],
  now: readonly Said[],
  keys: readonly ((s: Said) => string)[],
): ReadonlyMap<Said, Said> {
  const out = new Map<Said, Said>(),
    used = new Set<Said>()
  for (const key of keys) {
    const waiting = Map.groupBy(
      old.filter((s) => !used.has(s)),
      key,
    )
    for (const s of now) {
      const was = out.has(s) ? undefined : waiting.get(key(s))?.shift()
      if (was !== undefined) {
        out.set(s, was)
        used.add(was)
      }
    }
  }
  return out
}
export function takeComments(
  taking: Taking,
  mine: WorkbookReader,
  gaveBook: WorkbookReader,
  pairs: readonly SheetPair[],
  fromCame: Crossing,
): void {
  const gave = sayings(gaveBook),
    came = sayings(taking.came)
  if (gave.length === 0 && came.length === 0) return
  if (came.length === 0) {
    taking.note(
      `The file came back without its ${gave.length === 1 ? 'comment' : `${gave.length} comments`}. ${gave.length === 1 ? 'It stays' : 'They stay'} here`,
    )
    return
  }
  const mineOf = paired(sayings(mine), gave, [byId, byMoment, byText]),
    gaveOf = paired(gave, came, [byId, byMoment, byText]),
    still = new Set(gaveOf.values()),
    roots = new Map<Comment, CommentId>(),
    later: (() => boolean)[] = []
  for (const s of came) {
    const was = gaveOf.get(s),
      own = was === undefined ? undefined : mineOf.get(was)
    if (own === undefined || was === undefined) continue
    if (s.isFirst) roots.set(s.root, own.root.id)
    if (s.its.text.trim() !== was.its.text.trim())
      if (!mayChangeWordsOf(taking.who, own.its.by))
        taking.note(
          `The words of a comment by ${own.its.byName} were changed in the file. Only its author can do that, so it stays as it was`,
        )
      else taking.put('editComment', { comment: own.root.id, part: own.its.id, text: s.its.text })
    if (s.isFirst && was.isFirst && s.root.open !== was.root.open)
      later.push(() => taking.put('resolveComment', { comment: own.root.id, open: s.root.open }))
  }
  for (const s of came) {
    if (gaveOf.has(s)) continue
    const id = readCommentId(`m_${taking.ids.next()}`),
      root = roots.get(s.root),
      { by, byName, when, text } = s.its,
      said = { id, by, byName, when, text }
    if (root !== undefined) {
      taking.put('replyToComment', { comment: root, ...said })
      continue
    }
    const at = anchorOf(s.root, pairs, fromCame)
    if (at === undefined) {
      taking.note('A comment from Excel was not taken over, because its cell could not be found')
      continue
    }
    taking.put('addComment', { ...said, at, notify: [] })
    roots.set(s.root, id)
    if (!s.root.open) later.push(() => taking.put('resolveComment', { comment: id, open: false }))
  }
  for (const next of later) next()
  const gone = gave.filter((s) => !still.has(s)).flatMap((s) => mineOf.get(s) ?? []),
    whole = new Set(gone.filter((s) => s.isFirst).map((s) => s.root.id))
  for (const s of gone)
    if (!mayChangeWordsOf(taking.who, s.its.by))
      taking.note(
        `A comment by ${s.its.byName} is missing in the file. Only its author or an owner can delete it, so it stays here`,
      )
    else if (s.isFirst || !whole.has(s.root.id)) taking.put('deleteComment', { comment: s.root.id, part: s.its.id })
}
function anchorOf(root: Comment, pairs: readonly SheetPair[], crossing: Crossing): UserText | undefined {
  const area = readAreaName(placeFrom(root.at)),
    pair = pairs.find((p) => `${root.at}/`.startsWith(`${p.came}/`)),
    row = area?.rows === undefined || pair === undefined ? undefined : crossing.row(pair.came, area.rows.from),
    column =
      area?.columns === undefined || pair === undefined ? undefined : crossing.column(pair.came, area.columns.from)
  return pair === undefined || row === undefined || column === undefined
    ? undefined
    : Schema.decodeUnknownSync(UserText)(placeOfCell(pair.mine, row, column))
}
