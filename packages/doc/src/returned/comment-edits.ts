import { Schema } from 'effect'
import { CommentId, mayChangeWordsOf, UserText, type Returning, type StoredEdit } from '@office/core'
import type { Comment } from '@office/draw'
import { readSpot, writeSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { markOf, textOffset } from '../model/ids.ts'
import { fresh } from '../model/targets.ts'
import { spans } from './anchors.ts'
import type { Comparison } from './comparison.ts'
import { strung } from './paragraph-changes.ts'
const readCommentId = Schema.decodeUnknownSync(CommentId)

interface Said {
  readonly root: Comment
  readonly id: CommentId
  readonly by: Comment['by']
  readonly byName: Comment['byName']
  readonly when: Comment['when']
  readonly text: Comment['text']
  readonly first: boolean
}
const sayings = (doc: DocReader): readonly Said[] =>
  doc.margin.comments.flatMap((root) => [
    { root, ...pick(root), first: true },
    ...root.replies.map((r) => ({ root, ...pick(r), first: false })),
  ])
const pick = ({ id, by, byName, when, text }: Omit<Said, 'root' | 'first'>): Omit<Said, 'root' | 'first'> => ({
  id,
  by,
  byName,
  when,
  text,
})
const sameText = (s: Said): string => `${s.byName}|${s.text.trim()}`,
  sameMoment = (s: Said): string => (s.when === '' ? `${s.byName}|${s.id}` : `${s.byName}|${s.when.slice(0, 16)}`)
function paired(old: readonly Said[], now: readonly Said[]): ReadonlyMap<Said, Said> {
  const out = new Map<Said, Said>(),
    used = new Set<Said>()
  for (const key of [sameText, sameMoment]) {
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
const stored = (edit: string, recorded: unknown): StoredEdit => ({ edit, version: 1, recorded })

export function commentEdits(cmp: Comparison, now: DocReader, who: Returning['who']): readonly StoredEdit[] {
  const gave = sayings(cmp.gave),
    came = sayings(cmp.came)
  if (gave.length === 0 && came.length === 0) return []
  if (came.length === 0) {
    cmp.say(
      `The file came back without its ${gave.length === 1 ? 'comment' : `${gave.length} comments`}. ${gave.length === 1 ? 'It stays' : 'They stay'} here`,
    )
    return []
  }
  const mineOf = paired(sayings(cmp.mine), gave),
    gaveOf = paired(gave, came),
    still = new Set(gaveOf.values()),
    edits: StoredEdit[] = [],
    later: StoredEdit[] = [],
    roots = new Map<Comment, CommentId>(),
    tellsState = cmp.came.related('commentsExtended') !== undefined
  for (const s of came) {
    const was = gaveOf.get(s),
      own = was === undefined ? undefined : mineOf.get(was)
    if (own === undefined || was === undefined) continue
    if (s.first) roots.set(s.root, own.root.id)
    if (s.text.trim() === '' && was.text.trim() !== '')
      cmp.say('The file came back without the words of a comment. They stay here')
    else if (s.text.trim() !== was.text.trim() && !mayChangeWordsOf(who, own.by))
      cmp.say(
        `The words of a comment by ${own.byName} were changed in the file. Only its author can do that, so it stays as it was`,
      )
    else if (s.text.trim() !== was.text.trim())
      edits.push(stored('editComment', { comment: own.root.id, part: own.id, text: s.text }))
    if (s.first && was.first && tellsState && s.root.open !== was.root.open)
      (s.root.open ? edits : later).push(stored('resolveComment', { comment: own.root.id, open: s.root.open }))
  }
  for (const s of came) {
    if (gaveOf.has(s)) continue
    const id = readCommentId(`m_${fresh(cmp)}`),
      root = roots.get(s.root),
      said = { id, by: s.by, byName: s.byName, when: s.when, text: s.text }
    if (root !== undefined) {
      edits.push(stored('replyToComment', { comment: root, ...said }))
      continue
    }
    const at = anchorOf(cmp, now, s.root)
    if (at === undefined) {
      cmp.say('A comment from Office was not taken over, because its place could not be found')
      continue
    }
    edits.push(stored('addComment', { ...said, at, notify: [] }))
    if (s.first) roots.set(s.root, id)
    if (s.first && !s.root.open) later.push(stored('resolveComment', { comment: id, open: false }))
  }
  const gone = gave.filter((s) => !still.has(s)).flatMap((s) => mineOf.get(s) ?? []),
    whole = new Set(gone.filter((s) => s.first).map((s) => s.root.id))
  const kept = gone.filter((s) => !mayChangeWordsOf(who, s.by))
  for (const s of kept)
    cmp.say(
      `A comment by ${s.byName} is missing in the file. Only its author or an owner can delete it, so it stays here`,
    )
  const deleted = gone
    .filter((s) => !kept.includes(s))
    .filter((s) => s.first || !whole.has(s.root.id))
    .map((s) => stored('deleteComment', { comment: s.root.id, part: s.id }))
  return [...edits, ...later, ...deleted]
}
function anchorOf(cmp: Comparison, now: DocReader, root: Comment): UserText | undefined {
  const { came } = cmp,
    spot = readSpot(root.at),
    theirs = spot === undefined ? undefined : came.find(spot.block),
    own = spot === undefined ? undefined : cmp.seatOf(spot.block),
    mine = own === undefined ? undefined : now.find(own),
    path = spot === undefined ? undefined : came.storyOf(spot.block)?.path
  if (theirs === undefined || own === undefined || mine === undefined || path === undefined) return undefined
  const whole = writeSpot({ block: own }),
    number = spot?.inside?.slice(1)
  if (theirs.name !== 'w:p' || mine.name !== 'w:p' || number === undefined) return whole
  const beads = spans(strung(came, path, [theirs])),
    markAt = (name: string): number | undefined =>
      [...beads].find(([{ bead }]) =>
        bead.items.some(({ node }) => node.name === name && node.attributes['w:id'] === number),
      )?.[1].from
  const from = markAt('w:commentRangeStart'),
    to = markAt('w:commentRangeEnd'),
    text = came.inline(theirs).text,
    has = now.inline(mine).text,
    words = from === undefined || to === undefined ? '' : text.slice(from, to)
  if (from === undefined || to === undefined || words === '' || words.length === text.length) return whole
  const at = text === has ? from : has.indexOf(words) === has.lastIndexOf(words) ? has.indexOf(words) : -1
  return at < 0
    ? whole
    : writeSpot({ block: own, words: { from: textOffset(at), to: textOffset(at + words.length), was: markOf(has) } })
}
