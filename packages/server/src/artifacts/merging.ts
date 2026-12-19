import { placeFrom, standing, type Change, type StoredEdit } from '@office/core'
import { z } from 'zod'
import { change as changeRows } from '../store/change.ts'
import type { ReviewItem } from '../store/review-item.ts'
import { freshId, printOfContent } from '../store/together/transaction.ts'
import type { Opened, Work } from './keeper.ts'
import type { Moved, ReliedOn } from './marks.ts'
import { contextFor, zonedNow } from './save.ts'
import { partsOfFile } from './marks.ts'
import { cellAt, changedBy, movedByBoth, moversOf, whatFits, withRest, type Clashing, type Found, type Item } from './merged-parts.ts'
import type { Piece } from './pieces.ts'

const Relied = z.array(z.tuple([z.string(), z.array(z.tuple([z.string(), z.object({ mark: z.string(), revision: z.number() })]))]))
async function drafted(work: Work, main: Opened, branch: Opened): Promise<{ readonly edits: readonly Piece[]; readonly theirs: readonly Change[] }> {
  const mine = standing(branch.held.after(0)), undone = new Set(mine.flatMap((c) => c.undoes)), began = branch.draft?.began_at ?? 0
  const at = new Map((await work.tx.all(changeRows.find, { ids: [...undone] })).map((c) => [c.id, c.revision])), sinceOf = (c: Change): number => c.undoes.reduce((least, id) => Math.min(least, at.get(id) ?? least), began)
  await work.reach(main.held, Math.min(began, ...mine.map(sinceOf)))
  const after = (since: number): readonly Change[] => standing(main.held.after(since)).filter((c) => c.recorded.touched.length > 0 && !undone.has(c.id))
  return { edits: mine.flatMap((c) => { const theirs = after(sinceOf(c)); return c.recorded.edits.map((edit) => ({ edit, theirs, own: c.recorded.touched })) }), theirs: after(began) }
}
const inAnotherFile = 'A place in another file'
interface Asked { readonly put: (found: Found) => string | undefined; readonly items: () => readonly Item[] }
export function askedIn({ held }: Opened, began: number, kept: ReadonlyMap<string, ReviewItem>): Asked {
  const items = new Map<string, { readonly found: Found; readonly id: string; readonly based: string; readonly choice: string | undefined }>()
  return {
    put: (found) => {
      const { why, marks = null, sides: { main: ours, draft: theirsNow, merged } } = found, based = printOfContent({ why, marks, main: ours, draft: theirsNow, merged }), had = kept.get(found.place), same = had?.based_on === based ? had : undefined, choice = same?.choice ?? undefined
      const shown = items.get(found.place)
      if (shown !== undefined) return shown.choice
      items.set(found.place, { found, id: same?.id ?? freshId('i'), based, choice })
      return choice
    },
    items: () => {
      const all = [...items.values()], before = held.asOf(began, () => all.map(({ found }) => cellAt(held, found.at)))
      return all.map(({ found: { place, shownAt, why, sides }, id, based, choice }, i) => ({ id, place, shownAt, why, based, choice, sides: { ...sides, before: before[i] } }))
    },
  }
}
export async function tryMerge(work: Work, main: Opened, branch: Opened, kept: ReadonlyMap<string, ReviewItem>, stale: (relied: ReliedOn) => Promise<readonly Moved[]>): Promise<{ readonly items: readonly Item[]; readonly edits: readonly StoredEdit[] }> {
  const now = await zonedNow(work, main.row.workspace_id), { held } = main, { edits, theirs } = await drafted(work, main, branch), { put, items } = askedIn(main, branch.draft?.began_at ?? 0, kept), movers = moversOf(held, theirs)
  const sides: Clashing = { main: held, branch: branch.held, context: contextFor(work, main.role, now, new Map(), { file: () => undefined, upload: () => undefined }) }, asks = branch.draft?.asks ?? []
  const fitting = whatFits(sides, edits, asks, now, put)
  for (const { place, shownAt, why } of asks) if (!fitting.met.has(place)) put({ place: `asked ${place}`, at: place, shownAt, why, sides: { choices: ['draft'], main: cellAt(held, place), draft: cellAt(branch.held, place) } })
  const reliedOn = (await stale(await reliedIn(work, branch))).filter((m) => partsOfFile(m.file).branch === 'main').map((moved): Found => {
    const place = placeFrom(moved.place), isHere = moved.file === main.row.id, source = isHere ? held : work.opened(moved.file)?.held, by = isHere ? movers.get(place) : undefined
    return { place: `relied ${moved.file} ${moved.place}`, ...(isHere ? { at: place } : {}), shownAt: isHere ? moved.shownAt : inAnotherFile, why: 'The draft was made from this, and it has changed since', sides: { choices: ['draft'], ...(isHere ? {} : { elsewhere: [{ file: partsOfFile(moved.file).artifact, shownAt: moved.shownAt }] }), ...(source === undefined ? {} : { main: cellAt(source, place) }), ...(isHere ? { draft: cellAt(branch.held, place) } : {}), ...changedBy(by) }, marks: source?.file.markOf(place) }
  })
  for (const found of withRest('relied', reliedOn)) put(found)
  for (const found of movedByBoth(sides, fitting, now, movers)) put(found)
  return { items: items(), edits: fitting.pieces.map((p) => p.edit) }
}
async function reliedIn(work: Work, branch: Opened): Promise<ReliedOn> {
  const all = new Map<string, Map<string, { readonly mark: string; readonly revision: number }>>()
  for (const { relied } of await work.tx.all(changeRows.reliedIn, { branch: branch.held.key.branch, artifact: branch.row.id })) for (const [file, places] of Relied.parse(relied ?? [])) {
    const its = all.get(file) ?? new Map<string, { readonly mark: string; readonly revision: number }>()
    all.set(file, its)
    for (const [place, mark] of places) its.set(place, mark)
  }
  return all
}
