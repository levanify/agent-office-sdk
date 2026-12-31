import { byDefault, isRefusal, refuse, type Refusal } from '@office/core'
import { Schema } from 'effect'
import { mayOpenDraft, notThere } from '../access/roles.ts'
import type { Elsewhere } from '../artifacts/merged-parts.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { person } from '../store/person.ts'
import { reviewItem, type Held, type ReviewItem } from '../store/review-item.ts'
import type { Answer, Call } from './handler.ts'
import { handoverOf, type Handover } from './handing-over.ts'
import { decisionBy } from './past.ts'
import { agreedAt, agreedPlace, anotherFile, reviewOf, type ReviewedVersion } from './reviewing.ts'

function decision(
  { choice, decided_by: who, by_agent: agent }: ReviewItem,
  names: ReadonlyMap<string, string>,
): object {
  if (choice === null) return {}
  if (who === null) return { choice }
  const { by, via, why, handedOverBy } = decisionBy({ person: who, agent: agent ?? undefined }, names)
  return { choice, decidedBy: by, decidedVia: via, ...(why === undefined ? {} : { decidedWhy: why, handedOverBy }) }
}
async function openTo(work: Work, files: readonly string[]): Promise<ReadonlySet<string>> {
  const all = await Promise.all([...new Set(files)].map(async (file) => ({ file, about: await work.about(file) })))
  return new Set(all.flatMap(({ file, about }) => (isRefusal(about) || about.role === undefined ? [] : [file])))
}
const placesIn = ({ shown }: ReviewItem | Held): readonly Elsewhere[] =>
  Schema.decodeUnknownSync(
    Schema.Struct({
      elsewhere: byDefault(Schema.Array(Schema.Struct({ file: Schema.String, shownAt: Schema.String })), []),
    }),
  )(shown).elsewhere
export const comesFrom = ({ shown }: ReviewItem | Held): readonly string[] =>
  Schema.decodeUnknownSync(Schema.Struct({ comesFrom: byDefault(Schema.Array(Schema.String), []) }))(shown).comesFrom
function shownTo(item: ReviewItem | Held, open: ReadonlySet<string>): object {
  const { elsewhere: _all, comesFrom: _from, main, merged, ...rest } = item.shown,
    all = placesIn(item),
    [first] = all,
    seen = all.filter((p) => open.has(p.file))
  const place =
    all.length === 0 || seen.length < all.length
      ? item.shown_at
      : all.length === 1 && first !== undefined
        ? first.shownAt
        : `${item.shown_at} (${seen
            .slice(0, 8)
            .map((p) => p.shownAt)
            .join(', ')})`
  return {
    ...rest,
    ...(main === undefined || seen.length < all.length ? {} : { main }),
    ...(merged === undefined || !comesFrom(item).every((f) => open.has(f)) ? {} : { merged }),
    place,
  }
}
const filesNamed = (all: readonly (ReviewItem | Held)[]): readonly string[] =>
  all.flatMap((i) => [...placesIn(i).map((p) => p.file), ...comesFrom(i)])
const part = ({ who }: Call, state: string, handed: Handover | undefined): object =>
  state !== 'review' || who.only_reads
    ? {}
    : { youMay: who.kind === 'web' || handed !== undefined ? 'decide' : 'suggest' }
interface Asked {
  readonly draft?: string | undefined
  readonly place?: string | undefined
  readonly after?: string | undefined
  readonly limit: number
}
async function heldIn(
  work: Work,
  opened: About,
  draft: string,
  item: string,
  { after = '0', limit }: Asked,
): Promise<Answer['body'] | Refusal> {
  const from = Number(after),
    found = Number.isSafeInteger(from)
      ? await work.tx.all(reviewItem.rest, { id: item, draft, artifact: opened.row.id, after: from, most: limit + 1 })
      : [],
    page = found.slice(0, limit),
    open = await openTo(work, filesNamed(page)),
    last = page.at(-1)
  if (last === undefined)
    return refuse(
      'not_found',
      'There is no question with this ID that holds several places, or no more of them. Look at the draft again',
    )
  return {
    title: opened.row.title,
    draft,
    clashes: page.map((one) => ({ ...shownTo(one, open), item, why: one.why })),
    ...(found.length > limit ? { next: String(last.number) } : {}),
  }
}
export async function readDraft(
  work: Work,
  call: Call,
  opened: About,
  asked: Asked,
): Promise<Answer['body'] | Refusal> {
  const { draft: id, place } = asked
  if (id === undefined) return refuse('invalid', 'Name the "draft"')
  const its = await work.tx.one(draft.one, { id }),
    no = mayOpenDraft(its, opened),
    file = opened.row.id
  if (no !== undefined || its === undefined) return no ?? notThere()
  if (place !== undefined) return heldIn(work, opened, id, place, asked)
  const versions: ReviewedVersion[] = []
  const all = await work.tx.all(reviewItem.of, { draft: id }),
    handed = await handoverOf(work, its),
    inFile = all.filter((i) => i.artifact_id === file),
    items = inFile.filter((i) => i.place !== agreedPlace),
    alsoIn: object[] = [],
    notes: string[] = []
  const names = new Map(
    (
      await work.tx.all(person.some, {
        ids: [...new Set(inFile.flatMap((i) => [i.decided_by ?? [], i.by_agent?.handedBy ?? []].flat()))],
      })
    ).map((p) => [p.id, p.name]),
  )
  for (const { artifact_id: other, revision } of await work.tx.all(draftFile.of, { draft: id })) {
    const by =
      other === file
        ? inFile.find((i) => i.place === agreedPlace && i.based_on === agreedAt(revision))?.decided_by
        : undefined
    if (by !== undefined && by !== null)
      notes.push(`${names.get(by) ?? 'Somebody'} agreed to what the draft does in this file`)
    const open = all.filter((i) => i.artifact_id === other && i.choice === null).length,
      about = other === file ? undefined : await work.about(other),
      isShut = about !== undefined && (isRefusal(about) || mayOpenDraft(its, about) !== undefined)
    if (isShut && !notes.includes(anotherFile)) notes.push(anotherFile)
    if (other === file) versions.push({ id: file, revision, fileRevision: opened.row.revision })
    if (about !== undefined && !isRefusal(about) && !isShut) {
      const pair = { id: other, revision, fileRevision: about.row.revision }
      versions.push(pair)
      alsoIn.push({ ...pair, title: about.row.title, open })
    }
  }
  const open = await openTo(work, filesNamed(items))
  return {
    review: reviewOf(id, versions),
    title: opened.row.title,
    draft: id,
    draftState: its.state,
    fileRevision: opened.row.revision,
    ...part(call, its.state, handed),
    ...(handed === undefined ? {} : { handedOver: { by: handed.by, at: handed.at } }),
    ...(alsoIn.length === 0 ? {} : { alsoIn }),
    ...(notes.length === 0 ? {} : { notes }),
    clashes: items.map((i) => ({
      ...shownTo(i, open),
      item: i.id,
      why: i.why,
      ...(i.holds === 0 ? {} : { holds: i.holds }),
      ...decision(i, names),
      ...(i.suggestion === null
        ? {}
        : { suggests: i.suggestion.choice, suggestsWhy: i.suggestion.why, suggestedBy: i.suggestion.by }),
    })),
  }
}
