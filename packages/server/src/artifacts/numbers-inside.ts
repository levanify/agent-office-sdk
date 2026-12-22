import {
  isRefusal,
  type EditPrincipal,
  type Context,
  type OldNumber,
  type Recorded,
  type Refusal,
  type SettleContext,
  type StoredEdit,
} from '@office/core'
import type { HeldFile } from './held.ts'
import type { Found } from './merged-parts.ts'
import type { PlacedLink } from './served-type.ts'

export interface Sides {
  readonly main: HeldFile
  readonly branch: HeldFile
}
export interface Newest {
  readonly edits: readonly StoredEdit[]
  readonly shown: ReadonlyMap<string, string>
  readonly told: ReadonlyMap<string, string>
}
const shownIn = ({ file }: HeldFile, ids: ReadonlySet<string>): ReadonlyMap<string, string> =>
  new Map(
    file
      .links()
      .filter((l) => ids.has(l.id))
      .map((l) => [l.id, l.shown]),
  )

export function linksInside({ main, branch }: Sides, files: ReadonlySet<string>): readonly PlacedLink[] {
  const had = new Set(main.file.links().map((l) => `${l.id} ${l.artifact} ${l.mark}`))
  return branch.file
    .links()
    .filter(
      (l) => files.has(l.artifact) && l.artifact !== main.key.artifact && !had.has(`${l.id} ${l.artifact} ${l.mark}`),
    )
}
interface Followed {
  readonly made: readonly Recorded[]
  readonly told: ReadonlyMap<string, string>
}
const whyAsked = (stands: readonly OldNumber[]): string =>
  `This number comes from another file of the draft, and ${stands.some((old) => old.why === 'other_labels') ? 'other labels stand beside its cell now, so it may be another number' : 'it is out of date there, or may be old'}`
function followed(
  { file }: HeldFile,
  ids: readonly string[],
  context: Context,
  settle: SettleContext,
  principal: EditPrincipal,
): Followed {
  const asks = (
    links: readonly string[],
    more: Readonly<Record<string, unknown>> = {},
    its = context,
  ): Recorded | Refusal => {
    const done = file.request([{ edit: 'updateLinks', links, ...more }], its, settle, { principal })
    return 'refusal' in done ? done.refusal : done
  }
  const all = asks(ids)
  if (!isRefusal(all)) return { made: [all], told: new Map() }
  const made: Recorded[] = [],
    told = new Map<string, string>()
  for (const id of ids) {
    const stands: OldNumber[] = [],
      plain = asks([id]),
      done = isRefusal(plain)
        ? asks(
            [id],
            { oldIsFine: true },
            {
              ...context,
              letStand: (old) => {
                stands.push(old)
              },
            },
          )
        : plain
    if (isRefusal(done)) {
      told.set(id, `This number stays as the draft shows it. ${done.message}`)
      continue
    }
    if (isRefusal(plain)) told.set(id, whyAsked(stands))
    made.push(done)
  }
  return { made, told }
}
export function withNewest(
  main: HeldFile,
  edits: readonly StoredEdit[],
  inside: readonly PlacedLink[],
  context: Context,
  settle: SettleContext,
  principal: EditPrincipal,
): Newest {
  const ids = new Set(inside.map((l) => l.id)),
    { file } = main,
    plain = { edits, shown: new Map<string, string>(), told: new Map<string, string>() }
  if (ids.size === 0 || edits.length === 0) return plain
  const tried = file.accept(edits, settle, { principal }, 'undo')
  if ('refusal' in tried) return plain
  const there = file
      .links()
      .filter((l) => ids.has(l.id))
      .map((l) => l.id),
    { made, told } =
      there.length === 0 ? { made: [], told: plain.told } : followed(main, there, context, settle, principal),
    shown = shownIn(main, ids)
  for (const one of [tried, ...made].toReversed()) file.takeBack(one)
  return { edits: [...edits, ...made.flatMap((m) => m.edits)], shown, told }
}
export function otherNumbers(
  { main }: Sides,
  inside: readonly PlacedLink[],
  { shown, told }: Newest,
): readonly Found[] {
  const now = new Map(main.file.links().map((l) => [l.id, l.shown]))
  return inside.flatMap((l): readonly Found[] => {
    const merged = shown.get(l.id),
      ours = now.get(l.id),
      why = told.get(l.id)
    return merged === undefined || (merged === l.shown && why === undefined)
      ? []
      : [
          {
            place: `number ${l.id}`,
            shownAt: l.shownAt,
            why:
              why ??
              'This number comes from another file of the draft, and after the merge it is another one than the draft shows',
            marks: l.mark,
            sides: {
              choices: ['draft'],
              comesFrom: [l.artifact],
              ...(ours === undefined ? {} : { main: { state: 'calculated', value: ours } }),
              draft: { state: 'calculated', value: l.shown },
              merged: { state: 'calculated', value: merged },
            },
          },
        ]
  })
}
