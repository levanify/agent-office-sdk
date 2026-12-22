import { placeFrom, some, type NonEmpty, type Touch } from '@office/core'
import { chartStepTouches } from '@office/draw'
import { elementsOf, type Element } from '@office/ooxml'
import { chartsRead } from './charts.ts'
import { listsStyleOf } from './contents.ts'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import { bookmarkPlace, bookmarksUsed, lostAndMade } from './lost-contents.ts'
import { afterNow } from './neighbours.ts'
import { gapPlace, holderOf, madePlace, partPlace, slotPlace, titlePlace } from './places.ts'
import { keyOf, type Step, type Steps } from './steps.ts'
import { idsIn } from './story.ts'
import { idOf } from './tree.ts'
import { staysUsed } from './users-left.ts'
import { namesIn } from './users.ts'

type Placing = Extract<Step, { readonly kind: 'put' | 'move' }>
type Made = ReadonlySet<string>
const edges: ReadonlySet<string> = new Set(['w:hdr', 'w:ftr'])

function intoGap(doc: DocReader, step: Placing, made: Made): readonly Touch[] {
  const { inside } = step,
    after = step.after !== null && made.has(step.after) ? step.after : (afterNow(doc, step) ?? step.after),
    story = doc.storyOf(inside),
    joins: readonly Touch[] =
      story === undefined ||
      (inside === story.id && (story.container.name === 'w:footnotes' || story.container.name === 'w:endnotes'))
        ? []
        : [{ joins: gapPlace(inside, after) }]
  if (inside !== story?.id)
    return [
      { uses: placeFrom(`${doc.placeOf(inside)}/order`), what: 'content' },
      { uses: doc.placeOf(inside), what: 'existence' },
      ...joins,
    ]
  const edge: readonly Touch[] = story.path === doc.main ? [] : [{ uses: doc.placeOf(inside), what: 'existence' }]
  if (step.kind === 'move') return [...edge, ...joins]
  const { blocks } = story,
    at = after === null ? -1 : blocks.findIndex((b) => idOf(b) === after),
    next = blocks[at + 1],
    nextId = next === undefined ? undefined : idOf(next)
  return [
    {
      opens: [
        after === null || made.has(after) ? 'start' : doc.placeOf(after),
        nextId === undefined ? 'end' : doc.placeOf(nextId),
      ],
    },
    ...edge,
    ...joins,
  ]
}
function goesIn(old: Element, stays: ReadonlySet<string>): readonly BlockId[] {
  const id = idOf(old)
  return id !== undefined && !idsIn(old).some((own) => stays.has(own))
    ? [id]
    : elementsOf(old).flatMap((e) => goesIn(e, stays))
}
function makes(doc: DocReader, step: Step): readonly Touch[] {
  if (step.kind === 'put')
    return elementsOf(doc.treeOf(step))
      .flatMap((b) => idOf(b) ?? idsIn(b)[0] ?? [])
      .map((id) => ({ writes: madePlace(id), what: 'existence' }))
  const story = step.kind === 'part' && step.part?.xml !== undefined ? doc.treeOf({ xml: step.part.xml }) : undefined,
    id = story === undefined || !edges.has(story.name) ? undefined : idOf(story)
  return id === undefined ? [] : [{ writes: madePlace(id), what: 'existence' }]
}
function touchesOfOne(doc: DocReader, step: Step, made: Made): readonly Touch[] {
  switch (step.kind) {
    case 'instead': {
      const tree = doc.treeOf(step),
        now = doc.find(step.of),
        next = idOf(tree),
        becomes: readonly Touch[] =
          next === undefined || next === step.of ? [] : [{ writes: madePlace(next), what: 'existence' }]
      return made.has(step.of)
        ? becomes
        : [
            { writes: doc.placeOf(step.of), what: becomes.length === 0 ? 'content' : 'existence' },
            ...becomes,
            ...(now === undefined || now.name === 'w:p' || becomes.length > 0
              ? []
              : goesIn(now, new Set(idsIn(tree))).map((id): Touch => ({ writes: doc.placeOf(id), what: 'existence' }))),
          ]
    }
    case 'take':
      return step.ids.filter((id) => !made.has(id)).map((id) => ({ writes: doc.placeOf(id), what: 'existence' }))
    case 'move':
      return [
        ...step.ids
          .filter((id) => !made.has(id))
          .flatMap((id): readonly Touch[] => [
            { writes: doc.placeOf(id), what: 'format' },
            { joins: gapPlace(holderOf(doc, id), id) },
          ]),
        ...(made.has(step.inside) ? [] : intoGap(doc, step, made)),
      ]
    case 'put':
      return [...makes(doc, step), ...(made.has(step.inside) ? [] : intoGap(doc, step, made))]
    case 'slot': {
      const place = slotPlace(step.path, step.key)
      return [
        step.xml === null
          ? { writes: place, what: 'existence' }
          : step.shared === undefined
            ? { writes: place, what: 'content' }
            : { uses: place, what: 'content' },
      ]
    }
    case 'link':
    case 'source':
      return [{ writes: placeFrom(step.id), what: 'content' }]
    case 'anchor':
    case 'carry':
      return []
    case 'title':
      return [{ writes: titlePlace(), what: 'content' }]
    case 'chart':
      return chartStepTouches(chartsRead(doc), step.step)
    case 'part':
      return step.part === null ? [{ writes: partPlace(step.path), what: 'existence' }] : makes(doc, step)
    case 'relation':
      return step.to === null || step.to.external || step.shared === undefined
        ? []
        : [{ uses: partPlace(step.to.target), what: 'existence' }]
  }
}
interface Swap {
  readonly now: Element | undefined
  readonly next: readonly Element[]
}
function swapOf(doc: DocReader, step: Step): Swap {
  if (step.kind === 'instead') return { now: doc.find(step.of), next: [doc.treeOf(step)] }
  if (step.kind === 'put') return { now: undefined, next: elementsOf(doc.treeOf(step)) }
  if (step.kind !== 'slot' || step.xml === null) return { now: undefined, next: [] }
  const tree = doc.tree(step.path)
  return {
    now: tree === undefined ? undefined : elementsOf(tree).find((e) => keyOf(e) === step.key),
    next: [doc.treeOf({ xml: step.xml })],
  }
}
function namesNeeded(doc: DocReader, step: Step): readonly Touch[] {
  const { now, next } = swapOf(doc, step)
  if (next.length === 0) return []
  const had = now === undefined ? undefined : namesIn([now]),
    linked = now === undefined ? undefined : bookmarksUsed([now]),
    numbering = doc.related('numbering'),
    styles = doc.related('styles')
  return [
    ...[...namesIn(next).keys()].flatMap((key): readonly Touch[] => {
      const path = key.startsWith('w:style/') ? styles : key.startsWith('w:num/') ? numbering : undefined
      return path === undefined || had?.has(key) === true || (step.kind === 'slot' && step.key === key)
        ? []
        : [{ uses: slotPlace(path, key), what: 'existence' }]
    }),
    ...[...bookmarksUsed(next)].flatMap((name): readonly Touch[] =>
      linked?.has(name) === true ? [] : [{ uses: bookmarkPlace(name), what: 'existence' }],
    ),
  ]
}
const contentsPlace = 'contents'
function contentsTouched(doc: DocReader, steps: readonly Step[]): readonly Touch[] {
  const there = doc.contentsFields
  if (there.length === 0) return []
  const inside = new Set(there.flatMap((c) => c.paragraphs).map(idOf)),
    levelOf = (p: Element): boolean =>
      doc.formatting.paragraph(p).outline !== undefined || there.some((c) => listsStyleOf(doc, c.code, p))
  const written = steps
    .flatMap((s) => [
      ...(s.kind === 'instead' ? [s.of] : s.kind === 'take' || s.kind === 'move' ? s.ids : []),
      ...((s.kind === 'put' || s.kind === 'move') && s.after !== null ? [s.after] : []),
    ])
    .filter((id) => inside.has(id))
  const listOf = (p: Element | undefined): string =>
      JSON.stringify(p === undefined ? undefined : doc.formatting.paragraph(p).list),
    counts = (p: Element): boolean => levelOf(p) || doc.formatting.paragraph(p).list !== undefined
  const rests =
    steps.some(
      (s) => s.kind === 'instead' && doc.find(s.of)?.name === 'w:p' && listOf(doc.find(s.of)) !== listOf(doc.treeOf(s)),
    ) ||
    steps.some((s) =>
      s.kind === 'slot'
        ? /^w:(style|num|abstractNum)\//.test(s.key)
        : [
            ...(s.kind === 'instead'
              ? [doc.treeOf(s), doc.find(s.of)]
              : s.kind === 'put'
                ? elementsOf(doc.treeOf(s))
                : s.kind === 'take' || s.kind === 'move'
                  ? s.ids.map((id) => doc.find(id))
                  : []),
          ].some((e) => e !== undefined && doc.paragraphsOf(e).some(s.kind === 'instead' ? levelOf : counts)),
    )
  return [
    ...written.map((id): Touch => ({ writes: placeFrom(`${contentsPlace}/${id}`), what: 'meaning' })),
    ...(rests ? [{ uses: placeFrom(contentsPlace), what: 'meaning' } as const] : []),
  ]
}
export function touchesOf(doc: DocReader, { steps }: Steps): NonEmpty<Touch> {
  const made = new Set(
    steps
      .flatMap((s) =>
        s.kind === 'put'
          ? elementsOf(doc.treeOf(s)).flatMap(idsIn)
          : s.kind === 'part' && s.part?.xml !== undefined
            ? idsIn(doc.treeOf({ xml: s.part.xml }))
            : [],
      )
      .filter((id) => doc.storyOf(id) === undefined),
  )
  const stays = staysUsed(doc, steps),
    { lost, made: named } = lostAndMade(doc, steps),
    all = [
      ...steps.filter((s) => !stays(s)).flatMap((s) => [...touchesOfOne(doc, s, made), ...namesNeeded(doc, s)]),
      ...[...lost, ...named].map((place): Touch => ({ writes: place, what: 'existence' })),
      ...contentsTouched(doc, steps),
    ]
  return (
    some([...new Map(all.map((t) => [JSON.stringify(t), t])).values()]) ?? [{ uses: titlePlace(), what: 'existence' }]
  )
}
