import { Schema } from 'effect'
import { UserText } from '@office/core'
import { at, child, elementsOf, numberAt, textOf, withChild, type Element } from '@office/ooxml'
import { carryLayout } from '../model/carry.ts'
import type { DeckChange } from '../model/changes.ts'
import type { DeckReader } from '../model/deck.ts'
import { layoutsOf, type LayoutChoice } from '../model/inherit.ts'
import { order } from '../model/order.data.ts'
import { keptXml } from '../model/parts.ts'
import { alike, sameMeaning } from './same-meaning.ts'
import type { Upload } from './taken-shape.ts'
import { differs, over } from './three-way.ts'

export function layoutFor(
  { taking, came }: Upload,
  path: string,
): { readonly path: string; readonly changes: readonly DeckChange[] } {
  return carryLayout(came, taking.work, path, taking.context)
}

interface DesignPair {
  readonly mine: string
  readonly gave: string
  readonly came: string
  readonly says: string
}
const nth = (all: readonly LayoutChoice[], layout: LayoutChoice): string =>
  `${layout.name} ${all.filter((l) => l.name === layout.name).indexOf(layout)}`
function designPairs({ taking, gave, came }: Upload): {
  readonly pairs: readonly DesignPair[]
  readonly gone: readonly string[]
  readonly added: readonly string[]
} {
  const now = layoutsOf(came),
    old = layoutsOf(gave),
    byName = new Map(now.map((l) => [nth(now, l), l])),
    pairs = new Map<string, DesignPair>(),
    gone: string[] = [],
    known = new Set<string>()
  const add = (gavePath: string | undefined, camePath: string | undefined, says: string): void => {
    if (
      gavePath !== undefined &&
      camePath !== undefined &&
      taking.work.part(gavePath) !== undefined &&
      !pairs.has(gavePath)
    )
      pairs.set(gavePath, { mine: gavePath, gave: gavePath, came: camePath, says })
  }
  for (const layout of old) {
    const key = nth(old, layout),
      next = byName.get(key)
    if (next === undefined) {
      gone.push(layout.name)
      continue
    }
    known.add(key)
    add(layout.path, next.path, `the layout "${layout.name}"`)
    add(layout.master, next.master, 'a slide master')
    add(gave.related(layout.master, 'theme'), came.related(next.master, 'theme'), 'the theme')
  }
  return { pairs: [...pairs.values()], gone, added: now.filter((l) => !known.has(nth(now, l))).map((l) => l.name) }
}
const withoutLists = (tree: Element): Element => ({
  ...tree,
  children: tree.children.filter((c) => typeof c === 'string' || c.name !== 'p:sldLayoutIdLst'),
})
const looks = (theme: Element | undefined): unknown => {
  const all = child(theme, 'a:themeElements')
  return [
    elementsOf(child(all, 'a:clrScheme') ?? { name: '', attributes: {}, children: [] }).map((c) => [
      c.name,
      (elementsOf(c)[0]?.attributes['lastClr'] ?? elementsOf(c)[0]?.attributes['val'])?.toUpperCase(),
    ]),
    ['a:majorFont', 'a:minorFont'].map((f) => at(all, 'a:fontScheme', f, 'a:latin')?.attributes['typeface']),
  ]
}

export function takenDesign(upload: Upload): void {
  const { taking, gave, came, parts, program } = upload,
    { pairs, gone, added } = designPairs(upload),
    changes: DeckChange[] = []
  if (!program.keepsItAll) {
    const other = pairs.some(
      (p) => p.says === 'the theme' && !alike(looks(gave.tree(p.gave)), looks(came.tree(p.came)), 0),
    )
    if (other || gone.length + added.length > 0)
      taking.note(
        `The theme or the layouts of the deck are different in the file from ${program.name}. The design was left as it was here`,
      )
    return
  }
  for (const pair of pairs) {
    const mine = taking.work.tree(pair.mine),
      old = gave.tree(pair.gave),
      now = came.tree(pair.came)
    if (mine === undefined || old === undefined || now === undefined) continue
    const before = withoutLists(old),
      after = parts.resembling(parts.inOurTerms(withoutLists(now)), before)
    if (!differs(before, after)) continue
    const brought = parts.bring(over(mine, { ...before, children: before.children }, after))
    changes.push(...brought.changes, {
      kind: 'partXml',
      path: Schema.decodeUnknownSync(UserText)(pair.mine),
      xml: keptXml(brought.tree),
    })
  }
  taking.put('putBack', changes, 'the design of the deck')
  if (gone.length > 0) taking.note(`Layouts were removed in Office (${gone.length}). They were kept here`)
  if (added.length > 0) {
    const used = new Set(
        came.slides.map((s) => layoutsOf(came).find((l) => l.path === came.related(s.path, 'slideLayout'))?.name),
      ),
      idle = added.filter((name) => !used.has(name)).length
    if (idle > 0) taking.note(`New layouts that no slide uses were not taken over (${idle})`)
  }
}

const size = (tree: Element | undefined): readonly (number | undefined)[] => [
  numberAt(child(tree, 'p:sldSz'), 'cx'),
  numberAt(child(tree, 'p:sldSz'), 'cy'),
]
const settings = ['p:custShowLst', 'p:defaultTextStyle', 'p:kinsoku', 'p:photoAlbum', 'p:embeddedFontLst'] as const
export function takenSettings({ taking, gave, came, parts, program }: Upload): void {
  const old = gave.tree(gave.main),
    now = came.tree(came.main),
    mine = taking.work.tree(taking.work.main),
    next = child(now, 'p:sldSz')
  if (old === undefined || now === undefined || mine === undefined) return
  if (next !== undefined && !alike(size(old), size(now), program.keepsItAll ? 0 : 1_000))
    taking.put(
      'putBack',
      [
        {
          kind: 'partXml',
          path: Schema.decodeUnknownSync(UserText)(taking.work.main),
          xml: keptXml(withChild(mine, next, order.presentation)),
        },
      ],
      'the size of the slides',
    )
  if (program.keepsItAll) {
    const first = now.attributes['firstSlideNum']
    if ((first ?? '1') !== (old.attributes['firstSlideNum'] ?? '1') && first !== mine.attributes['firstSlideNum']) {
      if (first === undefined || (/^\d+$/.test(first) && Number.isSafeInteger(Number(first))))
        taking.put(
          'putBack',
          [
            {
              kind: 'firstSlideNumber',
              ...(first === undefined ? {} : { value: Schema.decodeUnknownSync(UserText)(first) }),
            },
          ],
          'the first slide number',
        )
      else taking.note('The returned first slide number is not a whole number')
    }
    const ours = parts.resembling(parts.inOurTerms(now), old)
    if (settings.some((name) => child(now, name) !== undefined && !sameMeaning(child(old, name), child(ours, name))))
      taking.note(
        'Settings of the whole deck were changed in Office, such as a custom show or the fonts that are kept in the file. They were not taken over',
      )
    const show = (deck: DeckReader): Element | undefined =>
      child(deck.tree(deck.related(deck.main, 'presProps') ?? ''), 'p:showPr')
    if (differs(show(gave), show(came))) taking.note('How the show runs was changed in Office. That was not taken over')
  }
  const macros = (deck: DeckReader): string =>
    deck.paths
      .flatMap((p) => {
        const part = deck.part(p)
        return part?.type.endsWith('vbaProject') === true ? [parts.markIn(deck, p)] : []
      })
      .join()
  if (macros(gave) !== macros(came))
    taking.note('The macros of the file were changed or removed in Office. They were left as they were here')
  const comments = (deck: DeckReader): ReadonlySet<string> =>
      new Set(
        deck.paths.flatMap((p) =>
          /comments\+xml$/i.test(deck.part(p)?.type ?? '')
            ? elementsOf(deck.tree(p) ?? { name: '', attributes: {}, children: [] }).map((e) => textOf(e))
            : [],
        ),
      ),
    known = comments(gave),
    left = comments(came),
    written = [...left].filter((c) => !known.has(c)).length,
    removed = program.keepsItAll ? [...known].filter((c) => !left.has(c)).length : 0
  if (written > 0)
    taking.note(
      `Comments were written or answered in PowerPoint (${written}). They were not taken over. Copy them into the comments here if they matter`,
    )
  if (removed > 0)
    taking.note(`Comments were removed or changed in PowerPoint (${removed}). They were left as they were here`)
}
