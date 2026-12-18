import { pairLines } from '@office/core'
import { child, type Element } from '@office/ooxml'
import type { Chain } from '../model/inherit.ts'
import { order } from '../model/order.data.ts'
import { replaced } from '../model/pieces.ts'
import { bodyText, emptyBody, paragraphText, paragraphsOf } from '../model/text-body.ts'
import { ParagraphMerge, paragraphsWith, type Marks } from './merged-paragraph.ts'
import { sameMeaning } from './same-meaning.ts'
import { wordsIn } from './saving-program.ts'
import { overMaybe } from './three-way.ts'
import { boxWithoutNoise, type BothWords } from './words-without-noise.ts'

export interface ThreeBodies { readonly mine: Element | undefined; readonly gave: Element | undefined; readonly came: Element | undefined }
const line = (p: Element) => { const text = paragraphText(p); return { print: text, words: wordsIn(text) } }

function mergedParagraphs(mine: Element, gave: Element, came: Element, both: BothWords, marks: Marks): readonly Element[] {
  const ours = paragraphsOf(mine), old = paragraphsOf(gave), now = paragraphsOf(came), { oldOf } = pairLines(old.map(line), now.map(line)), ownOf = pairLines(ours.map(line), old.map(line)).oldOf, merge = new ParagraphMerge(both, marks), blank: Element = { name: 'a:p', attributes: {}, children: [] }
  const pairAt = (j: number): { readonly own: Element; readonly was: Element } | undefined => { const i = oldOf[j], was = i === undefined ? undefined : old[i], own = i === undefined ? undefined : ours[ownOf[i] ?? -1]; return was === undefined || own === undefined ? undefined : { own, was } }
  return now.map((p, j) => {
    const pair = pairAt(j)
    if (pair !== undefined) return merge.merged({ mine: pair.own, gave: pair.was, came: p, isNew: false })
    let like: { readonly own: Element; readonly was: Element } | undefined
    for (let before = j - 1, after = j + 1; like === undefined && (before >= 0 || after < now.length); before--, after++) like = pairAt(before) ?? pairAt(after)
    return merge.merged({ mine: like?.own ?? ours[0] ?? blank, gave: like?.was ?? old[0] ?? blank, came: p, isNew: true })
  })
}
export function mergedText({ mine, gave, came }: ThreeBodies, both: BothWords, marks: Marks, chains: { readonly gave: Chain; readonly came: Chain } | undefined): Element | undefined {
  if (gave === undefined && mine === undefined && came !== undefined && bodyText(came) === '') return undefined
  if (came === undefined || gave === undefined && mine === undefined) return came === undefined && gave !== undefined ? undefined : came
  const name = came.name === 'p:txBody' ? 'p:txBody' : 'a:txBody', ours = mine ?? emptyBody(name), old = gave ?? emptyBody(name)
  const paragraphs = mergedParagraphs(ours, old, came, both, marks), before = paragraphsOf(ours), same = paragraphs.length === before.length && paragraphs.every((p, i) => p === before[i])
  const box = { mine: child(ours, 'a:bodyPr'), gave: child(old, 'a:bodyPr'), came: child(came, 'a:bodyPr') }, list = { mine: child(ours, 'a:lstStyle'), gave: child(old, 'a:lstStyle'), came: child(came, 'a:lstStyle') }
  const nextBox = chains === undefined ? box.mine : overMaybe(box.mine, box.gave, boxWithoutNoise(box.gave, box.came, chains, both.precision)), nextList = both.precision.keepsItAll && !sameMeaning(list.gave, list.came) ? overMaybe(list.mine, list.gave, list.came) : list.mine
  const boxed = nextBox === box.mine ? ours : replaced(ours, ['a:bodyPr'], [nextBox ?? { name: 'a:bodyPr', attributes: {}, children: [] }], order.textBody), listed = nextList === list.mine ? boxed : replaced(boxed, ['a:lstStyle'], nextList === undefined ? [] : [nextList], order.textBody)
  return same ? listed : paragraphsWith(listed, paragraphs)
}
