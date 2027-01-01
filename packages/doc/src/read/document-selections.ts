import { Result } from 'effect'
import { readAs, placeFrom, type EditsDone, type Place } from '@office/core'
import { everyElement, type Element } from '@office/ooxml'
import { addressOf, locate, writeSpot } from '../model/address.ts'
import { reachAfter } from '../model/carried-anchors.ts'
import type { DocReader } from '../model/doc.ts'
import { markOf, readBlockId, textOffset, type BlockId } from '../model/ids.ts'
import { readBlocks, readKept, Steps, type Step } from '../model/steps.ts'
import { idOf } from '../model/tree.ts'
import { blockIn } from './places.ts'

interface Reach {
  readonly from: number
  readonly to: number
}
interface Held {
  readonly block: BlockId
  readonly words: Reach | undefined
}
const written = (doc: DocReader, { block, words }: Held): Place =>
  placeFrom(
    doc.placeOf(block) +
      (words === undefined ? '' : `${words.to > words.from ? `/to_${words.to}` : ''}/at_${words.from}`),
  )
function wordsAt(place: string): Reach | undefined {
  const found = /(?:\/to_(\d+))?\/at_(\d+)$/.exec(place)
  if (found === null) return undefined
  const from = Number(found[2])
  return { from, to: Math.max(from, Number(found[1] ?? from)) }
}
function heldAt(doc: DocReader, place: string): Held | undefined {
  const id = blockIn(doc, placeFrom(place.replace(/(?:\/to_\d+)?\/at_\d+$/, '')))?.id
  return id === undefined ? undefined : { block: id, words: wordsAt(place) }
}
const paragraphOf = (doc: DocReader, block: BlockId): Element | undefined => {
  const found = doc.find(block)
  return found?.name === 'w:p' ? found : undefined
}
function at(doc: DocReader, address: string): Place | undefined {
  const spot = locate(doc, address)
  if (spot === undefined || spot.drawing !== undefined || spot.inside !== undefined) return undefined
  return paragraphOf(doc, spot.block) === undefined ? undefined : written(doc, { block: spot.block, words: spot.words })
}
function address(doc: DocReader, place: string): string | undefined {
  const held = heldAt(doc, place),
    paragraph = held === undefined ? undefined : paragraphOf(doc, held.block)
  if (held === undefined || paragraph === undefined) return undefined
  const { block, words } = held
  return addressOf(
    doc,
    writeSpot(
      words === undefined || words.to <= words.from
        ? { block }
        : {
            block,
            words: { from: textOffset(words.from), to: textOffset(words.to), was: markOf(doc.inline(paragraph).text) },
          },
    ),
  )
}

const stepsOf = (edits: EditsDone['edits']): readonly (readonly Step[])[] =>
  edits.map((e) => {
    const read = readAs(Steps, e.recorded)
    return Result.isSuccess(read) ? read.success.steps : []
  })
const treesOf = (step: Step): readonly Element[] =>
  step.kind === 'instead' ? [readKept(step.xml)] : step.kind === 'put' ? readBlocks(step.xml) : []
function textWritten(doc: DocReader, steps: readonly Step[], block: BlockId): string | undefined {
  for (const step of steps.toReversed())
    for (const tree of treesOf(step))
      for (const e of everyElement(tree)) if (e.name === 'w:p' && idOf(e) === block) return doc.inline(e).text
  return undefined
}
function follow(doc: DocReader, place: string, { edits, undo }: EditsDone): Place | undefined {
  const [, id] = /(?:^|\/)(k_[0-9A-Za-z]+)(?:\/to_\d+)?(?:\/at_\d+)?$/.exec(place) ?? [],
    start = readBlockId(id)
  if (start === undefined) return blockIn(doc, placeFrom(place)) === undefined ? undefined : placeFrom(place)
  const words = wordsAt(place)
  if (words === undefined) return doc.find(start) === undefined ? undefined : placeFrom(doc.placeOf(start))
  let block = start,
    reach = words,
    text = textWritten(doc, stepsOf(undo).flat(), block)
  for (const steps of stepsOf(edits)) {
    const carried = steps.find(
      (s) => s.kind === 'carry' && s.block === block && s.from <= reach.from && reach.to <= s.to,
    )
    if (carried?.kind === 'carry') {
      const by = carried.at - carried.from
      block = carried.into
      reach = { from: reach.from + by, to: reach.to + by }
      text = textWritten(doc, steps, block)
      continue
    }
    const next = textWritten(doc, steps, block)
    if (next === undefined) continue
    if (text !== undefined && next !== text) reach = keptIn(text, next, reach)
    text = next
  }
  return paragraphOf(doc, block) === undefined ? undefined : written(doc, { block, words: reach })
}
function keptIn(had: string, has: string, reach: Reach): Reach {
  const { from, to } = reachAfter(had, has, reach)
  return reach.to > reach.from && to > from ? { from, to } : { from: Math.min(from, to), to: Math.min(from, to) }
}
export const documentSelections = { at, address, follow } as const
