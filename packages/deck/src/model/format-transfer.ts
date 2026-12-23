import { isRefusal, refuse } from '@office/core'
import {
  at,
  child,
  element,
  elementsOf,
  everyElement,
  mapElements,
  numberAt,
  withAttributes,
  withChildren,
  withChild,
  without,
  type Element,
} from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { chainOf, firstIn, lookOf, surroundings, type Chain, type Surroundings } from './inherit.ts'
import { order } from './order.data.ts'
import { readPiece, replaced } from './pieces.ts'
import { fillIn } from './read-fill.ts'
import { styleOf } from './read-look.ts'
import { bodyIn } from './shape-body.ts'
import { shapeAtAddress, textAt, type FoundShape } from './targets.ts'
import { bodyText, changeParagraphs, changeRuns, paragraphsOf, runSettings, runsOf } from './text-body.ts'
import { merged, paragraphSettings, runSettingsOver, styleLayers } from './text-layers.ts'

export const formatGroups = ['fill', 'line', 'effects', 'text', 'paragraph'] as const
export type FormatGroup = (typeof formatGroups)[number]

export function formatTarget(deck: DeckReader, address: string) {
  const place = shapeAtAddress(deck, address)
  if (isRefusal(place)) return place
  if (place.found.mark !== undefined) return refuse('invalid', 'Name a shape or cell rather than a linked value')
  if (place.found.cell !== undefined) return textAt(deck, address)
  if (
    place.shape.element.name === 'mc:AlternateContent' ||
    !['shape', 'text', 'picture', 'line'].includes(place.shape.kind)
  )
    return refuse('unsupported', 'Choose a text box, a shape, a line, a picture or a table cell')
  return place
}

export function groupsFor(place: FoundShape): readonly FormatGroup[] {
  if (place.found.cell !== undefined) return ['text', 'paragraph']
  if (place.shape.kind === 'picture') return ['fill', 'line', 'effects']
  if (place.shape.kind === 'line') return ['line', 'effects']
  return formatGroups
}

const fills: readonly string[] = ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill']
const effects: readonly string[] = ['a:effectLst', 'a:effectDag']
const runKeys: readonly string[] = ['sz', 'b', 'i', 'u', 'strike', 'kern', 'cap', 'spc', 'normalizeH', 'baseline']
const paragraphKeys: readonly string[] = [
  'marL',
  'marR',
  'lvl',
  'indent',
  'algn',
  'defTabSz',
  'rtl',
  'eaLnBrk',
  'fontAlgn',
  'latinLnBrk',
  'hangingPunct',
]
const runNames: readonly string[] = [
  'a:ln',
  'a:noFill',
  'a:solidFill',
  'a:gradFill',
  'a:blipFill',
  'a:pattFill',
  'a:grpFill',
  'a:effectLst',
  'a:effectDag',
  'a:highlight',
  'a:uLnTx',
  'a:uLn',
  'a:uFillTx',
  'a:uFill',
  'a:latin',
  'a:ea',
  'a:cs',
  'a:sym',
  'a:rtl',
]
const paragraphNames: readonly string[] = [
  'a:lnSpc',
  'a:spcBef',
  'a:spcAft',
  'a:buClrTx',
  'a:buClr',
  'a:buSzTx',
  'a:buSzPct',
  'a:buSzPts',
  'a:buFontTx',
  'a:buFont',
  'a:buNone',
  'a:buAutoNum',
  'a:buChar',
  'a:buBlip',
  'a:tabLst',
]

function sample(settings: Element, keys: readonly string[], names: readonly string[]) {
  return element(
    settings.name,
    Object.fromEntries(keys.map((k) => [k, settings.attributes[k]])),
    elementsOf(settings).filter((e) => names.includes(e.name)),
  )
}
function themed(chain: Chain, around: Surroundings, slot: string, list: string) {
  const ref = child(styleOf(chain), slot)
  const index = numberAt(ref, 'idx') ?? 0
  if (index <= 0 || !ref) return undefined
  const section = at(around.theme, 'a:themeElements', 'a:fmtScheme', index > 1000 ? 'a:bgFillStyleLst' : list)
  const choice = section === undefined ? undefined : elementsOf(section)[index - (index > 1000 ? 1001 : 1)]
  const colour = elementsOf(ref)[0]
  if (!choice || !colour) return choice
  return mapElements(choice, (e) =>
    e.name === 'a:schemeClr' && e.attributes['val'] === 'phClr'
      ? withChildren(colour, [...colour.children, ...e.children])
      : e,
  )
}

export function sourceFormat(deck: DeckReader, source: FoundShape) {
  const around = surroundings(deck, source.slide.path)
  if (!around) return refuse('invalid', 'The source slide is missing')
  const shape = source.shape.shown
  const chain = chainOf(around, shape)
  const body = bodyIn(source.shape, source.found.cell)
  const first = paragraphsOf(body)[0]
  const paragraph = paragraphSettings(
    styleLayers(around, source.found.cell === undefined ? shape : undefined),
    child(first, 'a:pPr'),
  )
  const run = first === undefined ? undefined : runsOf(first).find((r) => r.kind !== 'break')
  const settings = runSettingsOver(
    paragraph,
    run === undefined ? child(first, 'a:endParaRPr') : runSettings(run.element),
  )
  const fill =
    firstIn(chain, (s) => fillIn(lookOf(s))) ??
    themed(chain, around, 'a:fillRef', 'a:fillStyleLst') ??
    element('a:noFill')
  const line =
    [...chain.shapes]
      .reverse()
      .reduce<Element | undefined>(
        (now, s) => merged(now, child(lookOf(s), 'a:ln'), order.line),
        themed(chain, around, 'a:lnRef', 'a:lnStyleLst'),
      ) ?? element('a:ln', {}, [element('a:noFill')])
  const effect =
    firstIn(chain, (s) => child(lookOf(s), 'a:effectLst') ?? child(lookOf(s), 'a:effectDag')) ??
    child(themed(chain, around, 'a:effectRef', 'a:effectStyleLst'), 'a:effectLst') ??
    element('a:effectLst')
  return {
    fill,
    line,
    lineRef: at(shape, 'p:style', 'a:lnRef'),
    lineOverrides: child(lookOf(shape), 'a:ln'),
    effects: effect,
    text: sample(settings, runKeys, runNames),
    paragraph: sample(paragraph, paragraphKeys, paragraphNames),
  }
}
type Sample = Extract<ReturnType<typeof sourceFormat>, { readonly line: Element }>
export function transferable(e: Element): boolean {
  return !everyElement(e).some(
    (n) =>
      n.name === 'a:grpFill' || n.name === 'a:blip' || Object.keys(n.attributes).some((name) => name.startsWith('r:')),
  )
}

export function copiedLook(target: FoundShape, source: Sample, wanted: ReadonlySet<FormatGroup>) {
  const piece = readPiece(target.shape.element, 'look')
  let next = child(piece, 'p:spPr') ?? element('p:spPr'),
    style = child(piece, 'p:style')
  if (wanted.has('fill')) next = replaced(next, fills, [source.fill], order.shapeLook)
  if (wanted.has('line')) {
    if (style && source.lineRef && transferable(source.lineRef)) {
      style = withChild(style, source.lineRef, ['a:lnRef', 'a:fillRef', 'a:effectRef', 'a:fontRef'])
      next = replaced(next, ['a:ln'], source.lineOverrides ? [source.lineOverrides] : [], order.shapeLook)
    } else next = replaced(next, ['a:ln'], [source.line], order.shapeLook)
  }
  if (wanted.has('effects')) next = replaced(next, effects, [source.effects], order.shapeLook)
  return [next, style]
}
function restyled(
  current: Element,
  source: Element,
  keys: readonly string[],
  names: readonly string[],
  sequence: readonly string[],
) {
  const attributes = withAttributes(current, Object.fromEntries(keys.map((k) => [k, source.attributes[k]])))
  return merged(without(attributes, ...names), { ...source, name: current.name }, sequence) ?? attributes
}
export function copiedWords(body: Element, source: Sample, wanted: ReadonlySet<FormatGroup>) {
  const part = { from: 0, to: bodyText(body).length }
  const styled = wanted.has('text')
    ? changeRuns(body, part, (e) => restyled(e, source.text, runKeys, runNames, order.runSettings))
    : body
  return wanted.has('paragraph')
    ? changeParagraphs(styled, part, (e) =>
        restyled(e, source.paragraph, paragraphKeys, paragraphNames, order.paragraphSettings),
      )
    : styled
}
