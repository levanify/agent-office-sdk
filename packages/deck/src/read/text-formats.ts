import { bodySettingsIn, readBody } from '../model/read-body.ts'
import { writingMode } from '../model/writing-mode.ts'
import { Numbering, numberText } from '../layout/numbering.ts'
import { chainOf, surroundings } from '../model/inherit.ts'
import type { DeckReader } from '../model/deck.ts'
import type { TextPlace } from '../model/targets.ts'
import { styleLayers, paragraphSettings } from '../model/text-layers.ts'
import { attribute, child, childrenOf, flagAt, numberAt, shareAt, type Element } from '@office/ooxml'
import { inFile, numberings, sides, themeColours } from '../model/style-input.ts'
import { toPoints } from '../model/ids.ts'
import { paragraphsOf, runsOf, runSettings } from '../model/text-body.ts'

function hundredths(e: Element | undefined, key: string) {
  const value = numberAt(e, key)
  return value === undefined ? undefined : value / 100
}

function colour(parent: Element | undefined) {
  const rgb = child(parent, 'a:srgbClr'),
    fixed = attribute(rgb, 'val'),
    scheme = child(parent, 'a:schemeClr')
  const opacity = shareAt(child(rgb ?? scheme, 'a:alpha'), 'val')
  if (fixed !== undefined) return opacity === undefined ? '#' + fixed : { fixed: '#' + fixed, opacity }
  const name = attribute(scheme, 'val')
  const theme = themeColours.find((k) => (inFile.get(k) ?? k) === name)
  if (theme === undefined) return undefined
  const lighter = shareAt(child(scheme, 'a:lumOff'), 'val')
  const factor = shareAt(childrenOf(scheme, 'a:lumMod')[lighter === undefined ? 0 : 1], 'val')
  return {
    theme,
    lighter,
    darker: factor === undefined ? undefined : Math.round((1 - factor) * 100000) / 100000,
    opacity,
  }
}

function style(r: Element | undefined) {
  const type = attribute(child(r, 'a:latin'), 'typeface')
  const underline = attribute(r, 'u'),
    strike = attribute(r, 'strike'),
    base = shareAt(r, 'baseline')
  const highlight = colour(child(r, 'a:highlight'))
  return {
    font: type === '+mj-lt' ? 'heading' : type === '+mn-lt' ? 'body' : type,
    size: hundredths(r, 'sz'),
    bold: flagAt(r, 'b'),
    italic: flagAt(r, 'i'),
    colour: colour(child(r, 'a:solidFill')),
    highlight: typeof highlight === 'string' ? highlight : undefined,
    underline: underline === undefined ? undefined : underline !== 'none',
    strike: strike === undefined ? undefined : strike !== 'noStrike',
    raised: base === undefined || base === 0 ? undefined : base > 0 ? 'super' : 'sub',
    spacing: hundredths(r, 'spc'),
    capitals: attribute(r, 'cap'),
  }
}

function bulletOf(p: Element | undefined) {
  if (child(p, 'a:buNone')) return 'none'
  const sign = attribute(child(p, 'a:buChar'), 'char'),
    ink = colour(child(p, 'a:buClr'))
  if (sign !== undefined) return { sign, font: attribute(child(p, 'a:buFont'), 'typeface'), colour: ink }
  const auto = child(p, 'a:buAutoNum')
  if (auto === undefined) return undefined
  const numbers = Object.entries(numberings).find(([key]) => key === (auto.attributes['type'] ?? 'arabicPeriod'))?.[1]
  return numbers === undefined ? undefined : { numbers, from: numberAt(auto, 'startAt'), colour: ink }
}

function paragraphStyle(p: Element | undefined) {
  const left = numberAt(p, 'marL'),
    indent = numberAt(p, 'indent'),
    level = numberAt(p, 'lvl')
  const points = (name: string) => hundredths(child(child(p, name), 'a:spcPts'), 'val')
  const exact = points('a:lnSpc')
  return {
    align: Object.entries(sides).find(([, value]) => value === attribute(p, 'algn'))?.[0],
    spaceBefore: points('a:spcBef'),
    spaceAfter: points('a:spcAft'),
    lineSpacing: exact === undefined ? shareAt(child(child(p, 'a:lnSpc'), 'a:spcPct'), 'val') : { points: exact },
    indent: left === undefined ? undefined : toPoints(left),
    hanging: indent === undefined ? undefined : -toPoints(indent),
    level: level === undefined ? undefined : level + 1,
    bullet: bulletOf(p),
    rightToLeft: flagAt(p, 'rtl'),
  }
}

export function textFormats(deck: DeckReader, { body, shape, slide, found }: TextPlace) {
  const around = surroundings(deck, slide.path)
  const layers = around === undefined ? [] : styleLayers(around, found.cell === undefined ? shape.shown : undefined)
  const bodySettings =
    found.cell === undefined
      ? readBody(around ? bodySettingsIn(chainOf(around, shape.shown)) : child(body, 'a:bodyPr'))
      : undefined
  const sequence = new Numbering()
  let start = 0
  return paragraphsOf(body).flatMap((p, index) => {
    const direct = child(p, 'a:pPr')
    const shared = paragraphStyle(direct)
    const settings = paragraphSettings(layers, direct)
    const level = shared.level ?? 1
    const runs = runsOf(p)
    const empty = runs.every((r) => r.text === '')
    const counter = sequence.next(level - 1, settings, empty)
    const marker =
      counter === undefined
        ? attribute(child(settings, 'a:buChar'), 'char')
        : numberText(counter.scheme, counter.number).text
    const indent = toPoints(numberAt(settings, 'marL') ?? 0)
    const display = {
      writingMode: bodySettings ? writingMode(bodySettings) : undefined,
      warp: bodySettings?.warp,
      rightToLeft: flagAt(settings, 'rtl') ?? false,
      level,
      indent,
      hanging: Math.min(indent, -toPoints(numberAt(settings, 'indent') ?? 0)),
      marker: empty ? null : (marker ?? null),
    }
    const entries =
      runs.length === 0
        ? [{ kind: 'empty', text: '', settings: child(p, 'a:endParaRPr') }]
        : runs.map((r) => ({ kind: r.kind, text: r.text, settings: runSettings(r.element) }))
    const formats = entries.map(({ kind, text, settings }) => {
      const from = start
      start += text.length
      return {
        paragraph: index + 1,
        from,
        to: start,
        text,
        kind,
        style: style(settings),
        paragraphStyle: shared,
        display,
      }
    })
    start++
    return formats
  })
}
