import {
  child,
  childrenOf,
  element,
  elementsOf,
  isElement,
  mapElements,
  textOf,
  withAttributes,
  withChildren,
  without,
  type Element,
} from '@office/ooxml'
import { replacementRuns } from './replace-runs.ts'
import { linePairs } from './line-pairs.ts'
import { ownId } from './names.ts'
import { order } from './order.data.ts'
import { replaced } from './pieces.ts'

export interface Run {
  readonly kind: 'run' | 'break' | 'field'
  readonly element: Element
  readonly text: string
}
const runNames: readonly string[] = ['a:r', 'a:br', 'a:fld']
const isRun = (e: Element): boolean => runNames.includes(e.name)
export const runOf = (e: Element): Run =>
  e.name === 'a:br'
    ? { kind: 'break', element: e, text: '\v' }
    : { kind: e.name === 'a:fld' ? 'field' : 'run', element: e, text: textOf(child(e, 'a:t')) }
export const runsOf = (paragraph: Element): readonly Run[] => elementsOf(paragraph).filter(isRun).map(runOf)
export const paragraphText = (paragraph: Element): string =>
  runsOf(paragraph)
    .map((r) => r.text)
    .join('')
export const paragraphsOf = (body: Element | undefined): readonly Element[] => childrenOf(body, 'a:p')
export const bodyText = (body: Element | undefined): string => paragraphsOf(body).map(paragraphText).join('\n')

export const makeRun = (text: string, settings: Element | undefined): Element =>
  element('a:r', {}, [settings, element('a:t', {}, text === '' ? [] : [text])])
const makeBreak = (settings: Element | undefined): Element => element('a:br', {}, [settings])
const named = (settings: Element, name: 'a:rPr' | 'a:endParaRPr'): Element => ({ ...settings, name })
export const runSettings = (e: Element | undefined): Element | undefined => child(e, 'a:rPr')
const endSettings = (p: Element): Element | undefined => {
  const end = child(p, 'a:endParaRPr')
  return end === undefined ? undefined : named(end, 'a:rPr')
}

function piecesFor(text: string, settings: Element | undefined): readonly Element[] {
  return text
    .split('\v')
    .flatMap((part, i) => [
      ...(i === 0 ? [] : [makeBreak(settings)]),
      ...(part === '' ? [] : [makeRun(part, settings)]),
    ])
}
function cut(runs: readonly Run[], from: number, to: number): readonly Element[] {
  const kept: Element[] = []
  let at = 0
  for (const run of runs) {
    const start = Math.max(from, at),
      end = Math.min(to, at + run.text.length)
    if (run.text.length > 0 && start < end) {
      if (start === at && end === at + run.text.length) kept.push(run.element)
      else if (run.kind === 'run') kept.push(makeRun(run.text.slice(start - at, end - at), runSettings(run.element)))
    }
    at += run.text.length
  }
  return kept
}
export function withRuns(paragraph: Element, runs: readonly Element[]): Element {
  const others = paragraph.children.filter((c) => !isElement(c) || !isRun(c)),
    before = others.filter((c) => isElement(c) && c.name === 'a:pPr')
  return withChildren(paragraph, [...before, ...runs, ...others.filter((c) => !before.includes(c))])
}

export interface Spot {
  readonly paragraph: number
  readonly offset: number
}
export interface Stretch {
  readonly from: number
  readonly to: number
}
export function spotAt(paragraphs: readonly Element[], offset: number): Spot {
  let left = offset
  for (const [paragraph, p] of paragraphs.entries()) {
    const length = paragraphText(p).length
    if (left <= length || paragraph === paragraphs.length - 1) return { paragraph, offset: Math.min(left, length) }
    left -= length + 1
  }
  return { paragraph: 0, offset: 0 }
}
function wholeFields(paragraph: Element, from: number, to: number): Stretch {
  let at = 0,
    first = from,
    last = to
  for (const run of runsOf(paragraph)) {
    const end = at + run.text.length
    if (run.kind === 'field') {
      if (from > at && from < end) first = to === from ? end : at
      if (to > at && to < end) last = end
    }
    at = end
  }
  return { from: Math.min(first, last), to: last }
}
function settingsAt(paragraph: Element, offset: number, replacing: boolean): Element | undefined {
  const runs = runsOf(paragraph)
  let at = 0
  for (const run of runs) {
    const end = at + run.text.length
    if (replacing ? offset < end : offset <= end && run.text.length > 0) return runSettings(run.element)
    at = end
  }
  const last = runs.at(-1)
  return last === undefined ? endSettings(paragraph) : runSettings(last.element)
}

export function stretchedFrom(body: Element, stretch: Stretch): number {
  const paragraphs = paragraphsOf(body),
    start = spotAt(paragraphs, stretch.from),
    end = spotAt(paragraphs, stretch.to),
    p = paragraphs[start.paragraph]
  return p === undefined
    ? 0
    : stretch.from -
        start.offset +
        wholeFields(p, start.offset, start.paragraph === end.paragraph ? end.offset : start.offset).from
}
function styledLine(paragraph: Element, from: number, to: number, line: string): readonly Element[] {
  const selected = cut(runsOf(paragraph), from, to).map(runOf)
  if (selected.length < 2 || line === '' || selected.some((r) => r.kind === 'field'))
    return piecesFor(line, settingsAt(paragraph, from, to > from))
  const parts = replacementRuns(
    selected.map((r) => r.text),
    line,
  )
  return selected.flatMap((r, i) => piecesFor(parts[i] ?? '', runSettings(r.element)))
}
export function replaceStretch(body: Element, stretch: Stretch, text: string): Element {
  const paragraphs = paragraphsOf(body),
    start = spotAt(paragraphs, stretch.from),
    end = spotAt(paragraphs, stretch.to)
  const first = paragraphs[start.paragraph],
    last = paragraphs[end.paragraph]
  if (first === undefined || last === undefined)
    return withChildren(body, [
      ...body.children,
      ...text.split('\n').map((line) => element('a:p', {}, piecesFor(line, undefined))),
    ])
  const oneLine = start.paragraph === end.paragraph,
    from = wholeFields(first, start.offset, oneLine ? end.offset : start.offset).from
  const to = wholeFields(last, oneLine ? start.offset : end.offset, end.offset).to
  const settings = settingsAt(first, from, stretch.to > stretch.from),
    lines = text.split('\n')
  const head = cut(runsOf(first), 0, from),
    tail = cut(runsOf(last), to, Number.MAX_SAFE_INTEGER)
  const matched = lines.length === end.paragraph - start.paragraph + 1
  const finished = lines.map((line, i) => {
    const closing = i === lines.length - 1
    const original = matched
      ? (paragraphs[start.paragraph + i] ?? first)
      : closing && i > 0 && !oneLine && tail.length > 0
        ? last
        : first
    const left = i === 0 ? from : 0,
      right = closing ? to : paragraphText(original).length
    const inserted = matched ? styledLine(original, left, right, line) : piecesFor(line, settings)
    const next = withRuns(original, [...(i === 0 ? head : []), ...inserted, ...(closing ? tail : [])])
    if (runsOf(next).length > 0) return next
    const empty = matched ? settingsAt(original, left, right > left) : settings
    return empty === undefined
      ? next
      : withChildren(next, [...elementsOf(next).filter((c) => c.name !== 'a:endParaRPr'), named(empty, 'a:endParaRPr')])
  })
  let number = -1
  return withChildren(
    body,
    body.children.flatMap((c) => {
      if (!isElement(c) || c.name !== 'a:p') return [c]
      number++
      return number === start.paragraph ? finished : number > start.paragraph && number <= end.paragraph ? [] : [c]
    }),
  )
}

export function putInside(
  body: Element,
  { from, to }: Stretch,
  make: (settings: Element | undefined) => Element,
): Element | undefined {
  const paragraphs = paragraphsOf(body),
    start = spotAt(paragraphs, from),
    end = spotAt(paragraphs, to),
    p = paragraphs[start.paragraph]
  if (p === undefined || start.paragraph !== end.paragraph) return undefined
  const inside = wholeFields(p, start.offset, end.offset),
    runs = runsOf(p),
    next = withRuns(p, [
      ...cut(runs, 0, inside.from),
      make(settingsAt(p, inside.from, inside.to > inside.from)),
      ...cut(runs, inside.to, Number.MAX_SAFE_INTEGER),
    ])
  return withChildren(
    body,
    body.children.map((c) => (c === p ? next : c)),
  )
}

function changedPart(
  before: string,
  after: string,
): { readonly from: number; readonly to: number; readonly text: string } {
  let from = 0
  while (from < before.length && from < after.length && before[from] === after[from]) from++
  let back = 0
  while (
    back < before.length - from &&
    back < after.length - from &&
    before[before.length - 1 - back] === after[after.length - 1 - back]
  )
    back++
  const wordStart = (text: string, at: number): number => {
    let i = at
    while (i > 0 && /[\p{L}\p{N}\p{M}]/u.test(text[i - 1] ?? '')) i--
    return i
  }
  const half = (text: string, at: number): boolean =>
    /[\ud800-\udbff]/.test(text[at - 1] ?? '') && /[\udc00-\udfff]/.test(text[at] ?? '')
  const start = half(before, from) || half(after, from) ? from - 1 : wordStart(before, from)
  let end = before.length - back + (half(before, before.length - back) ? 1 : 0)
  while (end < before.length && /[\p{L}\p{N}\p{M}]/u.test(before[end] ?? '')) end++
  return { from: start, to: end, text: after.slice(start, after.length - (before.length - end)) }
}
const newLine = (paragraph: Element): Element =>
  withAttributes(
    mapElements(paragraph, (e) =>
      e.name === 'a:rPr' || e.name === 'a:endParaRPr' ? without(e, 'a:hlinkClick', 'a:hlinkMouseOver') : e,
    ),
    { [ownId]: undefined },
  )
export function replaceWhole(body: Element, text: string): Element {
  const lines = text.split('\n'),
    paragraphs = paragraphsOf(body)
  if (paragraphs.length === 0) return replaceStretch(body, { from: 0, to: 0 }, text)
  const pairs = linePairs(paragraphs.map(paragraphText), lines),
    next = lines.map((line, i) => {
      const pair = pairs[i],
        paragraph = paragraphs[pair?.like ?? 0] ?? element('a:p'),
        now = paragraphText(paragraph),
        within = element('a:txBody', {}, [paragraph])
      if (pair?.before === undefined)
        return newLine(paragraphsOf(replaceStretch(within, { from: 0, to: now.length }, line))[0] ?? paragraph)
      if (now === line) return paragraph
      const part = changedPart(now, line),
        whole = wholeFields(paragraph, part.from, part.to)
      return (
        paragraphsOf(replaceStretch(within, whole, line.slice(whole.from, line.length - (now.length - whole.to))))[0] ??
        paragraph
      )
    })
  const first = body.children.findIndex((c) => isElement(c) && c.name === 'a:p')
  return withChildren(body, [
    ...body.children.slice(0, first),
    ...next,
    ...body.children.slice(first).filter((c) => isElement(c) && c.name !== 'a:p'),
  ])
}

export function changeRuns(body: Element, stretch: Stretch, change: (settings: Element) => Element): Element {
  let at = 0
  return withChildren(
    body,
    body.children.map((c) => {
      if (!isElement(c) || c.name !== 'a:p') return c
      const runs = runsOf(c),
        length = runs.reduce((sum, r) => sum + r.text.length, 0),
        from = stretch.from - at,
        to = stretch.to - at,
        whole = from <= 0 && to >= length
      at += length + 1
      if (to < 0 || from > length || (from === to && length > 0) || (from === length && length > 0)) return c
      const inside = wholeFields(c, Math.max(0, from), Math.min(length, to))
      const styled = cut(runs, inside.from, inside.to).map((r) =>
        replaced(
          r,
          ['a:rPr'],
          [change(runSettings(r) ?? element('a:rPr', { lang: 'en-US' }))],
          r.name === 'a:fld' ? ['a:rPr', 'a:pPr', 'a:t'] : ['a:rPr', 'a:t'],
        ),
      )
      const next = withRuns(c, [...cut(runs, 0, inside.from), ...styled, ...cut(runs, inside.to, length)])
      const end = child(next, 'a:endParaRPr')
      if (!whole || (end === undefined && length > 0)) return next
      return replaced(
        next,
        ['a:endParaRPr'],
        [named(change(end === undefined ? element('a:rPr', { lang: 'en-US' }) : named(end, 'a:rPr')), 'a:endParaRPr')],
        order.paragraph,
      )
    }),
  )
}
export function changeParagraphs(body: Element, stretch: Stretch, change: (settings: Element) => Element): Element {
  let at = 0
  return withChildren(
    body,
    body.children.map((c) => {
      if (!isElement(c) || c.name !== 'a:p') return c
      const from = at,
        to = at + paragraphText(c).length
      at = to + 1
      if (to < stretch.from || from > stretch.to || (from === stretch.to && stretch.to > stretch.from)) return c
      const settings = change(child(c, 'a:pPr') ?? element('a:pPr')),
        plain = settings.children.length === 0 && Object.keys(settings.attributes).length === 0
      return replaced(c, ['a:pPr'], plain ? [] : [settings], order.paragraph)
    }),
  )
}

export const emptyBody = (name: 'p:txBody' | 'a:txBody'): Element =>
  element(name, {}, [element('a:bodyPr'), element('a:lstStyle'), element('a:p')])
export const bodyWith = (body: Element, text: string): Element => replaceWhole(body, text)
export const plainText = (text: string): string => text.replaceAll('\r\n', '\n').replaceAll('\r', '\n')
