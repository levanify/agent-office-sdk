import {
  attribute,
  child,
  childrenOf,
  element,
  elementsOf,
  numberAt,
  textOf,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { pulled, put } from './assembled.ts'

const themeColours = [
    'dark1',
    'light1',
    'dark2',
    'light2',
    'accent1',
    'accent2',
    'accent3',
    'accent4',
    'accent5',
    'accent6',
    'hyperlink',
    'followedHyperlink',
  ] as const,
  share = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1))
const inFile: ReadonlyMap<string, string> = new Map([
  ['dark1', 'tx1'],
  ['light1', 'bg1'],
  ['dark2', 'tx2'],
  ['light2', 'bg2'],
  ['hyperlink', 'hlink'],
  ['followedHyperlink', 'folHlink'],
])
const ThemeColour = taking({
  theme: Schema.Literals(themeColours),
  lighter: Schema.optional(share),
  darker: Schema.optional(share),
})
export type ThemeColour = Readonly<typeof ThemeColour.Type>
export const ChartColour = Schema.Union([
  Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/)).annotate({
    description: 'A fixed colour, such as #1F3A5F',
  }),
  ThemeColour,
]).annotate({ description: 'Prefer theme colours like {"theme":"accent1","lighter":0.4} to follow the file template.' })
export type Colour = string | ThemeColour
export const ColourOrNone = Schema.Union([ChartColour, Schema.Literal('none')]).annotate({
  description: 'none hides it',
})
export const dashNames = ['solid', 'dotted', 'dashed', 'dashDot', 'longDash'] as const
export type DashName = (typeof dashNames)[number]
const dashesInFile = {
  solid: 'solid',
  dotted: 'sysDot',
  dashed: 'dash',
  dashDot: 'dashDot',
  longDash: 'lgDash',
} as const
export const dashNamed = (inFile: string): DashName =>
  inFile === 'sysDot' || inFile === 'dot'
    ? 'dotted'
    : inFile === 'dash' || inFile === 'sysDash'
      ? 'dashed'
      : inFile === 'dashDot' || inFile === 'sysDashDot'
        ? 'dashDot'
        : inFile.startsWith('lgDash')
          ? 'longDash'
          : 'solid'
const darkAndLight: ReadonlyMap<string, string> = new Map([
  ['dk1', 'dark1'],
  ['lt1', 'light1'],
  ['dk2', 'dark2'],
  ['lt2', 'light2'],
  ['tx1', 'dark1'],
  ['bg1', 'light1'],
  ['tx2', 'dark2'],
  ['bg2', 'light2'],
  ['hlink', 'hyperlink'],
  ['folHlink', 'followedHyperlink'],
])
export const themeNamed = (code: string): string => darkAndLight.get(code) ?? code

const thousandths = (n: number): number => Math.round(n * 100_000)
export function colourElement(c: Colour): Element {
  if (typeof c === 'string') return element('a:srgbClr', { val: c.slice(1).toUpperCase() })
  const change =
    c.lighter !== undefined
      ? [element('a:lumMod', { val: thousandths(1 - c.lighter) }), element('a:lumOff', { val: thousandths(c.lighter) })]
      : c.darker !== undefined
        ? [element('a:lumMod', { val: thousandths(1 - c.darker) })]
        : []
  return element('a:schemeClr', { val: inFile.get(c.theme) ?? c.theme }, change)
}
export function solidColour(look: Element | undefined): Colour | undefined {
  const fill = child(look, 'a:solidFill'),
    fixed = attribute(child(fill, 'a:srgbClr'), 'val'),
    scheme = child(fill, 'a:schemeClr'),
    named = themeNamed(attribute(scheme, 'val') ?? ''),
    theme = themeColours.find((t) => t === named),
    share = (name: string): number | undefined => {
      const said = attribute(child(scheme, name), 'val')
      return said === undefined ? undefined : Number(said) / 100_000
    },
    light = share('a:lumOff'),
    dark = share('a:lumMod')
  if (fixed !== undefined) return `#${fixed}`
  if (theme === undefined) return undefined
  return light !== undefined ? { theme, lighter: light } : dark !== undefined ? { theme, darker: 1 - dark } : { theme }
}
export const solid = (c: Colour): Element => element('a:solidFill', {}, [colourElement(c)])
const none = (): Element => element('a:noFill')
const emptyLook = (): Element => element('c:spPr')
export const withFill = (look: Element | undefined, c: Colour): Element =>
  put('c:spPr', look ?? emptyLook(), c === 'none' ? none() : solid(c))
export interface LineChange {
  readonly colour?: Colour | undefined
  readonly width?: number | undefined
  readonly dash?: DashName | undefined
}
export function withLine(look: Element | undefined, change: LineChange): Element {
  const own = look ?? emptyLook(),
    before = child(own, 'a:ln') ?? element('a:ln')
  const coloured =
    change.colour === undefined
      ? before
      : change.colour === 'none'
        ? withChildren(pulled(before, 'a:solidFill', 'a:gradFill', 'a:pattFill', 'a:noFill'), [
            none(),
            ...elementsOf(pulled(before, 'a:solidFill', 'a:gradFill', 'a:pattFill', 'a:noFill')),
          ])
        : put('a:ln', before, solid(change.colour))
  const dashed =
    change.dash === undefined
      ? coloured
      : change.dash === 'solid'
        ? pulled(coloured, 'a:prstDash', 'a:custDash')
        : put('a:ln', coloured, element('a:prstDash', { val: dashesInFile[change.dash] }))
  return put(
    'c:spPr',
    own,
    change.width === undefined ? dashed : withAttributes(dashed, { w: Math.round(change.width * 12_700) }),
  )
}
export const withoutFill = (look: Element | undefined): Element | undefined =>
  look === undefined
    ? undefined
    : someLook(pulled(look, 'a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'))
export const withoutLine = (look: Element | undefined): Element | undefined =>
  look === undefined ? undefined : someLook(pulled(look, 'a:ln'))
export const someLook = (look: Element): Element | undefined =>
  look.children.length === 0 && Object.keys(look.attributes).length === 0 ? undefined : look

export interface WordChange {
  readonly size?: number | undefined
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  readonly colour?: Colour | undefined
  readonly font?: string | undefined
  readonly turned?: number | undefined
}
export function words(change: WordChange): Element {
  return withWords(
    element('c:txPr', {}, [
      element('a:bodyPr'),
      element('a:lstStyle'),
      element('a:p', {}, [element('a:pPr', {}, [element('a:defRPr')]), element('a:endParaRPr', { lang: 'en-US' })]),
    ]),
    change,
  )
}
const runChanged = (run: Element, change: WordChange): Element => {
  const sized = withAttributes(run, {
    ...(change.size === undefined ? {} : { sz: Math.round(change.size * 100) }),
    ...(change.bold === undefined ? {} : { b: change.bold }),
    ...(change.italic === undefined ? {} : { i: change.italic }),
  })
  const coloured = change.colour === undefined ? sized : put('a:rPr', sized, solid(change.colour))
  return change.font === undefined
    ? coloured
    : put(
        'a:rPr',
        put('a:rPr', coloured, element('a:latin', { typeface: change.font })),
        element('a:cs', { typeface: change.font }),
      )
}
const changedIn = (e: Element, name: string, change: (inside: Element) => Element): Element =>
  withChildren(
    e,
    e.children.map((c) => (typeof c !== 'string' && c.name === name ? change(c) : c)),
  )
function paragraphChanged(p: Element, change: WordChange): Element {
  const named = child(p, 'a:pPr') === undefined ? withChildren(p, [element('a:pPr'), ...p.children]) : p
  const styled = changedIn(named, 'a:pPr', (pPr) =>
    child(pPr, 'a:defRPr') === undefined
      ? withChildren(pPr, [...pPr.children, runChanged(element('a:defRPr'), change)])
      : changedIn(pPr, 'a:defRPr', (run) => runChanged(run, change)),
  )
  return ['a:r', 'a:fld'].reduce(
    (inside, name) =>
      changedIn(inside, name, (run) =>
        child(run, 'a:rPr') === undefined ? run : changedIn(run, 'a:rPr', (r) => runChanged(r, change)),
      ),
    styled,
  )
}
export function withWords(text: Element | undefined, change: WordChange): Element {
  if (text === undefined) return words(change)
  const turned =
    change.turned === undefined
      ? text
      : changedIn(text, 'a:bodyPr', (body) =>
          withAttributes(body, { rot: Math.round((change.turned ?? 0) * 60_000), vert: 'horz' }),
        )
  return changedIn(turned, 'a:p', (p) => paragraphChanged(p, change))
}
export const paragraphsOf = (text: Element | undefined): string =>
  childrenOf(text, 'a:p')
    .map((p) =>
      elementsOf(p)
        .filter((c) => c.name === 'a:r' || c.name === 'a:fld' || c.name === 'a:br')
        .map((c) =>
          c.name === 'a:br'
            ? '\n'
            : elementsOf(c)
                .filter((t) => t.name === 'a:t')
                .map((t) => textOf(t))
                .join(''),
        )
        .join(''),
    )
    .join('\n')
export function richText(text: string, like: Element | undefined): Element {
  const own = like ?? words({}),
    first = child(own, 'a:p'),
    style = child(child(first, 'a:pPr'), 'a:defRPr')
  const run = { ...(style ?? element('a:rPr')), name: 'a:rPr', attributes: { lang: 'en-US', ...style?.attributes } }
  const pPr = child(first, 'a:pPr')
  return element('c:rich', {}, [
    child(own, 'a:bodyPr') ?? element('a:bodyPr'),
    child(own, 'a:lstStyle') ?? element('a:lstStyle'),
    ...text
      .split('\n')
      .map((line) =>
        element('a:p', {}, [
          pPr,
          line === '' ? element('a:endParaRPr', run.attributes) : element('a:r', {}, [run, element('a:t', {}, [line])]),
        ]),
      ),
  ])
}
export const turnOf = (text: Element | undefined): number | undefined => {
  const units = numberAt(child(text, 'a:bodyPr'), 'rot'),
    up = attribute(child(text, 'a:bodyPr'), 'vert')
  return units === undefined || units === -60_000_000
    ? up === 'vert270'
      ? -90
      : up === 'vert'
        ? 90
        : undefined
    : units / 60_000 + (up === 'vert270' ? -90 : up === 'vert' ? 90 : 0)
}
