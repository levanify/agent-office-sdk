import { at, child, element, elementsOf, numberAt, type Element } from '@office/ooxml'
import { inkIn, type Palette } from '../model/colour.ts'
import type { Chain } from '../model/inherit.ts'
import { order } from '../model/order.data.ts'
import { bodySettingsIn, readBody, type BodySettings } from '../model/read-body.ts'
import { fillIn, readFill, type Fill } from '../model/read-fill.ts'
import { merged, paragraphSettings, runSettingsOver } from '../model/text-layers.ts'
import { runSettings, runsOf } from '../model/text-body.ts'
import { replacedFonts } from './office-habits.data.ts'
import { alike, valueAt } from './same-meaning.ts'
import { withoutNoise, type Aspect, type Precision } from './without-noise.ts'

export interface WordsOn { readonly layers: readonly Element[]; readonly palette: Palette; readonly theme: Element | undefined }
export interface BothWords { readonly gave: WordsOn; readonly came: WordsOn; readonly precision: Precision }
const fills = ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'] as const

export function styleWords(reference: Element | undefined): Element | undefined {
  const index = reference?.attributes['idx'], [own] = reference === undefined ? [] : elementsOf(reference), face = index === 'major' ? '+mj-lt' : index === 'minor' ? '+mn-lt' : undefined
  return reference === undefined ? undefined : element('a:defRPr', {}, [own === undefined ? undefined : element('a:solidFill', {}, [own]), face === undefined ? undefined : element('a:latin', { typeface: face })])
}
function faceOf(settings: Element, theme: Element | undefined): string {
  const name = child(settings, 'a:latin')?.attributes['typeface'] ?? '+mn-lt', family = name === '' || name.startsWith('+mn') ? 'a:minorFont' : name.startsWith('+mj') ? 'a:majorFont' : undefined
  return family === undefined ? name : at(theme, 'a:themeElements', 'a:fontScheme', family, 'a:latin')?.attributes['typeface'] ?? family
}
const inkOfWords = (settings: Element, palette: Palette): Fill | undefined => {
  const fill = fillIn(settings)
  return fill === undefined ? { kind: 'solid', ink: { colour: palette.colours.get('tx1') ?? '#000000', opacity: 1 } } : readFill(fill, palette)
}
const plainBlack = { kind: 'solid', ink: { colour: '#000000', opacity: 1 } } as const
const isDark = (ink: unknown): boolean => /"colour":"#[0-4].[0-4].[0-4].","opacity":1\}/i.test(JSON.stringify(ink))
const channelsIn = (ink: Fill | undefined): readonly (readonly number[])[] => (ink?.kind === 'solid' ? [ink.ink.colour] : ink?.kind === 'gradient' ? ink.stops.map((s) => s.colour) : []).map((c) => [1, 3, 5].map((at) => Number.parseInt(c.slice(at, at + 2), 16)))
function isWithinGradient(ink: Fill | undefined, gradient: Fill | undefined): boolean {
  const [own] = channelsIn(ink), stops = gradient?.kind === 'gradient' ? channelsIn(gradient) : []
  return own !== undefined && ink?.kind === 'solid' && stops.length > 0 && own.every((n, i) => n >= Math.min(...stops.map((s) => s[i] ?? 0)) - 8 && n <= Math.max(...stops.map((s) => s[i] ?? 0)) + 8)
}
const link = (settings: Element | undefined, name: string): unknown => { const e = child(settings, name); return e === undefined || (e.attributes['r:id'] ?? '') === '' && (valueAt(e, 'action') ?? '') === '' ? undefined : [e.attributes['r:id'], valueAt(e, 'action'), valueAt(e, 'tooltip')] }

export function runsWithoutNoise(gave: Element | undefined, came: Element | undefined, around: { readonly gave: Element | undefined; readonly came: Element | undefined }, both: BothWords): Element | undefined {
  const paragraphs = { gave: paragraphSettings(both.gave.layers, around.gave), came: paragraphSettings(both.came.layers, around.came) }
  const whole = (e: Element | undefined, side: 'gave' | 'came'): Element => runSettingsOver(paragraphs[side], e)
  const isLink = (side: 'gave' | 'came'): boolean => !both.precision.keepsItAll && link(side === 'gave' ? gave : came, 'a:hlinkClick') !== undefined
  const attribute = (name: string, usual: string): Aspect => ({ attributes: [name], of: (e, side) => valueAt(whole(e, side), name) ?? usual })
  const aspects: readonly Aspect[] = [
    { attributes: ['sz'], of: (e, side) => (numberAt(whole(e, side), 'sz') ?? 1800) / 100 }, attribute('b', '0'), attribute('i', '0'), { attributes: ['u'], of: (e, side) => (isLink(side) ? 'sng' : valueAt(whole(e, side), 'u') ?? 'none') }, attribute('strike', 'noStrike'), attribute('cap', 'none'),
    { attributes: ['baseline'], of: (e, side) => (numberAt(whole(e, side), 'baseline') ?? 0) / 100_000 }, { attributes: ['spc'], of: (e, side) => (numberAt(whole(e, side), 'spc') ?? 0) / 100 },
    { elements: fills, of: (e, side) => { if (isLink(side) && isLink('gave')) return 'as links are'; const ink = inkOfWords(whole(e, side), both[side].palette), own = inkOfWords(whole(gave, 'gave'), both.gave.palette); return side === 'came' && !both.precision.keepsItAll && fillIn(gave) === undefined && alike(ink, plainBlack, 0) && isDark(own) || side === 'came' && !both.precision.keepsItAll && isWithinGradient(ink, own) ? own : ink } }, { elements: ['a:latin'], of: (e, side) => { const face = faceOf(whole(e, side), both[side].theme); return both.precision.keepsItAll ? face : replacedFonts[face] ?? face } },
    { elements: ['a:highlight'], of: (e, side) => inkIn(child(whole(e, side), 'a:highlight'), both[side].palette) }, { elements: ['a:hlinkClick'], of: (e) => (e === undefined ? undefined : link(e, 'a:hlinkClick')) },
  ]
  return withoutNoise(gave, came, aspects, order.runSettings, both.precision)
}

const spacing = (settings: Element, name: string, usual: number, size: number | undefined): unknown => {
  const e = child(settings, name), share = (numberAt(child(e, 'a:spcPct'), 'val') ?? usual) / 100_000, points = numberAt(child(e, 'a:spcPts'), 'val')
  return points !== undefined ? ['points', points / 100] : size === undefined || share === 0 ? [share === 0 ? 'points' : 'share', share] : ['points', share * size]
}
const importedSize = 12, importedMargin = 216_000
const bulletSigns = ['a:buNone', 'a:buAutoNum', 'a:buChar', 'a:buBlip'] as const
const bulletIn = (settings: Element): Element | undefined => elementsOf(settings).find((e) => bulletSigns.some((n) => n === e.name))
const bulletSays = (settings: Element): unknown => { const e = bulletIn(settings); return e === undefined || e.name === 'a:buNone' ? 'none' : [e.name, e.attributes['char'], e.attributes['type'], valueAt(e, 'startAt'), child(e, 'a:blip')?.attributes['r:embed']] }
const isSymbol = (settings: Element): boolean => /wingdings|symbol|webdings|zapf|marlett|monotype sorts/i.test(child(settings, 'a:buFont')?.attributes['typeface'] ?? '') || /[\uE000-\uF8FF]/.test(bulletIn(settings)?.attributes['char'] ?? '')
const shown = (settings: Element, say: () => unknown): unknown => (bulletSays(settings) === 'none' ? 'none' : say())
export function paragraphWithoutNoise(gaveWhole: Element, cameWhole: Element, both: BothWords): Element | undefined {
  const { keepsItAll } = both.precision, paragraphs = { gave: gaveWhole, came: cameWhole }, gave = child(gaveWhole, 'a:pPr'), came = child(cameWhole, 'a:pPr')
  if (!keepsItAll && runsOf(gaveWhole).length === 0 && runsOf(cameWhole).length === 0) return gave
  const whole = (e: Element | undefined, side: 'gave' | 'came'): Element => paragraphSettings(both[side].layers, e)
  const firstRun = (side: 'gave' | 'came'): Element => runSettingsOver(whole(child(paragraphs[side], 'a:pPr'), side), runSettings(runsOf(paragraphs[side])[0]?.element))
  const size = (side: 'gave' | 'came'): number | undefined => (keepsItAll ? undefined : (numberAt(firstRun(side), 'sz') ?? 1800) / 100)
  const bulletInk = (e: Element | undefined, side: 'gave' | 'came'): unknown => {
    const ink = inkIn(child(whole(e, side), 'a:buClr'), both[side].palette), followsText = !keepsItAll && side === 'came' && child(whole(gave, 'gave'), 'a:buClr') === undefined && (ink?.colour === '#000000' || alike(inkOfWords(firstRun(side), both[side].palette), { kind: 'solid', ink }, 0.01))
    return followsText ? undefined : ink
  }
  const gapOf = (name: string): Aspect['of'] => (e, side) => {
    const was = whole(gave, 'gave'), own = spacing(was, name, 0, size('gave')), now = spacing(whole(e, side), name, 0, size(side))
    return side === 'came' && !keepsItAll && alike(now, spacing(was, name, 0, importedSize), both.precision.by) ? own : now
  }
  const filledIn = !keepsItAll && gave?.attributes['marL'] === undefined && gave?.attributes['indent'] === undefined && numberAt(came, 'indent') === -importedMargin && (numberAt(came, 'marL') ?? 1) % importedMargin === 0
  const margin = (name: string): Aspect['of'] => (e, side) => (numberAt(whole(filledIn ? gave : e, filledIn ? 'gave' : side), name) ?? 0) / 12_700
  const aspects: readonly Aspect[] = [
    { attributes: ['lvl'], of: (e, side) => (keepsItAll ? valueAt(e, 'lvl') ?? '0' : [margin('marL')(e, side), margin('indent')(e, side)]) }, { attributes: ['marL'], of: margin('marL') }, { attributes: ['indent'], of: margin('indent') },
    { attributes: ['algn'], of: (e, side) => (valueAt(whole(e, side), 'algn') ?? 'l').replace(keepsItAll ? 'never' : 'justLow', 'just') }, { attributes: ['rtl'], of: (e, side) => valueAt(whole(e, side), 'rtl') ?? '0' },
    { elements: ['a:lnSpc'], of: (e, side) => spacing(whole(e, side), 'a:lnSpc', 100_000, undefined) }, { elements: ['a:spcBef'], of: gapOf('a:spcBef') }, { elements: ['a:spcAft'], of: gapOf('a:spcAft') },
    { elements: bulletSigns, of: (e, side) => { const says = bulletSays(whole(e, side)), now = bulletIn(whole(e, side)), sign = now?.name, letter = now?.attributes['char'] ?? ''; return !keepsItAll && sign === 'a:buChar' && (side === 'gave' ? /[\uE000-\uF8FF]/.test(bulletIn(whole(came, 'came'))?.attributes['char'] ?? '') || isSymbol(whole(gave, 'gave')) : /[\uE000-\uF8FF]/.test(letter)) ? 'a symbol' : says } },
    { elements: ['a:buClrTx', 'a:buClr'], of: (e, side) => { const all = whole(e, side); return shown(all, () => bulletInk(e, side)) } },
    { elements: ['a:buFontTx', 'a:buFont'], of: (e, side) => { const all = whole(e, side); return shown(all, () => keepsItAll && child(all, 'a:buFont')?.attributes['typeface']) } },
    { elements: ['a:buSzTx', 'a:buSzPct', 'a:buSzPts'], of: (e, side) => { const all = whole(e, side); return shown(all, () => [numberAt(child(all, 'a:buSzPct'), 'val') ?? 100_000, child(all, 'a:buSzPts')?.attributes['val']]) } },
  ]
  return withoutNoise(gave, came, aspects, order.paragraphSettings, both.precision)
}

const fitNames = ['a:noAutofit', 'a:normAutofit', 'a:spAutoFit'] as const
const isSqueezed = (gave: BodySettings, came: BodySettings, { keepsItAll, by }: Precision): boolean => !keepsItAll && Math.min(gave.insets.top - came.insets.top, gave.insets.bottom - came.insets.bottom) > by * 2
export function insetsSqueezed(gave: Element | undefined, came: Element | undefined, chains: { readonly gave: Chain; readonly came: Chain }, precision: Precision): boolean {
  return isSqueezed(readBody(merged(bodySettingsIn(chains.gave), gave, order.bodySettings)), readBody(merged(bodySettingsIn(chains.came), came, order.bodySettings)), precision)
}
export function boxWithoutNoise(gave: Element | undefined, came: Element | undefined, chains: { readonly gave: Chain; readonly came: Chain }, precision: Precision): Element | undefined {
  const settings = { gave: merged(bodySettingsIn(chains.gave), gave, order.bodySettings), came: merged(bodySettingsIn(chains.came), came, order.bodySettings) }, read = { gave: readBody(settings.gave), came: readBody(settings.came) }
  const aspect = (attributes: readonly string[], of: (side: 'gave' | 'came') => unknown): Aspect => ({ attributes, of: (_, side) => of(side) })
  const saysFit = (gave === undefined ? [] : elementsOf(gave)).some((e) => fitNames.some((n) => n === e.name))
  const squeezed = isSqueezed(read.gave, read.came, precision)
  const inset = (name: string, where: 'left' | 'top' | 'right' | 'bottom'): Aspect => aspect([name], (s) => (squeezed && (where === 'top' || where === 'bottom') ? 'made smaller by the program' : !precision.keepsItAll && read.came.insets[where] < 0 ? 'too small for its words' : read[s].insets[where]))
  const aspects: readonly Aspect[] = [
    inset('lIns', 'left'), inset('tIns', 'top'), inset('rIns', 'right'), inset('bIns', 'bottom'), aspect(['anchor'], (s) => read[s].anchor), aspect(['anchorCtr'], (s) => read[s].centred), aspect(['wrap'], (s) => (!precision.keepsItAll && came?.attributes['wrap'] === undefined ? 'not said' : read[s].wrap)),
    aspect(['vert'], (s) => valueAt(settings[s], 'vert') ?? 'horz'), aspect(['numCol'], (s) => read[s].columns.count), aspect(['spcCol'], (s) => (read[s].columns.count > 1 ? read[s].columns.gap : 0)), aspect(['rot'], (s) => read[s].rotation), { elements: fitNames, of: (_, side) => (precision.keepsItAll ? side === 'came' && read.came.fit === 'shrink' && read.came.scale.font === 1 && read.came.scale.spacing === 0 && !saysFit ? read.gave.fit : read[side].fit : saysFit && read[side].fit === 'grow' ? 'grow' : 'stays') },
  ]
  return withoutNoise(gave, came, aspects, order.bodySettings, { ...precision, by: precision.keepsItAll ? 0 : 0.15 })
}
