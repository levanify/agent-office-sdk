import { at, child, element, elementsOf, numberAt, type Element } from '@office/ooxml'
import { inkIn, type Palette } from '../model/colour.ts'
import type { Chain, Surroundings } from '../model/inherit.ts'
import { order } from '../model/order.data.ts'
import { bodySettingsIn, readBody } from '../model/read-body.ts'
import { fillIn, readFill } from '../model/read-fill.ts'
import { merged, paragraphSettings, runSettingsOver } from '../model/text-layers.ts'
import { valueAt } from './same-meaning.ts'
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
const inkOfWords = (settings: Element, palette: Palette): unknown => { const fill = fillIn(settings); return fill === undefined ? { kind: 'solid', ink: { colour: palette.colours.get('tx1') ?? '#000000', opacity: 1 } } : readFill(fill, palette) }
const link = (settings: Element, name: string): unknown => { const e = child(settings, name); return e === undefined ? undefined : [e.attributes['r:id'], valueAt(e, 'action'), valueAt(e, 'tooltip')] }

export function runsWithoutNoise(gave: Element | undefined, came: Element | undefined, around: { readonly gave: Element | undefined; readonly came: Element | undefined }, both: BothWords): Element | undefined {
  const paragraphs = { gave: paragraphSettings(both.gave.layers, around.gave), came: paragraphSettings(both.came.layers, around.came) }
  const whole = (e: Element | undefined, side: 'gave' | 'came'): Element => runSettingsOver(paragraphs[side], e)
  const attribute = (name: string, usual: string): Aspect => ({ attributes: [name], of: (e, side) => valueAt(whole(e, side), name) ?? usual })
  const aspects: readonly Aspect[] = [
    { attributes: ['sz'], of: (e, side) => (numberAt(whole(e, side), 'sz') ?? 1800) / 100 }, attribute('b', '0'), attribute('i', '0'), attribute('u', 'none'), attribute('strike', 'noStrike'), attribute('cap', 'none'),
    { attributes: ['baseline'], of: (e, side) => (numberAt(whole(e, side), 'baseline') ?? 0) / 100_000 }, { attributes: ['spc'], of: (e, side) => (numberAt(whole(e, side), 'spc') ?? 0) / 100 },
    { elements: fills, of: (e, side) => inkOfWords(whole(e, side), both[side].palette) }, { elements: ['a:latin'], of: (e, side) => faceOf(whole(e, side), both[side].theme) },
    { elements: ['a:highlight'], of: (e, side) => inkIn(child(whole(e, side), 'a:highlight'), both[side].palette) }, { elements: ['a:hlinkClick'], of: (e) => (e === undefined ? undefined : link(e, 'a:hlinkClick')) },
  ]
  return withoutNoise(gave, came, aspects, order.runSettings, both.precision)
}

const spacing = (settings: Element, name: string, usual: number): unknown => { const e = child(settings, name), share = numberAt(child(e, 'a:spcPct'), 'val'), points = numberAt(child(e, 'a:spcPts'), 'val'); return points !== undefined ? ['points', points / 100] : ['share', (share ?? usual) / 100_000] }
const bulletSigns = ['a:buNone', 'a:buAutoNum', 'a:buChar', 'a:buBlip'] as const
const bulletIn = (settings: Element): Element | undefined => elementsOf(settings).find((e) => bulletSigns.some((n) => n === e.name))
const bulletSays = (settings: Element): unknown => { const e = bulletIn(settings); return e === undefined || e.name === 'a:buNone' ? 'none' : [e.name, e.attributes['char'], e.attributes['type'], valueAt(e, 'startAt'), child(e, 'a:blip')?.attributes['r:embed']] }
const shown = (settings: Element, say: () => unknown): unknown => (bulletSays(settings) === 'none' ? 'none' : say())
export function paragraphWithoutNoise(gave: Element | undefined, came: Element | undefined, both: BothWords): Element | undefined {
  const whole = (e: Element | undefined, side: 'gave' | 'came'): Element => paragraphSettings(both[side].layers, e)
  const aspects: readonly Aspect[] = [
    { attributes: ['lvl'], of: (e) => valueAt(e, 'lvl') ?? '0' }, { attributes: ['marL'], of: (e, side) => (numberAt(whole(e, side), 'marL') ?? 0) / 12_700 }, { attributes: ['indent'], of: (e, side) => (numberAt(whole(e, side), 'indent') ?? 0) / 12_700 },
    { attributes: ['algn'], of: (e, side) => valueAt(whole(e, side), 'algn') ?? 'l' }, { attributes: ['rtl'], of: (e, side) => valueAt(whole(e, side), 'rtl') ?? '0' },
    { elements: ['a:lnSpc'], of: (e, side) => spacing(whole(e, side), 'a:lnSpc', 100_000) }, { elements: ['a:spcBef'], of: (e, side) => spacing(whole(e, side), 'a:spcBef', 0) }, { elements: ['a:spcAft'], of: (e, side) => spacing(whole(e, side), 'a:spcAft', 0) },
    { elements: bulletSigns, of: (e, side) => bulletSays(whole(e, side)) },
    { elements: ['a:buClrTx', 'a:buClr'], of: (e, side) => { const all = whole(e, side); return shown(all, () => inkIn(child(all, 'a:buClr'), both[side].palette)) } },
    { elements: ['a:buFontTx', 'a:buFont'], of: (e, side) => { const all = whole(e, side); return shown(all, () => child(all, 'a:buFont')?.attributes['typeface']) } },
    { elements: ['a:buSzTx', 'a:buSzPct', 'a:buSzPts'], of: (e, side) => { const all = whole(e, side); return shown(all, () => [numberAt(child(all, 'a:buSzPct'), 'val') ?? 100_000, child(all, 'a:buSzPts')?.attributes['val']]) } },
  ]
  return withoutNoise(gave, came, aspects, order.paragraphSettings, both.precision)
}

export interface BoxSide { readonly chain: Chain; readonly around: Surroundings }
const fitNames = ['a:noAutofit', 'a:normAutofit', 'a:spAutoFit'] as const
export function boxWithoutNoise(gave: Element | undefined, came: Element | undefined, chains: { readonly gave: Chain; readonly came: Chain }, precision: Precision): Element | undefined {
  const settings = { gave: merged(bodySettingsIn(chains.gave), gave, order.bodySettings), came: merged(bodySettingsIn(chains.came), came, order.bodySettings) }, read = { gave: readBody(settings.gave), came: readBody(settings.came) }
  const aspect = (attributes: readonly string[], of: (side: 'gave' | 'came') => unknown): Aspect => ({ attributes, of: (_, side) => of(side) })
  const aspects: readonly Aspect[] = [
    aspect(['lIns'], (s) => read[s].insets.left), aspect(['tIns'], (s) => read[s].insets.top), aspect(['rIns'], (s) => read[s].insets.right), aspect(['bIns'], (s) => read[s].insets.bottom), aspect(['anchor'], (s) => read[s].anchor), aspect(['anchorCtr'], (s) => read[s].centred), aspect(['wrap'], (s) => read[s].wrap),
    aspect(['vert'], (s) => valueAt(settings[s], 'vert') ?? 'horz'), aspect(['numCol'], (s) => read[s].columns.count), aspect(['spcCol'], (s) => (read[s].columns.count > 1 ? read[s].columns.gap : 0)), aspect(['rot'], (s) => read[s].rotation), { elements: fitNames, of: (_, side) => read[side].fit },
  ]
  return withoutNoise(gave, came, aspects, order.bodySettings, { ...precision, by: precision.keepsItAll ? 0 : 0.15 })
}
