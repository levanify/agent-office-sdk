import { modelView } from '../model/model-view.ts'
import { diagramParts } from '../model/diagram-parts.ts'
import type { DiagramTree } from '../model/diagram-tree.ts'
import { timingOf, type SlideTiming } from '../model/transition.ts'
import { at, child, elementsOf } from '@office/ooxml'
import { paletteOf, type Palette } from '../model/colour.ts'
import type { DeckReader } from '../model/deck.ts'
import { findPlace } from '../model/address.ts'
import { chainOf, layoutsOf, lookOf, surroundings } from '../model/inherit.ts'
import { pictureTreatments, type PictureTreatments } from '../model/picture-effects.ts'
import { cropOf, type Crop } from '../model/picture.ts'
import { editableGradient } from '../model/shape-gradient.ts'
import { readFill, type GradientStop } from '../model/read-fill.ts'
import { effectsOf, fillOf, lineOf } from '../model/read-look.ts'
import { aboutShape, shapeElements, treeRoot } from '../model/shape-tree.ts'
import { placeholderOf, textBodyOf } from '../model/shapes.ts'
import { placeholderType } from '../model/inherit.ts'
import type { SlideEntry } from '../model/slides.ts'
import { stylesOf, usedStyle } from '../model/table-styles.ts'
import { officeStyle } from '../model/office-table-style.ts'
import { tableIn } from '../model/table-ids.ts'
import { bodyText } from '../model/text-body.ts'

export type Dash = 'solid' | 'dotted' | 'dashed' | 'dashDot' | 'longDash'
export type ArrowEnd = 'none' | 'arrow' | 'open' | 'circle' | 'diamond' | 'stealth'
export interface ShapeFacts {
  readonly model3d: ReturnType<typeof modelView>
  readonly diagram: DiagramTree | undefined
  readonly gradient: { readonly angle: number; readonly stops: readonly GradientStop[] } | undefined
  readonly fill: string | undefined
  readonly line:
    | {
        readonly colour: string
        readonly width: number
        readonly dash: Dash
        readonly start: ArrowEnd
        readonly end: ArrowEnd
      }
    | undefined
  readonly shadow: boolean
  readonly description: string
  readonly words: number
  readonly treatments: PictureTreatments | undefined
  readonly crop: Crop | undefined
  readonly table: (Readonly<Record<TableFlag, boolean>> & { readonly style: string }) | undefined
}
export const tableFlags = [
  'headingRow',
  'totalRow',
  'firstColumn',
  'lastColumn',
  'bandedRows',
  'bandedColumns',
] as const
export type TableFlag = (typeof tableFlags)[number]
const flagNames: Readonly<Record<TableFlag, string>> = {
  headingRow: 'firstRow',
  totalRow: 'lastRow',
  firstColumn: 'firstCol',
  lastColumn: 'lastCol',
  bandedRows: 'bandRow',
  bandedColumns: 'bandCol',
}
const dashOf = (name: string): Dash =>
  name === 'sysDot' || name === 'dot'
    ? 'dotted'
    : name === 'dash' || name === 'sysDash'
      ? 'dashed'
      : name === 'dashDot' || name === 'sysDashDot'
        ? 'dashDot'
        : name.startsWith('lgDash')
          ? 'longDash'
          : 'solid'
const ends: Readonly<Record<string, ArrowEnd>> = {
  triangle: 'arrow',
  arrow: 'open',
  oval: 'circle',
  diamond: 'diamond',
  stealth: 'stealth',
}
const endOf = (kind: string | undefined): ArrowEnd => (kind === undefined ? 'none' : (ends[kind] ?? 'none'))
const colour = (name: string): string => (name.startsWith('#') ? name : `#${name}`).slice(0, 7).toUpperCase()

export function shapeFacts(deck: DeckReader, entry: SlideEntry, id: string): ShapeFacts | undefined {
  const around = surroundings(deck, entry.path),
    shape = findPlace(deck, `${entry.id}/${id}`)?.shape
  if (around === undefined || shape === undefined) return undefined
  const palette = paletteOf(around),
    chain = chainOf(around, shape.shown),
    fill = fillOf(chain, around, palette, undefined),
    line = lineOf(chain, around, palette),
    table = tableIn(shape.shown),
    settings = child(table, 'a:tblPr'),
    style = table === undefined ? undefined : usedStyle(table)
  return {
    model3d: shape.kind === 'kept' ? modelView(deck, shape) : undefined,
    diagram: shape.kind === 'kept' ? diagramParts(deck, entry, shape.shown)?.tree : undefined,
    gradient:
      fill.kind === 'gradient' && editableGradient(lookOf(shape.shown)) !== undefined
        ? { angle: fill.angle, stops: fill.stops }
        : undefined,
    fill: fill.kind === 'solid' ? colour(fill.ink.colour) : fill.kind === 'none' ? undefined : 'other',
    line:
      line === undefined
        ? undefined
        : {
            colour: colour(line.ink.colour),
            width: Math.round(line.width * 100) / 100,
            dash: dashOf(line.dash),
            start: endOf(line.start?.kind),
            end: endOf(line.end?.kind),
          },
    treatments: shape.kind === 'picture' ? pictureTreatments(shape.shown, palette) : undefined,
    shadow: effectsOf(chain, around, palette).shadow !== undefined,
    description: aboutShape(shape.element)?.attributes['descr'] ?? '',
    words: bodyText(textBodyOf(shape.shown)).length,
    crop: shape.kind === 'picture' ? cropOf(child(shape.shown, 'p:blipFill')) : undefined,
    table:
      table === undefined
        ? undefined
        : {
            style:
              style === undefined
                ? ''
                : ((stylesOf(deck).find((s) => s.attributes['styleId'] === style) ?? officeStyle(style))?.attributes[
                    'styleName'
                  ] ?? ''),
            headingRow: on('headingRow'),
            totalRow: on('totalRow'),
            firstColumn: on('firstColumn'),
            lastColumn: on('lastColumn'),
            bandedRows: on('bandedRows'),
            bandedColumns: on('bandedColumns'),
          },
  }
  function on(flag: TableFlag): boolean {
    const value = settings?.attributes[flagNames[flag]]
    return value === '1' || value === 'true'
  }
}
export interface SlideFacts extends SlideTiming {
  readonly layout: string
  readonly layouts: readonly string[]
  readonly hidden: boolean
  readonly background: string | undefined
  readonly number: boolean
  readonly date: string | undefined
  readonly footer: string | undefined
  readonly section: string | undefined
  readonly begins: boolean
}
const footText = (deck: DeckReader, path: string, type: string): string | undefined => {
  const shape = shapeElements(treeRoot(deck.tree(path))).find((s) => {
    const ph = placeholderOf(s)
    return ph !== undefined && placeholderType(ph) === type
  })
  return shape === undefined ? undefined : bodyText(child(shape, 'p:txBody'))
}
export function layoutNames(deck: DeckReader, entry: SlideEntry | undefined): readonly string[] {
  const all = layoutsOf(deck),
    master =
      all.find((l) => l.path === (entry === undefined ? undefined : deck.related(entry.path, 'slideLayout')))?.master ??
      all[0]?.master
  return [...new Set(all.filter((l) => l.master === master).map((l) => l.name))]
}
export function slideFacts(deck: DeckReader, entry: SlideEntry): SlideFacts {
  const layout = layoutsOf(deck).find((l) => l.path === deck.related(entry.path, 'slideLayout')),
    tree = deck.tree(entry.path),
    around = surroundings(deck, entry.path),
    own = at(tree, 'p:cSld', 'p:bg', 'p:bgPr'),
    section = deck.sections.find((s) => s.id === entry.section)
  const found = own === undefined || around === undefined ? undefined : elementsOf(own)[0],
    fill = found === undefined || around === undefined ? undefined : readFill(found, paletteOf(around))
  return {
    ...timingOf(tree),
    layout: layout?.name ?? '',
    layouts: layoutNames(deck, entry),
    hidden: tree?.attributes['show'] === '0',
    background: fill?.kind === 'solid' ? colour(fill.ink.colour) : fill === undefined ? undefined : 'other',
    number: footText(deck, entry.path, 'sldNum') !== undefined,
    date: footText(deck, entry.path, 'dt'),
    footer: footText(deck, entry.path, 'ftr'),
    section: section?.name,
    begins: section !== undefined && deck.slides.find((s) => s.section === section.id)?.id === entry.id,
  }
}
const themeNames = [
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
  ] as const,
  inFile = ['tx1', 'bg1', 'tx2', 'bg2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'] as const
export interface ThemeColour {
  readonly name: (typeof themeNames)[number]
  readonly colour: string
}
export function themeColoursOf(deck: DeckReader, entry: SlideEntry | undefined): readonly ThemeColour[] {
  const around = entry === undefined ? undefined : surroundings(deck, entry.path),
    palette: Palette | undefined = around === undefined ? undefined : paletteOf(around)
  return palette === undefined
    ? []
    : themeNames.flatMap((name, i) => {
        const inChart = inFile[i],
          found = palette.colours.get(inChart ?? '')
        return found === undefined || inChart === undefined ? [] : [{ name, colour: colour(found) }]
      })
}
