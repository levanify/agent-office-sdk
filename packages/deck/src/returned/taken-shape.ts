import { child, elementsOf, isElement, mapElements, withAttributes, withChildren, type Element } from '@office/ooxml'
import type { DeckReader } from '../model/deck.ts'
import type { ShapeId, SlideId } from '../model/ids.ts'
import { chainOf, lookOf } from '../model/inherit.ts'
import { order } from '../model/order.data.ts'
import { cropOf } from '../model/picture.ts'
import { readFill } from '../model/read-fill.ts'
import { styleOf } from '../model/read-look.ts'
import { pieceChange } from '../model/shape-changes.ts'
import { shapeAt } from '../model/shape-tree.ts'
import { rowIds, tableIn } from '../model/table-ids.ts'
import { styleLayers } from '../model/text-layers.ts'
import type { CameParts } from './came-parts.ts'
import type { FollowingMarks } from './following-marks.ts'
import { lookWithoutNoise } from './look-without-noise.ts'
import { gridIsRegular, mergedTable } from './merged-table.ts'
import { mergedText } from './merged-text.ts'
import { sameMeaning, valueAt } from './same-meaning.ts'
import type { Program } from './saving-program.ts'
import type { SeenSlide } from './seen-slide.ts'
import { hasChart, takenChart } from './taken-chart.ts'
import type { Ordinary, TakingOver } from './taking-over.ts'
import { differs, overMaybe } from './three-way.ts'
import { withoutNoise, type Aspect, type Precision } from './without-noise.ts'
import { insetsSqueezed, styleWords, type WordsOn } from './words-without-noise.ts'

export interface Upload { readonly taking: TakingOver; readonly parts: CameParts; readonly marks: FollowingMarks; readonly program: Program; readonly precision: Precision; readonly gave: DeckReader; readonly came: DeckReader }
export interface ShapePair {
  readonly slide: SlideId
  readonly id: ShapeId
  readonly name: string
  readonly gave: { readonly on: SeenSlide; readonly shape: Element; readonly id: ShapeId }
  readonly came: { readonly on: SeenSlide; readonly shape: Element; readonly id: ShapeId }
}
const unnumbered = (e: Element): Element => mapElements(e, (c) => (c.name === 'p:cNvPr' ? withAttributes(c, { id: undefined }) : c))
const aboutOf = (e: Element): Element | undefined => elementsOf(e).find((c) => c.name.startsWith('p:nv') && c.name.endsWith('Pr'))
const bareLook = (e: Element): Element | undefined => { const look = lookOf(e); return look === undefined ? undefined : withChildren(look, look.children.filter((c) => !isElement(c) || c.name !== 'a:xfrm')) }
const wordsOn = ({ around, palette }: SeenSlide, shape: Element): WordsOn => ({ layers: styleLayers(around, shape, styleWords(child(styleOf(chainOf(around, shape)), 'a:fontRef'))), palette, theme: around.theme })

const targetOf = (fill: Element | undefined): string | undefined => { const blip = child(fill, 'a:blip'), target = valueAt(blip, 'r:embed') ?? valueAt(blip, 'r:link'); return target === '' ? undefined : target }
export class ShapeTaking {
  readonly #upload: Upload
  constructor(upload: Upload) { this.#upload = upload }
  readonly take = (found: ShapePair): void => {
    const pair: ShapePair = { ...found, came: { ...found.came, shape: this.#upload.parts.resembling(found.came.shape, found.gave.shape) } }, { gave, came } = pair
    if (sameMeaning(gave.shape, came.shape) && sameMeaning(gave.on.around.layout, came.on.around.layout)) return
    const mine = this.#mine(pair)
    if (mine === undefined) return
    if (mine.name === 'mc:AlternateContent' || mine.name === 'p:contentPart' || gave.shape.name === 'mc:AlternateContent') { this.#whole(pair, mine); return }
    this.#about(pair, mine)
    if (mine.name !== gave.shape.name || came.shape.name !== gave.shape.name) {
      if (mine.name !== gave.shape.name && came.shape.name === gave.shape.name && differs(child(gave.shape, 'p:blipFill'), child(came.shape, 'p:blipFill'))) this.#upload.taking.note(`The picture of "${pair.name}" was changed in Office. The file that was given out held only a picture of it, so the change was not taken over`)
      return
    }
    this.#look(pair, mine)
    if (mine.name === 'p:pic') this.#picture(pair, mine)
    if (mine.name === 'p:sp') this.#text(pair, mine)
    if (mine.name === 'p:graphicFrame') this.#frame(pair, mine)
  }
  #mine({ slide, id }: ShapePair): Element | undefined { const { work } = this.#upload.taking, entry = work.slide(slide); return entry === undefined ? undefined : shapeAt(work.tree(entry.path), id) }
  #put(edit: Ordinary, { slide, id, name }: ShapePair, piece: Parameters<typeof pieceChange>[2], ...given: readonly (Element | undefined)[]): void {
    const brought = given.map((e) => (e === undefined ? undefined : this.#upload.parts.bring(e)))
    this.#upload.taking.put(edit, [...brought.flatMap((b) => b?.changes ?? []), pieceChange(slide, id, piece, ...brought.map((b) => b?.tree)), ...this.#upload.marks.taken()], `"${name}"`)
  }
  #whole(pair: ShapePair, mine: Element): void {
    const { taking, program } = this.#upload, { gave, came } = pair
    if (!program.keepsItAll) { taking.note(`"${pair.name}" is of a kind that ${program.name} rewrites, so it was left as it was here`); return }
    if (came.shape.name !== gave.shape.name || mine.name !== gave.shape.name) { taking.note(`"${pair.name}" was changed in Office in a way that cannot be taken over. It was left as it was`); return }
    if (differs(unnumbered(gave.shape), unnumbered(came.shape))) this.#put('putBack', pair, 'all', overMaybe(mine, gave.shape, came.shape))
  }
  #about(pair: ShapePair, mine: Element): void {
    const { precision } = this.#upload, own = aboutOf(mine), was = aboutOf(pair.gave.shape), now = aboutOf(pair.came.shape)
    if (own === undefined || was === undefined || now === undefined || sameMeaning(was, now)) return
    const about = { mine: child(own, 'p:cNvPr'), gave: child(was, 'p:cNvPr'), came: child(now, 'p:cNvPr') }, plainName = (e: Element | undefined): string => { const name = e?.attributes['name'] ?? ''; return name === '' || /^(?:PlaceHolder |Diagram|Object|Chart)\d+$/.test(name) ? about.gave?.attributes['name'] ?? '' : name }
    const click = (e: Element | undefined): unknown => { const link = child(e, 'a:hlinkClick'); return link === undefined || valueAt(link, 'action')?.startsWith('ppaction://ole') === true || (link.attributes['r:id'] ?? '') === '' && (valueAt(link, 'action') ?? '') === '' ? undefined : [link.attributes['r:id'], valueAt(link, 'action')] }
    const aspects: readonly Aspect[] = [{ attributes: ['name'], of: precision.keepsItAll ? (e) => e?.attributes['name'] : plainName }, ...['descr', 'title', 'hidden'].map((n): Aspect => ({ attributes: [n], of: (e, side) => (n === 'hidden' && side === 'came' && !precision.keepsItAll && pair.gave.shape.name === 'p:graphicFrame' ? valueAt(about.gave, n) : valueAt(e, n)) })), { elements: ['a:hlinkClick'], of: click }, { attributes: ['id'], of: () => 'ours' }]
    const inner = overMaybe(about.mine, about.gave, withoutNoise(about.gave, about.came, aspects, order.about, precision)), rest = precision.keepsItAll && mine.name === pair.gave.shape.name && now.name === was.name ? overMaybe(own, was, now) ?? own : own
    const next = withChildren(rest, rest.children.map((c) => (isElement(c) && c.name === 'p:cNvPr' ? inner ?? c : c)))
    if (!sameMeaning(next, own)) this.#put('putBack', pair, 'about', next)
  }
  #look(pair: ShapePair, mine: Element): void {
    const { precision } = this.#upload, { gave, came } = pair, look = { mine: bareLook(mine), gave: bareLook(gave.shape), came: bareLook(came.shape) }, style = { mine: child(mine, 'p:style'), gave: child(gave.shape, 'p:style'), came: child(came.shape, 'p:style') }
    const side = ({ on, shape }: ShapePair['gave']) => ({ chain: chainOf(on.around, shape), around: on.around, palette: on.palette }), otherStyle = precision.keepsItAll && !sameMeaning(style.gave, style.came)
    if (sameMeaning(look.gave, look.came) && !otherStyle) return
    const quiet = otherStyle ? look.came : lookWithoutNoise(look.gave, look.came, { gave: side(gave), came: side(came), precision }), next = overMaybe(look.mine, look.gave, quiet), styled = otherStyle ? overMaybe(style.mine, style.gave, style.came) : style.mine
    if (!sameMeaning(next, look.mine) || !sameMeaning(styled, style.mine)) this.#put('setShapeStyle', pair, 'look', next, styled)
  }
  #picture(pair: ShapePair, mine: Element): void {
    const { precision } = this.#upload, fill = { mine: child(mine, 'p:blipFill'), gave: child(pair.gave.shape, 'p:blipFill'), came: child(pair.came.shape, 'p:blipFill') }
    if (fill.gave === undefined || fill.mine === undefined || targetOf(fill.came) === undefined) { if (precision.keepsItAll && differs(fill.gave, fill.came)) this.#upload.taking.note(`The picture "${pair.name}" was changed in Office in a way that we cannot take over`); return }
    const seen = (e: Element | undefined, side: 'gave' | 'came'): unknown => { const read = e === undefined ? undefined : readFill(e, pair[side].on.palette); return read?.kind === 'picture' ? [targetOf(e), read.opacity, read.recolour] : undefined }
    const aspects: readonly Aspect[] = [{ elements: ['a:blip'], of: seen }, { elements: ['a:srcRect'], of: (e) => cropOf(e) }], next = overMaybe(fill.mine, fill.gave, withoutNoise(fill.gave, fill.came, aspects, order.pictureFill, { ...precision, by: precision.keepsItAll ? 0 : 0.001 }))
    if (!sameMeaning(next, fill.mine)) this.#put('replacePicture', pair, 'picture', next)
  }
  #text(pair: ShapePair, mine: Element): void {
    const { precision, marks } = this.#upload, { slide, id, gave, came } = pair, body = child(mine, 'p:txBody'), was = child(gave.shape, 'p:txBody'), now = child(came.shape, 'p:txBody')
    if (sameMeaning(was, now)) return
    const chains = { gave: chainOf(gave.on.around, gave.shape), came: chainOf(came.on.around, came.shape) }
    if (insetsSqueezed(child(was, 'a:bodyPr'), child(now, 'a:bodyPr'), chains, precision)) this.#upload.taking.note(`${this.#upload.program.name} made the space above and below some words smaller, as it does when they do not fit. That space was left as it was here`)
    const next = mergedText({ mine: body, gave: was, came: now }, { gave: wordsOn(gave.on, gave.shape), came: wordsOn(came.on, came.shape), precision }, marks.at(`${slide}/${id}`), chains)
    if (next !== body && !sameMeaning(next, body)) this.#put('setText', pair, 'text', next)
  }
  #frame(pair: ShapePair, mine: Element): void {
    const { taking, program, gave: gaveDeck, came: cameDeck } = this.#upload, { slide, id, name, gave, came } = pair, graphic = { mine: child(mine, 'a:graphic'), gave: child(gave.shape, 'a:graphic'), came: child(came.shape, 'a:graphic') }
    if (tableIn(mine) !== undefined && tableIn(gave.shape) !== undefined && tableIn(came.shape) !== undefined) { this.#table(pair, mine); return }
    if (sameMeaning(graphic.gave, graphic.came)) return
    if (hasChart(graphic.gave) && hasChart(graphic.came)) { takenChart(taking, { at: `${slide}/${id}`, name, gave: { deck: gaveDeck, at: `${gave.on.entry.id}/${gave.id}` }, came: { deck: cameDeck, at: `${came.on.entry.id}/${came.id}` }, keepsItAll: program.keepsItAll, program: program.keepsItAll ? 'Office' : program.name }); return }
    this.#whole(pair, mine)
  }
  #table(pair: ShapePair, mine: Element): void {
    const { taking, precision, marks, parts, gave: gaveDeck, came: cameDeck } = this.#upload, { slide, id, name, gave, came } = pair, tables = { mine: tableIn(mine), gave: tableIn(gave.shape), came: tableIn(came.shape) }
    if (tables.mine === undefined || tables.gave === undefined || tables.came === undefined || sameMeaning(tables.gave, tables.came)) return
    if (![tables.mine, tables.gave, tables.came].every(gridIsRegular) || rowIds(tables.mine).length !== rowIds(tables.gave).length) { taking.note(`The table "${name}" has rows of different lengths, so its changes were not taken over`); return }
    const place = `${slide}/${id}`, merged = mergedTable({ mine: tables.mine, gave: { table: tables.gave, deck: gaveDeck, around: gave.on.around, palette: gave.on.palette }, came: { table: tables.came, deck: cameDeck, around: came.on.around, palette: came.on.palette }, precision, marks: (cell) => marks.at(cell === undefined ? place : `${place}/${cell.row}/${cell.column}`), ids: taking.context })
    const links = new Map(merged.cells.map((c) => [c, marks.taken((at) => at.startsWith(`${place}/${c.cell.row}/${c.cell.column}`))] as const)), others = marks.taken()
    if (merged.structure !== undefined) { const brought = parts.bring(merged.structure); taking.put('setTableLayout', [...brought.changes, pieceChange(slide, id, 'table', brought.tree), ...others], `"${name}"`) }
    for (const c of merged.cells) {
      const brought = parts.bring(c.element), change = pieceChange(slide, id, 'cell', brought.tree)
      taking.put('setTableCells', [...brought.changes, change.kind === 'shapePiece' ? { ...change, cell: c.cell } : change, ...(links.get(c) ?? [])], `a cell of "${name}"`)
    }
    for (const row of merged.twins) taking.twin(`${place}/table/${row}`)
    if (merged.unsure && taking.mine.margin.links.some((l) => l.at.startsWith(`${place}/`))) taking.ask(place, 'Rows of a table were added, removed or moved, and which row is which is partly a guess. Check the linked numbers in it')
  }
}
