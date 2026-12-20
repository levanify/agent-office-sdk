import { matrixOf, selectionFrames, shapePath, type Instruction } from '@office/draw'
import { paintMark, surfaceOf } from '@office/draw/editor'
import { markStretch } from '../model/link-fields.ts'
import { placeholderType } from '../model/inherit.ts'
import { placeholderOf } from '../model/shapes.ts'
import { outline, type ShapePosition } from '../model/position.ts'
import { boxOfCells, cellsIn } from './chosen-cells.ts'
import type { DeckView } from './deck-view.ts'
import type { GuideLine } from './guides.ts'
import { cropHandles, frameOf, handlesOf } from './handles.ts'
import { cornersOf, spotOf } from './hit-shape.ts'
import { chosenSpots } from './look.ts'
import { joined } from './matrix.ts'
import type { ShapeSpot, SlidePage } from './page-drawings.ts'
import { promptFor } from './prompts.ts'
import { slideColours as colours } from './slide-colours.data.ts'
import { spotOfOffset, laidAt } from './slide-writing.ts'
import { toScreen, type Stage } from './stage.ts'
import { dragOf, questionShown } from './states/deck-editor.ts'
import type { Point } from './states/dragging.ts'

type Context = CanvasRenderingContext2D
export type Paint = (view: DeckView, context: Context, stage: Pick<Stage, 'x' | 'y' | 'scale'>, instructions: readonly Instruction[]) => void
const label = '500 11px ui-sans-serif, -apple-system, "Segoe UI", system-ui, sans-serif'

function trace(context: Context, stage: Stage, position: ShapePosition): void {
  context.beginPath()
  cornersOf(position).forEach(([x, y], i) => { const at = toScreen(stage, { x, y }); if (i === 0) context.moveTo(at.x, at.y); else context.lineTo(at.x, at.y) })
  context.closePath()
}
function outlined(context: Context, stage: Stage, position: ShapePosition, colour: string, width: number, dash: readonly number[] = []): void {
  trace(context, stage, position)
  context.setLineDash([...dash])
  context.lineWidth = width
  context.strokeStyle = colour
  context.stroke()
  context.setLineDash([])
}
function named(context: Context, at: Point, name: string, colour: string): void {
  context.font = label
  const width = context.measureText(name).width + 10
  context.fillStyle = colour
  context.beginPath()
  context.roundRect(at.x - 1, at.y - 18, width, 17, [4, 4, 4, 0])
  context.fill()
  context.fillStyle = '#ffffff'
  context.textBaseline = 'middle'
  context.fillText(name, at.x + 4, at.y - 9)
}
function badge(context: Context, at: Point, text: string): void {
  context.font = label
  const width = context.measureText(text).width + 14
  context.fillStyle = 'rgb(20 23 31 / 88%)'
  context.beginPath()
  context.roundRect(at.x - width / 2, at.y, width, 20, 5)
  context.fill()
  context.fillStyle = '#ffffff'
  context.textBaseline = 'middle'
  context.fillText(text, at.x - width / 2 + 7, at.y + 10.5)
}
function textFrames(context: Context, stage: Stage, page: SlidePage, at: string, from: number, to: number, colour: string, under: boolean): void {
  const laid = laidAt(page, at)
  if (laid === undefined) return
  const lines = laid.paragraphs.map((p) => p.runs.map((r) => r.text).join('')), a = spotOfOffset(lines, from), b = spotOfOffset(lines, to)
  withText(context, stage, laid, () => {
    context.fillStyle = colour
    for (const { x, y, width, height } of selectionFrames(laid.layout, { paragraph: Number(a.block), at: a.at }, { paragraph: Number(b.block), at: b.at })) context.fillRect(x, under ? y + height - 0.5 : y, width, under ? 1.2 : height)
  })
}
function withText(context: Context, stage: Stage, laid: NonNullable<ReturnType<typeof laidAt>>, paint: () => void): void {
  const { matrix } = laid.layout, [a, b, c, d, e, f] = matrix === undefined ? laid.matrix : joined(laid.matrix, matrix)
  context.save()
  context.translate(stage.x, stage.y)
  context.scale(stage.scale, stage.scale)
  context.transform(a, b, c, d, e, f)
  paint()
  context.restore()
}
function paintPrompts(view: DeckView, context: Context, stage: Stage, page: SlidePage): void {
  const writing = view.writing?.at
  for (const spot of page.spots) {
    if (spot.drawn?.text === undefined || spot.drawn.text.paragraphs.some((p) => p.runs.some((r) => r.text !== ''))) continue
    const holder = placeholderOf(view.elementOf(spot.id)), prompt = holder === undefined ? undefined : promptFor(placeholderType(holder))
    if (prompt === undefined) continue
    outlined(context, stage, spot.position, colours.hintLine, 1, [4, 3])
    if (writing !== undefined && writing === `${page.entry.id}/${spot.id}` && view.writing?.writer.draft !== undefined) continue
    const { layout, paragraphs: [first], frame } = spot.drawn.text, line = layout.lines[0]
    if (first === undefined || line === undefined) continue
    withText(context, stage, spot.drawn.text, () => {
      context.font = `${Math.min(first.empty.size, 60)}px ui-sans-serif, -apple-system, "Segoe UI", system-ui, sans-serif`
      context.fillStyle = colours.hint
      context.globalAlpha = 0.75
      context.textBaseline = 'alphabetic'
      context.textAlign = first.align === 'center' ? 'center' : first.align === 'right' ? 'right' : 'left'
      const { left, right } = spot.drawn?.text?.settings.insets ?? { left: 0, right: 0 }, x = first.align === 'center' ? frame.x + frame.width / 2 : first.align === 'right' ? frame.x + frame.width - right : frame.x + left
      context.fillText(prompt, x, line.top + line.line.baseline, Math.max(1, frame.width - left - right))
      context.textAlign = 'left'
      context.globalAlpha = 1
    })
  }
}
function paintOthers(view: DeckView, context: Context, stage: Stage, page: SlidePage): void {
  const { people, held, me } = view.host.view()
  for (const person of people) {
    const [slide, shape] = person.place?.split('/') ?? [], spot = slide !== page.entry.id || person.connection === me?.connection ? undefined : spotOf(page, shape)
    if (spot === undefined) continue
    const writes = held.get(`${page.entry.id}/${spot.id}`)?.connection === person.connection, [x, y] = cornersOf(spot.position)[0] ?? [spot.position.x, spot.position.y]
    outlined(context, stage, spot.position, person.colour, 2)
    if (view.tags.has(person)) named(context, toScreen(stage, { x, y }), writes ? `${person.name} is typing` : person.name, person.colour)
  }
}
function covered(context: Context, stage: Stage, chart: ShapeSpot | undefined): void {
  if (chart === undefined) return
  const { x, y, width, height } = outline(chart.position)
  trace(context, stage, chart.position)
  context.fillStyle = colours.paper
  context.fill()
  outlined(context, stage, chart.position, colours.old, 1.5)
  badge(context, toScreen(stage, { x: x + width / 2, y: y + height / 2 }), 'The source of this chart has no numbers now')
}
function paintLinks(view: DeckView, context: Context, stage: Stage, page: SlidePage): void {
  for (const link of view.links.all) {
    if (!link.at.startsWith(`${page.entry.id}/`)) continue
    const at = link.at.split('/'), mark = at.at(-1) ?? '', whole = mark.startsWith('t_') ? at.slice(0, -1).join('/') : link.at, body = laidAt(page, whole)?.body, stretch = body === undefined || !mark.startsWith('t_') ? undefined : markStretch(body, mark), colour = link.state === 'changed' || link.state === 'gone' ? colours.old : colours.chosen
    if (stretch !== undefined) textFrames(context, stage, page, whole, stretch.from, stretch.to, colour, link.state !== 'gone')
    if (link.kind === 'embeds' && link.state === 'gone') covered(context, stage, spotOf(page, at.at(-1)))
  }
}
function paintGuides(context: Context, stage: Stage, lines: readonly GuideLine[]): void {
  context.fillStyle = colours.guide
  for (const { axis, at, from, to } of lines) {
    const a = toScreen(stage, axis === 'x' ? { x: at, y: from } : { x: from, y: at }), b = toScreen(stage, axis === 'x' ? { x: at, y: to } : { x: to, y: at })
    if (axis === 'x') context.fillRect(Math.round(a.x * stage.sharpness) / stage.sharpness, a.y, 1, b.y - a.y); else context.fillRect(a.x, Math.round(a.y * stage.sharpness) / stage.sharpness, b.x - a.x, 1)
  }
}
export class MarksPaint {
  readonly draw = (view: DeckView, canvas: HTMLCanvasElement, stage: Stage, paint: Paint): void => {
    const surface = surfaceOf(canvas), { preview, state, choice } = view, { page, dragged } = preview
    if (surface === undefined) return
    const { context } = surface, drag = dragOf(state), question = questionShown(state)
    context.clearRect(0, 0, surface.width, surface.height)
    context.globalAlpha = 1
    if (page === undefined) return
    if (view.canEdit) paintPrompts(view, context, stage, page)
    paintLinks(view, context, stage, page)
    paintOthers(view, context, stage, page)
    const spots = chosenSpots(page, choice), hover = view.hover === undefined || choice.shapes.includes(view.hover) || drag !== undefined ? undefined : spotOf(page, view.hover)
    if (hover !== undefined) outlined(context, stage, hover.position, colours.hover, 1.5)
    const { copied } = view
    if (copied?.slide === page.entry.id) for (const id of copied.shapes) { const spot = spotOf(page, id); if (spot !== undefined) { if (copied.cut !== undefined) { trace(context, stage, spot.position); context.fillStyle = colours.dim; context.fill() } outlined(context, stage, spot.position, colours.chosen, 1.5, [5, 3]) } }
    if (dragged?.copyBy !== undefined) { const { x, y } = dragged.copyBy, by = { x: stage.x + x * stage.scale, y: stage.y + y * stage.scale, scale: stage.scale }; for (const s of page.spots) if (s.drawn !== undefined && (choice.shapes.includes(s.id) || s.groups.some((g) => choice.shapes.includes(g)))) paint(view, context, by, s.drawn.instructions) }
    if (state.doing.kind === 'cropping') this.#crop(view, context, stage, spots[0]); else this.#choice(view, context, stage, spots, dragged?.copyBy)
    if (question !== undefined && (question.kind === 'refused' || question.kind === 'lost')) for (const id of question.at) { const spot = spotOf(page, id); if (spot !== undefined) outlined(context, stage, spot.position, colours.bad, 2.5) }
    paintGuides(context, stage, dragged?.lines ?? [])
    if (drag?.held.kind === 'around' && drag.began) this.#around(context, stage, drag.from, drag.to)
    const drawing = view.drawing()
    if (drawing !== undefined && drag?.began === true && drag.held.kind === 'draw') { this.#shape(context, stage, drag.held.what, drawing.position); paintGuides(context, stage, drawing.lines) }
    if (dragged?.words !== undefined && drag !== undefined) { const at = toScreen(stage, drag.to); badge(context, beneath(stage, drag.held.kind === 'move' ? dragged.frame ?? frameOf(spots) : undefined) ?? { x: at.x, y: at.y + 18 }, dragged.words) }
  }
  #choice(view: DeckView, context: Context, stage: Stage, spots: readonly ShapeSpot[], by: Point | undefined): void {
    const frame = frameOf(spots), { cells } = view.choice, { writing } = view, [only] = spots
    if (frame === undefined || only === undefined) return
    const moved = by === undefined ? stage : { ...stage, x: stage.x + by.x * stage.scale, y: stage.y + by.y * stage.scale }
    if (spots.length > 1) for (const s of spots) outlined(context, moved, s.position, colours.chosen, 1)
    if (cells !== undefined) this.#cells(view, context, stage, only)
    if (writing !== undefined) {
      const { writer, laid } = writing
      outlined(context, stage, only.position, colours.chosen, 1)
      if (laid === undefined) return
      const { from, to } = writer.over, { draft } = writer
      withText(context, stage, laid, () => {
        context.fillStyle = colours.words
        if (!writer.nothingChosen) for (const { frame: f } of writer.text.framesOf(from, to)) context.fillRect(f.x, f.y, f.width, f.height)
        context.fillStyle = colours.chosen
        if (draft?.composing !== undefined) for (const { frame: f } of writer.text.framesOf({ block: draft.block, at: draft.composing.from }, { block: draft.block, at: draft.composing.to })) context.fillRect(f.x, f.y + f.height - 1, f.width, 1)
      })
      return
    }
    if (spots.length > 1 || only.kind !== 'line') outlined(context, moved, frame, colours.chosen, 1.5)
    if (view.choice.mark !== undefined && only.kind === 'chart') {
      context.save()
      context.translate(moved.x, moved.y)
      context.scale(moved.scale, moved.scale)
      context.transform(...matrixOf(only.position))
      paintMark(context, view.choice.mark, moved.scale, colours.chosen)
      context.restore()
    }
    if (!view.canEdit || by !== undefined) return
    for (const { at, held } of handlesOf(spots, stage.scale)) {
      const on = toScreen(stage, at)
      context.fillStyle = '#ffffff'
      context.strokeStyle = colours.chosen
      context.lineWidth = 1.5
      context.beginPath()
      if (held.kind === 'size') context.roundRect(on.x - 4, on.y - 4, 8, 8, 2); else context.arc(on.x, on.y, 4.5, 0, Math.PI * 2)
      if (held.kind === 'turn') { const foot = toScreen(stage, middleOfTop(frame)); context.moveTo(foot.x, foot.y); context.lineTo(on.x, on.y) }
      context.stroke()
      context.beginPath()
      if (held.kind === 'size') context.roundRect(on.x - 4, on.y - 4, 8, 8, 2); else context.arc(on.x, on.y, 4.5, 0, Math.PI * 2)
      context.fill()
    }
  }
  #cells(view: DeckView, context: Context, stage: Stage, table: ShapeSpot): void {
    context.fillStyle = colours.chosenSoft
    for (const { frame } of cellsIn(table, boxOfCells(view.elementOf(table.id), view.choice.cells))) { const at = toScreen(stage, frame); context.fillRect(at.x, at.y, frame.width * stage.scale, frame.height * stage.scale) }
  }
  #crop(view: DeckView, context: Context, stage: Stage, spot: ShapeSpot | undefined): void {
    if (spot === undefined) return
    outlined(context, stage, spot.position, colours.chosen, 1.5)
    context.fillStyle = '#14171f'
    for (const { at } of cropHandles(spot.position)) { const on = toScreen(stage, at); context.fillRect(on.x - 5, on.y - 5, 10, 10) }
    if (view.preview.refused !== undefined) badge(context, toScreen(stage, { x: spot.position.x + spot.position.width / 2, y: spot.position.y }), view.preview.refused)
  }
  #around(context: Context, stage: Stage, from: Point, to: Point): void {
    const a = toScreen(stage, from), b = toScreen(stage, to)
    context.fillStyle = colours.chosenSoft
    context.strokeStyle = colours.chosen
    context.lineWidth = 1
    context.beginPath()
    context.rect(Math.min(a.x, b.x), Math.min(a.y, b.y), Math.abs(a.x - b.x), Math.abs(a.y - b.y))
    context.fill()
    context.stroke()
  }
  #shape(context: Context, stage: Stage, what: string, position: ShapePosition): void {
    const at = toScreen(stage, position), width = position.width * stage.scale, height = position.height * stage.scale, outlines = what === 'text' || what === 'table' ? undefined : shapePath(what, width, height)?.paths
    context.save()
    context.translate(at.x + (position.flipH ? width : 0), at.y + (position.flipV ? height : 0))
    context.scale(position.flipH ? -1 : 1, position.flipV ? -1 : 1)
    context.strokeStyle = colours.chosen
    context.lineWidth = 1.5
    if (outlines === undefined) context.strokeRect(0, 0, width, height); else for (const { path } of outlines) context.stroke(new Path2D(path))
    context.restore()
  }
}
const beneath = (stage: Stage, frame: ShapePosition | undefined): Point | undefined => { if (frame === undefined) return undefined; const { x, y, width, height } = outline(frame); return toScreen(stage, { x: x + width / 2, y: y + height + 12 / stage.scale }) }
const middleOfTop = (frame: ShapePosition): Point => { const [a, b] = cornersOf(frame); return a === undefined || b === undefined ? frame : { x: (a[0] + b[0]) / 2, y: (a[1] + b[1]) / 2 } }
