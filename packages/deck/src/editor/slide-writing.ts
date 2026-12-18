import type { RawEdit } from '@office/core'
import type { Frame, Matrix } from '@office/draw'
import { Lifetime, Writer, WritingPointer, samePlace, writtenIn, type Clip, type Erasing, type Spot, type Stretch, type WritingHost, type WrittenText } from '@office/draw/editor'
import type { LaidText } from '../layout/shape-text.ts'
import { bodyText } from '../model/text-body.ts'
import type { DeckView } from './deck-view.ts'
import type { TextLook } from './look.ts'
import type { SlidePage } from './page-drawings.ts'
import { setParagraphStyle, setText, setTextStyle, type Part } from './raw-edits.ts'
import { inverted, joined, onMatrix } from './matrix.ts'
import type { Point } from './states/dragging.ts'
import type { Typed } from './states/questions.ts'
import { TypedDraft } from './typed-draft.ts'

type Style = Readonly<Record<string, unknown>>
interface NextStyle { readonly style: Style; readonly look: Partial<TextLook>; readonly at: Spot }
interface Offered { readonly by: object | undefined; readonly next: NextStyle | undefined; readonly version: number; readonly edits: readonly RawEdit[]; readonly key: object }
interface Written { readonly page: SlidePage | undefined; readonly text: WrittenText; readonly laid: LaidText | undefined }
const nothing = (): WrittenText => writtenIn({ page: 0, layout: { lines: [], width: 0, height: 0, overflow: 0, matrix: undefined, notExact: [] }, paragraphs: [] })
const escaped = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

export function laidAt(page: SlidePage | undefined, at: string): LaidText | undefined {
  const [, shape] = at.split('/'), drawn = page?.spots.find((s) => s.id === shape)?.drawn
  return drawn?.place === at ? drawn.text : drawn?.cells?.find((c) => c.place === at)?.text
}
export const offsetOf = (paragraphs: readonly string[], { block, at }: Spot): number => paragraphs.slice(0, Number(block)).reduce((sum, text) => sum + text.length + 1, 0) + at
export function spotOfOffset(paragraphs: readonly string[], offset: number): Spot {
  let left = offset
  for (const [i, text] of paragraphs.entries()) { if (left <= text.length || i === paragraphs.length - 1) return { block: String(i), at: Math.min(left, text.length) }; left -= text.length + 1 }
  return { block: '0', at: 0 }
}
export class SlideWriting implements WritingHost {
  readonly at: string
  readonly writer: Writer
  readonly pointer: WritingPointer
  readonly #view: DeckView
  readonly #attempt: number
  #life = new Lifetime()
  #typed: TypedDraft | undefined
  #written: Written | undefined
  #next: NextStyle | undefined
  #offered: Offered | undefined
  constructor(view: DeckView, at: string, attempt: number) {
    this.#view = view
    this.at = at
    this.#attempt = attempt
    this.writer = new Writer(this, { block: '0', at: 0 })
    this.pointer = new WritingPointer(this.writer)
    this.open()
  }
  readonly open = (): void => { this.#life.close(); this.#life = new Lifetime(); this.writer.begin(this.#life) }
  readonly close = (): void => { this.#life.close() }
  get laid(): LaidText | undefined { return this.#now().laid }
  get saved(): string { const own = laidAt(this.#view.page, this.at); return own === undefined ? '' : bodyText(own.body) }
  get paragraphs(): readonly string[] { return this.saved.split('\n') }
  get spot(): { readonly paragraph: number; readonly at: number } { const { from, to } = this.writer.over; return { paragraph: Number(from.block), at: from.block === to.block && from.at === to.at ? from.at : from.at + 1 } }
  get part(): Part { const { paragraphs } = this, { from, to } = this.writer.over; return { from: offsetOf(paragraphs, from), to: offsetOf(paragraphs, to) } }
  get #styled(): NextStyle | undefined { const next = this.#next; return next !== undefined && (this.writer.draft !== undefined || samePlace(next.at, this.writer.state.head)) ? next : undefined }
  get nextLook(): Partial<TextLook> | undefined { return this.#styled?.look }
  get matrix(): Matrix | undefined { const { laid } = this; return laid === undefined ? undefined : laid.layout.matrix === undefined ? laid.matrix : joined(laid.matrix, laid.layout.matrix) }
  #offer(): Offered {
    const { draft } = this.writer, { version } = this.#view.host.view(), known = this.#offered
    if (known !== undefined && known.by === draft && known.next === this.#styled && known.version === version) return known
    const missing = laidAt(this.#view.page, this.at) === undefined ? [setText(this.at, '')] : []
    const edits = draft === undefined ? missing : [...missing, ...this.#edits({ from: offsetOf(this.paragraphs, { block: draft.block, at: draft.from }), to: offsetOf(this.paragraphs, { block: draft.block, at: draft.to }) }, draft.text)]
    return this.#offered = { by: draft, next: this.#styled, version, edits, key: {} }
  }
  get previewEdits(): readonly RawEdit[] { return this.#offer().edits }
  get previewKey(): object { return this.#offer().key }
  #edits(part: Part, text: string): readonly RawEdit[] { return [setText(this.at, text, part), ...(this.#next === undefined || text.replace(/\n/g, '') === '' ? [] : [setTextStyle(this.at, this.#next.style, { from: part.from, to: part.from + text.length })])] }
  #now(): Written {
    const { page } = this.#view.preview, known = this.#written
    if (known !== undefined && known.page === page) return known
    const laid = laidAt(page, this.at)
    const written: Written = { page, laid, text: laid === undefined ? nothing() : writtenIn({ page: 0, layout: laid.layout, paragraphs: this.paragraphs.map((text, i) => ({ block: String(i), text })), height: laid.frame.height }) }
    this.#written = written
    return written
  }
  readonly atEnd = (): void => { const { paragraphs } = this, last = paragraphs.length - 1; this.writer.choose({ block: String(last), at: paragraphs[last]?.length ?? 0 }) }
  readonly text = (): WrittenText => this.#now().text
  readonly mayWrite = (): boolean => this.#view.canEdit
  readonly pointOf = (event: { readonly clientX: number; readonly clientY: number }): { readonly page: number; readonly x: number; readonly y: number } | undefined => {
    const on = this.#view.pointOf(event), at = on === undefined ? undefined : this.pointAt(on)
    return at === undefined ? undefined : { page: 0, ...at }
  }
  readonly pointAt = (on: Point): Point | undefined => { const { matrix } = this; return matrix === undefined ? undefined : onMatrix(inverted(matrix), on) }
  readonly onScreen = (_page: number, { x, y, width, height }: Frame): Frame | undefined => { const scale = this.#view.stage?.scale; return scale === undefined ? undefined : { x: x * scale, y: y * scale, width: width * scale, height: height * scale } }
  readonly scroller = (): undefined => undefined
  readonly reveal = (spot: Spot): void => {
    const caret = this.text().caretOf(spot), { matrix } = this
    if (caret === undefined || matrix === undefined) return
    const { x, y } = onMatrix(matrix, caret)
    this.#view.reveal({ x: x - 4, y: y - 4, width: 8, height: caret.height + 8 })
  }
  readonly begins = (): void => { this.#typed ??= this.#draft() }
  readonly fitted = (): void => { this.#typed?.fitted() }
  readonly ends = (): void => { this.#forget()?.cancel() }
  #forget(): TypedDraft | undefined { const typed = this.#typed; this.#typed = undefined; return typed }
  #draft(): TypedDraft {
    const draft: TypedDraft = new TypedDraft(this.#view, { at: this.at, was: this.saved, finish: this.writer.settle, refused: (typed, why) => {
      if (this.#typed !== draft) { this.#view.notTaken(typed, why); return }
      this.leave()
      this.#view.send(typed.text === '' ? { kind: 'stop' } : { kind: 'taken', attempt: this.#attempt, message: `${why.by?.name ?? 'Somebody else'} is typing here`, text: typed.text, draft: typed.draft })
      if (typed.text === '') this.#view.notTaken(typed, why)
    } })
    return draft
  }
  readonly leave = (): Typed | undefined => { const typed = this.#forget()?.typed; this.writer.drop(); return typed }
  #become(draft: TypedDraft, part: Part, text: string): void { const { saved } = this; draft.become(saved.slice(0, part.from) + text + saved.slice(part.to), text) }
  readonly layer = (): void => { this.writer.takeKeys() }
  get transform(): string {
    const { matrix } = this, stage = this.#view.stage
    if (matrix === undefined || stage === undefined) return 'none'
    const [a, b, c, d, e, f] = matrix
    return `matrix(${a}, ${b}, ${c}, ${d}, ${stage.x + e * stage.scale}, ${stage.y + f * stage.scale})`
  }
  readonly write = ({ from, to }: Stretch, text: string): Spot | undefined => {
    const { paragraphs } = this, part = { from: offsetOf(paragraphs, from), to: offsetOf(paragraphs, to) }, said = text.replace(/\r\n?/g, '\n'), edits = this.#edits(part, said)
    const draft = this.#forget() ?? this.#draft()
    this.#become(draft, part, said)
    this.#next = undefined
    return this.#view.edit(edits, said === '' ? 'Delete text' : 'Type', draft.typed) ? spotOfOffset(this.paragraphs, part.from + said.length) : undefined
  }
  readonly enter = (over: Stretch): Spot | undefined => this.write(over, '\n')
  readonly tab = (back: boolean): boolean => {
    const [, shape = '', row, column] = this.at.split('/')
    if (row !== undefined && column !== undefined) { this.#turnCell(shape, { row, column }, back ? -1 : 1); return true }
    const { spot, laid } = this, paragraph = laid?.paragraphs[spot.paragraph]
    if (this.writer.nothingChosen && spot.at > 0 || paragraph?.bullet === undefined && !back) { if (!back) this.writer.write('\t'); return true }
    this.level(back ? -1 : 1)
    return true
  }
  #turnCell(shape: string, now: { readonly row: string; readonly column: string }, by: 1 | -1): void {
    const cells = this.#view.spot(shape)?.drawn?.cells ?? [], at = cells.findIndex((c) => c.place.endsWith(`/${now.row}/${now.column}`)), next = cells[at + by]
    const [, , row, column] = next?.place.split('/') ?? []
    if (row === undefined || column === undefined) return
    this.#view.write(shape, { row, column })?.writer.chooseAll()
  }
  readonly level = (by: 1 | -1): void => {
    const body = this.#view.look.text
    if (body === undefined) return
    const level = Math.max(1, Math.min(9, body.level + by))
    if (level !== body.level) this.#view.edit([setParagraphStyle(this.at, { level }, this.part)], by > 0 ? 'Indent' : 'Less indent')
  }
  readonly erase = (what: Erasing): boolean => {
    const { head } = this.writer.state, { laid } = this
    if (!this.writer.nothingChosen || !what.endsWith('Before') || head.at !== 0 || laid?.paragraphs[Number(head.block)]?.bullet === undefined) return false
    return this.#view.edit([setParagraphStyle(this.at, { bullet: 'none' }, this.part)], 'Remove the bullet')
  }
  readonly copied = (_over: Stretch, text: string): Clip => ({ text: text.replace(/\v/g, '\n'), html: text.split('\n').map((line) => `<p>${escaped(line).replace(/\v/g, '<br>')}</p>`).join('') })
  readonly paste = (clip: Clip, files: readonly File[]): void => { if (clip.text === '' && files.length > 0) { this.#view.putFiles(files); return } this.writer.write(clip.text.replace(/\r\n?/g, '\n').replace(/\n$/, '')) }
  readonly undo = (): void => { this.#view.turnBack('undo') }
  readonly redo = (): void => { this.#view.turnBack('redo') }
  readonly lost = (text: string): void => { this.#view.send({ kind: 'ask', question: { kind: 'notSaved', at: this.at, text, why: 'deleted', message: 'Somebody deleted what you were typing in', draft: this.#forget()?.typed.draft } }) }
  readonly changed = (): void => {
    const { draft } = this.writer, typed = this.#typed, { paragraphs } = this
    if (draft !== undefined && typed !== undefined) this.#become(typed, { from: offsetOf(paragraphs, { block: draft.block, at: draft.from }), to: offsetOf(paragraphs, { block: draft.block, at: draft.to }) }, draft.text)
    this.#view.writingChanged()
  }
  readonly fileChanged = (): void => { this.#written = undefined; this.writer.fileChanged() }
  readonly drawn = (): void => { this.writer.drawn() }
  readonly restyle = (style: Style, look: Partial<TextLook>, says: string): void => {
    this.writer.settle()
    if (!this.writer.nothingChosen) { this.#view.edit([setTextStyle(this.at, style, this.part)], says); return }
    const now = this.#styled
    this.#next = { style: { ...now?.style, ...style }, look: { ...now?.look, ...look }, at: this.writer.state.head }
    this.changed()
  }
}
