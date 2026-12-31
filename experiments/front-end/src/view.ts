// One view of a file: where it is scrolled to, and the canvas it draws on. It is made when a file is opened, and not while React draws.
import { cellId, type OpenFile } from './file.ts'
import type { CellId } from './states.ts'
type Go = () => void
export interface Screen { readonly rowHeight: number; readonly columnWidth: number; readonly paint: (canvas: HTMLCanvasElement, view: View) => void; readonly frame: (go: Go) => Go }
/** This many frames without scrolling mean that it has come to rest. Then the copy for screen readers follows, this many rows in each frame. All at once cost a frame. */
const calm = 8, rowsAtOnce = 5

export class View {
  #top = 0; #still = 0; readonly #rows: number[]; #canvas: HTMLCanvasElement | undefined; #cancel: Go | undefined; #old = false; readonly #followers = new Map<number, Set<Go>>()
  readonly name: string; readonly file: OpenFile; readonly screen: Screen; readonly shown: number
  constructor(name: string, file: OpenFile, screen: Screen, shown: number) { this.name = name; this.file = file; this.screen = screen; this.shown = shown; this.#rows = Array.from({ length: shown }, (_, line) => line) }
  readonly top = () => this.#top
  /** Which row of the file stands in a line of the copy for screen readers. It follows once scrolling has come to rest, and not in every frame. */
  readonly row = (line: number) => this.#rows[line] ?? 0
  readonly followRow = (line: number, go: Go) => { const set = this.#followers.get(line) ?? new Set<Go>(); this.#followers.set(line, set.add(go)); return () => { set.delete(go) } }
  scroll(to: number) { this.#top = Math.max(0, Math.min(to, this.file.rows - this.shown)); this.#still = 0; this.#ask(true) }
  /** The cell under a point of the canvas. */
  cellAt(x: number, y: number): CellId { return cellId(Math.min(this.file.rows - 1, Math.floor(this.#top + y / this.screen.rowHeight)), Math.min(this.file.columns - 1, Math.floor(x / this.screen.columnWidth))) }
  /** The keyboard goes to the cells, and the page stays where it is. */
  takeKeys() { this.#canvas?.parentElement?.focus({ preventScroll: true }) }
  shows(changed: ReadonlySet<CellId>) {
    for (let row = Math.floor(this.#top); row < this.#top + this.shown; row++) for (let column = 0; column < this.file.columns; column++) if (changed.has(cellId(row, column))) return true
    return false
  }
  /** React calls this when the canvas appears, and calls what it gives back when the canvas goes. */
  readonly attach = (canvas: HTMLCanvasElement) => {
    const size = new ResizeObserver(() => { this.#ask(true) }), leave = this.file.watch((changed) => { if (this.shows(changed)) this.#ask(true) })
    this.#canvas = canvas; size.observe(canvas); this.#ask(true)
    return () => { this.#cancel?.(); this.#cancel = undefined; this.#canvas = undefined; size.disconnect(); leave() }
  }
  /** Whatever happens between two frames, the picture is drawn once. */
  #ask(old: boolean) {
    if (!this.#canvas) return
    this.#old ||= old
    this.#cancel ??= this.screen.frame(() => {
      this.#cancel = undefined
      if (this.#old && this.#canvas) { this.#old = false; this.screen.paint(this.#canvas, this) }
      const first = Math.floor(this.#top), behind = this.#rows.flatMap((row, line) => row === first + line ? [] : [line]); if (behind.length === 0) return
      this.#still += 1
      if (this.#still > calm) for (const line of behind.slice(0, rowsAtOnce)) { this.#rows[line] = first + line; for (const go of Array.from(this.#followers.get(line) ?? [])) go() }
      this.#ask(false)
    })
  }
}
/** A question stands above everything, and takes the keyboard. No button has the focus, so an Enter that was meant for a cell answers nothing.
 *  Closing it gives the keyboard back to where it was. */
export const asQuestion = (box: HTMLDialogElement) => { box.showModal(); box.focus(); return () => { box.close() } }
