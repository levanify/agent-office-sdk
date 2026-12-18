import { Lifetime } from '../hooks/lifetime.ts'
import type { Spot, Stretch, Unit } from '../states/writing.ts'
import { wordAround } from './steps.ts'
import type { Writer } from './writer.ts'
import { inOrder } from './written-text.ts'

interface At { readonly clientX: number; readonly clientY: number }
interface Pressed extends At { readonly button: number; readonly detail: number; readonly shiftKey: boolean; readonly currentTarget: Element; readonly preventDefault: () => void }
const edge = 24, fastest = 40

export class WritingPointer {
  readonly #writer: Writer
  #last: At = { clientX: 0, clientY: 0 }
  #pulling: Lifetime | undefined
  constructor(writer: Writer) { this.#writer = writer }
  get pulling(): boolean { return this.#pulling !== undefined }
  #spot(at: At): Spot | undefined { const point = this.#writer.host.pointOf(at); return point === undefined ? undefined : this.#writer.text.spotAt(point) }
  #whole(spot: Spot, by: Unit): Stretch {
    const text = this.#writer.text.textOf(spot.block) ?? '', { from, to } = by === 'letter' ? { from: spot.at, to: spot.at } : by === 'word' ? wordAround(text, spot.at) : { from: 0, to: text.length }
    return by === 'letter' ? { from: spot, to: spot } : { from: { block: spot.block, at: from }, to: { block: spot.block, at: to } }
  }
  readonly down = (event: Pressed): void => {
    const page = event.currentTarget.ownerDocument.defaultView
    if (event.button !== 0 || page === null) return
    event.preventDefault()
    this.#writer.settle()
    const spot = this.#spot(event)
    this.#writer.takeKeys()
    if (spot === undefined) return
    if (event.shiftKey) this.#writer.choose(this.#writer.state.anchor, spot)
    const by: Unit = event.detail === 2 ? 'word' : event.detail >= 3 ? 'paragraph' : 'letter', { anchor } = this.#writer.state
    this.#writer.send({ kind: 'pull', by, held: event.shiftKey ? { from: anchor, to: anchor } : this.#whole(spot, by) })
    if (event.shiftKey) this.#pullTo(spot)
    this.#last = event
    this.#pulling?.close()
    this.#pulling = new Lifetime()
    this.#pulling.listen<WindowEventMap, 'mousemove'>(page, 'mousemove', (moved) => { if (moved.buttons === 0) this.#letGo(); else this.#move(moved) })
    this.#pulling.listen<WindowEventMap, 'mouseup'>(page, 'mouseup', this.#letGo)
    this.#creep(this.#pulling)
  }
  readonly #move = (event: At): void => {
    if (this.#pulling === undefined) return
    this.#last = event
    const spot = this.#spot(event)
    if (spot !== undefined) this.#pullTo(spot)
  }
  readonly #letGo = (): void => {
    if (this.#pulling === undefined) return
    this.#pulling.close()
    this.#pulling = undefined
    this.#writer.send({ kind: 'letGo' })
  }
  #pullTo(spot: Spot): void {
    const { pulling } = this.#writer.state
    if (pulling === undefined) return
    const { text } = this.#writer, over = this.#whole(spot, pulling.by), { held } = pulling
    this.#writer.send({ kind: 'pullTo', over, order: inOrder(text, over.from, held.from) < 0 ? -1 : inOrder(text, over.to, held.to) > 0 ? 1 : 0 })
  }
  #creep(life: Lifetime): void {
    life.frame(() => {
      const scroller = this.#writer.host.scroller(), box = scroller?.getBoundingClientRect(), { clientX: x, clientY: y } = this.#last
      if (scroller !== undefined && box !== undefined) {
        const by = (at: number, from: number, to: number): number => (at < from + edge ? -Math.min(fastest, (from + edge - at) / 2) : at > to - edge ? Math.min(fastest, (at - to + edge) / 2) : 0), down = by(y, box.top, box.bottom), across = scroller.scrollWidth > scroller.clientWidth ? by(x, box.left, box.right) : 0
        if (down !== 0 || across !== 0) { const { scrollTop, scrollLeft } = scroller; scroller.scrollBy(across, down); if (scroller.scrollTop !== scrollTop || scroller.scrollLeft !== scrollLeft) this.#move(this.#last) }
      }
      this.#creep(life)
    })
  }
}
