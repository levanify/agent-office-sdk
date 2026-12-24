import {
  Followers,
  Lifetime,
  oncePerFrame,
  pointIn,
  scrolledTo,
  scrollTo,
  sizeTo,
  watchSize,
  type Followed,
  type Stop,
} from '@office/draw/editor'

export interface Size {
  readonly width: number
  readonly height: number
}
export interface Shown {
  readonly zoom: number
  readonly scale: number
  readonly page: number
  readonly first: number
  readonly last: number
  readonly tops: readonly number[]
  readonly width: number
  readonly fit: Fit | undefined
}
export type Fit = 'width' | 'page'
export interface Spot {
  readonly page: number
  readonly x: number
  readonly y: number
}
interface Aim {
  readonly spot: Spot
  readonly atX: number
  readonly atY: number
}
interface Stay extends Aim {
  readonly zoom: number
  readonly fit: Fit | undefined
}
export const smallestZoom = 0.25
export const largestZoom = 8
const cssPixels = 4 / 3
const gap = 16
const margin = 20
const widest = 1.5
const paper: Size = Object.freeze({ width: 612, height: 792 })
const within = (value: number, least: number, most: number): number => Math.max(least, Math.min(most, value))

export class PageView implements Followed {
  readonly #followers = new Followers()
  #count: number
  #sizes: readonly Size[]
  #box: HTMLElement | undefined
  #zoom = 1
  #fit: Fit | undefined = 'width'
  #paper: HTMLElement | undefined
  #aim: Aim | undefined
  #placedAt = 0
  #back: readonly Stay[] = []
  #forward: readonly Stay[] = []
  #shown: Shown
  constructor(count: number, first: number) {
    this.#count = count
    this.#sizes = Array.from({ length: count }, () => paper)
    this.#aim = { spot: { page: within(first, 1, count), x: 0, y: 0 }, atX: 0, atY: 0 }
    this.#shown = this.#laidOut(this.#aim.spot.page)
  }
  readonly follow = (part: string, go: () => void): Stop => this.#followers.follow(part, go)
  readonly now = (): Shown => this.#shown
  readonly travels = (): string => `${this.#back.length > 0 ? 'back' : ''} ${this.#forward.length > 0 ? 'forward' : ''}`
  readonly attach = (box: HTMLElement | null): Stop | undefined => {
    if (box === null) return undefined
    const life = new Lifetime()
    this.#box = box
    life.until(watchSize(box, oncePerFrame(life, this.#resized)))
    life.listen<HTMLElementEventMap, 'scroll'>(box, 'scroll', oncePerFrame(life, this.#scrolled), { passive: true })
    life.listen<HTMLElementEventMap, 'wheel'>(
      box,
      'wheel',
      (event) => {
        if (!event.ctrlKey && !event.metaKey) return
        event.preventDefault()
        this.zoomTo(this.#zoom * Math.pow(2, -within(event.deltaY, -50, 50) / 100), pointIn(box, event))
      },
      { passive: false },
    )
    this.#resized()
    return () => {
      life.close()
      this.#box = undefined
    }
  }
  readonly hold = (element: HTMLElement | null): Stop | undefined => {
    if (element === null) return undefined
    this.#paper = element
    this.#resize()
    return () => {
      this.#paper = undefined
    }
  }
  readonly setSizes = (sizes: readonly Size[]): void => {
    if (sizes.length === 0) return
    const aim = this.#aimed()
    const spot = { ...aim.spot, page: Math.min(aim.spot.page, sizes.length) }
    this.#sizes = sizes
    this.#count = sizes.length
    this.#refit()
    this.#place(spot, aim.atX, aim.atY)
  }
  readonly zoomTo = (zoom: number, around?: { readonly x: number; readonly y: number }): void => {
    const box = this.#box
    const { width, height } = box === undefined ? { width: 0, height: 0 } : scrolledTo(box)
    const { x, y } = around ?? { x: width / 2, y: height / 2 }
    const spot = this.#spotAt(x, y)
    this.#zoom = within(zoom, smallestZoom, largestZoom)
    this.#fit = undefined
    this.#place(spot, x, y)
  }
  readonly fitTo = (fit: Fit): void => {
    const { page } = this.#shown
    const spot = fit === 'page' ? { page, x: 0, y: 0 } : this.#spotAt(0, 0)
    this.#fit = fit
    this.#refit()
    this.#place(spot, 0, 0)
  }
  readonly goTo = (page: number, y = 0): void => {
    const next = within(page, 1, this.#count)
    this.#back = [...this.#back, this.#stay()].slice(-64)
    this.#forward = []
    this.#place({ page: next, x: 0, y: Math.max(0, y) }, 0, 0)
    this.#followers.tell('travels')
  }
  readonly goBack = (): void => {
    const stay = this.#back.at(-1)
    if (stay === undefined) return
    this.#forward = [...this.#forward, this.#stay()]
    this.#back = this.#back.slice(0, -1)
    this.#return(stay)
  }
  readonly goForward = (): void => {
    const stay = this.#forward.at(-1)
    if (stay === undefined) return
    this.#back = [...this.#back, this.#stay()]
    this.#forward = this.#forward.slice(0, -1)
    this.#return(stay)
  }
  readonly spotOf = (event: { readonly clientX: number; readonly clientY: number }): Spot | undefined => {
    if (this.#box === undefined) return undefined
    const { x, y } = pointIn(this.#box, event)
    return this.#spotAt(x, y)
  }
  #aimed(): Aim {
    return this.#aim ?? { spot: this.#spotAt(0, 0), atX: 0, atY: 0 }
  }
  #stay(): Stay {
    return { ...this.#aimed(), zoom: this.#zoom, fit: this.#fit }
  }
  #return({ spot, atX, atY, zoom, fit }: Stay): void {
    this.#zoom = zoom
    this.#fit = fit
    this.#place(spot, atX, atY)
    this.#followers.tell('travels')
  }
  #left(page: number): number {
    return (this.#shown.width - (this.#sizes[page - 1] ?? paper).width * this.#zoom * cssPixels) / 2
  }
  #spotAt(x: number, y: number): Spot {
    const scrolled = this.#box === undefined ? { x: 0, y: 0 } : scrolledTo(this.#box)
    const { tops } = this.#shown
    const scale = this.#zoom * cssPixels
    const below = tops.findIndex((top) => top > scrolled.y + y)
    const page = within(below < 0 ? tops.length : below, 1, this.#count)
    return {
      page,
      x: (scrolled.x + x - this.#left(page)) / scale,
      y: (scrolled.y + y - (tops[page - 1] ?? 0)) / scale,
    }
  }
  #place({ page, x, y }: Spot, atX: number, atY: number): void {
    this.#aim = { spot: { page, x, y }, atX, atY }
    this.#show(page)
    const box = this.#box
    if (box === undefined) return
    const scale = this.#zoom * cssPixels
    const wanted = this.#left(page) + x * scale - atX
    const across = atX === 0 && x === 0 ? Math.max(0, (this.#shown.width - scrolledTo(box).width) / 2) : wanted
    const down = (this.#shown.tops[page - 1] ?? 0) + y * scale - atY - (y === 0 && atY === 0 ? margin / 2 : 0)
    scrollTo(box, across, down)
    this.#placedAt = scrolledTo(box).y
    this.#show(page)
  }
  readonly #scrolled = (): void => {
    const box = this.#box
    if (box === undefined) return
    if (Math.abs(scrolledTo(box).y - this.#placedAt) > 2) this.#aim = undefined
    this.#show(this.#aim?.spot.page)
  }
  #resize(): void {
    if (this.#paper === undefined) return
    sizeTo(this.#paper, this.#shown.width, this.#shown.tops.at(-1) ?? 0)
  }
  readonly #resized = (): void => {
    const { spot, atX, atY } = this.#aimed()
    this.#refit()
    this.#place(spot, atX, atY)
  }
  #refit(): void {
    const box = this.#box
    if (box === undefined || this.#fit === undefined) return
    const room = scrolledTo(box)
    if (room.width === 0) return
    const { width, height } = this.#sizes[(this.#aim?.spot.page ?? this.#shown.page) - 1] ?? paper
    const across = (room.width - 2 * margin) / (width * cssPixels)
    const down = (room.height - 2 * margin) / (height * cssPixels)
    this.#zoom = within(
      this.#fit === 'width' ? Math.min(widest, across) : Math.min(across, down),
      smallestZoom,
      largestZoom,
    )
  }
  #laidOut(aimed: number | undefined): Shown {
    const scale = this.#zoom * cssPixels
    const box = this.#box === undefined ? { x: 0, y: 0, width: 0, height: 900 } : scrolledTo(this.#box)
    const tops: number[] = []
    let down = margin
    let across = 0
    for (const { width, height } of this.#sizes) {
      tops.push(down)
      down += height * scale + gap
      across = Math.max(across, width * scale)
    }
    const middle = box.y + box.height / 2
    const found = (y: number): number => {
      const below = tops.findIndex((top) => top > y)
      return Math.max(1, below < 0 ? tops.length : below)
    }
    return {
      zoom: this.#zoom,
      scale,
      fit: this.#fit,
      tops: [...tops, down + margin - gap],
      width: Math.max(box.width, across + 2 * margin),
      page: Math.min(this.#count, aimed ?? found(middle)),
      first: Math.max(1, found(box.y - box.height / 2)),
      last: Math.min(this.#count, found(box.y + box.height * 1.5)),
    }
  }
  #show(aimed: number | undefined): void {
    const before = this.#shown
    const next = this.#laidOut(aimed)
    this.#shown = next
    const isSame =
      before.scale === next.scale &&
      before.width === next.width &&
      before.fit === next.fit &&
      before.page === next.page &&
      before.first === next.first &&
      before.last === next.last &&
      before.tops.at(-1) === next.tops.at(-1)
    if (isSame) {
      this.#shown = before
      return
    }
    this.#resize()
    this.#followers.tell('view')
  }
}
