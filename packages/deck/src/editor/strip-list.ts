import { skippedSlide } from '../model/slide-visibility.ts'
import { Lifetime, pointIn, scrollTo, scrolledTo, takeKeys, watchSize } from '@office/draw/editor'
import type { DeckReader } from '../model/deck.ts'
import type { DeckView } from './deck-view.ts'
import { moveSlides } from './raw-edits.ts'

export const pictureWidth = 148
const between = 14,
  heading = 26,
  beyond = 240,
  reach = 5
export type StripRow =
  | {
      readonly kind: 'section'
      readonly id: string
      readonly name: string
      readonly collapsed: boolean
      readonly editor: boolean
      readonly canMoveUp: boolean
      readonly canMoveDown: boolean
      readonly top: number
      readonly height: number
    }
  | {
      readonly kind: 'slide'
      readonly id: string
      readonly number: number
      readonly hidden: boolean
      readonly chosen: boolean
      readonly shown: boolean
      readonly marked: boolean
      readonly people: readonly { readonly name: string; readonly colour: string }[]
      readonly top: number
      readonly height: number
    }
interface Spot {
  readonly kind: 'section' | 'slide'
  readonly id: string
  readonly name: string
  readonly top: number
  readonly height: number
  readonly number: number
  readonly collapsed?: boolean
}
export interface StripShown {
  readonly rows: readonly StripRow[]
  readonly tall: number
  readonly pictureHeight: number
  readonly dropAt: number | undefined
  readonly count: number
}

const pictureHeight = (deck: Pick<DeckReader, 'size'>): number =>
  Math.round((pictureWidth * deck.size.height) / deck.size.width)
export function stripSpots(
  deck: Pick<DeckReader, 'slides' | 'sections' | 'size'>,
  local?: ReadonlyMap<string, boolean>,
): readonly Spot[] {
  const high = pictureHeight(deck) + between,
    out: Spot[] = []
  const headings = new Map<string, DeckReader['sections'][number]>(deck.sections.map((entry) => [entry.id, entry]))
  let closed = false,
    top = 8,
    section: string | undefined
  deck.slides.forEach((slide, i) => {
    if (slide.section !== section) {
      section = slide.section
      const label = section === undefined ? undefined : headings.get(section),
        name = label?.name
      closed = section === undefined ? false : (local?.get(section) ?? label?.collapsed === true)
      if (section !== undefined && name !== undefined) {
        out.push({ kind: 'section', id: section, name, top, height: heading, number: i + 1, collapsed: closed })
        top += heading
      }
    }
    if (closed) return
    out.push({ kind: 'slide', id: slide.id, name: '', top, height: high, number: i + 1 })
    top += high
  })
  return out
}
export class StripList {
  readonly #view: DeckView
  #room: HTMLElement | undefined
  #spots:
    | {
        readonly height: number
        readonly slides: DeckReader['slides']
        readonly sections: DeckReader['sections']
        readonly editor: boolean
        readonly spots: readonly Spot[]
      }
    | undefined
  #shown: StripShown | undefined
  #drag:
    | {
        readonly by: number
        readonly from: number
        readonly lifetime: Lifetime
        readonly began: boolean
        readonly to: number | undefined
      }
    | undefined
  #wanted = ''
  readonly #local = new Map<string, boolean>()
  readonly localFold = (section: string, closed: boolean): void => {
    this.#local.set(section, closed)
    this.#spots = undefined
    this.tell()
  }
  constructor(view: DeckView) {
    this.#view = view
  }
  get spots(): readonly Spot[] {
    const { deck } = this.#view,
      { slides, sections } = deck
    const height = pictureHeight(deck),
      editor = this.#view.canEdit
    if (
      this.#spots?.slides !== slides ||
      this.#spots.sections !== sections ||
      this.#spots.height !== height ||
      this.#spots.editor !== editor
    )
      this.#spots = { slides, sections, height, editor, spots: stripSpots(deck, editor ? undefined : this.#local) }
    return this.#spots.spots
  }
  get shown(): StripShown {
    const { deck, choice, host } = this.#view,
      { spots } = this,
      room = this.#room === undefined ? { y: 0, height: 800 } : scrolledTo(this.#room),
      { people, me } = host.view(),
      last = spots.at(-1),
      lost = new Set(
        this.#view.links.all.filter((l) => l.state === 'changed' || l.state === 'gone').map((l) => l.at.split('/')[0]),
      )
    const rows = spots
      .filter((s) => s.top + s.height > room.y - beyond && s.top < room.y + room.height + beyond)
      .map((s): StripRow =>
        s.kind === 'section'
          ? {
              kind: 'section',
              id: s.id,
              name: s.name,
              collapsed: s.collapsed === true,
              editor: this.#view.canEdit,
              canMoveUp: s.number > 1,
              canMoveDown: deck.slides.at(-1)?.section !== s.id,
              top: s.top,
              height: s.height,
            }
          : {
              kind: 'slide',
              id: s.id,
              number: s.number,
              top: s.top,
              height: s.height,
              hidden: skippedSlide(deck.tree(deck.slides[s.number - 1]?.path ?? '')),
              shown: s.id === choice.slide,
              chosen: choice.slides.includes(s.id),
              marked: lost.has(s.id),
              people: people
                .filter((p) => p.connection !== me?.connection && p.place?.split('/')[0] === s.id)
                .slice(0, 4)
                .map(({ name, colour }) => ({ name, colour })),
            },
      )
    const to = this.#drag?.began === true ? this.#drag.to : undefined,
      dropAt =
        to === undefined
          ? undefined
          : (spots.find((s) => s.number === to + 1)?.top ?? (last === undefined ? 0 : last.top + last.height))
    const next: StripShown = {
      rows,
      tall: last === undefined ? 0 : last.top + last.height,
      pictureHeight: pictureHeight(deck),
      dropAt,
      count: deck.slides.length,
    }
    return (this.#shown =
      this.#shown !== undefined && JSON.stringify(this.#shown) === JSON.stringify(next) ? this.#shown : next)
  }
  readonly room = (element: HTMLDivElement): (() => void) => {
    this.#room = element
    const stop = watchSize(element, this.tell)
    this.#seek()
    return () => {
      stop()
      this.#drag?.lifetime.close()
      this.#drag = undefined
      this.#room = undefined
    }
  }
  readonly tell = (): void => {
    this.#view.followers.tell('strip')
  }
  readonly takeKeys = (): void => {
    takeKeys(this.#room)
  }
  readonly reveal = (slide: string): void => {
    this.#wanted = slide
    this.#seek()
    this.tell()
  }
  #seek(): void {
    const target = this.#view.deck.slides.find((slide) => slide.id === this.#wanted)
    const spot = this.spots.find((s) => s.id === this.#wanted || (s.collapsed === true && s.id === target?.section)),
      element = this.#room
    if (spot === undefined || element === undefined) return
    const { x, y, height } = scrolledTo(element),
      to =
        spot.top < y + 8 ? spot.top - 8 : spot.top + spot.height > y + height ? spot.top + spot.height - height + 4 : y
    scrollTo(element, x, Math.max(0, to))
  }
  readonly press = (
    id: string,
    event: {
      readonly shiftKey: boolean
      readonly metaKey: boolean
      readonly ctrlKey: boolean
      readonly button: number
      readonly clientY: number
      readonly pointerId: number
      readonly currentTarget: Element
    },
  ): void => {
    if (this.#drag !== undefined && this.#drag.by !== event.pointerId) return
    const { choice, deck, canEdit } = this.#view,
      all = deck.slides.map((s) => String(s.id))
    if (event.button !== 0) {
      if (!choice.slides.includes(id)) this.#view.showSlide(id)
      return
    }
    if (event.shiftKey) {
      const a = all.indexOf(choice.slide),
        b = all.indexOf(id)
      this.#choose(choice.slide, all.slice(Math.min(a, b), Math.max(a, b) + 1))
      return
    }
    if (event.metaKey || event.ctrlKey) {
      const slides = choice.slides.includes(id) ? choice.slides.filter((s) => s !== id) : [...choice.slides, id],
        [first] = slides
      if (first !== undefined)
        this.#choose(choice.slides.includes(id) && id === choice.slide ? first : choice.slide, slides)
      return
    }
    const several = choice.slides.length > 1 && choice.slides.includes(id)
    if (!several) this.#view.showSlide(id)
    if (canEdit)
      this.#begin(
        event.pointerId,
        event.clientY,
        event.currentTarget.ownerDocument.defaultView,
        several ? id : undefined,
      )
  }
  #choose(slide: string, slides: readonly string[]): void {
    this.#view.send({ kind: 'choose', with: { kind: 'slides', slide, slides } })
  }
  #begin(by: number, from: number, page: Window | null, alone: string | undefined): void {
    if (page === null) return
    this.#drag?.lifetime.close()
    const lifetime = new Lifetime()
    this.#drag = { by, from, lifetime, began: false, to: undefined }
    lifetime.listen<WindowEventMap, 'pointermove'>(page, 'pointermove', (event) => {
      if (event.pointerId !== by) return
      if (event.buttons === 0) this.#end(false, undefined)
      else this.#move(event.clientY)
    })
    lifetime.listen<WindowEventMap, 'pointerup'>(page, 'pointerup', (event) => {
      if (event.pointerId === by) this.#end(true, alone)
    })
    lifetime.listen<WindowEventMap, 'pointercancel'>(page, 'pointercancel', (event) => {
      if (event.pointerId === by) this.#end(false, undefined)
    })
  }
  #move(at: number): void {
    const drag = this.#drag,
      element = this.#room
    if (drag === undefined || element === undefined || (!drag.began && Math.abs(at - drag.from) < reach)) return
    const over = pointIn(element, { clientX: 0, clientY: at }).y,
      { x, y, height } = scrolledTo(element),
      on = over + y,
      overSpot = this.spots.find((s) => s.top + s.height / 2 >= on),
      to = overSpot === undefined ? this.#view.deck.slides.length : overSpot.number - 1
    this.#drag = { ...drag, began: true, to }
    if (over < 30) scrollTo(element, x, y - 12)
    else if (over > height - 30) scrollTo(element, x, y + 12)
    this.tell()
  }
  #end(done: boolean, alone: string | undefined): void {
    const drag = this.#drag
    drag?.lifetime.close()
    this.#drag = undefined
    this.tell()
    if (!done || drag === undefined) return
    if (!drag.began) {
      if (alone !== undefined) this.#view.showSlide(alone)
      return
    }
    if (drag.to !== undefined) this.#put(drag.to)
  }
  #put(to: number): void {
    const {
        deck: { slides },
        choice,
      } = this.#view,
      moving = slides.filter((s) => choice.slides.includes(s.id)),
      after = slides.slice(0, to).findLast((s) => !choice.slides.includes(s.id)),
      rest = slides.filter((s) => !choice.slides.includes(s.id)),
      at = after === undefined ? 0 : rest.indexOf(after) + 1
    const next = [...rest.slice(0, at), ...moving, ...rest.slice(at)]
    if (moving.length > 0 && next.some((s, i) => s !== slides[i]))
      this.#view.edit(
        [
          moveSlides(
            moving.map((s) => s.id),
            after === undefined ? 'start' : { after: after.id },
          ),
        ],
        moving.length > 1 ? 'Move slides' : 'Move a slide',
      )
  }
  readonly step = (by: 1 | -1, extend: boolean): void => {
    const {
        deck: { slides },
        choice,
      } = this.#view,
      at = slides.findIndex((s) => s.id === choice.slide),
      rows = this.spots.filter((s) => s.kind === 'slide'),
      next = by > 0 ? rows.find((s) => s.number > at + 1) : rows.findLast((s) => s.number < at + 1)
    if (next === undefined) return
    if (extend)
      this.#choose(
        next.id,
        choice.slides.includes(next.id) ? choice.slides.filter((s) => s !== choice.slide) : [...choice.slides, next.id],
      )
    else this.#view.showSlide(next.id)
  }
  readonly moveBy = (by: 1 | -1): void => {
    const {
        deck: { slides },
        choice,
      } = this.#view,
      at = slides.flatMap((s, i) => (choice.slides.includes(s.id) ? [i] : [])),
      first = at[0],
      last = at.at(-1)
    if (first === undefined || last === undefined) return
    if (by < 0 ? first > 0 : last < slides.length - 1) this.#put(by < 0 ? first - 1 : last + 2)
  }
  readonly all = (): void => {
    const {
      deck: { slides },
      choice,
    } = this.#view
    this.#choose(
      choice.slide,
      slides.map((s) => s.id),
    )
  }
}
