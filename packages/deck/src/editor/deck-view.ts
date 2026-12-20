import type { FileHost, NotTaken, RawEdit } from '@office/core'
import { ParagraphCache, type FontBook } from '@office/draw'
import { Followers, Lifetime, LinkStates, NamesShown, nothingHasKeys, oncePerFrame, overLinkAsks, overLinkSays, plainMessage, pointIn, scrollTo, scrolledTo, takeKeys, watchSize, writingElsewhere, type OverLink } from '@office/draw/editor'
import { child, type Element } from '@office/ooxml'
import { findPlace } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { layoutsOf } from '../model/inherit.ts'
import { pictureOf } from '../model/picture.ts'
import { placeholderOf } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { tableIn } from '../model/table-ids.ts'
import { DeckPictures } from './deck-pictures.ts'
import { lengthUnit } from './lengths.ts'
import { draggedTo, drawnBox, type DragGround, type Dragged } from './dragged-to.ts'
import { FactsShown, type Facts } from './facts-shown.ts'
import { stopsOf, type Stops } from './guides.ts'
import { spotOf } from './hit-shape.ts'
import { aboutSpot, chosenSpots, firstText, textLookOf, type Look } from './look.ts'
import { putBackground, putFiles, putInstead } from './put-files.ts'
import type { PastedCells } from './pasted-cells.ts'
import { PageDrawings, type ShapeSpot, type SlidePage } from './page-drawings.ts'
import { addSlide } from './raw-edits.ts'
import { Rehearsal } from './rehearsal.ts'
import { SlideWriting } from './slide-writing.ts'
import { leastZoom, mostZoom, scrollForZoom, scrollToSee, stageOf, toSlide, zoomOf, type Stage } from './stage.ts'
import { placeInDeck } from './place-in-deck.ts'
import { StripList } from './strip-list.ts'
import { ShownDeck } from './shown-deck.ts'
import { StripPictures } from './strip-pictures.ts'
import type { Cells, Choice } from './states/choosing.ts'
import { deckEditor, dragOf, questionShown, type DeckEditor, type EditorEvent } from './states/deck-editor.ts'
import type { Point } from './states/dragging.ts'
import type { Typed } from './states/questions.ts'

export type PanelName = 'format' | 'chart' | 'comments' | 'sources' | 'links' | 'find' | 'checks'
export type DialogName = 'table' | 'chart' | 'webLink' | 'fileLink' | 'section' | 'picture' | 'source'
export interface MenuShown { readonly of: 'shape' | 'slide' | 'desk' | 'cells' | 'text'; readonly x: number; readonly y: number }
export interface Copied { readonly slide: string; readonly shapes: readonly string[]; readonly cut: string | undefined }
export interface PaintOn { readonly page: (view: DeckView, canvas: HTMLCanvasElement, stage: Stage) => void; readonly marks: (view: DeckView, canvas: HTMLCanvasElement, stage: Stage) => void }
interface Preview { readonly by: object; readonly version: number; readonly page: SlidePage | undefined; readonly dragged: Dragged | undefined; readonly refused: string | undefined }
interface Awaited { readonly slide: string; readonly shapes: ReadonlySet<string>; readonly slides: ReadonlySet<string> }

export class DeckView {
  readonly host: FileHost<DeckReader>
  readonly fonts: FontBook
  readonly followers = new Followers()
  readonly pages: PageDrawings
  readonly pictures = new DeckPictures()
  readonly strip: StripPictures
  readonly list: StripList
  readonly links: LinkStates
  readonly shown: ShownDeck
  readonly tags = new NamesShown()
  readonly #facts = new FactsShown(this)
  readonly #paintOn: PaintOn
  #lifetime = new Lifetime()
  #ask: () => void = () => undefined
  #canvas: HTMLCanvasElement | undefined
  #marks: HTMLCanvasElement | undefined
  #scroller: HTMLElement | undefined
  #spacer: HTMLElement | undefined
  #keys: HTMLElement | undefined
  #state: DeckEditor
  #version: number
  #index = 0
  #stage: Stage | undefined
  #zoom: number | 'fit' = 'fit'
  #wish: Point | undefined
  #look: Look | undefined
  #lookKey: readonly unknown[] = []
  #panel: PanelName | undefined
  #dialog: DialogName | undefined
  #menu: MenuShown | undefined
  #copied: Copied | undefined
  #pasted: PastedCells | undefined
  #notice: string | undefined
  #notesShown = true
  #writing: SlideWriting | undefined
  #rehearsal: { readonly of: Rehearsal; readonly version: number; readonly slide: string } | undefined
  #preview: Preview | undefined
  #stops: { readonly page: SlidePage; readonly shapes: readonly string[]; readonly stops: Stops } | undefined
  #hover: string | undefined
  #presenting: string | undefined
  #awaited: Awaited | undefined
  #here = ''
  #went = 0
  constructor(host: FileHost<DeckReader>, fonts: FontBook, paintOn: PaintOn, place: string | undefined) {
    this.host = host
    this.fonts = fonts
    this.#paintOn = paintOn
    const cache = new ParagraphCache(fonts)
    this.pages = new PageDrawings(cache)
    this.shown = new ShownDeck(this, cache)
    this.strip = new StripPictures(this)
    this.list = new StripList(this)
    this.links = new LinkStates(host, (at) => placeInDeck(host.view().reader, at), () => { this.list.tell(); this.strip.changed(); this.followers.tell('state'); this.ask() })
    const { reader, version } = host.view(), found = place === undefined ? undefined : findPlace(reader, place)
    this.#state = deckEditor.start(found?.slide.id ?? reader.slides[0]?.id ?? '')
    if (found?.shape !== undefined) this.#state = deckEditor.step(this.#state, { kind: 'choose', with: { kind: 'shapes', shapes: [found.shape.id] } })
    this.#version = version
  }
  get state(): DeckEditor { return this.#state }
  get choice(): Choice { return this.#state.choice }
  get deck(): DeckReader { return this.host.view().reader }
  get entry(): SlideEntry | undefined { return this.deck.slides.find((s) => s.id === this.choice.slide) }
  get page(): SlidePage | undefined { const { entry } = this; return entry === undefined ? undefined : this.pages.page(this.deck, entry) }
  get stage(): Stage | undefined { return this.#stage }
  get zoom(): number { return this.#stage === undefined ? 1 : zoomOf(this.#stage) }
  get fits(): boolean { return this.#zoom === 'fit' }
  get panel(): PanelName | undefined { return this.#panel }
  get dialog(): DialogName | undefined { return this.#dialog }
  get menu(): MenuShown | undefined { return this.#menu }
  get copied(): Copied | undefined { return this.#copied }
  get pasted(): PastedCells | undefined { return this.#pasted }
  get notesShown(): boolean { return this.#notesShown }
  get notice(): string | undefined { return this.#notice }
  get writing(): SlideWriting | undefined { return this.#writing }
  get lifetime(): Lifetime { return this.#lifetime }
  get hover(): string | undefined { return this.#hover }
  get presenting(): string | undefined { return this.#presenting }
  get chosen(): readonly ShapeSpot[] { return chosenSpots(this.page, this.choice) }
  get facts(): Facts { return this.#facts.now }
  get canEdit(): boolean { const { role } = this.host.view(); return role === 'editor' || role === 'owner' }
  get canSay(): boolean { return this.host.view().role !== 'viewer' }
  readonly can = (edit: string): boolean => this.host.canDo?.(edit) ?? true
  readonly elementOf = (id: string): Element | undefined => { const { entry } = this; return entry === undefined ? undefined : findPlace(this.deck, `${entry.id}/${id}`)?.shape?.shown }
  readonly isPlaceholder = (id: string): boolean => placeholderOf(this.elementOf(id)) !== undefined
  readonly addressOf = (id: string): string => `${this.choice.slide}/${id}`
  get addresses(): readonly string[] { return this.choice.shapes.map(this.addressOf) }
  get look(): Look {
    const { version } = this.host.view(), { choice, canEdit, canSay, page } = this, { doing } = this.#state, key = [version, choice, doing, canEdit, canSay, page, this.#writing?.writer.state, this.#writing?.nextLook], known = this.#look
    if (known !== undefined && key.every((x, i) => x === this.#lookKey[i])) return known
    this.#lookKey = key
    const writing = doing.kind === 'writing', spot = this.#writing?.spot
    const { chosen } = this, cell = choice.cells === undefined ? undefined : `/${choice.cells.from.row}/${choice.cells.from.column}`, laid = writing ? this.#writing?.laid : firstText(chosen, cell), text = textLookOf(laid, spot ?? { paragraph: 0, at: 0 }), pending = this.#writing?.nextLook
    const next: Look = { version, slide: choice.slide, number: this.deck.slides.findIndex((s) => s.id === choice.slide) + 1, slides: this.deck.slides.length, chosenSlides: choice.slides.length, shapes: chosen.map(aboutSpot), cells: choice.cells, writing, text: text === undefined || pending === undefined ? text : { ...text, ...pending }, body: laid === undefined ? undefined : { anchor: laid.settings.anchor, fit: laid.settings.fit, wrap: laid.settings.wrap, insets: laid.settings.insets }, canEdit, canSay }
    return this.#look = known !== undefined && JSON.stringify(known) === JSON.stringify(next) ? known : next
  }

  readonly root = (root: HTMLDivElement): (() => void) => {
    const lifetime = this.#lifetime = new Lifetime()
    this.#ask = oncePerFrame(lifetime, this.#paint)
    lifetime.follow(this.host.subscribe, this.#hostChanged)
    this.pictures.begin(lifetime, () => this.deck, this.fonts, () => { this.strip.changed(); this.ask() })
    this.strip.begin(lifetime)
    this.links.begin(lifetime, root.ownerDocument)
    this.tags.begin(lifetime, this.host, this.ask)
    if (this.#scroller !== undefined) {
      lifetime.until(watchSize(this.#scroller, this.#ask))
      lifetime.listen<HTMLElementEventMap, 'wheel'>(this.#scroller, 'wheel', (event) => { if (event.ctrlKey || event.metaKey) { event.preventDefault(); this.setZoom(this.zoom * Math.exp(-event.deltaY / 300), this.#scroller === undefined ? undefined : pointIn(this.#scroller, event)) } }, { passive: false })
    }
    lifetime.listen<DocumentEventMap, 'visibilitychange'>(root.ownerDocument, 'visibilitychange', this.#ask)
    this.#writing?.open()
    this.#hostChanged()
    this.#ask()
    this.#wantFonts()
    lifetime.until(this.fonts.whenLate(this.#drawAgain))
    return () => { this.#writing?.close(); lifetime.close() }
  }
  readonly #drawAgain = (): void => { if (!this.#lifetime.open) return; this.#preview = undefined; this.pages.forget(); this.shown.forget(); this.strip.forget(); this.followers.tell('state'); this.ask() }
  #wantFonts(): void {
    const names = new Set<string>(), { deck } = this
    for (const path of deck.paths) if (/theme\d*\.xml$/.test(path)) JSON.stringify(deck.tree(path), (key, value: unknown) => { if (key === 'typeface' && typeof value === 'string' && value !== '' && !value.startsWith('+')) names.add(value); return value })
    const report = (): void => { this.say('We could not load every font of this deck. Some text is drawn with another font') }
    this.fonts.want([...names]).then(this.#drawAgain, report)
  }
  readonly canvas = (element: HTMLCanvasElement): (() => void) => { this.#canvas = element; return () => { this.#canvas = undefined } }
  readonly marks = (element: HTMLCanvasElement): (() => void) => { this.#marks = element; return () => { this.#marks = undefined } }
  readonly scroller = (element: HTMLDivElement): (() => void) => { this.#scroller = element; return () => { this.#scroller = undefined } }
  readonly spacer = (element: HTMLDivElement): (() => void) => { this.#spacer = element; return () => { this.#spacer = undefined } }
  readonly keys = (element: HTMLTextAreaElement): (() => void) => { this.#keys = element; if (nothingHasKeys()) takeKeys(element); return () => { this.#keys = undefined } }
  readonly ask = (): void => { this.#ask() }
  readonly takeKeys = (): void => { if (this.#writing === undefined) takeKeys(this.#keys); else this.#writing.writer.takeKeys() }
  readonly pointOf = (event: { readonly clientX: number; readonly clientY: number }): Point | undefined => (this.#scroller === undefined || this.#stage === undefined ? undefined : toSlide(this.#stage, pointIn(this.#scroller, event)))

  readonly send = (event: EditorEvent): void => {
    if (this.#state.doing.kind === 'writing' && (event.kind === 'choose' || event.kind === 'drag' || event.kind === 'place' || event.kind === 'crop' || event.kind === 'write' || event.kind === 'stop')) this.#writing?.writer.settle()
    const before = this.#state, after = deckEditor.step(before, event)
    if (after === before) return
    this.#state = after
    const { doing } = after
    if (doing.kind !== 'writing' && before.doing.kind === 'writing' || doing.kind === 'writing' && before.doing.kind === 'writing' && doing.attempt !== before.doing.attempt) { this.#writing?.close(); this.#writing = undefined }
    if (doing.kind === 'writing' && (before.doing.kind !== 'writing' || before.doing.attempt !== doing.attempt)) this.#writing = new SlideWriting(this, doing.at, doing.attempt)
    if (after.choice !== before.choice) { this.list.tell(); this.#notice = undefined; if (event.kind !== 'moved') { this.#awaited = undefined; this.#pasted = undefined } this.#index = Math.max(0, this.deck.slides.findIndex((s) => s.id === after.choice.slide)) }
    if (after.choice.slide !== before.choice.slide) { this.list.reveal(after.choice.slide); this.#wish = { x: 0, y: 0 } }
    if (questionShown(after) !== undefined) this.#menu = undefined
    this.followers.tell('state')
    this.ask()
  }
  readonly showSlide = (slide: string): void => { this.send({ kind: 'choose', with: { kind: 'show', slide } }) }
  readonly turnSlide = (by: number): void => { const next = this.deck.slides[Math.max(0, Math.min(this.deck.slides.length - 1, this.#index + by))]; if (next !== undefined) this.showSlide(next.id) }
  readonly choose = (shapes: readonly string[]): void => { this.send({ kind: 'choose', with: { kind: 'shapes', shapes } }) }
  readonly write = (shape: string, cell?: { readonly row: string; readonly column: string }): SlideWriting | undefined => {
    if (!this.canEdit) { this.say('You can look at this file, and not change it'); return undefined }
    const holder = this.host.view().held.get(this.addressOf(shape))
    if (holder !== undefined && holder.connection !== this.host.view().me?.connection) { this.say(`${holder.name} is typing here`); return undefined }
    const cells: Cells | undefined = cell === undefined ? undefined : { from: cell, to: cell }
    this.send({ kind: 'write', at: cell === undefined ? this.addressOf(shape) : `${this.addressOf(shape)}/${cell.row}/${cell.column}`, shape, cells })
    return this.#writing
  }
  readonly goToPlace = (place: string): void => {
    const found = findPlace(this.deck, place)
    if (found === undefined) { this.say('That place is not in the file any more'); return }
    this.showSlide(found.slide.id)
    const { shape, cell } = found
    if (shape !== undefined) this.send({ kind: 'choose', with: cell === undefined ? { kind: 'shapes', shapes: [shape.id] } : { kind: 'cells', table: shape.id, cells: { from: cell, to: cell } } })
    this.revealChosen()
  }
  readonly revealChosen = (): void => { const spot = this.chosen[0]; if (spot !== undefined) this.reveal(spot.position) }
  readonly reveal = (frame: { readonly x: number; readonly y: number; readonly width: number; readonly height: number }): void => {
    const to = this.#stage === undefined || this.#scroller === undefined ? undefined : scrollToSee(this.#stage, scrolledTo(this.#scroller), frame)
    if (to !== undefined) { this.#wish = to; this.ask() }
  }
  readonly setZoom = (zoom: number | 'fit', at?: Point): void => {
    const next = zoom === 'fit' ? zoom : Math.min(mostZoom, Math.max(leastZoom, Math.round(zoom * 100) / 100)), stage = this.#stage
    if (stage !== undefined && next !== 'fit') this.#wish = scrollForZoom(stage, this.deck.size, next * 96 / 72, at ?? { x: stage.width / 2, y: stage.height / 2 })
    this.#zoom = next
    this.followers.tell('state')
    this.ask()
  }
  readonly #paint = (): void => {
    if (this.#scroller === undefined || this.#spacer === undefined || this.#canvas === undefined || this.#marks === undefined) return
    const ask = { size: this.deck.size, zoom: this.#zoom, sharpness: this.#scroller.ownerDocument.defaultView?.devicePixelRatio ?? 1 }, first = stageOf({ ...ask, room: scrolledTo(this.#scroller) })
    if (first.width === 0 || first.height === 0) return
    this.#spacer.style.width = `${first.wide > first.width ? first.wide : 0}px`
    this.#spacer.style.height = `${first.high > first.height ? first.high : 0}px`
    if (this.#wish !== undefined) { scrollTo(this.#scroller, this.#wish.x, this.#wish.y); this.#wish = undefined }
    this.#stage = stageOf({ ...ask, room: scrolledTo(this.#scroller) })
    this.#paintOn.page(this, this.#canvas, this.#stage)
    this.#paintOn.marks(this, this.#marks, this.#stage)
    this.#writing?.drawn()
    this.#sayHere()
    this.followers.tell('frame')
  }
  #sayHere(): void {
    const { choice } = this, place = this.#state.doing.kind === 'writing' ? this.#state.doing.at : choice.shapes[0] === undefined ? choice.slide : this.addressOf(choice.shapes[0])
    if (place === this.#here || place === '' || dragOf(this.#state) !== undefined) return
    this.#here = place
    this.host.here(place)
  }

  get preview(): Preview {
    const drag = dragOf(this.#state), by = drag ?? this.#writing?.previewKey ?? this.#state.choice, { version } = this.host.view(), known = this.#preview
    if (known?.by === by && known.version === version) return known
    const dragged = drag === undefined ? undefined : draggedTo(drag, this.ground), edits = dragged?.edits ?? this.#writing?.previewEdits ?? []
    return this.#preview = { by, version, dragged, ...this.#rehearse(dragged?.copyBy === undefined ? edits : []) }
  }
  #rehearse(edits: readonly RawEdit[]): Pick<Preview, 'page' | 'refused'> {
    const { entry } = this
    if (entry === undefined || edits.length === 0) return { page: this.page, refused: undefined }
    const { version } = this.host.view()
    if (this.#rehearsal?.version !== version || this.#rehearsal.slide !== entry.id) this.#rehearsal = { of: new Rehearsal(this.deck, entry), version, slide: entry.id }
    const after = this.#rehearsal.of.after(edits)
    return typeof after === 'string' ? { page: this.page, refused: after } : { page: this.pages.changed(after, entry), refused: undefined }
  }
  get ground(): DragGround {
    const { chosen, choice, page } = this, reach = 6 / (this.#stage?.scale ?? 1), element = choice.shapes[0] === undefined ? undefined : this.elementOf(choice.shapes[0])
    const known = this.#stops, stops = page === undefined ? { x: [], y: [] } : known?.page === page && known.shapes === choice.shapes ? known.stops : stopsOf(page, this.deck.size, new Set(choice.shapes))
    if (page !== undefined) this.#stops = { page, shapes: choice.shapes, stops }
    return { slide: choice.slide, spots: chosen, stops, reach, unit: lengthUnit(navigator.language), table: tableIn(element), picture: element === undefined || pictureOf(child(element, 'p:blipFill')) === undefined ? undefined : child(element, 'p:blipFill') }
  }
  readonly drawing = (): ReturnType<typeof drawnBox> | undefined => { const drag = dragOf(this.#state); return drag?.held.kind === 'draw' ? drawnBox(drag, drag.held.what, this.ground.stops, this.ground.reach) : undefined }
  readonly drop = (): void => {
    const { dragged } = this.preview
    this.send({ kind: 'drop' })
    if (dragged === undefined || dragged.edits.length === 0) return
    if (dragged.copyBy === undefined) this.edit(dragged.edits, dragged.says); else this.editNew(dragged.edits, dragged.says)
  }

  readonly #hostChanged = (): void => {
    const view = this.host.view()
    if (view.version !== this.#version) { this.#version = view.version; this.#follow(); this.strip.changed(); this.#takeNew() }
    for (const { turn, says, message, edits } of view.lost) if (!this.#state.questions.some((q) => q.kind === 'lost' && q.turn === turn)) this.send({ kind: 'ask', question: { kind: 'lost', turn, says, message, at: edits.flatMap((e) => JSON.stringify(e).match(/s_[0-9A-Za-z]+/g) ?? []) } })
    if (view.goTo !== undefined && view.goTo.turn !== this.#went) { this.#went = view.goTo.turn; this.goToPlace(view.goTo.place) }
    this.list.tell()
    this.followers.tell('state')
    this.ask()
  }
  #follow(): void {
    const { choice, deck } = this, { slides } = deck, here = slides.find((s) => s.id === choice.slide) ?? slides[Math.min(this.#index, slides.length - 1)], at = this.#state.doing.kind === 'writing' ? this.#state.doing.at : undefined
    const there = new Set(here?.id === choice.slide ? this.page?.spots.map((s) => s.id) : []), shapes = choice.shapes.filter((id) => there.has(id)), kept = choice.slides.filter((id) => slides.some((s) => s.id === id)), { cells } = choice
    const still = cells !== undefined && shapes[0] !== undefined && [cells.from, cells.to].every((c) => findPlace(deck, `${choice.slide}/${shapes[0] ?? ''}/${c.row}/${c.column}`)?.cell !== undefined)
    const mark = choice.mark === undefined ? undefined : this.page?.spots.find((spot) => spot.id === shapes[0])?.drawn?.targets?.find((target) => target.seriesId === choice.mark?.seriesId && target.key === choice.mark.key)
    const next: Choice = { mark, slide: here?.id ?? '', slides: kept.length > 0 && here?.id === choice.slide ? kept : here === undefined ? [] : [here.id], shapes, cells: still ? cells : undefined }, gone = at !== undefined && findPlace(deck, at) === undefined, left = gone ? this.#writing?.leave() : undefined
    this.send({ kind: 'moved', choice: next, writing: gone ? 'gone' : 'stays', message: 'Somebody deleted what you were typing in', text: left?.text ?? '', draft: left?.draft })
    if (left?.text === '') left.draft.cancel()
    this.#index = Math.max(0, slides.findIndex((s) => s.id === next.slide))
    this.#writing?.fileChanged()
  }
  readonly notTaken = ({ at, text, draft }: Typed, { reason, message, by }: NotTaken): void => {
    const says = by === undefined ? plainMessage(message) : `${by.name} is typing here`
    if (text.trim() === '') { draft.cancel(); this.say(says) } else this.send({ kind: 'ask', question: { kind: 'notSaved', at, text, why: by !== undefined ? 'locked' : reason === 'deleted' ? 'deleted' : 'refused', message: says, draft } })
  }
  readonly edit = (edits: readonly RawEdit[], says: string, typed?: Typed, link?: OverLink): boolean => {
    if (edits.length === 0) return true
    this.#pasted = undefined
    const message = (typed === undefined ? this.host.edit(edits, says) : typed.draft.send(edits, says))?.refusal.message
    if (message === undefined) return true
    if (typed !== undefined) this.send({ kind: 'stop' })
    const allows = /"(\w+)": true/.exec(message)?.[1], at = edits.flatMap((e) => JSON.stringify(e).match(/s_[0-9A-Za-z]+/g) ?? [])
    if (allows !== undefined && !edits.some((e) => e[allows] === true)) this.send({ kind: 'ask', question: { kind: 'confirm', says, ...(link === undefined ? { title: `${says}?`, yes: 'Do it anyway', no: 'Cancel', message: plainMessage(message) } : { ...overLinkAsks, message: overLinkSays(link) }), edits: edits.map((e) => ({ ...e, [allows]: true })), typed } })
    else if (typed !== undefined && typed.text !== '') this.send({ kind: 'ask', question: { kind: 'notSaved', at: typed.at, text: typed.text, why: 'refused', message: plainMessage(message), draft: typed.draft } })
    else { typed?.draft.cancel(); this.send({ kind: 'ask', question: { kind: 'refused', says, message: plainMessage(message), at } }) }
    return false
  }
  readonly showPasted = (pasted: PastedCells | undefined): void => { this.#pasted = pasted; this.followers.tell('state'); this.ask() }
  readonly putPasted = (pasted: PastedCells, edits: readonly RawEdit[], says: string, typed: Typed, isNew: boolean): boolean => {
    if (!(isNew ? this.editNew(edits, says, typed, pasted) : this.edit(edits, says, typed))) return false
    this.showPasted(pasted)
    return true
  }
  readonly editNew = (edits: readonly RawEdit[], says: string, typed?: Typed, pasted?: PastedCells): boolean => {
    const awaited = { slide: this.choice.slide, shapes: new Set(this.page?.spots.map((s) => s.id)), slides: new Set<string>(this.deck.slides.map((s) => s.id)) }
    if (!this.edit(edits, says, typed)) return false
    this.#awaited = awaited
    this.#pasted = pasted
    this.#takeNew()
    return true
  }
  #takeNew(): void {
    const awaited = this.#awaited
    if (awaited === undefined) return
    const slide = this.deck.slides.find((s) => !awaited.slides.has(s.id)), shapes = awaited.slide === this.choice.slide ? this.page?.spots.filter((s) => !awaited.shapes.has(s.id)) ?? [] : [], least = Math.min(...shapes.map((s) => s.groups.length))
    if (slide !== undefined) { this.#awaited = undefined; this.showSlide(slide.id) } else if (shapes.length > 0) {
      const { pasted } = this, mine = shapes.filter((s) => s.groups.length === least && (pasted === undefined || pasted.arrived(s.id))).map((s) => s.id)
      if (mine.length === 0) return
      this.#awaited = undefined
      this.choose(mine)
      if (pasted !== undefined) this.showPasted(pasted)
    }
  }
  readonly writingChanged = (): void => { this.followers.tell('state'); this.ask() }
  readonly turnBack = (way: 'undo' | 'redo'): void => { const report = (): void => { this.say(way === 'undo' ? 'We could not undo that' : 'We could not do that again') }; this.#writing?.writer.settle(); this.host[way]().catch(report) }
  readonly addSlide = (layout?: string): void => {
    const { deck, entry } = this, all = layoutsOf(deck), now = all.find((l) => entry !== undefined && l.path === deck.related(entry.path, 'slideLayout')), own = all.filter((l) => l.master === (now ?? all[0])?.master)
    const next = now !== undefined && now.type !== 'title' && now.type !== 'secHead' ? now : own.find((l) => l.type === 'obj') ?? own[1] ?? own[0], name = layout ?? next?.name
    if (name !== undefined) this.editNew([addSlide(name, entry === undefined ? 'end' : { after: entry.id })], 'Add a slide')
  }
  readonly putFiles = (files: readonly File[], at?: Point): void => { putFiles(this, files, at) }
  readonly putBackground = (file: File): void => { putBackground(this, file) }
  readonly putInstead = (file: File): void => { const [at] = this.addresses; if (at !== undefined) putInstead(this, at, file) }
  readonly say = (notice: string | undefined): void => { this.#notice = notice; this.followers.tell('state') }
  readonly openPanel = (panel: PanelName | undefined): void => { this.#panel = panel === this.#panel ? undefined : panel; this.followers.tell('state'); if (this.#panel === undefined) this.takeKeys() }
  readonly openDialog = (dialog: DialogName | undefined): void => { this.#dialog = dialog; this.followers.tell('state'); }
  readonly keysAfterQuestion = (): void => { if (this.#dialog === undefined && questionShown(this.#state) === undefined && !writingElsewhere(this.#keys)) this.takeKeys() }
  readonly openMenu = (menu: MenuShown | undefined): void => { this.#menu = menu; this.followers.tell('state'); if (menu === undefined) this.takeKeys() }
  readonly keepCopied = (copied: Copied | undefined): void => { this.#copied = copied; this.followers.tell('state'); this.ask() }
  readonly present = (slide: string | undefined): void => { this.#presenting = slide; this.followers.tell('state'); if (slide === undefined) this.takeKeys() }
  readonly showNotes = (shown: boolean): void => { this.#notesShown = shown; this.followers.tell('state') }
  readonly hoverOn = (id: string | undefined): void => { if (this.#hover === id) return; this.#hover = id; this.ask() }
  readonly spot = (id: string): ShapeSpot | undefined => spotOf(this.page, id)
}
