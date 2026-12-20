import { placeFrom, refuse, type Refusal, type FileHost, type RawEdit } from '@office/core'
import type { FontBook } from '@office/draw'
import { Followers, Lifetime, LinkStates, nothingHasKeys, oncePerFrame, onPage, plainMessage, pointIn, scrollTo, scrolledTo, watchSize, type Spot, type Stretch } from '@office/draw/editor'
import { everyElement, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { headingsOf } from '../model/headings.ts'
import { readBlockId } from '../model/ids.ts'
import { blockIn } from '../read/places.ts'
import { readSpot } from '../model/address.ts'
import type { TextStyleInput } from '../model/style-input.ts'
import { deskEdge, deskOf, frameOnDesk, heldAt, leastZoom, mostZoom, pagesSeen, pixelsPerPoint, scrollForHeld, scrollToShow, type Desk, type Held } from './desk.ts'
import { DocDrafts } from './doc-drafts.ts'
import { DocPictures } from './doc-pictures.ts'
import { DocWriting } from './doc-writing.ts'
import { edgesOf } from './edge-facts.ts'
import { OutlineFacts } from './outline-facts.ts'
import { LookReader, type Look } from './look-reader.ts'
import { MarginMarks } from './margin-marks.ts'
import { bookmarkSpot } from './link-target.ts'
import { pictureSpot } from './pictures-on-page.ts'
import { placeInDocument } from './place-in-document.ts'
import type { PastedCells } from './pasted-cells.ts'
import { PageSource, sizesOf, type LaidPages } from './page-source.ts'
import { ParagraphOrder, type Flow } from './paragraph-order.ts'
import { wordsLost } from './words-lost.ts'
import { putFiles } from './put-files.ts'
import { setList, setParagraphStyle, setTableCells } from './raw-edits.ts'
import { documentEditor, questionShown, type DocumentEditing, type EditingEvent } from './states/document-editor.ts'
import { reached, spotAfter, type After } from './stretch-edits.ts'
import { StyleNames, type StyleFacts } from './style-names.ts'
import { styleEdits } from './style-edits.ts'

const flowModes: ReadonlySet<string> = new Set(['print', 'continuous'])
export type PanelName = 'styles' | 'paragraph' | 'outline' | 'find' | 'comments' | 'changes' | 'links' | 'sources' | 'checks' | 'page' | 'edges' | 'table' | 'picture' | 'notes'
export type DialogName = 'picture' | 'chart' | 'chartCells' | 'link' | 'numberLink' | 'table' | 'publication' | 'reference' | 'caption' | 'contents' | 'footnote' | 'source' | 'special' | 'section'
export interface MenuShown { readonly of: 'text' | 'picture'; readonly x: number; readonly y: number }
export interface Found { readonly block: string; readonly from: number; readonly to: number }
export interface PaintOn { readonly pages: (view: DocView, canvas: HTMLCanvasElement, desk: Desk, laid: LaidPages) => void; readonly marks: (view: DocView, canvas: HTMLCanvasElement, desk: Desk, laid: LaidPages) => void }
interface Anchor { readonly block: string; readonly y: number; readonly caret: boolean }
const slice = 7, paragraphOf = (place: string): string => place.slice(0, place.lastIndexOf('/at_'))

export class DocView {
  readonly host: FileHost<DocReader>
  readonly fonts: FontBook
  readonly followers = new Followers()
  readonly pictures = new DocPictures()
  readonly writing: DocWriting
  readonly drafts = new DocDrafts(this)
  readonly margin = new MarginMarks()
  readonly links: LinkStates
  readonly #paint: PaintOn
  readonly #source: PageSource
  readonly #order = new ParagraphOrder()
  readonly #looks = new LookReader()
  readonly #names = new StyleNames()
  readonly #outline = new OutlineFacts()
  #folded: ReadonlySet<string> = new Set()
  #notExact: readonly string[] = []
  #lifetime = new Lifetime()
  #ask: () => void = () => undefined
  #state: DocumentEditing = documentEditor.start(undefined)
  #canvas: HTMLCanvasElement | undefined
  #marks: HTMLCanvasElement | undefined
  #scroller: HTMLDivElement | undefined
  #spacer: HTMLDivElement | undefined
  #desk: Desk | undefined
  #flowWidth: number | undefined
  #fixedWidth: number | undefined
  #zoom: number | 'fit' = 'fit'
  #panel: PanelName | undefined
  #dialog: DialogName | undefined
  #menu: MenuShown | undefined
  #notice: string | undefined
  #pasted: PastedCells | undefined
  #version: number
  #own = false
  #went = 0
  #here = ''
  #anchors: readonly Anchor[] = []
  #keep = false
  #keptAt = 0
  #wish: { readonly kind: 'to'; readonly x: number; readonly y: number } | { readonly kind: 'spot'; readonly spot: Spot } | { readonly kind: 'held'; readonly held: Held } | undefined
  #comment: string | undefined
  #found: readonly Found[] = []
  #foundNow = -1
  #going = false
  #pageNow = 0
  constructor(host: FileHost<DocReader>, fonts: FontBook, paint: PaintOn, place: string | undefined) {
    this.host = host
    this.fonts = fonts
    this.#paint = paint
    this.#source = new PageSource(fonts)
    this.#version = host.view().version
    const at = place === undefined ? undefined : this.#stretchOf(place), first = this.#order.body(this.doc).ids[0] ?? ''
    this.links = new LinkStates(host, (at) => placeInDocument(host.view().reader, at), () => { this.followers.tell('state'); this.ask() })
    this.writing = new DocWriting(this, at?.from ?? { block: first, at: 0 })
    if (at !== undefined) this.#wish = { kind: 'spot', spot: at.from }
  }
  get doc(): DocReader { return this.host.view().reader }
  get state(): DocumentEditing { return this.#state }
  get lifetime(): Lifetime { return this.#lifetime }
  get desk(): Desk | undefined { return this.#desk }
  get live(): Desk | undefined { return this.#desk === undefined || this.#scroller === undefined ? this.#desk : { ...this.#desk, ...scrolledTo(this.#scroller) } }
  get pages(): LaidPages { return this.#source.pages(this.doc, this.writing.typing, this.#lastSeen, this.#folded, this.#flowWidth) }
  get styles(): StyleFacts { return this.#names.read(this.doc.formatting.sheet) }
  get pageNumbers(): ReadonlyMap<string, string> { return this.#outline.numbers(this) }
  get headingNow(): string | undefined { return this.#outline.headingAt(this) }
  get notExact(): readonly string[] { return this.#notExact }
  get commentShown(): string | undefined { return this.#comment }
  get laidOut(): boolean { return this.#source.done }
  get #lastSeen(): number { return this.#desk === undefined ? 1 : pagesSeen(this.#desk).at(-1)?.index ?? 0 }
  get panel(): PanelName | undefined { return this.#panel }
  get dialog(): DialogName | undefined { return this.#dialog }
  get menu(): MenuShown | undefined { return this.#menu }
  get notice(): string | undefined { return this.#notice }
  get pasted(): PastedCells | undefined { return this.#pasted?.isHere === true ? this.#pasted : undefined }
  readonly showPasted = (pasted: PastedCells | undefined): void => { this.#pasted = pasted; this.followers.tell('state'); this.ask() }
  get found(): readonly Found[] { return this.#found }
  get foundNow(): number { return this.#foundNow }
  get pageNow(): number { return this.#pageNow }
  get pageCount(): number { return this.#desk?.pages.length ?? 1 }
  get scrollRoom(): HTMLElement | undefined { return this.#scroller }
  get over(): Stretch { return this.writing.writer.over }
  get canEdit(): boolean { const { role } = this.host.view(); return role === 'editor' || role === 'owner' }
  get canSay(): boolean { return this.host.view().role !== 'viewer' }
  get zoom(): number { return this.#zoom === 'fit' ? this.continuous ? 1 : this.#fits(1) : this.#zoom }
  get look(): Look { return this.#looks.read(this) }
  get lookShown(): Look { return this.#looks.shown(this) }
  get isLaid(): boolean { return this.#desk === undefined || this.#source.has(this.doc, this.writing.typing, this.#folded, this.#flowWidth) }
  readonly can = (edit: string): boolean => this.host.canDo?.(edit) ?? true
  readonly flowOf = (block: string): Flow | undefined => this.#order.flowOf(this.doc, block, this.hidden)
  get body(): Flow { return this.#order.body(this.doc, this.hidden) }
  get folded(): ReadonlySet<string> { return this.#folded }
  get hidden(): ReadonlyMap<string, string> | undefined { return this.#source.visibility(this.doc, this.#folded)?.under }
  readonly fold = (block: string, closed: boolean): void => {
    if (!headingsOf(this.doc).some((h) => h.block === block)) { this.say('Choose a heading in this document'); return }
    if (this.#folded.has(block) === closed) return
    this.writing.writer.settle()
    const next = new Set(this.#folded)
    if (closed) next.add(block)
    else next.delete(block)
    this.#folded = next
    this.goToPlace(block)
    this.writingChanged()
  }
  #expand(block: string): void {
    const hidden = this.hidden
    if (hidden === undefined || !hidden.has(block)) return
    const next = new Set(this.#folded)
    for (let parent = hidden.get(block); parent !== undefined; parent = hidden.get(parent)) next.delete(parent)
    this.#folded = next
    this.writingChanged()
  }
  get continuous(): boolean { return this.#flowWidth !== undefined }
  #available(width: number): number {
    const scale = (this.#zoom === 'fit' ? 1 : this.#zoom) * pixelsPerPoint
    return Math.max(12, Math.floor((width - 2 * deskEdge) / scale))
  }
  readonly setFlowMode = (mode: 'print' | 'continuous', viewport?: number): Refusal | undefined => {
    if (!flowModes.has(mode)) return refuse('invalid', 'Choose print or continuous layout')
    if (viewport !== undefined && (!Number.isFinite(viewport) || viewport < 12 || viewport > 16384)) return refuse('invalid', 'Choose a viewport from 12 to 16384 points')
    if (mode === 'continuous' && this.flowOf(this.writing.writer.state.head.block)?.where !== 'body') return refuse('invalid', 'Return to the body before switching to continuous layout')
    this.writing.writer.settle()
    this.#fixedWidth = mode === 'continuous' ? viewport : undefined
    this.#flowWidth = mode === 'continuous' ? viewport ?? this.#available(this.#scroller === undefined ? 1200 : scrolledTo(this.#scroller).width) : undefined
    this.#notExact = []
    this.reveal(this.writing.writer.state.head)
    this.followers.tell('state')
    return undefined
  }
  #fits(most: number): number {
    const widest = this.#desk?.pages.reduce((wide, p) => Math.max(wide, p.width / (this.#desk?.scale ?? 1)), 0) ?? 595, room = this.#scroller === undefined ? 1200 : scrolledTo(this.#scroller).width
    return room === 0 ? 1 : Math.max(leastZoom, Math.min(most, Math.floor((room - 2 * deskEdge) / (widest * pixelsPerPoint) * 100) / 100))
  }

  readonly root = (root: HTMLDivElement): (() => void) => {
    const lifetime = this.#lifetime = new Lifetime()
    this.#ask = oncePerFrame(lifetime, this.#draw)
    lifetime.follow(this.host.subscribe, this.#hostChanged)
    this.pictures.begin(lifetime, () => this.doc, this.fonts, this.ask)
    this.writing.writer.begin(lifetime)
    this.links.begin(lifetime, root.ownerDocument)
    if (this.#scroller !== undefined) {
      lifetime.until(watchSize(this.#scroller, this.#ask))
      lifetime.listen<HTMLElementEventMap, 'wheel'>(this.#scroller, 'wheel', (event) => { if (event.ctrlKey || event.metaKey) { event.preventDefault(); this.setZoom(this.zoom * Math.exp(-event.deltaY / 300), this.inScroller(event)) } }, { passive: false })
    }
    lifetime.listen<DocumentEventMap, 'visibilitychange'>(root.ownerDocument, 'visibilitychange', this.#ask)
    this.#hostChanged()
    this.#ask()
    this.#wantFonts(lifetime)
    if (nothingHasKeys()) this.takeKeys()
    return () => { lifetime.close() }
  }
  #wantFonts(lifetime: Lifetime): void {
    const { formatting } = this.doc, names = new Set<string>([formatting.sheet.theme.major.latin, formatting.sheet.theme.minor.latin].filter((n) => n !== ''))
    for (const path of this.doc.paths) if (/(?:document|styles|numbering|fontTable)\.xml$/.test(path)) JSON.stringify(this.doc.tree(path), (key, value: unknown) => { if (/^w:(?:ascii|hAnsi|cs|eastAsia)$/.test(key) && typeof value === 'string' && value !== '') names.add(value); return value })
    const again = (): void => { if (!lifetime.open) return; this.#source.forget(); this.#looks.forget(); this.followers.tell('state'); this.ask() }, report = (): void => { this.say('We could not load every font of this document. Some text is drawn with another font') }
    lifetime.until(this.fonts.whenLate(again))
    this.fonts.want([...names]).then(again, report)
  }
  readonly canvas = (element: HTMLCanvasElement): (() => void) => { this.#canvas = element; return () => { this.#canvas = undefined } }
  readonly marks = (element: HTMLCanvasElement): (() => void) => { this.#marks = element; return () => { this.#marks = undefined } }
  readonly scroller = (element: HTMLDivElement): (() => void) => { this.#scroller = element; return () => { this.#scroller = undefined } }
  readonly spacer = (element: HTMLDivElement): (() => void) => { this.#spacer = element; return () => { this.#spacer = undefined } }
  readonly ask = (): void => { this.#ask() }
  readonly takeKeys = (): void => { this.writing.writer.takeKeys() }
  readonly inScroller = (event: { readonly clientX: number; readonly clientY: number }): { readonly x: number; readonly y: number } => (this.#scroller === undefined ? { x: 0, y: 0 } : pointIn(this.#scroller, event))
  readonly writingChanged = (): void => { this.followers.tell('state'); this.ask() }
  readonly send = (event: EditingEvent): void => {
    const before = this.#state, after = documentEditor.step(before, event)
    if (after === before) return
    this.#state = after
    if (questionShown(after) !== undefined) this.#menu = undefined
    this.followers.tell('state')
    this.ask()
  }

  #measure(): Desk | undefined {
    if (this.#scroller === undefined) return undefined
    const room = scrolledTo(this.#scroller)
    if (room.width === 0 || room.height === 0) return undefined
    if (this.continuous) this.#flowWidth = this.#fixedWidth ?? this.#available(room.width)
    const make = (laid: LaidPages): Desk => deskOf({ continuous: this.continuous, sizes: sizesOf(laid), zoom: this.zoom, room, sharpness: this.#scroller?.ownerDocument.defaultView?.devicePixelRatio ?? 1 })
    const first = this.#desk === undefined
    this.#desk = make(this.pages)
    if (first && this.#zoom === 'fit') this.#desk = make(this.pages)
    return this.#desk
  }
  #wished(desk: Desk): { readonly x: number; readonly y: number } | undefined {
    if (!this.#hasArrived()) return undefined
    const wish = this.#wish, kept = this.#keep && Math.abs(desk.y - this.#keptAt) < 1 ? this.#kept(desk) : undefined
    this.#wish = undefined
    this.#keep = false
    this.#own = false
    if (wish?.kind === 'held') return scrollForHeld(desk, wish.held)
    if (wish?.kind !== 'spot') return wish ?? kept
    const at = this.#frameOf(wish.spot, desk)
    return at === undefined ? kept : scrollToShow(kept === undefined ? desk : { ...desk, ...kept }, at) ?? kept
  }
  #frameOf(spot: Spot, desk: Desk): ReturnType<typeof frameOnDesk> { const caret = this.writing.text().caretOf(spot); return caret === undefined ? undefined : frameOnDesk(desk, caret.page, { x: caret.x, y: caret.y, width: 1, height: caret.height }) }
  #kept(desk: Desk): { readonly x: number; readonly y: number } | undefined {
    const there = this.#anchor, now = there === undefined ? undefined : this.#frameOf({ block: there.block, at: 0 }, desk)
    return there === undefined || now === undefined || Math.abs(now.y - desk.y - there.y) < 0.75 ? undefined : { x: desk.x, y: Math.max(0, now.y - there.y) }
  }
  get #anchor(): Anchor | undefined { return this.#anchors.find((a) => !(this.#own && a.caret) && this.doc.find(readBlockId(a.block) ?? this.doc.body.id)?.name === 'w:p') }
  #hasArrived(): boolean { const wish = this.#wish, anchor = this.#keep ? this.#anchor : undefined; return (wish?.kind !== 'spot' || this.#source.reaches(wish.spot.block)) && (anchor === undefined || this.#source.reaches(anchor.block)) }
  #anchorsNow(desk: Desk): readonly Anchor[] {
    const { pages } = this, { head } = this.writing.writer.state, out: Anchor[] = [], put = (block: string, caret: boolean): void => { const at = this.writing.text().caretOf({ block, at: 0 }), frame = at === undefined ? undefined : frameOnDesk(desk, at.page, { x: at.x, y: at.y, width: 1, height: at.height }); if (frame !== undefined) out.push({ block, y: frame.y - desk.y, caret }) }
    const caret = this.writing.text().caretOf(head), seen = caret === undefined ? undefined : frameOnDesk(desk, caret.page, { x: caret.x, y: caret.y, width: 1, height: caret.height })
    if (seen !== undefined && this.flowOf(head.block)?.where === 'body' && seen.y >= desk.y && seen.y < desk.y + desk.height) put(head.block, true)
    for (const page of pagesSeen(desk)) for (const line of pages.linesOn(page.index)) { if (out.length > 8) return out; if (line.part === 'body' && line.from === 0 && page.top + line.top * desk.scale >= desk.y && out.at(-1)?.block !== line.block) put(line.block, false) }
    return out
  }
  readonly #draw = (): void => {
    let desk = this.#measure()
    if (desk === undefined || this.#canvas === undefined || this.#marks === undefined || this.#scroller === undefined || this.#spacer === undefined) return
    this.#spacer.style.width = `${desk.wide}px`
    this.#spacer.style.height = `${desk.high}px`
    const to = this.#wished(desk)
    if (to !== undefined) { scrollTo(this.#scroller, to.x, to.y); desk = this.#measure() ?? desk }
    const laid = this.pages
    this.#paint.pages(this, this.#canvas, desk, laid)
    this.#paint.marks(this, this.#marks, desk, laid)
    if (!this.#keep) { this.#anchors = this.#anchorsNow(desk); this.#keptAt = desk.y }
    const more = pagesSeen(desk).flatMap((p) => laid.page(p.index)?.notExact ?? []).filter((says) => !this.#notExact.includes(says))
    if (more.length > 0) this.#notExact = [...new Set([...this.#notExact, ...more])]
    this.#pageNow = pagesSeen({ ...desk, y: desk.y + desk.height / 3, height: 1 })[0]?.index ?? pagesSeen(desk)[0]?.index ?? 0
    this.margin.place(this, desk, laid)
    this.writing.writer.drawn()
    this.#sayHere()
    if (this.#looks.wasLate()) this.followers.tell('state')
    this.followers.tell('frame')
    if (!this.#source.done) this.#goOn()
  }
  #goOn(): void {
    if (this.#going) return
    this.#going = true
    let left = 12
    const step = (): void => {
      const isOnTheWay = !this.#hasArrived(), done = this.#source.more(slice)
      if (!done && --left > 0 && !(isOnTheWay && this.#hasArrived())) { this.#lifetime.frame(step); return }
      this.#going = false
      if (done) this.followers.tell('state')
      this.ask()
    }
    this.#lifetime.frame(step)
  }
  #sayHere(): void {
    const place = this.writing.hereSaid, { draft } = this.writing.writer
    if (place === undefined || place === this.#here || (draft !== undefined && paragraphOf(place) === paragraphOf(this.#here))) return
    this.#here = place
    this.host.here(place)
  }
  readonly wholeLaid = (): LaidPages => { const laid = this.pages; this.#source.whole(); return laid }

  readonly reveal = (spot: Spot): void => { this.#wish = { kind: 'spot', spot }; this.ask() }
  readonly scrollBy = (x: number, y: number): void => { if (this.#desk !== undefined) { this.#wish = { kind: 'to', x: this.#desk.x + x, y: this.#desk.y + y }; this.ask() } }
  readonly goToPage = (number: number): void => { const page = this.#desk?.pages[Math.max(0, Math.min(this.pageCount, number) - 1)]; if (page !== undefined) { this.#wish = { kind: 'to', x: this.#desk?.x ?? 0, y: Math.max(0, page.top - 12) }; this.ask() } }
  readonly setZoom = (zoom: number | 'width' | 'page', at?: { readonly x: number; readonly y: number }): void => {
    const { live } = this, held = live === undefined ? undefined : heldAt(live, at ?? { x: live.width / 2, y: live.height / 3 }), page = live?.pages[this.#pageNow], high = live === undefined || page === undefined ? 1 : (live.height - 2 * 12) / (page.height / live.scale * pixelsPerPoint)
    this.#zoom = Math.min(mostZoom, Math.max(leastZoom, Math.round((zoom === 'width' ? this.#fits(mostZoom) : zoom === 'page' ? high : zoom) * 100) / 100))
    if (held !== undefined) this.#wish = { kind: 'held', held }
    this.followers.tell('state')
    this.ask()
  }
  #stretchOf(place: string): Stretch | undefined {
    const spot = readSpot(place), words = spot?.words, home = blockIn(this.doc, this.#placeOf(place)), first = home === undefined ? undefined : firstParagraph(home.element)
    if (first === undefined) return undefined
    const at = Number(/\/at_(\d+)$/.exec(place)?.[1] ?? 0)
    return words === undefined ? { from: { block: first, at }, to: { block: first, at } } : { from: { block: first, at: words.from }, to: { block: first, at: words.to } }
  }
  #placeOf(place: string): Parameters<typeof blockIn>[1] { const id = readBlockId(readSpot(place)?.block); return id === undefined || this.doc.find(id) === undefined ? placeFrom(place) : this.doc.placeOf(id) }
  readonly goToPlace = (place: string): void => {
    const at = this.#stretchOf(place)
    if (at === undefined) { this.say('That place is not in the file any more'); return }
    this.choose(at)
  }
  readonly choose = ({ from, to }: Stretch): void => {
    if (this.continuous && this.flowOf(from.block)?.where !== 'body') this.setFlowMode('print')
    this.#expand(from.block); this.#expand(to.block); this.send({ kind: 'choosePicture', picture: undefined }); this.writing.writer.choose(from, to); this.reveal(from)
  }

  readonly #hostChanged = (): void => {
    const view = this.host.view()
    if (view.version !== this.#version && this.#folded.size > 0) {
      const current = new Set<string>(headingsOf(view.reader).map((h) => h.block))
      if ([...this.#folded].some((id) => !current.has(id))) this.#folded = new Set([...this.#folded].filter((id) => current.has(id)))
      this.#expand(this.writing.writer.state.head.block)
    }
    if (view.version !== this.#version) { this.#version = view.version; this.#keep = true; const { pasted } = this; this.writing.writer.fileChanged(); pasted?.fileChanged(); const { picture } = this.#state; if (picture !== undefined && blockIn(view.reader, placeFrom(picture)) === undefined) this.send({ kind: 'choosePicture', picture: undefined }) }
    for (const { turn, says, message, edits } of view.lost) if (!this.#state.questions.some((q) => q.kind === 'lost' && q.turn === turn)) this.send({ kind: 'ask', question: { kind: 'lost', turn, says, message, text: wordsLost(edits) } })
    if (view.goTo !== undefined && view.goTo.turn !== this.#went) { this.#went = view.goTo.turn; this.goToPlace(view.goTo.place) }
    this.followers.tell('state')
    this.ask()
  }
  readonly showComment = (comment: string | undefined): void => { this.#comment = comment; if (this.#panel !== 'comments') this.openPanel('comments'); else this.followers.tell('state'); this.ask() }
  readonly chooseNear = ({ address, block }: { readonly address: string; readonly block: string }): void => { const spot = pictureSpot(this.doc, address); this.writing.writer.choose(spot ?? { block, at: 0 }); this.send({ kind: 'choosePicture', picture: address }) }
  readonly goToBookmark = (target: string): void => { const spot = bookmarkSpot(this.doc, target); if (spot === undefined) this.say('That place is not in the file any more'); else this.choose({ from: spot, to: spot }) }
  readonly goToNote = (note: string): void => { const id = readBlockId(note), e = id === undefined ? undefined : this.doc.find(id), first = e === undefined ? undefined : firstParagraph(e); if (first !== undefined) this.choose({ from: { block: first, at: 0 }, to: { block: first, at: 0 } }) }
  readonly enterEdge = (kind: 'header' | 'footer', pages: 'others' | 'first' | 'even'): void => { const { first } = edgesOf(this.doc, this.look.section)[kind][pages]; if (first !== undefined) this.choose({ from: { block: first, at: 0 }, to: { block: first, at: 0 } }) }
  readonly backToBody = (): void => {
    const page = this.#desk?.pages[this.#pageNow], line = page === undefined ? undefined : this.pages.linesOn(page.index).find((l) => l.part === 'body'), block = line?.block ?? this.body.ids[0]
    if (block !== undefined) this.writing.writer.choose({ block, at: line?.from ?? 0 })
    this.ask()
    this.takeKeys()
  }
  readonly changes = (): void => { this.#own = true }
  #request(edits: readonly RawEdit[], says: string): string | undefined {
    this.#pasted = undefined
    this.#own = true
    return this.host.edit(edits, says)?.refusal.message
  }
  #refused(message: string, edits: readonly RawEdit[], says: string): boolean {
    const allows = /"(\w+)": true/.exec(message)?.[1]
    if (allows === undefined || edits.some((e) => e[allows] === true)) return false
    this.send({ kind: 'ask', question: { kind: 'confirm', says, title: `${says}?`, yes: 'Do it anyway', no: 'Cancel', message: plainMessage(message), edits: edits.map((e) => ({ ...e, [allows]: true })) } })
    return true
  }
  readonly edit = (edits: readonly RawEdit[], says: string, after?: After): boolean => {
    this.writing.writer.settle()
    const message = edits.length === 0 ? undefined : this.#request(edits, says)
    if (message !== undefined) { if (!this.#refused(message, edits, says)) this.send({ kind: 'ask', question: { kind: 'refused', says, message: plainMessage(message) } }); return false }
    if (after !== undefined) { const spot = spotAfter(this.doc, this.flowOf(after.block), after); this.writing.writer.choose(spot); this.reveal(spot) }
    if (this.canEdit) this.takeKeys()
    return true
  }
  readonly turnBack = (way: 'undo' | 'redo'): void => {
    const report = (): void => { this.say(way === 'undo' ? 'That could not be undone' : 'That could not be done again') }, seen = (): void => { this.reveal(this.writing.writer.state.head) }
    this.writing.writer.settle()
    this.#pasted = undefined
    this.#own = true
    this.host[way]().then(seen).catch(report)
  }
  get chosenParagraphs(): readonly string[] { const { over } = this, flow = this.flowOf(over.from.block), cells = this.look.table; return flow === undefined ? [] : cells?.many === true ? this.#looks.inCells(this) : reached(this.doc, flow, over).map((r) => r.block) }
  readonly numbered = (block: string): boolean => { const id = readBlockId(block); return id !== undefined && this.doc.label(id) !== undefined }
  readonly restyleChosen = (style: TextStyleInput, says: string): void => { this.edit(styleEdits(this, style), says) }
  readonly restyleParagraphs = (style: Readonly<Record<string, unknown>>, says: string): void => { this.edit([setParagraphStyle(this.chosenParagraphs, { style })], says) }
  readonly emptyCells = (): void => { const { table } = this.look; if (table !== undefined) this.edit([setTableCells(table.table, table.address, { content: Array.from({ length: table.toRow - table.fromRow + 1 }, () => Array.from({ length: table.toColumn - table.fromColumn + 1 }, () => '')) })], 'Empty the cells') }
  readonly level = (by: 1 | -1): void => {
    const { paragraph } = this.look, next = paragraph.level + by
    if (paragraph.list === undefined) { this.restyleParagraphs({ indent: Math.max(0, paragraph.indent + by * 36) }, by > 0 ? 'More indent' : 'Less indent'); return }
    if (next >= 1 && next <= 9) this.edit([setList(this.chosenParagraphs, { level: next })], by > 0 ? 'Next level' : 'Level before')
  }
  readonly putFiles = (files: readonly File[], spot?: Spot): void => { putFiles(this, files, spot) }
  readonly showFound = (found: readonly Found[], now: number): void => { this.#found = found; this.#foundNow = now; this.ask() }
  readonly say = (notice: string | undefined): void => { this.#notice = notice; this.followers.tell('state') }
  readonly openPanel = (panel: PanelName | undefined): void => { this.#panel = panel === this.#panel ? undefined : panel; if (this.#panel !== 'find') this.#found = []; if (this.#panel !== 'comments') this.#comment = undefined; this.ask(); this.followers.tell('state'); if (this.#panel === undefined) this.takeKeys() }
  readonly openDialog = (dialog: DialogName | undefined): void => { this.writing.writer.settle(); this.#dialog = dialog; this.followers.tell('state') }
  readonly keysAfterQuestion = (): void => { if (this.#dialog === undefined && questionShown(this.state) === undefined) this.takeKeys() }
  readonly openMenu = (menu: MenuShown | undefined): void => { this.#menu = menu; this.followers.tell('state'); if (menu === undefined) this.takeKeys() }
  readonly pagePoint = (at: { readonly x: number; readonly y: number }): { readonly x: number; readonly y: number } => (this.#scroller === undefined ? at : onPage(this.#scroller, at))
}
function firstParagraph(e: Element): string | undefined { for (const one of everyElement(e)) if (one.name === 'w:p') return one.attributes['k']; return undefined }
