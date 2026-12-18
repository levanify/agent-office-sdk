import type { FileHost, PersonHere, RawEdit } from '@office/core'
import type { FontBook } from '@office/draw'
import { fillField, Followers, Lifetime, LinkStates, nothingHasKeys, oncePerFrame, onPage, PageFonts, readField, type Scrolled, scrolledTo, scrollTo, takeKeys, watchSize, writeField } from '@office/draw/editor'
import { quotedSheet, writeBox, type Box } from '../model/address.ts'
import type { Cell } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import { placeOfCell } from '../model/place.ts'
import type { InputRule, SheetParts } from '../model/sheet-parts.ts'
import type { CellStyle } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { SheetMetrics } from '../layout/sheet-metrics.ts'
import { choiceOfKeys, drawingOfPlace, keysOfChoice, keysOfSpot, pickOfPlace, placeOfPick, spotOfKeys, startAt, type ChoiceKeys } from './choice-keys.ts'
import { groundOf, wholeMerges, type Ground } from './ground.ts'
import { firstShown, stepTo, turnWithin, type Direction } from './moves.ts'
import { suggestionsAt, wordsIn, type Suggestion } from './formula-words.ts'
import { extentOf, frameOnScreen, mostScrolled, panesOf, scrollToShow, type Panes } from './panes.ts'
import { DrawingsHere } from './drawings-here.ts'
import { placeOfField, type FieldPlace } from './field-place.ts'
import { NamedCells, namesToType } from './named-cells.ts'
import { ReadAloud } from './read-aloud.ts'
import { listAt, marksOf, type SheetMarks } from './sheet-marks.ts'
import { ChoiceTotals } from './totals.ts'
import { typedEdits } from './typed-edits.ts'
import { WaitingCells } from './waiting-cells.ts'
import { wordsOfCell } from './cell-words.ts'
import { boxOfPick, currentPick, oneCell, type Choice, type Pick, type Spot } from './states/choosing.ts'
import { fieldOf, questionShown, sheetEditor, type EditorEvent, type SheetEditor, type Sent } from './states/sheet-editor.ts'
import type { Begin, Typing } from './states/typing.ts'

export type PanelName = 'format' | 'rules' | 'input' | 'names' | 'find' | 'comments' | 'trace' | 'checks' | 'page' | 'drawing' | 'tables' | 'files'
export type DialogName = 'goalSeek' | 'sort' | 'link' | 'functions' | 'pasteSpecial' | 'size' | 'chart' | 'sensitivity' | 'calculation' | 'protect' | 'fileLink' | 'outside' | 'source'
export interface MenuShown { readonly of: 'cells' | 'rows' | 'columns' | 'tab' | 'filter' | 'list' | 'drawing'; readonly x: number; readonly y: number; readonly id: string }
export interface Copied { readonly id: string; readonly sheet: SheetId; readonly keys: ChoiceKeys; readonly cut: boolean; readonly cells: readonly (Cell | undefined)[] }
interface Kept { readonly choice: Choice; readonly x: number; readonly y: number; readonly zoom: number }
interface Measured { readonly sheet: SheetReader; readonly version: number; readonly ground: Ground; readonly metrics: SheetMetrics; readonly marks: SheetMarks }
export interface Look { readonly sheet: SheetId; readonly sheetName: string; readonly parts: SheetParts; readonly version: number; readonly choice: Choice; readonly address: string; readonly cell: Cell | undefined; readonly style: CellStyle; readonly canEdit: boolean }
interface Suggested { readonly start: number; readonly end: number; readonly list: readonly Suggestion[]; readonly index: number }
interface Pictures { readonly begin: (lifetime: Lifetime, book: () => WorkbookReader, fonts: FontBook, changed: () => void) => void }
type Draw = (view: SheetView, canvas: HTMLCanvasElement, panes: Panes) => void

export class SheetView {
  readonly host: FileHost<WorkbookReader>
  readonly fonts: FontBook
  readonly followers = new Followers()
  readonly waiting: WaitingCells
  readonly links: LinkStates
  readonly #draw: Draw
  readonly #pictures: Pictures
  readonly #kept = new Map<SheetId, Kept>()
  readonly #measured = new Map<SheetId, Measured>()
  #lifetime = new Lifetime()
  #ask: () => void = () => undefined
  #canvas: HTMLCanvasElement | undefined
  #scroller: HTMLElement | undefined
  #spacer: HTMLElement | undefined
  #field: HTMLTextAreaElement | undefined
  #writing = false
  #state: SheetEditor
  #keys: ChoiceKeys
  #fieldKeys: ReturnType<typeof keysOfSpot> | undefined
  #version: number
  #panes: Panes | undefined
  #look: Look | undefined
  #panel: PanelName | undefined
  #dialog: DialogName | undefined
  #menu: MenuShown | undefined
  #copied: Copied | undefined
  #drawing: string | undefined
  #hover: { readonly x: number; readonly y: number; readonly says: readonly string[] } | undefined
  #wish: { readonly x: number; readonly y: number } | undefined
  #here = ''
  #went = 0
  #notice: string | undefined
  #breaks = false
  #tabFrom: number | undefined
  #renaming: SheetId | undefined
  #place: FieldPlace | undefined
  readonly pageFonts = new PageFonts()
  readonly read = new ReadAloud(this)
  readonly totals = new ChoiceTotals(this)
  readonly drawings = new DrawingsHere(this)
  readonly #names = new NamedCells()
  #suggested: { readonly field: Typing | undefined; readonly by: object; readonly found: Suggested | undefined } | undefined
  #suggest: { readonly text: string; readonly index: number; readonly closed: boolean } = { text: '', index: 0, closed: false }
  constructor(host: FileHost<WorkbookReader>, fonts: FontBook, draw: Draw, pictures: Pictures, place: string | undefined) {
    this.host = host
    this.fonts = fonts
    this.#draw = draw
    this.#pictures = pictures
    this.links = new LinkStates(host, () => { this.followers.tell('state') })
    this.waiting = new WaitingCells(() => { this.followers.tell('waiting'); this.ask() })
    const { reader, version } = host.view(), { sheet, choice, drawing, asked } = startAt(reader, place)
    this.#drawing = drawing
    this.#state = sheetEditor.start({ sheet: sheet.id, choice })
    this.#keys = keysOfChoice(sheet, choice)
    this.#version = version
    this.#wish = asked ? { x: -1, y: -1 } : undefined
  }
  get state(): SheetEditor { return this.#state }
  get book(): WorkbookReader { return this.host.view().reader }
  get panel(): PanelName | undefined { return this.#panel }
  get dialog(): DialogName | undefined { return this.#dialog }
  get menu(): MenuShown | undefined { return this.#menu }
  get copied(): Copied | undefined { return this.#copied }
  get drawing(): string | undefined { return this.#drawing }
  get hover(): { readonly x: number; readonly y: number; readonly says: readonly string[] } | undefined { return this.#hover }
  get notice(): string | undefined { return this.#notice }
  get panes(): Panes | undefined { return this.#panes }
  get renaming(): SheetId | undefined { return this.#renaming }
  get place(): FieldPlace | undefined { return this.#place }
  get lifetime(): Lifetime { return this.#lifetime }
  get sheet(): SheetReader { return this.sheetOf(this.#state.sheet) }
  readonly sheetOf = (id: string): SheetReader => {
    const { sheets } = this.book, found = sheets.find((s) => s.id === id) ?? sheets.find((s) => s.visibility === 'visible') ?? sheets[0]
    if (found === undefined) throw new Error('A workbook has at least one sheet')
    return found
  }
  readonly measured = (sheet: SheetReader = this.sheet): Measured => {
    const known = this.#measured.get(sheet.id), version = this.host.view().version
    if (known?.version === version && known.sheet === sheet) return known
    const metrics = known?.sheet === sheet ? known.metrics : new SheetMetrics(this.book, sheet, this.fonts)
    if (known?.sheet === sheet) metrics.changed()
    const made = { sheet, version, metrics, ground: groundOf(sheet), marks: marksOf(this.book, sheet, metrics) }
    this.#measured.set(sheet.id, made)
    return made
  }
  get ground(): Ground { return this.measured().ground }
  get canEdit(): boolean { const { role } = this.host.view(); return role === 'editor' || role === 'owner' }
  readonly can = (edit: string): boolean => this.host.canDo?.(edit) ?? true
  get look(): Look {
    const { version } = this.host.view(), { choice } = this.#state, { sheet } = this, known = this.#look
    if (known?.version === version && known.choice === choice && known.sheet === sheet.id && known.canEdit === this.canEdit) return known
    const { active } = choice, cell = this.ground.cellAt(active.row, active.column), { row, column } = keysOfSpot(sheet, active)
    const style = cell?.style ?? (row === undefined ? undefined : sheet.rowSizes.get(row)?.style) ?? (column === undefined ? undefined : sheet.columnSizes.get(column)?.style) ?? 0
    return this.#look = { sheet: sheet.id, sheetName: sheet.name, parts: sheet.parts, version, choice, cell, style: this.book.style(style), address: writeBox({ fromRow: active.row, toRow: active.row, fromColumn: active.column, toColumn: active.column }), canEdit: this.canEdit }
  }
  get names(): NamedCells { return this.#names.read(this.book, this.host.view().version) }
  get breaksShown(): boolean { return this.#breaks }
  readonly showBreaks = (on: boolean): void => { this.#breaks = on; this.followers.tell('state'); this.ask() }
  readonly listAt = (spot: Spot): InputRule | undefined => listAt(this.measured().marks, spot)
  get zoom(): number { return this.#kept.get(this.sheet.id)?.zoom ?? Math.min(4, Math.max(0.25, this.sheet.parts.view.zoom / 100)) }

  readonly root = (root: HTMLDivElement): (() => void) => {
    const lifetime = this.#lifetime = new Lifetime()
    this.#ask = oncePerFrame(lifetime, this.#paint)
    lifetime.follow(this.host.subscribe, this.#hostChanged)
    this.#pictures.begin(lifetime, () => this.book, this.fonts, this.ask)
    if (this.#scroller !== undefined) {
      lifetime.until(watchSize(this.#scroller, this.#ask))
      lifetime.listen<HTMLElementEventMap, 'wheel'>(this.#scroller, 'wheel', (event) => { if (event.ctrlKey || event.metaKey) { event.preventDefault(); this.setZoom(this.zoom * Math.exp(-event.deltaY / 300)) } }, { passive: false })
    }
    lifetime.listen<DocumentEventMap, 'visibilitychange'>(root.ownerDocument, 'visibilitychange', this.#ask)
    this.waiting.begin(lifetime, this.book)
    this.read.begin(lifetime)
    this.links.begin(lifetime, root.ownerDocument)
    this.totals.begin(lifetime)
    this.#hostChanged()
    const { doing } = this.#state
    if (doing.kind === 'typing') this.#hold(doing.attempt, doing.field.sheet, doing.field.at)
    this.#ask()
    lifetime.until(this.pageFonts.open())
    this.#wantFonts()
    lifetime.until(this.fonts.whenLate(this.#remeasure))
    return () => { this.host.release(); lifetime.close() }
  }
  #wantFonts(): void {
    const report = (): void => { this.say('We could not load every font of this file. Some text is drawn with another font') }
    this.fonts.want([...new Set(this.book.styles.map((s) => s.font.name))]).then(this.#remeasure, report)
  }
  readonly #remeasure = (): void => { if (!this.#lifetime.open) return; this.#measured.clear(); this.followers.tell('state'); this.ask() }
  readonly canvas = (element: HTMLCanvasElement): (() => void) => { this.#canvas = element; return () => { this.#canvas = undefined } }
  readonly scroller = (element: HTMLDivElement): (() => void) => { this.#scroller = element; return () => { this.#scroller = undefined } }
  readonly spacer = (element: HTMLDivElement): (() => void) => { this.#spacer = element; return () => { this.#spacer = undefined } }
  readonly field = (element: HTMLTextAreaElement): (() => void) => { this.#field = element; this.#writeField(); if (nothingHasKeys()) takeKeys(element); return () => { this.#field = undefined } }
  readonly ask = (): void => { this.#ask() }
  readonly takeKeys = (): void => { takeKeys(this.#field) }
  readonly fieldChanged = (): void => {
    if (this.#field === undefined || this.#writing) return
    const now = readField(this.#field), { doing } = this.#state
    if (doing.kind === 'typing') this.send({ kind: 'type', with: { kind: 'change', ...(/^[-+]?[\d.,]+%%$/.test(now.text) && now.to === now.text.length - 1 ? { text: now.text.slice(0, -1), from: now.to, to: now.to } : now) } })
    else if (doing.kind === 'looking' && now.text !== '' && questionShown(this.#state) === undefined && this.canEdit) {
      const percent = /^[-+]?[\d.]$/.test(now.text) && /%/.test(this.look.style.numberFormat), begun = this.#begin(now.text, 'quick', 'cell')
      this.send({ kind: 'begin', field: percent ? { ...begun, text: `${now.text}%`, from: now.to, to: now.to } : { ...begun, from: now.from, to: now.to } })
    } else this.#writeField()
  }
  readonly caretMoved = (): void => {
    if (this.#field === undefined || this.#writing || this.#state.doing.kind !== 'typing') return
    const { from, to } = readField(this.#field)
    this.send({ kind: 'type', with: { kind: 'caret', from, to } })
  }
  #begin(text: string, way: Begin['way'], place: Begin['place']): Begin { return { sheet: this.#state.sheet, at: this.#state.choice.active, text, original: undefined, way, place } }
  readonly typeIn = (text: string | undefined, place: Begin['place'], caret?: number): void => {
    if (!this.canEdit) { this.say('You can look at this file, and not change it'); return }
    const original = wordsOfCell(this.book, this.sheet, this.#state.choice.active), field = text ?? original
    this.send({ kind: 'begin', field: { ...this.#begin(field, 'full', place), original, ...(caret === undefined ? {} : { from: caret, to: caret }) } })
    this.takeKeys()
  }
  #writeField(): void {
    if (this.#field === undefined) return
    const field = fieldOf(this.#state), now = readField(this.#field)
    this.#writing = true
    if (field === undefined) { if (now.text !== '') fillField(this.#field, { text: '', from: 0, to: 0 }) }
    else if (now.text === '' || !this.#field.matches(':focus')) { if (now.text !== field.text || now.from !== field.from || now.to !== field.to) fillField(this.#field, field) }
    else if (now.text !== field.text || now.from !== field.from || now.to !== field.to) writeField(this.#field, field)
    this.#writing = false
  }

  get suggestions(): Suggested | undefined {
    const field = fieldOf(this.#state), known = this.#suggested, by = this.#suggest
    if (known?.field === field && known?.by === by) return known.found
    const found = field === undefined || field.from !== field.to || by.closed && by.text === field.text ? undefined : suggestionsAt(wordsIn(field.text), field.to, namesToType(this.book))
    this.#suggested = { field, by, found: found === undefined ? undefined : { ...found, index: by.text === field?.text ? Math.min(by.index, found.list.length - 1) : 0 } }
    return this.#suggested.found
  }
  readonly suggest = (by: number | 'close'): void => {
    const field = fieldOf(this.#state), now = this.suggestions
    if (field === undefined || now === undefined) return
    this.#suggest = by === 'close' ? { text: field.text, index: 0, closed: true } : { text: field.text, index: (now.index + by + now.list.length) % now.list.length, closed: false }
    this.followers.tell('state')
  }
  readonly accept = (chosen?: Suggestion): void => {
    const now = this.suggestions, one = chosen ?? now?.list[now.index]
    if (now === undefined || one === undefined) return
    this.send({ kind: 'type', with: { kind: 'swap', start: now.start, end: now.end, text: one.kind === 'function' ? `${one.text}(` : one.text } })
    this.takeKeys()
  }
  readonly finish = (way?: Direction, how: 'here' | 'everywhere' | 'leaving' = 'here'): void => {
    const field = fieldOf(this.#state)
    if (field === undefined) return
    const { ground } = this.measured(this.sheetOf(field.sheet)), { choice } = this.#state
    if (how === 'leaving') this.forgetTab()
    this.send({ kind: 'finish', choice: way === undefined ? choice : how === 'leaving' ? oneCell(stepTo(ground, choice.active, way)) : this.#after(ground, choice, way), everywhere: how === 'everywhere' })
    this.revealActive()
  }
  readonly turn = (way: Direction): void => {
    this.send({ kind: 'choose', with: { kind: 'replace', choice: this.#after(this.ground, this.#state.choice, way) } })
    this.revealActive()
  }
  #after(ground: Ground, choice: Choice, way: Direction): Choice {
    const inside = turnWithin(ground, choice, way)
    if (inside !== undefined) return { ...choice, ...inside }
    const across = way === 'left' || way === 'right', tabbed = this.#tabFrom
    this.#tabFrom = across ? tabbed ?? choice.active.column : undefined
    const from = !across && way === 'down' && tabbed !== undefined ? { row: choice.active.row, column: tabbed } : choice.active
    return oneCell(stepTo(ground, from, way))
  }
  readonly send = (event: EditorEvent): void => {
    const before = this.#state, after = sheetEditor.step(before, event)
    if (after === before) return
    this.#state = after
    const field = fieldOf(after), sheetChanged = after.sheet !== before.sheet
    if (sheetChanged) this.#keep(before)
    if (after.choice !== before.choice || sheetChanged) { this.#keys = keysOfChoice(field === undefined ? this.sheet : this.sheetOf(field.sheet), after.choice); this.#notice = undefined }
    if (after.doing.kind === 'typing' && (before.doing.kind !== 'typing' || before.doing.attempt !== after.doing.attempt)) this.#hold(after.doing.attempt, after.doing.field.sheet, after.doing.field.at)
    else if (after.doing.kind !== 'typing' && before.doing.kind === 'typing') { this.host.release(); this.#fieldKeys = undefined }
    for (const sent of after.sending) if (!before.sending.includes(sent)) this.#deliver(sent)
    if (questionShown(this.#state) !== undefined) this.#menu = undefined
    this.#hover = undefined
    this.#writeField()
    this.followers.tell('state')
    this.ask()
  }
  #keep(s: SheetEditor): void {
    const id = this.sheetOf(s.sheet).id, at = this.#scroller === undefined ? undefined : scrolledTo(this.#scroller), next = this.#kept.get(this.sheet.id)
    this.#kept.set(id, { zoom: this.#kept.get(id)?.zoom ?? this.sheetOf(s.sheet).parts.view.zoom / 100, choice: fieldOf(s) === undefined ? s.choice : this.#kept.get(id)?.choice ?? s.choice, x: at?.x ?? 0, y: at?.y ?? 0 })
    this.#wish = next === undefined ? { x: 0, y: 0 } : { x: next.x, y: next.y }
    this.#drawing = undefined
  }
  readonly showSheet = (id: string, choice?: Choice): void => {
    const sheet = this.sheetOf(id)
    this.send({ kind: 'show', sheet: sheet.id, choice: choice ?? this.#kept.get(sheet.id)?.choice ?? oneCell(firstShown(this.measured(sheet).ground, { row: 1, column: 1 })) })
  }
  readonly forgetTab = (): void => { this.#tabFrom = undefined }
  readonly goTo = (sheet: string, pick: Pick): void => {
    const choice: Choice = { active: pick.from, picks: [pick], current: 0 }
    this.chooseDrawing(undefined)
    if (this.sheet.id === sheet) this.send({ kind: 'choose', with: { kind: 'replace', choice } }); else this.showSheet(sheet, choice)
    this.reveal({ fromRow: pick.from.row, toRow: pick.from.row, fromColumn: pick.from.column, toColumn: pick.from.column })
  }
  readonly goToPlace = (place: string): void => {
    const cells = pickOfPlace(this.book, place), drawn = cells === undefined ? drawingOfPlace(this.book, place) : undefined, sheet = cells?.sheet ?? drawn?.sheet
    if (sheet === undefined) { this.say('That place is not in the file any more'); return }
    if (sheet.visibility !== 'visible') this.say(`${sheet.name} is a hidden sheet`)
    if (cells !== undefined) this.goTo(sheet.id, cells.pick)
    if (drawn !== undefined) { if (this.sheet.id !== sheet.id) this.showSheet(sheet.id); this.chooseDrawing(drawn.drawing.id); this.revealInNextFrame() }
  }
  readonly choose = (pick: Pick, options: { readonly reveal?: boolean } = {}): void => {
    this.send({ kind: 'choose', with: { kind: 'pick', at: pick.from, to: pick.to, whole: pick.whole } })
    if (options.reveal !== false) this.revealActive()
  }
  readonly revealActive = (): void => { const { active } = this.#state.choice; this.reveal(wholeMerges(this.ground, { fromRow: active.row, toRow: active.row, fromColumn: active.column, toColumn: active.column })) }
  readonly revealInNextFrame = (): void => { this.#wish = { x: -1, y: -1 }; this.ask() }
  readonly reveal = (box: Box): void => {
    const panes = this.#measurePanes()
    if (panes === undefined) { this.revealInNextFrame(); return }
    this.scrollBy(scrollToShow(panes, box))
  }
  readonly scrollBy = ({ x, y }: { readonly x: number; readonly y: number }): void => { this.#wish = { x, y }; this.ask() }

  #measurePanes(): Panes | undefined {
    if (this.#scroller === undefined) return undefined
    const { x, y, width, height }: Scrolled = scrolledTo(this.#scroller), wish = this.#wish, { metrics, ground } = this.measured(), { view } = this.sheet.parts
    if (width === 0 || height === 0) return undefined
    const at = wish === undefined || wish.x < 0 ? { x, y } : wish
    return panesOf({ metrics, width, height, sharpness: this.#scroller.ownerDocument.defaultView?.devicePixelRatio ?? 1, zoom: this.zoom, x: Math.min(at.x, mostScrolled - width), y: Math.min(at.y, mostScrolled - height), headings: view.headings, levels: ground.levels })
  }
  readonly #paint = (): void => {
    let panes = this.#measurePanes()
    if (panes === undefined || this.#canvas === undefined || this.#scroller === undefined || this.#spacer === undefined) return
    if (this.#wish !== undefined && this.#wish.x < 0) { this.#wish = scrollToShow(panes, this.drawings.box ?? boxOfPick(currentPick(this.#state.choice))); panes = this.#measurePanes() ?? panes }
    const { used } = this.ground, extent = extentOf(panes, { row: used.rows, column: used.columns })
    this.#spacer.style.width = `${extent.width}px`
    this.#spacer.style.height = `${extent.height}px`
    if (this.#wish !== undefined) { scrollTo(this.#scroller, this.#wish.x, this.#wish.y); this.#wish = undefined }
    this.#panes = panes
    this.#place = placeOfField(this, panes, this.#place)
    this.#draw(this, this.#canvas, panes)
    this.#sayHere()
    this.followers.tell('frame')
  }
  #sayHere(): void {
    const place = this.drawings.chosen?.drawing.id ?? placeOfPick(this.sheet, currentPick(this.#state.choice))
    if (place === undefined || place === this.#here || fieldOf(this.#state) !== undefined) return
    this.#here = place
    this.host.here(place)
  }
  readonly setZoom = (zoom: number): void => {
    const next = Math.min(4, Math.max(0.25, Math.round(zoom * 100) / 100)), panes = this.#panes, at = this.#scroller === undefined ? undefined : scrolledTo(this.#scroller), { id } = this.sheet, scale = next / this.zoom
    this.#kept.set(id, { choice: this.#state.choice, x: 0, y: 0, ...this.#kept.get(id), zoom: next })
    if (panes !== undefined && at !== undefined) this.#wish = { x: at.x * scale, y: at.y * scale }
    this.followers.tell('state')
    this.ask()
  }

  readonly #hostChanged = (): void => {
    const view = this.host.view()
    if (view.version !== this.#version) {
      this.#version = view.version
      this.waiting.changed(view.reader, view.waiting)
      this.#follow()
    } else this.waiting.settled(view.waiting)
    for (const { turn, says, message } of view.lost) if (!this.#state.questions.some((q) => q.kind === 'lost' && q.turn === turn)) this.send({ kind: 'ask', question: { kind: 'lost', turn, says, message } })
    if (view.goTo !== undefined && view.goTo.turn !== this.#went) { this.#went = view.goTo.turn; this.goToPlace(view.goTo.place) }
    this.followers.tell('state')
    this.ask()
  }
  #follow(): void {
    const s = this.#state, field = fieldOf(s), home = this.book.sheets.find((sheet) => sheet.id === (field?.sheet ?? s.sheet)), shown = this.sheet
    if (home === undefined) { const choice = oneCell(firstShown(this.ground, { row: 1, column: 1 })); this.send({ kind: 'moved', sheet: shown.id, choice, field: undefined, message: 'Somebody deleted the sheet you were typing in' }); return }
    const choice = choiceOfKeys(home, this.#keys), at = this.#fieldKeys === undefined ? undefined : spotOfKeys(home, this.#fieldKeys)
    this.send({ kind: 'moved', sheet: shown.id, choice, field: at, message: 'Somebody deleted the cell you were typing in' })
  }
  #hold(attempt: number, id: string, at: Spot): void {
    const sheet = this.sheetOf(id), keys = keysOfSpot(sheet, at)
    this.#fieldKeys = keys
    if (keys.row === undefined || keys.column === undefined) return
    const taken = (person: PersonHere | undefined): void => { if (person !== undefined) this.send({ kind: 'taken', attempt, message: `${person.name} is typing in this cell` }) }
    const report = (): void => { this.say('We cannot ask whether somebody else is typing in this cell') }
    this.host.hold(placeOfCell(sheet.id, keys.row, keys.column)).then(taken, report)
  }
  #deliver(sent: Sent): void {
    const sheet = this.sheetOf(sent.sheet), made = typedEdits(this.book, sheet, sent)
    if ('confirm' in made) { this.send({ kind: 'saved', id: sent.id }); this.send({ kind: 'ask', question: { kind: 'confirm', says: made.says, yes: made.yes, message: made.confirm, edits: made.edits } }); return }
    if ('message' in made) { this.send({ kind: 'notSaved', id: sent.id, message: made.message }); return }
    const attempt = this.#request(made.edits, made.says)
    this.send(attempt === undefined ? { kind: 'saved', id: sent.id } : { kind: 'notSaved', id: sent.id, message: plainMessage(attempt) })
    if (attempt === undefined && made.notice !== undefined) this.say(made.notice)
  }
  #request(edits: readonly RawEdit[], says: string): string | undefined {
    if (edits.length === 0) return undefined
    const before = this.waiting.before(this.book, edits), attempt = this.host.edit(edits, says)
    if (attempt === undefined) this.waiting.made(this.book, edits, before)
    return attempt?.refusal.message
  }
  readonly edit = (edits: readonly RawEdit[], says: string): boolean => {
    const message = this.#request(edits, says)
    if (message === undefined) { this.takeKeys(); return true }
    const allows = /"(\w+)": true/.exec(message)?.[1]
    if (allows !== undefined && !edits.some((e) => e[allows] === true)) this.send({ kind: 'ask', question: { kind: 'confirm', says, yes: 'Do it anyway', message: plainMessage(message), edits: edits.map((e) => ({ ...e, [allows]: true })) } })
    else this.send({ kind: 'ask', question: { kind: 'refused', says, message: plainMessage(message) } })
    return false
  }
  readonly addressOf = (pick: Pick, sheet: SheetReader = this.sheet): string => `${quotedSheet(sheet.name)}!${writeBox(boxOfPick(pick), pick.whole === 'sheet' ? 'rows' : pick.whole)}`
  readonly say = (notice: string | undefined): void => { this.#notice = notice; this.followers.tell('state') }
  readonly openPanel = (panel: PanelName | undefined): void => { this.#panel = panel === this.#panel ? undefined : panel; this.followers.tell('state'); if (this.#panel === undefined) this.takeKeys() }
  readonly openDialog = (dialog: DialogName | undefined): void => { this.#dialog = dialog; this.followers.tell('state'); if (dialog === undefined) this.keysAfterDialog() }
  readonly keysAfterDialog = (): void => { this.#lifetime.frame(() => { if (this.#dialog === undefined && questionShown(this.#state) === undefined) this.takeKeys() }) }
  readonly openMenu = (menu: MenuShown | undefined): void => { this.#menu = menu; this.#hover = undefined; this.followers.tell('state'); if (menu === undefined) this.takeKeys() }
  readonly rename = (sheet: SheetId | undefined): void => { this.#renaming = sheet; this.followers.tell('state'); if (sheet === undefined) this.takeKeys() }
  readonly keepCopied = (copied: Copied | undefined): void => { this.#copied = copied; this.followers.tell('state'); this.ask() }
  readonly chooseDrawing = (id: string | undefined): void => { if (this.#drawing === id) return; this.#drawing = id; this.followers.tell('state'); this.ask() }
  readonly explain = (hover: { readonly x: number; readonly y: number; readonly says: readonly string[] } | undefined): void => {
    if (hover === this.#hover || hover !== undefined && this.#hover?.x === hover.x && this.#hover.y === hover.y && this.#hover.says.join() === hover.says.join()) return
    this.#hover = hover
    this.followers.tell('state')
  }
  readonly underFrame = ({ x, y, height }: { readonly x: number; readonly y: number; readonly height: number }): { readonly x: number; readonly y: number } => { const at = { x, y: y + height }; return this.#scroller === undefined ? at : onPage(this.#scroller, at) }
  readonly frameOf = (box: Box): ReturnType<typeof frameOnScreen> | undefined => (this.#panes === undefined ? undefined : frameOnScreen(this.#panes, box))
}
export const plainMessage = (message: string): string => message.replace(/\s*(?:Add|Say|Send) "\w+": true[^.]*\.?/g, '').replace(/ with (setSensitivityTable|protectSheet)/g, '').trim()
