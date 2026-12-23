import { whySelection } from './selection-rules.ts'
import { PersonalFilters, type PersonalFilter } from './personal-filters.ts'
import type { Draft, FileHost, RawEdit } from '@office/core'
import type { ChartTarget, FontBook } from '@office/draw'
import { Followers, Lifetime, LinkStates, NamesShown, oncePerFrame, onPage, PageFonts, plainMessage, type Scrolled, scrolledTo, scrollTo, takeKeys, watchSize, writingElsewhere } from '@office/draw/editor'
import { quotedSheet, writeBox, type Box } from '../model/address.ts'
import { rulesBroken } from '../calculator/input-rules.ts'
import type { Cell } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { InputRule, SheetParts } from '../model/sheet-parts.ts'
import type { CellStyle } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { SheetMetrics } from '../layout/sheet-metrics.ts'
import type { Explained } from './explaining.ts'
import { CellTyping } from './cell-typing.ts'
import { choiceOfKeys, drawingOfPlace, keysOfChoice, keysOfSpot, orderOfPlace, pickOfPlace, placeOfKeys, placeOfPick, startAt } from './choice-keys.ts'
import { groundOf, wholeMerges, type Ground } from './ground.ts'
import { firstShown, stepTo, turnWithin, type Direction } from './moves.ts'
import { shapeOf } from './held-words.ts'
import { extentOf, frameOnScreen, mostScrolled, panesOf, scrollToShow, type Panes } from './panes.ts'
import { DrawingsHere } from './drawings-here.ts'
import { placeOfField, type FieldPlace } from './field-place.ts'
import { NamedCells } from './named-cells.ts'
import { ReadAloud } from './read-aloud.ts'
import { listAt, marksOf, type SheetMarks } from './sheet-marks.ts'
import { ChoiceTotals } from './totals.ts'
import { WaitingCells } from './waiting-cells.ts'
import { LostCells } from './lost-cells.ts'
import { boxOfPick, currentPick, oneCell, type Choice, type Pick, type Spot, type ChoiceKeys } from './states/choosing.ts'
import type { Question } from './states/questions.ts'
import { fieldOf, questionShown, sheetEditor, type EditorEvent, type SheetEditor } from './states/sheet-editor.ts'
import { mayPoint } from './states/typing.ts'

export type PanelName = 'format' | 'rules' | 'input' | 'names' | 'find' | 'comments' | 'trace' | 'checks' | 'page' | 'drawing' | 'tables' | 'files'
export type DialogName = 'structure' | 'fixedArray' | 'goalSeek' | 'report' | 'duplicates' | 'splitText' | 'personal' | 'sparklines' | 'sort' | 'link' | 'functions' | 'pasteSpecial' | 'size' | 'chart' | 'sensitivity' | 'calculation' | 'protect' | 'fileLink' | 'outside' | 'source'
export interface Begun { readonly since: number; readonly shape: string }
interface Asks { readonly says: string; readonly yes: string; readonly message: string; readonly edits: readonly RawEdit[] }
interface Sending extends Partial<Begun> { readonly lands?: Choice | undefined }
export interface MenuShown extends MenuAsked { readonly since: number }
interface MenuAsked { readonly of: 'cells' | 'rows' | 'columns' | 'tab' | 'filter' | 'list' | 'drawing'; readonly x: number; readonly y: number; readonly id: string }
export interface Copied { readonly id: string; readonly sheet: SheetId; readonly keys: ChoiceKeys; readonly cut: boolean; readonly cells: readonly (Cell | undefined)[] }
interface Kept { readonly choice: Choice; readonly x: number; readonly y: number; readonly zoom: number }
interface Measured { readonly sheet: SheetReader; readonly version: number; readonly ground: Ground; readonly metrics: SheetMetrics; readonly marks: SheetMarks }
export interface Look { readonly sheet: SheetId; readonly sheetName: string; readonly parts: SheetParts; readonly version: number; readonly choice: Choice; readonly address: string; readonly cell: Cell | undefined; readonly style: CellStyle; readonly canEdit: boolean }
interface Pictures { readonly begin: (lifetime: Lifetime, book: () => WorkbookReader, fonts: FontBook, changed: () => void) => void }
type Draw = (view: SheetView, canvas: HTMLCanvasElement, panes: Panes) => void

export class SheetView {
  readonly host: FileHost<WorkbookReader>
  readonly fonts: FontBook
  readonly followers = new Followers()
  readonly waiting: WaitingCells
  readonly lost: LostCells
  readonly links: LinkStates
  readonly tags = new NamesShown()
  readonly #draw: Draw
  readonly #pictures: Pictures
  readonly #kept = new Map<SheetId, Kept>()
  readonly personal: PersonalFilters
  readonly #measured = new Map<SheetId, Measured>()
  #lifetime = new Lifetime()
  #ask: () => void = () => undefined
  #canvas: HTMLCanvasElement | undefined
  #scroller: HTMLElement | undefined
  #spacer: HTMLElement | undefined
  #state: SheetEditor
  #keys: ChoiceKeys
  #shape: string
  #version: number
  #panes: Panes | undefined
  #look: Look | undefined
  #panel: PanelName | undefined
  #dialog: DialogName | undefined
  #menu: MenuShown | undefined
  #copied: Copied | undefined
  #drawing: string | undefined
  #mark: ChartTarget | undefined
  #hover: Explained | undefined
  #wish: { readonly x: number; readonly y: number } | undefined
  #here = ''
  #went = 0
  #notice: string | undefined
  #breaks = false
  #tabFrom: number | undefined
  #renaming: SheetId | undefined
  #place: FieldPlace | undefined
  readonly pageFonts = new PageFonts()
  readonly typing = new CellTyping(this)
  readonly read = new ReadAloud(this)
  readonly totals = new ChoiceTotals(this)
  readonly drawings = new DrawingsHere(this)
  readonly #names = new NamedCells()
  constructor(host: FileHost<WorkbookReader>, fonts: FontBook, draw: Draw, pictures: Pictures, place: string | undefined) {
    this.personal = new PersonalFilters(host)
    this.host = host
    this.fonts = fonts
    this.#draw = draw
    this.#pictures = pictures
    this.links = new LinkStates(host, (at) => orderOfPlace(this.book, at), () => { this.lost.look(this.host.view().version, this.links.all); this.followers.tell('state') })
    this.waiting = new WaitingCells(() => { this.followers.tell('waiting'); this.ask() })
    this.lost = new LostCells(this.waiting.follow, () => { this.followers.tell('state'); this.ask() })
    const { reader, version } = host.view(), { sheet, choice, drawing, asked } = startAt(reader, place)
    this.#drawing = drawing
    this.#state = sheetEditor.start({ sheet: sheet.id, choice })
    this.#keys = keysOfChoice(sheet, choice)
    this.#version = version
    this.#shape = shapeOf(reader)
    this.#wish = asked ? { x: -1, y: -1 } : undefined
  }
  get state(): SheetEditor { return this.#state }
  get keys(): ChoiceKeys { return this.#keys }
  get begun(): Begun { return { since: this.host.view().revision, shape: this.#shape } }
  get version(): number { return this.host.view().version + this.lost.turn }
  get book(): WorkbookReader { const { reader, version } = this.host.view(); return this.lost.shown(reader, version) }
  get panel(): PanelName | undefined { return this.#panel }
  get dialog(): DialogName | undefined { return this.#dialog }
  get menu(): MenuShown | undefined { return this.#menu }
  get copied(): Copied | undefined { return this.#copied }
  get chartMark(): ChartTarget | undefined {
    const picked = this.#mark, chosen = this.drawings.chosen
    if (picked === undefined || chosen === undefined) return undefined
    const object = this.measured().metrics.objects.of(chosen.drawing, chosen.frame)
    return typeof object === 'string' ? undefined : object.targets?.find((target) => target.seriesId === picked.seriesId && target.key === picked.key)
  }
  get drawing(): string | undefined { return this.#drawing }
  get hover(): Explained | undefined { return this.#hover }
  get notice(): string | undefined { return this.#notice }
  get panes(): Panes | undefined { return this.#panes }
  get renaming(): SheetId | undefined { return this.#renaming }
  get place(): FieldPlace | undefined { return this.#place }
  get lifetime(): Lifetime { return this.#lifetime }
  get sheet(): SheetReader { return this.sheetOf(this.#state.sheet) }
  readonly sheetOf = (id: string): SheetReader => {
    const { sheets } = this.book, found = sheets.find((s) => s.id === id) ?? sheets.find((s) => s.visibility === 'visible') ?? sheets[0]
    if (found === undefined) throw new Error('A workbook has at least one sheet')
    return this.personal.showing(found, this.version)
  }
  readonly applyView = (filter: PersonalFilter | undefined): void => {
    const sheet = this.sheet
    this.personal.apply(sheet, filter)
    this.#measured.delete(sheet.id)
    this.#look = undefined
    const { active } = this.state.choice
    if (!this.ground.shownRow(active.row)) {
      const visible = firstShown(this.ground, active)
      this.choose({ from: visible, to: visible, whole: 'cells' })
    }
    this.openDialog(undefined)
    this.ask()
  }
  readonly measured = (sheet: SheetReader = this.sheet): Measured => {
    const known = this.#measured.get(sheet.id), { version } = this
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
    const { version, sheet } = this, { choice } = this.#state, known = this.#look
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
    this.waiting.begin(lifetime, this.host.view().reader)
    this.read.begin(lifetime)
    this.links.begin(lifetime, root.ownerDocument)
    this.tags.begin(lifetime, this.host, this.ask)
    this.totals.begin(lifetime)
    this.#hostChanged()
    lifetime.until(this.pageFonts.open())
    this.#wantFonts()
    lifetime.until(this.fonts.whenLate(this.#remeasure))
    return () => { lifetime.close() }
  }
  #wantFonts(): void {
    const report = (): void => { this.say('We could not load every font of this file. Some text is drawn with another font') }
    this.fonts.want([...new Set(this.book.styles.map((s) => s.font.name))]).then(this.#remeasure, report)
  }
  readonly #remeasure = (): void => { if (!this.#lifetime.open) return; this.#measured.clear(); this.followers.tell('state'); this.ask() }
  readonly canvas = (element: HTMLCanvasElement): (() => void) => { this.#canvas = element; return () => { this.#canvas = undefined } }
  readonly scroller = (element: HTMLDivElement): (() => void) => { this.#scroller = element; return () => { this.#scroller = undefined } }
  readonly spacer = (element: HTMLDivElement): (() => void) => { this.#spacer = element; return () => { this.#spacer = undefined } }
  readonly ask = (): void => { this.#ask() }
  readonly takeKeys = (): void => { takeKeys(this.typing.element) }
  readonly turn = (way: Direction): void => {
    this.send({ kind: 'choose', with: { kind: 'replace', choice: this.after(this.ground, this.#state.choice, way) } })
    this.revealActive()
  }
  readonly after = (ground: Ground, choice: Choice, way: Direction): Choice => {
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
    if (event.kind === 'choose') {
      const reason = whySelection(this.book, this.sheet, after.choice)
      if (reason !== undefined) { this.say(reason); return }
    }
    this.#state = after
    const field = fieldOf(after), sheetChanged = after.sheet !== before.sheet
    if (sheetChanged) this.#keep(before)
    if (after.choice !== before.choice || sheetChanged) { this.#keys = keysOfChoice(field === undefined ? this.sheet : this.sheetOf(field.sheet), after.choice); this.#notice = undefined }
    this.typing.moved(before, after)
    if (questionShown(this.#state) !== undefined) this.#menu = undefined
    this.#hover = undefined
    this.followers.tell('state')
    this.ask()
  }
  #keep(s: SheetEditor): void {
    const id = this.sheetOf(s.sheet).id, at = this.#scroller === undefined ? undefined : scrolledTo(this.#scroller), next = this.#kept.get(this.sheet.id)
    this.#kept.set(id, { zoom: this.#kept.get(id)?.zoom ?? this.sheetOf(s.sheet).parts.view.zoom / 100, choice: fieldOf(s) === undefined ? s.choice : this.#kept.get(id)?.choice ?? s.choice, x: at?.x ?? 0, y: at?.y ?? 0 })
    this.#wish = next === undefined ? { x: 0, y: 0 } : { x: next.x, y: next.y }
    this.#mark = undefined
    this.#drawing = undefined
  }
  readonly showSheet = (id: string, choice?: Choice): void => {
    const sheet = this.sheetOf(id), field = fieldOf(this.#state)
    if (field !== undefined && sheet.id !== this.sheet.id && !mayPoint(field)) this.typing.finish()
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
    const typing = fieldOf(this.#state), place = typing === undefined ? this.drawings.chosen?.drawing.id ?? placeOfPick(this.sheet, currentPick(this.#state.choice)) : placeOfKeys(this.sheetOf(typing.sheet), typing.cell)
    if (place === undefined || place === this.#here) return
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
      this.lost.look(view.version, this.links.all)
      this.#follow()
    } else this.waiting.settled(view.waiting)
    for (const { turn, says, message } of view.lost) if (!this.#state.questions.some((q) => q.kind === 'lost' && q.turn === turn)) this.send({ kind: 'ask', question: { kind: 'lost', turn, says, message } })
    if (view.goTo !== undefined && view.goTo.turn !== this.#went) { this.#went = view.goTo.turn; this.goToPlace(view.goTo.place) }
    this.followers.tell('state')
    this.ask()
  }
  #follow(): void {
    const s = this.#state, { doing } = s, shape = shapeOf(this.book), isSame = shape === this.#shape
    this.#shape = shape
    if (isSame) return
    if (doing.kind === 'dragging' && doing.drag.kind !== 'object') this.send({ kind: 'cancel' })
    const home = this.book.sheets.find((sheet) => sheet.id === (fieldOf(s)?.sheet ?? s.sheet)), shown = this.sheet, typed = home === undefined || doing.kind !== 'typing' ? undefined : this.typing.now(home, doing)
    const choice = home === undefined ? oneCell(firstShown(this.ground, { row: 1, column: 1 })) : choiceOfKeys(home, this.#keys)
    this.send({ kind: 'moved', sheet: shown.id, choice, field: typed?.field, pointing: typed?.pointing, message: home === undefined ? 'Somebody deleted the sheet you were typing in' : 'Somebody deleted the cell you were typing in' })
  }
  readonly request = (edits: readonly RawEdit[], says: string, by: { readonly draft?: Draft | undefined; readonly since?: number } = {}): string | undefined => {
    if (edits.length === 0) return undefined
    const { reader } = this.host.view(), before = this.waiting.before(reader, edits), attempt = by.draft === undefined ? this.host.edit(edits, says, by.since) : by.draft.send(edits, says)
    if (attempt === undefined) this.waiting.made(reader, edits, before)
    return attempt?.refusal.message
  }
  readonly edit = (edits: readonly RawEdit[], says: string, { since = this.begun.since, shape = this.#shape, lands }: Sending = {}): boolean => {
    if (shape !== this.#shape) { this.refuse(says, 'Rows, columns or sheets have moved since you opened this, so its cells may not be the ones you mean. Nothing was changed. Look at the cells, and do it again'); return false }
    const message = this.request(edits, says, { since })
    if (message === undefined) { if (lands !== undefined) this.#landed(lands); this.takeKeys(); return true }
    const allows = /"(\w+)": true/.exec(message)?.[1]
    if (allows !== undefined && !edits.some((e) => e[allows] === true)) this.confirm({ says, yes: 'Do it anyway', message: plainMessage(message), edits: edits.map((e) => ({ ...e, [allows]: true })), lands })
    else this.refuse(says, plainMessage(message))
    return false
  }
  readonly confirm = ({ lands, since = this.begun.since, ...asks }: Asks & Sending): void => { this.send({ kind: 'ask', question: { ...asks, kind: 'confirm', begun: { since, shape: this.#shape, lands } } }) }
  #landed(lands: Choice): void {
    this.send({ kind: 'choose', with: { kind: 'replace', choice: lands } })
    this.mentionRules(this.sheet, lands)
  }
  readonly mentionRules = (sheet: SheetReader, choice: Choice): void => {
    const broken = rulesBroken(this.book, choice.picks.map((pick) => ({ sheet, box: boxOfPick(pick) })))
    if (broken !== undefined) this.say(broken.message)
  }
  readonly agree = ({ id, edits, says, begun }: Extract<Question, { readonly kind: 'confirm' }>): void => { this.send({ kind: 'answered', id }); this.edit(edits, says, begun) }
  readonly refuse = (says: string, message: string): void => { this.send({ kind: 'ask', question: { kind: 'refused', says, message } }) }
  readonly addressOf = (pick: Pick, sheet: SheetReader = this.sheet): string => `${quotedSheet(sheet.name)}!${writeBox(boxOfPick(pick), pick.whole === 'sheet' ? 'rows' : pick.whole)}`
  readonly say = (notice: string | undefined): void => { this.#notice = notice; this.followers.tell('state') }
  readonly openPanel = (panel: PanelName | undefined): void => { this.#panel = panel === this.#panel ? undefined : panel; this.followers.tell('state'); if (this.#panel === undefined) this.takeKeys() }
  readonly openDialog = (dialog: DialogName | undefined): void => { this.#dialog = dialog; this.followers.tell('state'); }
  readonly keysAfterQuestion = (): void => { if (this.#dialog === undefined && questionShown(this.#state) === undefined && !writingElsewhere(this.typing.element)) this.typing.resume() }
  readonly openMenu = (menu: MenuAsked | undefined): void => { this.#menu = menu === undefined ? undefined : { ...menu, since: this.begun.since }; this.#hover = undefined; this.followers.tell('state'); if (menu === undefined) this.takeKeys() }
  readonly rename = (sheet: SheetId | undefined): void => { this.#renaming = sheet; this.followers.tell('state'); if (sheet === undefined) this.takeKeys() }
  readonly keepCopied = (copied: Copied | undefined): void => { this.#copied = copied; this.followers.tell('state'); this.ask() }
  readonly chooseDrawing = (id: string | undefined, mark?: ChartTarget): void => { if (this.#drawing === id && this.#mark === mark) return; this.#drawing = id; this.#mark = mark; this.followers.tell('state'); this.ask() }
  readonly explain = (hover: Explained | undefined): void => {
    if (hover === this.#hover || hover !== undefined && this.#hover?.x === hover.x && this.#hover.y === hover.y && this.#hover.old === hover.old && this.#hover.says.join() === hover.says.join()) return
    this.#hover = hover
    this.followers.tell('state')
  }
  readonly underFrame = ({ x, y, height }: { readonly x: number; readonly y: number; readonly height: number }): { readonly x: number; readonly y: number } => { const at = { x, y: y + height }; return this.#scroller === undefined ? at : onPage(this.#scroller, at) }
  readonly frameOf = (box: Box): ReturnType<typeof frameOnScreen> | undefined => (this.#panes === undefined ? undefined : frameOnScreen(this.#panes, box))
}
