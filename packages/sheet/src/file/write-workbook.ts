import { largest } from '../model/extremes.ts'
import { UserText } from '@office/core'
import type { PictureCutter } from '@office/draw'
import { attribute, bytesOfText, canonicalXml, childrenOf, element, mapElements, numberAt, OfficePackage, orderOf, readXml, withAttributes, withChildren, writeXml, type Element } from '@office/ooxml'
import { calculatorOf, startCalculating } from '../calculator/calculate.ts'
import { chartToWrite, isHidden, plotsOnlyVisible } from '../calculator/chart-cells.ts'
import { shownValue, type Cell } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { Drawing } from '../model/sheet-parts.ts'
import { plainStyle } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { blankTheme } from './blank-theme.ts'
import { writeCalculation } from './calculation-settings.ts'
import { sameScalar } from './cell-values.ts'
import { ChangedPackage, sameBytes } from './changed-package.ts'
import { refreshed, type Plotted } from './chart-caches.ts'
import { chartDataIn } from './chart-data-found.ts'
import { withChartData } from './chart-data-sheet.ts'
import { cleanBook } from './clean-copy.ts'
import { blankPackage } from './empty-workbook.ts'
import { writeNames } from './names.ts'
import { contentTypes } from './part-kinds.data.ts'
import type { View } from './places.ts'
import { spillingMarks } from './read-cells.ts'
import { keptParts, originalFile, readPackage, type Opened } from './read-workbook.ts'
import { sameFormula } from './same-cells.ts'
import { SharedTexts } from './shared-texts.ts'
import { headingNames, tableMeaning } from './tables.ts'
import { threadsOn } from './threaded-comments.ts'
import { whatLeaves, type Copy, type Leaving, type NotCurrent } from './what-leaves.ts'
import { writeCells } from './write-cells.ts'
import { writeEverybody, writeSheetComments } from './write-comments.ts'
import { drawingMeaning, linkedIds, withRelations, writeDrawings, type DrawingLinks } from './write-drawings.ts'
import { writePivots } from './write-pivots.ts'
import { touchProperties, withSpilling, writeTitle } from './write-properties.ts'
import { sameMeaning, writeSheet } from './write-sheet.ts'
import { SpillErrors } from './write-spill-errors.ts'
import { StyleWriter } from './write-styles.ts'
import { TableNumbers, writeSheetTables } from './write-tables.ts'
import { joined, replaced, slicesNamed, slicesOf, sliceOf, treesNamed, type Sliced } from './xml-slices.ts'

export interface HowToWrite { readonly copy: Copy; readonly now: string; readonly cut?: PictureCutter | undefined; readonly title?: string | undefined }
export interface Written { readonly bytes: Uint8Array; readonly kind: string | undefined; readonly notCurrent: readonly NotCurrent[] }

export function writeWorkbook(book: WorkbookReader, how: HowToWrite): Written {
  const leaving = whatLeaves(book, how.copy), clean = how.copy === 'clean' || how.copy === 'numbers', original = clean ? undefined : book.keptPart(originalFile)
  const normal = book.styles[0] ?? plainStyle(), source = original === undefined ? blankPackage(normal, blankTheme(book.theme.colours, book.theme.major, book.theme.minor)) : OfficePackage.open(original)
  const base = readPackage(source, { title: book.title, zone: book.calculation.zone }), data = chartDataIn(base.book), derived = how.copy === 'numbers' ? book : withChartData(book, leaving.cell, data.known)
  const writer = new WorkbookWriter(clean ? { ...cleanBook(derived, how.copy === 'clean', how.cut), title: UserText.parse(how.title ?? book.title) } : derived, base, leaving, { own: original !== undefined, when: how.now, charts: data.charts })
  const changed = writer.write(clean)
  return { bytes: changed === undefined && original !== undefined ? original : changed ?? source.save(1), kind: base.file.parts.contentType(base.file.workbook), notCurrent: leaving.notCurrent }
}

interface Basis { readonly own: boolean; readonly when: string; readonly charts: ReadonlyMap<string, Drawing> }
class WorkbookWriter {
  readonly #now: WorkbookReader
  readonly #base: Opened
  readonly #leaving: Leaving
  readonly #own: boolean
  readonly #when: string
  readonly #out: ChangedPackage
  readonly #texts: SharedTexts
  readonly #styles: StyleWriter
  readonly #tables: TableNumbers
  readonly #blank: Opened
  readonly #parts = new Map<SheetId, string>()
  readonly #charts = new Map<string, string>()
  readonly #owners = new Map<string, string>()
  readonly #chartsBefore: ReadonlyMap<string, Drawing>
  #dynamic: { readonly mark: number; readonly tree: Element; readonly added: boolean } | undefined
  #errors: SpillErrors | undefined
  #openingValues: ReadonlyMap<Cell, number> | undefined
  #formulasMoved = false
  constructor(now: WorkbookReader, base: Opened, leaving: Leaving, { own, when, charts }: Basis) {
    const { file } = base, textsPath = file.one(file.workbook, 'sharedStrings')
    this.#now = now
    this.#base = base
    this.#leaving = leaving
    this.#own = own
    this.#when = when
    this.#chartsBefore = charts
    this.#out = new ChangedPackage(file)
    this.#texts = new SharedTexts(textsPath === undefined ? undefined : file.text(textsPath), base.texts)
    this.#styles = new StyleWriter(base.styleTree, base.styles, now.styles, own)
    this.#tables = new TableNumbers(file)
    this.#blank = readPackage(blankPackage(plainStyle()), { title: '', zone: 'UTC' })
  }
  write(clean: boolean): Uint8Array | undefined {
    const { file } = this.#base, reachable = new Set(file.everyPart().keys())
    if (!clean) this.#keptParts()
    for (const sheet of this.#now.sheets) this.#parts.set(sheet.id, this.#partOf(sheet))
    this.#chooseCharts()
    for (const [i, sheet] of this.#now.sheets.entries()) this.#sheet(sheet, i + 1)
    this.#writeMetadata()
    this.#everybody()
    const sheetsChanged = this.#workbook(clean)
    this.#lists()
    if (!this.#out.changed) return undefined
    if (this.#formulasMoved || sheetsChanged) this.#out.keepRelations(file.workbook, (r) => !r.type.endsWith('/calcChain') && !r.type.endsWith('/volatileDependencies'))
    this.#out.keepRelations('', (r) => !r.type.endsWith('/digital-signature/origin'))
    if (clean) writeTitle(this.#now.title, this.#out); else touchProperties(this.#when, sheetsChanged, this.#out)
    this.#out.removeUnreachable(reachable)
    return this.#out.save()
  }
  #keptParts(): void {
    const before = this.#own ? keptParts(this.#base.file, new Uint8Array()) : new Map<string, Uint8Array>()
    for (const path of this.#now.keptPaths) { const bytes = this.#now.keptPart(path); if (path !== originalFile && bytes !== undefined && !sameBytes(bytes, before.get(path))) this.#out.put(path, bytes) }
    const gone = new Set([...before.keys()].filter((path) => path !== originalFile && this.#now.keptPart(path) === undefined))
    for (const path of gone) this.#out.remove(path)
    if (gone.size > 0) for (const path of ['', ...this.#base.file.everyPart().keys()]) if (!gone.has(path)) this.#out.keepRelations(path, (r) => r.external || !gone.has(r.target))
  }
  #before(sheet: SheetReader): { readonly view: View; readonly sliced: Sliced; readonly text: string; readonly known: boolean } {
    const found = this.#own ? this.#base.book.sheet(sheet.id) : undefined, sliced = found === undefined ? undefined : this.#base.sheets.get(found.id)
    if (found !== undefined && found.part !== undefined && sliced !== undefined) return { view: { book: this.#base.book, sheet: found }, sliced, text: this.#base.file.text(found.part) ?? '', known: true }
    const [blank] = this.#blank.book.sheets, none = blank === undefined ? undefined : this.#blank.sheets.get(blank.id)
    if (blank === undefined || none === undefined) throw new Error('The blank workbook has no sheet')
    const open = slicesNamed(none, 'sheetViews')[0]?.text ?? '', text = joined(none).replace(open, open.replace(' tabSelected="1"', ''))
    return { view: { book: this.#blank.book, sheet: blank }, sliced: slicesOf(text), text, known: false }
  }
  #partOf(sheet: SheetReader): string {
    const before = this.#before(sheet)
    if (before.known) return before.view.sheet.part ?? ''
    const path = this.#out.freePath('xl/worksheets/sheet#.xml')
    this.#out.write(path, before.text, contentTypes.worksheet)
    return path
  }

  #sheet(sheet: SheetReader, number: number): void {
    const { file } = this.#base, before = this.#before(sheet), now: View = { book: this.#now, sheet }, part = this.#parts.get(sheet.id) ?? '', out = this.#out
    if (!before.sliced.open.includes('<worksheet')) return
    const cells = writeCells(now, before.view, before.text, { texts: this.#texts, styleNumber: this.#styles.number, spillMark: this.#spillMark, blockedMark: (row, column) => this.#blockedMark(sheet, row, column), leaving: this.#cellsOf(now, before.view) })
    if (cells?.formulasMoved === true) this.#formulasMoved = true
    const tables = writeSheetTables(now, before.view, part, file, out, this.#tables, this.#styles), shapes = writeSheetComments(now, before.view, part, number, this.#leaving.notes.get(sheet.id) ?? [], before.known ? file : undefined, out), drawing = this.#drawing(now, before.view, part, before.known, attribute(treesNamed(before.sliced, 'drawing')[0], 'r:id'))
    const written = writeSheet({ now, before: before.view, sliced: before.sliced, cells, looks: this.#styles, links: { hyperlink: (target) => out.relate(part, 'hyperlink', target, true), drawing, shapes, tables } })
    if (written === undefined) return
    out.write(part, written, before.known ? undefined : contentTypes.worksheet)
    const used = new Set([...written.matchAll(/\sr:\w+="([^"]+)"/g)].map((m) => m[1]))
    out.keepRelations(part, (r) => !r.type.endsWith('/hyperlink') || used.has(r.id))
  }
  #cellsOf(now: View, before: View): Leaving['cell'] {
    const headings = new Map<string, string>(), was = new Map(before.sheet.parts.tables.map((t) => [t.id, t]))
    for (const table of now.sheet.parts.tables) {
      const old = was.get(table.id), row = now.sheet.rows.positionOf(table.area.fromRow)
      if (!table.headings || row === undefined || (old !== undefined && sameMeaning(tableMeaning(now, table), tableMeaning(before, old)))) continue
      const names = headingNames(now, table)
      for (const [i, c] of table.columns.entries()) headings.set(`${row}:${now.sheet.columns.positionOf(c.column) ?? 0}`, names[i] ?? c.name)
    }
    if (headings.size === 0) return this.#leaving.cell
    return (sheet, row, column, cell) => {
      const name = headings.get(`${row}:${column}`), next = this.#leaving.cell(sheet, row, column, cell)
      return name === undefined || next.typed === name ? next : { ...next, typed: name, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined }
    }
  }
  readonly #spillMark = (): number => this.#dynamicMetadata().mark
  #dynamicMetadata() {
    if (this.#dynamic !== undefined) return this.#dynamic
    const { file } = this.#base, path = file.one(file.workbook, 'sheetMetadata'), tree = path === undefined ? undefined : file.tree(path), [known] = spillingMarks(tree)
    this.#dynamic = known === undefined || tree === undefined ? { ...withSpilling(tree), added: true } : { tree, mark: known, added: false }
    return this.#dynamic
  }
  #blockedMark(sheet: SheetReader, down: number, across: number): number | undefined {
    const row = sheet.rows.keyAt(down), column = sheet.columns.keyAt(across)
    if (row === undefined || column === undefined) return undefined
    const size = calculatorOf(this.#now)?.blockedSize({ sheet: sheet.id, row, column })
    if (size === undefined) return undefined
    this.#errors ??= new SpillErrors(this.#base.file, this.#dynamicMetadata().tree)
    return this.#errors.mark(size.columns, size.rows)
  }
  #writeMetadata(): void {
    if (this.#dynamic === undefined) return
    const { file } = this.#base, { tree, added } = this.#dynamic, next = this.#errors?.write(this.#out, tree) ?? tree
    if (!added && tree === next) return
    const to = file.one(file.workbook, 'sheetMetadata') ?? 'xl/metadata.xml'
    this.#out.write(to, writeXml(next), contentTypes.metadata)
    this.#out.relate(file.workbook, 'sheetMetadata', to)
  }

  #drawing(now: View, before: View, part: string, known: boolean, old: string | undefined): string | undefined {
    const { file } = this.#base, out = this.#out, path = known ? file.one(part, 'drawing') : undefined, drawings = now.sheet.parts.drawings, was = new Map(before.sheet.parts.drawings.map((d) => [d.id, d]))
    const same = drawings.length === was.size && drawings.every((d) => { const old = was.get(d.id); return old !== undefined && drawingMeaning(now, d) === drawingMeaning(before, old) && (d.part === undefined || this.#charts.get(d.id) === undefined) })
    if (same) return old
    if (drawings.length === 0) { out.keepRelations(part, (r) => !r.type.endsWith('/drawing')); return undefined }
    const to = path ?? out.freePath('xl/drawings/drawing#.xml'), text = writeDrawings(now, before, path === undefined ? undefined : file.text(path), { relate: (kind, target, external) => out.relate(to, kind, target, external), partFor: (d) => this.#charts.get(d.id) ?? d.part })
    out.write(to, text, contentTypes.drawing)
    const used = new Set([...text.matchAll(/\sr:\w+="([^"]+)"/g)].map((m) => m[1]))
    out.keepRelations(to, (r) => used.has(r.id))
    return out.relate(part, 'drawing', to)
  }
  #chooseCharts(): void {
    const out = this.#out, owners = this.#owners, all = this.#now.sheets.flatMap((s) => s.parts.drawings), before = new Map(this.#base.book.sheets.flatMap((s) => s.parts.drawings).map((d) => [d.id, d]))
    for (const d of all) if (this.#own && d.part !== undefined && before.get(d.id)?.part === d.part) owners.set(d.part, d.id)
    for (const d of all) {
      const part = this.#chartPart(d)
      if (part !== undefined && part !== d.part) this.#charts.set(d.id, part)
      if (d.kind === 'chart' && part !== undefined) this.#freshCaches(part)
      if (d.kind === 'picture' && !this.#own && d.part !== undefined) { const bytes = this.#now.keptPart(d.part); if (bytes !== undefined) out.put(d.part, bytes) }
    }
  }
  #chartPart(d: Drawing): string | undefined {
    if (d.kind !== 'chart') return d.part
    const owners = this.#owners, owner = d.part === undefined ? undefined : owners.get(d.part), own = d.part !== undefined && (owner === undefined || owner === d.id), pattern = 'xl/charts/chart#.xml'
    const part = own ? d.part : d.part === undefined ? d.chart === undefined ? undefined : this.#out.freePath(pattern) : this.#out.copy(d.part, pattern)
    if (part !== undefined) owners.set(part, d.id)
    if (part !== undefined && d.chart !== undefined) this.#writeChart(part, d, d.part === undefined || !this.#own ? undefined : this.#chartsBefore.get(d.part))
    return part
  }
  #writeChart(part: string, drawing: Drawing, before: Drawing | undefined): void {
    const now = chartToWrite(this.#now, drawing, this.#leaving.cell), was = before === undefined ? undefined : chartToWrite(this.#base.book, before), out = this.#out
    if (now === undefined || now.text === was?.text) return
    const links: DrawingLinks = { relate: (kind, target, external) => out.relate(part, kind, target, external), partFor: () => undefined }
    if (now.overlay === undefined) out.put(part, bytesOfText(writeXml(withRelations(now.xml(), links))), contentTypes.chart)
    else {
      const known = out.relations(part).find((r) => r.type.endsWith('/chartUserShapes'))?.target, to = known ?? out.freePath('xl/drawings/drawing#.xml')
      out.put(to, bytesOfText(writeXml(withRelations(now.overlay, { ...links, relate: (kind, target, external) => out.relate(to, kind, target, external) }))), contentTypes.chartShapes)
      const id = out.relate(part, 'chartUserShapes', to)
      out.put(part, bytesOfText(writeXml(withRelations(mapElements(now.xml(), (e) => (e.name === 'c:userShapes' ? withAttributes(e, { 'r:id': id }) : e)), links))), contentTypes.chart)
    }
    const used = linkedIds(out.text(part) ?? '')
    out.keepRelations(part, (r) => used.has(r.id) || /\/(chartStyle|chartColorStyle|themeOverride)$/.test(r.type))
  }
  #freshCaches(part: string): void {
    const raw = this.#out.text(part), text = raw === undefined ? undefined : canonicalXml(raw)
    if (text === undefined || !text.includes('Cache>')) return
    const tree = readXml(text), onlyVisible = plotsOnlyVisible(tree), next = refreshed(tree, { stale: (at) => this.#stale(at, onlyVisible), values: (at) => this.#cellsIn(this.#now, at, true, onlyVisible).map((c) => (c === undefined ? null : shownValue(c))) })
    if (next !== tree) this.#out.write(part, writeXml(next))
  }
  #stale(at: Plotted, onlyVisible: boolean): boolean {
    const sheet = this.#now.sheetNamed(at.sheet), original = this.#base.book.sheetNamed(at.sheet)
    if (sheet === undefined) return false
    if (!this.#own || original === undefined) return true
    const now = this.#cellsIn(this.#now, at, true, onlyVisible), before = this.#cellsIn(this.#base.book, at, false, onlyVisible)
    return now.length !== before.length || now.some((cell, i) => {
      const old = before[i], value = shownValue(cell), saved = shownValue(old)
      if (sameScalar(value, saved)) return false
      if (typeof value !== 'number' || typeof saved !== 'number' || cell?.result?.state !== 'calculated' || cell.formula === undefined || old?.formula === undefined) return true
      if (sheet.id !== original.id || !sameFormula(cell.formula, old.formula, { book: this.#now, sheet }, { book: this.#base.book, sheet: original })) return true
      this.#openingValues ??= this.#calculatedOnOpen()
      return this.#openingValues.get(old) !== value
    })
  }
  #calculatedOnOpen(): ReadonlyMap<Cell, number> {
    const { book, file } = this.#base, copy = readPackage(file.parts, { title: book.title, zone: book.calculation.zone }), values = new Map<Cell, number>()
    for (const { sheet, row, column, calculated } of startCalculating(copy.book).differences()) {
      const cell = book.sheet(sheet)?.cell(row, column)
      if (cell !== undefined && typeof calculated === 'number') values.set(cell, calculated)
    }
    return values
  }
  #cellsIn(book: WorkbookReader, { box, sheet: name }: Plotted, leaving: boolean, onlyVisible: boolean): readonly (Cell | undefined)[] {
    const sheet = book.sheetNamed(name), chosen = onlyVisible && (box.fromRow < box.toRow || box.fromColumn < box.toColumn), found: (Cell | undefined)[] = []
    for (let row = box.fromRow; row <= box.toRow; row++) for (let column = box.fromColumn; column <= box.toColumn; column++) {
      const r = sheet?.rows.keyAt(row), c = sheet?.columns.keyAt(column), cell = r === undefined || c === undefined ? undefined : sheet?.cell(r, c)
      if (chosen && sheet !== undefined && isHidden(sheet, r, c)) continue
      found.push(cell === undefined || sheet === undefined || !leaving ? cell : this.#leaving.cell(sheet.id, row, column, cell))
    }
    return found
  }

  #everybody(): void {
    const people = new Map<string, string>()
    for (const sheet of this.#now.sheets) for (const t of threadsOn({ book: this.#now, sheet })) for (const s of t.said) people.set(s.by, s.byName)
    if (people.size > 0) writeEverybody(people, this.#base.file.workbook, this.#base.file, this.#out)
  }
  #workbook(clean: boolean): boolean {
    const { file, workbook, book } = this.#base, out = this.#out, order = orderOf('s:CT_Workbook'), old = childrenOf(treesNamed(workbook, 'sheets')[0], 'sheet'), entries = new Map(book.sheets.map((s, i): readonly [SheetId, Element | undefined] => [s.id, this.#own ? old[i] : undefined]))
    let last = largest(old.map((e) => numberAt(e, 'sheetId') ?? 0), 0), next = workbook
    const sheets = this.#now.sheets.map((s) => {
      const e = entries.get(s.id), id = e === undefined ? ++last : undefined
      return withAttributes(e ?? element('sheet', { name: s.name }), { name: s.name, ...(id === undefined ? {} : { sheetId: id }), state: s.visibility === 'visible' ? undefined : s.visibility, 'r:id': out.relate(file.workbook, relationOf(file.parts.relations(file.workbook), this.#parts.get(s.id) ?? ''), this.#parts.get(s.id) ?? '') })
    })
    const listed = this.#own && book.sheets.length === sheets.length && book.sheets.every((s, i) => this.#now.sheets[i]?.id === s.id), changed = !listed || book.sheets.some((s, i) => { const now = this.#now.sheets[i]; return s.part === undefined || s.name !== now?.name || s.visibility !== now.visibility })
    if (changed) next = replaced(next, ['sheets'], [sliceOf(element('sheets', {}, sheets))], order)
    if (!listed) {
      const ids = new Set(sheets.map((s) => attribute(s, 'r:id')))
      out.keepRelations(file.workbook, (r) => !/\/(worksheet|chartsheet|dialogsheet)$/.test(r.type) || ids.has(r.id))
      next = replaced(next, ['bookViews'], treesNamed(next, 'bookViews').map((v) => sliceOf(this.#bookViews(v))), order)
      next = replaced(next, ['customWorkbookViews'], treesNamed(next, 'customWorkbookViews').map((v) => sliceOf(withChildren(v, childrenOf(v, 'customWorkbookView').map((c) => (sheets.some((s) => s.attributes['sheetId'] === c.attributes['activeSheetId']) ? c : withAttributes(c, { activeSheetId: sheets[0]?.attributes['sheetId'] })))))), order)
    }
    const defined = slicesNamed(next, 'definedNames')[0], names = writeNames(this.#now, this.#own ? book : this.#blank.book, defined === undefined ? [] : slicesOf(defined.text).children)
    if (names !== undefined) next = replaced(next, ['definedNames'], names.length === 0 ? [] : [{ name: 'definedNames', text: `<definedNames>${names.map((n) => n.text).join('')}</definedNames>` }], order)
    if (!sameMeaning({ ...this.#now.calculation, day: undefined, moment: undefined, random: 0, zone: '' }, { ...book.calculation, day: undefined, moment: undefined, random: 0, zone: '' }) || this.#leaving.recalculate) next = replaced(next, ['calcPr'], [sliceOf(writeCalculation(this.#now.calculation, treesNamed(next, 'calcPr')[0], this.#leaving.recalculate))], order)
    if ((this.#now.structure === undefined) !== (book.structure === undefined)) {
      const existing = treesNamed(next, 'workbookProtection')[0] ?? element('workbookProtection')
      const protection = withAttributes(existing, { lockStructure: this.#now.structure === undefined ? undefined : true })
      next = replaced(next, ['workbookProtection'], Object.keys(protection.attributes).length === 0 ? [] : [sliceOf(protection)], order)
    }
    if (this.#now.calculation.date1904 !== book.calculation.date1904) next = replaced(next, ['workbookPr'], [sliceOf(withAttributes(treesNamed(next, 'workbookPr')[0] ?? element('workbookPr'), { date1904: this.#now.calculation.date1904 ? true : undefined }))], order)
    if (this.#own && this.#now.outside.length === 0 && book.outside.length > 0) {
      next = replaced(next, ['externalReferences'], [], order)
      out.keepRelations(file.workbook, (r) => !r.type.endsWith('/externalLink'))
    }
    if (!clean) {
      const restored = file.related(file.workbook, 'pivotCacheDefinition').some((r) => !r.external && !out.has(r.target))
      if (restored) next = replaced(next, ['pivotCaches'], [], order)
      const caches = writePivots(this.#now, this.#parts, out, file.workbook, treesNamed(next, 'pivotCaches')[0])
      if (caches !== undefined) next = replaced(next, ['pivotCaches'], [sliceOf(caches)], order)
    }
    if (next !== workbook) out.write(file.workbook, joined(next))
    return changed
  }
  #bookViews(views: Element): Element {
    const { sheets } = this.#now, before: readonly SheetReader[] = this.#base.book.sheets, shown = Math.max(0, sheets.findIndex((s) => s.visibility === 'visible'))
    return withChildren(views, childrenOf(views, 'workbookView').map((v) => {
      const find = (name: string): number => { const id = before[numberAt(v, name) ?? 0]?.id, at = sheets.findIndex((s) => s.id === id); return at < 0 || sheets[at]?.visibility !== 'visible' ? shown : at }, active = find('activeTab'), first = find('firstSheet')
      return withAttributes(v, { activeTab: active === 0 ? undefined : active, firstSheet: first === 0 ? undefined : Math.min(first, active) })
    }))
  }
  #lists(): void {
    const { file } = this.#base, out = this.#out
    if (this.#texts.added) { const path = file.one(file.workbook, 'sharedStrings') ?? 'xl/sharedStrings.xml'; out.write(path, this.#texts.written(), contentTypes.sharedStrings); out.relate(file.workbook, 'sharedStrings', path) }
    if (this.#styles.changed) { const path = file.one(file.workbook, 'styles') ?? 'xl/styles.xml'; out.write(path, this.#styles.written(), contentTypes.styles); out.relate(file.workbook, 'styles', path) }
  }
}
const relationOf = (relations: readonly { readonly target: string; readonly type: string }[], path: string): string => { const type = relations.find((r) => r.target === path)?.type; return type === undefined ? 'worksheet' : type.slice(type.lastIndexOf('/') + 1) }
