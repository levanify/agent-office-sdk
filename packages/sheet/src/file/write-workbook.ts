import { Schema } from 'effect'
import { UserText } from '@office/core'
import type { PictureCutter } from '@office/draw'
import { attribute, bytesOfText, bytesTogether, OfficePackage, writeXml, type Element } from '@office/ooxml'
import { calculatorOf } from '../calculator/calculate.ts'
import type { SheetId } from '../model/ids.ts'
import type { Drawing } from '../model/sheet-parts.ts'
import { plainStyle } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { blankTheme } from './blank-theme.ts'
import { ChangedPackage, sameBytes } from './changed-package.ts'
import { chartDataIn } from './chart-data-found.ts'
import { withChartData } from './chart-data-sheet.ts'
import { packageReview } from './package-review.ts'
import { pivotsLeftAsValues } from './pivots-left-as-values.ts'
import { cleanBook } from './clean-copy.ts'
import { blankPackage, chartPage } from './empty-workbook.ts'
import { contentTypes } from './part-kinds.data.ts'
import type { View } from './places.ts'
import { CellMedia } from './cell-media.ts'
import type { CellPicture } from '../model/cell.ts'
import { spillingMarks } from './read-cells.ts'
import { keptParts, originalFile, readPackage, type Opened } from './read-workbook.ts'
import { SharedTexts } from './shared-texts.ts'
import { headingNames, tableMeaning } from './tables.ts'
import { threadsOn } from './threaded-comments.ts'
import { loadableRules } from './loadable-rules.ts'
import { functionsInMacros } from './macros-in.ts'
import { removedNotes, replacedNotes, whatLeaves, type Copy, type Leaving, type NotCurrent } from './what-leaves.ts'
import { writeCells } from './write-cells.ts'
import { writeEverybody, writeSheetComments } from './write-comments.ts'
import { touchProperties, withSpilling, writeTitle } from './write-properties.ts'
import { LinkedCells } from './linked-cells.ts'
import { moveControls } from './moved-controls.ts'
import { placeOfCells, sameMeaning, writeSheet } from './write-sheet.ts'
import { RichErrors } from './write-spill-errors.ts'
import { StyleWriter } from './write-styles.ts'
import { TableNumbers, writeSheetTables } from './write-tables.ts'
import { joined, slicesNamed, slicesOf, treesNamed, type Sliced } from './xml-slices.ts'
import { writeBookSettings } from './write-book-settings.ts'
import { WorkbookDrawings } from './write-workbook-drawings.ts'

export interface HowToWrite {
  readonly copy: Copy
  readonly now: string
  readonly cut?: PictureCutter | undefined
  readonly title?: string | undefined
  readonly tidy?: (() => void) | undefined
}
const largeSheet = 20_000_000

export interface Written {
  readonly notes?: readonly string[]
  readonly bytes: Uint8Array
  readonly kind: string | undefined
  readonly notCurrent: readonly NotCurrent[]
}

export function writeWorkbook(given: WorkbookReader, how: HowToWrite): Written {
  const { book, names, rules } = loadableRules(given),
    leaving = whatLeaves(book, how.copy, how.copy === 'full' ? functionsInMacros(book) : undefined),
    clean = how.copy === 'clean' || how.copy === 'numbers',
    original = clean ? undefined : book.keptPart(originalFile)
  const normal = book.styles[0] ?? plainStyle(),
    source =
      original === undefined
        ? blankPackage(normal, blankTheme(book.theme.colours, book.theme.major, book.theme.minor))
        : OfficePackage.open(original)
  const base = readPackage(source, { title: book.title, zone: book.calculation.zone, known: book }),
    data = chartDataIn(base.book),
    derived = how.copy === 'numbers' ? book : withChartData(book, leaving.cell, data.known)
  const writer = new WorkbookWriter(
    clean
      ? {
          ...cleanBook(derived, how.copy === 'clean', how.cut),
          title: Schema.decodeUnknownSync(UserText)(how.title ?? book.title),
        }
      : derived,
    base,
    leaving,
    { own: original !== undefined, when: how.now, charts: data.charts, tidy: how.tidy },
  )
  const changed = writer.write(clean)
  const bytes = changed === undefined && original !== undefined ? original : (changed ?? source.save(1))
  const notes = [
    ...(clean ? pivotsLeftAsValues(book) : []),
    ...replacedNotes(leaving.replaced, { sheets: book.sheets, others: [...names, ...rules] }),
    ...removedNotes(leaving),
    ...packageReview(book, base.file, bytes, clean),
  ]
  return {
    bytes,
    ...(notes.length === 0 ? {} : { notes }),
    kind: base.file.parts.contentType(base.file.workbook),
    notCurrent: leaving.notCurrent,
  }
}

interface Basis {
  readonly own: boolean
  readonly when: string
  readonly charts: ReadonlyMap<string, Drawing>
  readonly tidy: (() => void) | undefined
}
class WorkbookWriter {
  readonly #now: WorkbookReader
  readonly #base: Opened
  readonly #leaving: Leaving
  readonly #own: boolean
  readonly #when: string
  readonly #tidy: () => void
  readonly #out: ChangedPackage
  readonly #texts: SharedTexts
  readonly #styles: StyleWriter
  readonly #tables: TableNumbers
  readonly #blank: Opened
  readonly #parts = new Map<SheetId, string>()
  readonly #drawings: WorkbookDrawings
  #dynamic: { readonly mark: number; readonly tree: Element; readonly added: boolean } | undefined
  #errors: RichErrors | undefined
  readonly #media: CellMedia
  readonly #linked: LinkedCells
  #formulasMoved = false
  constructor(now: WorkbookReader, base: Opened, leaving: Leaving, { own, when, charts, tidy }: Basis) {
    const { file } = base,
      textsPath = file.one(file.workbook, 'sharedStrings')
    this.#now = now
    this.#base = base
    this.#leaving = leaving
    this.#own = own
    this.#when = when
    this.#tidy = tidy ?? (() => {})
    this.#out = new ChangedPackage(file)
    this.#media = new CellMedia(file)
    this.#linked = new LinkedCells(now, base.book)
    this.#drawings = new WorkbookDrawings(now, base, this.#out, leaving, own, charts)
    this.#texts = new SharedTexts(textsPath === undefined ? undefined : file.text(textsPath), base.texts)
    this.#styles = new StyleWriter(base.styleTree, base.styles, now.styles, own)
    this.#tables = new TableNumbers(file)
    this.#blank = readPackage(blankPackage(plainStyle()), { title: '', zone: 'UTC' })
  }
  write(clean: boolean): Uint8Array | undefined {
    const { file } = this.#base,
      reachable = new Set([...file.everyPart().keys(), ...this.#now.keptPaths.filter((path) => !file.parts.has(path))])
    if (!clean) this.#keptParts()
    for (const sheet of this.#now.sheets) this.#parts.set(sheet.id, this.#partOf(sheet))
    this.#drawings.chooseCharts()
    for (const [i, sheet] of this.#now.sheets.entries()) this.#sheet(sheet, i + 1)
    this.#writeMetadata()
    this.#everybody()
    const sheetsChanged = writeBookSettings({
      now: this.#now,
      base: this.#base,
      out: this.#out,
      parts: this.#parts,
      own: this.#own,
      blank: this.#blank.book,
      recalculate: this.#leaving.recalculate,
      clean,
    })
    this.#lists()
    if (!this.#out.changed) return undefined
    if (this.#formulasMoved || sheetsChanged)
      this.#out.keepRelations(
        file.workbook,
        (r) => !r.type.endsWith('/calcChain') && !r.type.endsWith('/volatileDependencies'),
      )
    this.#out.keepRelations('', (r) => !r.type.endsWith('/digital-signature/origin'))
    if (clean) writeTitle(this.#now.title, this.#out)
    else touchProperties(this.#when, sheetsChanged, this.#out)
    this.#out.removeUnreachable(reachable)
    return this.#out.save()
  }
  #keptParts(): void {
    const before = this.#own ? keptParts(this.#base.file, new Uint8Array()) : new Map<string, Uint8Array>()
    for (const path of this.#now.keptPaths) {
      const bytes = this.#now.keptPart(path)
      if (path !== originalFile && bytes !== undefined && !sameBytes(bytes, before.get(path)))
        this.#out.put(path, bytes)
    }
    const gone = new Set(
      [...before.keys()].filter((path) => path !== originalFile && this.#now.keptPart(path) === undefined),
    )
    for (const path of gone) this.#out.remove(path)
    if (gone.size > 0)
      for (const path of ['', ...this.#base.file.everyPart().keys()])
        if (!gone.has(path)) this.#out.keepRelations(path, (r) => r.external || !gone.has(r.target))
  }
  #before(sheet: SheetReader): {
    readonly view: View
    readonly sliced: Sliced
    readonly text: string
    readonly known: boolean
  } {
    const found = this.#own ? this.#base.book.sheet(sheet.id) : undefined,
      sliced = found === undefined ? undefined : this.#base.sheets.get(found.id)
    if (found !== undefined && found.part !== undefined && sliced !== undefined)
      return {
        view: { book: this.#base.book, sheet: found },
        sliced,
        text: this.#base.file.text(found.part) ?? '',
        known: true,
      }
    const [blank] = this.#blank.book.sheets,
      none = blank === undefined ? undefined : this.#blank.sheets.get(blank.id)
    if (blank === undefined || none === undefined) throw new Error('The blank workbook has no sheet')
    const open = slicesNamed(none, 'sheetViews')[0]?.text ?? '',
      text = joined(none).replace(open, open.replace(' tabSelected="1"', ''))
    return { view: { book: this.#blank.book, sheet: blank }, sliced: slicesOf(text), text, known: false }
  }
  #partOf(sheet: SheetReader): string {
    const before = this.#before(sheet)
    if (before.known) return before.view.sheet.part ?? ''
    if (sheet.parts.chartTab === true) {
      const tab = this.#out.freePath('xl/chartsheets/sheet#.xml')
      this.#out.write(tab, '', contentTypes.chartsheet)
      return tab
    }
    const path = this.#out.freePath('xl/worksheets/sheet#.xml')
    this.#out.write(path, before.text, contentTypes.worksheet)
    return path
  }

  #sheet(sheet: SheetReader, number: number): void {
    const { file } = this.#base,
      before = this.#before(sheet),
      now: View = { book: this.#now, sheet },
      part = this.#parts.get(sheet.id) ?? '',
      out = this.#out
    if (sheet.parts.chartTab === true) {
      const original = attribute(treesNamed(before.sliced, 'drawing')[0], 'r:id')
      const link = this.#drawings.write(now, before.view, part, before.known, original)
      if (!before.known && link !== undefined)
        out.write(part, chartPage(sheet.parts.page, link), contentTypes.chartsheet)
      return
    }
    if (!before.sliced.open.includes('<worksheet')) return
    if (before.text.length > largeSheet) this.#tidy()
    const cells = writeCells(now, before.view, before.text, {
      texts: this.#texts,
      styleNumber: this.#styles.number,
      spillMark: this.#spillMark,
      calculationMark: () => this.#richErrors().calculation(),
      pictureMark: (picture) => this.#pictureMark(picture),
      blockedMark: (row, column) => this.#blockedMark(sheet, row, column),
      leaving: this.#cellsOf(now, before.view),
    })
    if (before.text.length > largeSheet) this.#tidy()
    if (cells?.formulasMoved === true) this.#formulasMoved = true
    const tables = writeSheetTables(now, before.view, part, file, out, this.#tables, this.#styles),
      shapes = writeSheetComments(
        now,
        before.view,
        part,
        number,
        this.#leaving.notes.get(sheet.id) ?? [],
        before.known ? file : undefined,
        out,
      ),
      drawing = this.#drawings.write(
        now,
        before.view,
        part,
        before.known,
        attribute(treesNamed(before.sliced, 'drawing')[0], 'r:id'),
      )
    if (before.known) moveControls(sheet, part, this.#linked, out)
    const written = writeSheet({
      now,
      before: before.view,
      sliced: before.sliced,
      cells,
      looks: this.#styles,
      links: {
        hyperlink: (target) => out.relate(part, 'hyperlink', target, true),
        drawing,
        shapes,
        tables,
        linked: this.#linked,
      },
    })
    if (written === undefined) return
    const [start = '', end] = written.split(placeOfCells)
    out.put(
      part,
      end === undefined
        ? bytesOfText(start)
        : bytesTogether([bytesOfText(start), ...(cells?.bytes ?? []), bytesOfText(end)]),
      before.known ? undefined : contentTypes.worksheet,
    )
    const used = new Set([...written.matchAll(/\sr:\w+="([^"]+)"/g)].map((m) => m[1]))
    out.keepRelations(part, (r) => !r.type.endsWith('/hyperlink') || used.has(r.id))
  }
  #cellsOf(now: View, before: View): Leaving['cell'] {
    const headings = new Map<string, string>(),
      was = new Map(before.sheet.parts.tables.map((t) => [t.id, t]))
    for (const table of now.sheet.parts.tables) {
      const old = was.get(table.id),
        row = now.sheet.rows.positionOf(table.area.fromRow)
      if (
        !table.headings ||
        row === undefined ||
        (old !== undefined && sameMeaning(tableMeaning(now, table), tableMeaning(before, old)))
      )
        continue
      const names = headingNames(now, table)
      for (const [i, c] of table.columns.entries())
        headings.set(`${row}:${now.sheet.columns.positionOf(c.column) ?? 0}`, names[i] ?? c.name)
    }
    if (headings.size === 0) return this.#leaving.cell
    return (sheet, row, column, cell) => {
      const name = headings.get(`${row}:${column}`),
        next = this.#leaving.cell(sheet, row, column, cell)
      return name === undefined || next.typed === name
        ? next
        : { ...next, typed: name, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined }
    }
  }
  readonly #spillMark = (): number => this.#dynamicMetadata().mark
  #dynamicMetadata() {
    if (this.#dynamic !== undefined) return this.#dynamic
    const { file } = this.#base,
      path = file.one(file.workbook, 'sheetMetadata'),
      tree = path === undefined ? undefined : file.tree(path),
      [known] = spillingMarks(tree)
    this.#dynamic =
      known === undefined || tree === undefined
        ? { ...withSpilling(tree), added: true }
        : { tree, mark: known, added: false }
    return this.#dynamic
  }
  #blockedMark(sheet: SheetReader, down: number, across: number): number | undefined {
    const row = sheet.rows.keyAt(down),
      column = sheet.columns.keyAt(across)
    if (row === undefined || column === undefined) return undefined
    const size = calculatorOf(this.#now)?.blockedSize({ sheet: sheet.id, row, column })
    if (size === undefined) return undefined
    return this.#richErrors().blocked(size.columns - 1, size.rows - 1)
  }
  #pictureMark({ part, about }: CellPicture): number | undefined {
    const bytes = this.#now.keptPart(part)
    if (bytes === undefined) return undefined
    this.#out.put(part, bytes)
    return this.#richErrors().picture(this.#media.slot(part), about)
  }
  #richErrors(): RichErrors {
    return (this.#errors ??= new RichErrors(this.#base.file, this.#dynamicMetadata().tree))
  }
  #writeMetadata(): void {
    this.#media.write(this.#now, this.#out)
    if (this.#dynamic === undefined) return
    const { file } = this.#base,
      { tree, added } = this.#dynamic,
      next = this.#errors?.write(this.#out, tree) ?? tree
    if (!added && tree === next) return
    const to = file.one(file.workbook, 'sheetMetadata') ?? 'xl/metadata.xml'
    this.#out.write(to, writeXml(next), contentTypes.metadata)
    this.#out.relate(file.workbook, 'sheetMetadata', to)
  }

  #everybody(): void {
    const people = new Map<string, string>()
    for (const sheet of this.#now.sheets)
      for (const t of threadsOn({ book: this.#now, sheet })) for (const s of t.said) people.set(s.by, s.byName)
    if (people.size > 0) writeEverybody(people, this.#base.file.workbook, this.#base.file, this.#out)
  }
  #lists(): void {
    const { file } = this.#base,
      out = this.#out
    if (this.#texts.added) {
      const path = file.one(file.workbook, 'sharedStrings') ?? 'xl/sharedStrings.xml'
      out.write(path, this.#texts.written(), contentTypes.sharedStrings)
      out.relate(file.workbook, 'sharedStrings', path)
    }
    if (this.#styles.changed) {
      const path = file.one(file.workbook, 'styles') ?? 'xl/styles.xml'
      out.write(path, this.#styles.written(), contentTypes.styles)
      out.relate(file.workbook, 'styles', path)
    }
  }
}
