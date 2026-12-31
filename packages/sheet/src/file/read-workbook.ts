import { type Result } from 'effect'
import { ownData } from '@office/core'
import { readCellWatches } from './cell-watches.ts'
import { readScenarios } from './scenarios.ts'
import { digitOf } from '../model/column-width.ts'
import { addAll } from '../model/extremes.ts'
import { Margin, type Comment } from '@office/draw'
import {
  attribute,
  child,
  childrenOf,
  notOffice,
  OfficePackage,
  reading,
  readXml,
  relationsPath,
  withoutChoices,
  type Damage,
  type Element,
} from '@office/ooxml'
import { holdsCells } from '../model/holds-cells.ts'
import { SheetId } from '../model/ids.ts'
import { Workbook } from '../model/open-workbook.ts'
import { SheetParts, emptyParts, protections } from '../model/sheet-parts.ts'
import { plainStyle, StyleTable } from '../model/style.ts'
import { OutsideBook, Sheet, type Theme, type WorkbookStart, type WorkbookReader } from '../model/workbook.ts'
import { doubtIn, readCalculation } from './calculation-settings.ts'
import { foundChartData } from './chart-data-found.ts'
import { readColumnSizes } from './column-sizes.ts'
import { readOutlines } from './outline-visibility.ts'
import { markFiltered, readFilter } from './filters.ts'
import { readFormatRules } from './format-rules.ts'
import { readInputRules } from './input-rules.ts'
import { readLinks, readMerges, keptXml } from './links.ts'
import { readNames, type FileNames } from './names.ts'
import { readNotes } from './notes.ts'
import { OpenedFile, relationKind } from './opened-file.ts'
import { readPage, readProtection } from './page-setup.ts'
import { ownedByModel } from './part-kinds.data.ts'
import { richCells } from './rich-errors.ts'
import { readCells, spillingMarks } from './read-cells.ts'
import { withPreviews } from './object-previews.ts'
import { editableIn, readDrawings, withChart } from './read-drawings.ts'
import { FormulaReader } from './read-formulas.ts'
import { restoredPivots } from './read-pivots.ts'
import { readStyles, type FileStyles } from './read-styles.ts'
import type { FileText } from './rich-text.ts'
import { readSharedTexts } from './shared-texts.ts'
import { sheetSource, given } from './sheet-source.ts'
import { readSizes, readView, usesOldRules } from './sheet-view.ts'
import { readSparklines } from './sparklines.ts'
import { readTable } from './tables.ts'
import { readTheme } from './theme.ts'
import { peopleIn, readThreads } from './threaded-comments.ts'
import { upgraded } from './strict-files.ts'
import { linksCells, withLinks } from '../calculator/chart-cells.ts'
import { hasMacros, isSigned, unknownInFile, unknownInSheet } from './unknown-parts.ts'
import { vendorNote } from './vendor-note.ts'
import { firstStyles } from './write-styles.ts'
import { slicesNamed, slicesOf, treesNamed, type Sliced } from './xml-slices.ts'
const readOutsideBook = ownData(OutsideBook)
const readSheetParts = ownData(SheetParts)

export const originalFile = 'original.xlsx'
export interface Opened {
  readonly book: Workbook
  readonly start: WorkbookStart
  readonly notes: readonly string[]
  readonly file: OpenedFile
  readonly workbook: Sliced
  readonly sheets: ReadonlyMap<SheetId, Sliced>
  readonly texts: readonly FileText[]
  readonly styles: FileStyles
  readonly styleTree: Element
}
export interface ReadOptions {
  readonly title: string
  readonly zone: string
  readonly known?: WorkbookReader
}

export interface OpenedWorkbook {
  readonly book: Workbook
  readonly notes: readonly string[]
}
export const workbookFrom = (bytes: Uint8Array, options: ReadOptions): Result.Result<OpenedWorkbook, Damage> =>
  reading(() => readWorkbook(bytes, options))
export function readWorkbook(bytes: Uint8Array, options: ReadOptions): OpenedWorkbook {
  const opened = readPackage(OfficePackage.open(bytes), options, bytes)
  const start = restoredPivots(opened.book, opened.start, opened.file, treesNamed(opened.workbook, 'pivotCaches')[0])
  const book = start === opened.start ? opened.book : new Workbook(start),
    found = foundChartData(book),
    said = [...opened.notes, ...found.notes]
  if (found.sheets.size === 0) return { book, notes: said }
  const sheets = start.sheets.filter((s) => !found.sheets.has(s.id))
  for (const sheet of sheets)
    if (sheet.parts.drawings.some((d) => found.drawings.has(d.id)))
      sheet.putPart(
        'drawings',
        sheet.parts.drawings.map((d) => found.drawings.get(d.id) ?? d),
      )
  return { book: new Workbook({ ...start, sheets }), notes: said }
}

export function readPackage(parts: OfficePackage, options: ReadOptions, original?: Uint8Array): Opened {
  const file = new OpenedFile(upgraded(parts)),
    workbook = slicesOf(file.text(file.workbook) ?? ''),
    kept = keptParts(file, original)
  const themePath = file.one(file.workbook, 'theme'),
    theme: Theme = readTheme(themePath === undefined ? undefined : file.tree(themePath))
  const stylesPath = file.one(file.workbook, 'styles'),
    ownStyles = stylesPath === undefined ? undefined : file.tree(stylesPath),
    anyStyle = childrenOf(child(ownStyles, 'cellXfs'), 'xf').length > 0
  const styleTree = withoutChoices(
      ownStyles !== undefined && anyStyle ? ownStyles : readXml(firstStyles(plainStyle())),
    ),
    styles = { ...readStyles(styleTree, theme), empty: ownStyles !== undefined && !anyStyle }
  const textsPath = file.one(file.workbook, 'sharedStrings'),
    texts = readSharedTexts(textsPath === undefined ? undefined : file.text(textsPath), theme)
  const protection = treesNamed(workbook, 'workbookProtection')[0]?.attributes
  const structure =
    protection !== undefined && ['true', '1', 'on'].includes(protection['lockStructure'] ?? '')
      ? {
          allowed: [],
          ...(Object.keys(protection).some((name) => name.startsWith('workbook')) ? { managed: true as const } : {}),
        }
      : undefined
  const calcPr = treesNamed(workbook, 'calcPr')[0],
    calculation = readCalculation(
      calcPr,
      treesNamed(workbook, 'workbookPr')[0],
      options.zone,
      treesNamed(workbook, 'extLst')[0],
    )
  const places = file.parts.relations(file.workbook),
    entries = childrenOf(treesNamed(workbook, 'sheets')[0], 'sheet'),
    used = new Set<string>()
  if (entries.length === 0) notOffice('This workbook has no sheets that we can read')
  const sheets = entries.map((e, i) => {
    const part = places.find((r) => r.id === attribute(e, 'r:id')),
      state = attribute(e, 'state'),
      own = `w_${attribute(e, 'sheetId') ?? ''}`,
      id = used.has(own) || !/^w_\d+$/.test(own) ? `w_x${i}` : own
    used.add(id)
    const sheet = new Sheet(
      SheetId.make(id),
      attribute(e, 'name') ?? `Sheet${i + 1}`,
      emptyParts(),
      undefined,
      part?.target,
    )
    if (state === 'hidden' || state === 'veryHidden') sheet.show(state)
    return sheet
  })
  const outside = childrenOf(treesNamed(workbook, 'externalReferences')[0], 'externalReference').map((e, i) =>
    outsideBook(file, places.find((r) => r.id === attribute(e, 'r:id'))?.target, i + 1),
  )
  const about = {
    title: options.title,
    sheets,
    styles: new StyleTable(styles.styles),
    structure,
    calculation,
    outside,
    theme,
    kept,
    changedHere: false,
    originalDoubt: doubtIn(calcPr),
  }
  const draft = new Workbook({ ...about, names: [], unknownParts: [], margin: new Margin() }),
    formulas = new FormulaReader(draft)
  const defined = slicesNamed(workbook, 'definedNames')[0],
    names = readNames(defined === undefined ? [] : slicesOf(defined.text).children, sheets, sheets[0], formulas)
  const path = file.one(file.workbook, 'sheetMetadata'),
    metadata = path === undefined ? undefined : file.tree(path)
  const source = {
    texts,
    theme,
    spilling: spillingMarks(metadata),
    errors: richCells(file, metadata),
    date1904: calculation.date1904,
    formulas,
    known: options.known,
  }
  const slices = new Map<SheetId, Sliced>(),
    people = new Map(file.related(file.workbook, 'person').flatMap((r) => [...peopleIn(file.tree(r.target))])),
    comments: Comment[] = [],
    inside: string[] = []
  const named = new Map(sheets.map((sheet, i) => [sheet.id, attribute(entries[i], 'r:id')]))
  for (const sheet of sheets) readTables(file, sheet, formulas, styles)
  for (const [i, sheet] of sheets.entries()) {
    const text = sheet.part === undefined ? undefined : file.text(sheet.part)
    if (sheet.part === undefined && named.get(sheet.id) === '') continue
    if (sheet.part === undefined || text === undefined)
      notOffice(
        'The cells of a sheet are missing from this file. Open it in Excel, let Excel repair it, and save it again',
      )
    const sliced = slicesOf(text)
    slices.set(sheet.id, sliced)
    for (const comment of readParts(file, sliced, sheet, i + 1, { formulas, names, styles, theme, people }))
      comments.push(comment)
    if (sliced.open.includes('<worksheet')) readCells(text, sheet, source)
    if (sheet.parts.foreignScenarios === true) inside.push(sheet.part + ' scenarios')
    addAll(inside, unknownInSheet(sheet.part, sliced))
  }
  const unreadable = [...formulas.unreadable].map(([name, count]) => `${name}: ${count} formulas that cannot be read`)
  const held = new Set(
    sheets.flatMap((s) =>
      s.parts.drawings.flatMap((d) => (d.kind === 'chart' && d.part !== undefined ? [String(d.part)] : [])),
    ),
  )
  const start: WorkbookStart = {
      ...about,
      names: names.names,
      unknownParts: [...unknownInFile(file).filter((path) => !held.has(path)), ...inside, ...unreadable],
      margin: new Margin({ comments, links: [], sources: [] }),
    },
    book = new Workbook(start)
  for (const sheet of sheets) {
    markFiltered(book, sheet)
    const sliced = slices.get(sheet.id)
    if (sliced !== undefined) readOutlines(sheet, sliced)
  }
  for (const sheet of sheets)
    if (sheet.parts.drawings.some((d) => d.kind === 'chart' || d.kept?.includes(' textlink="') === true))
      sheet.putPart(
        'drawings',
        sheet.parts.drawings.map((d) => withLinks(withChart(file, book, d), (link) => linksCells(link, book, sheet))),
      )
  return {
    book,
    start,
    notes: notesOn(file, book, unreadable),
    file,
    workbook,
    sheets: slices,
    texts,
    styles,
    styleTree,
  }
}

function readTables(file: OpenedFile, sheet: Sheet, formulas: FormulaReader, styles: FileStyles): void {
  if (sheet.part === undefined) return
  const tables = file.related(sheet.part, 'table').flatMap((r) => {
    const tree = file.tree(r.target)
    return tree === undefined ? [] : (readTable(tree, r.target, sheet, formulas, styles.ruleStyles) ?? [])
  })
  if (tables.length > 0) sheet.putPart('tables', tables)
}
interface PartSources {
  readonly formulas: FormulaReader
  readonly names: FileNames
  readonly styles: FileStyles
  readonly theme: Theme
  readonly people: ReadonlyMap<string, string>
}
function readParts(
  file: OpenedFile,
  sliced: Sliced,
  sheet: Sheet,
  number: number,
  { formulas, names, styles, theme, people }: PartSources,
): readonly Comment[] {
  const path = sheet.part ?? '',
    source = sheetSource(sliced, { sheet, number, formulas, ruleStyles: styles.ruleStyles, theme }),
    drawing = file.one(path, 'drawing'),
    noted = file.one(path, 'comments'),
    threads = file.one(path, 'threadedComment')
  readColumnSizes(source)
  const notes = noted === undefined ? undefined : file.tree(noted),
    said = threads === undefined ? undefined : file.tree(threads),
    drawn = drawing === undefined ? undefined : file.text(drawing)
  const parts = readSheetParts({
    ...(sliced.open.includes('<chartsheet') ? { chartTab: true } : {}),
    ...readScenarios(source),
    merges: readMerges(source),
    links: readLinks(source, file.parts.relations(path)),
    inputRules: readInputRules(source),
    formatRules: readFormatRules(source),
    tables: sheet.parts.tables,
    filter: readFilter(source.one('autoFilter'), styles.ruleStyles) ?? null,
    notes: notes === undefined ? [] : readNotes(notes, theme, said),
    view: { ...readView(source), ...readCellWatches(source) },
    page: readPage(source, names.print.get(sheet.id) ?? { areas: [], rows: undefined, columns: undefined }),
    protection: readProtection(source, protections, keptXml),
    drawings: withPreviews(
      file,
      path,
      drawn === undefined || drawing === undefined
        ? []
        : readDrawings(drawn, file.parts.relations(drawing), number, editableIn(file)),
      number,
    ),
    sparklines: readSparklines(source),
    ...readSizes(source, digitOf((styles.styles[0] ?? plainStyle()).font)),
    ...given('oldFormulaRules', usesOldRules(source)),
    ...given('codeName', hasMacros(file) ? attribute(source.one('sheetPr'), 'codeName') : undefined),
  })
  for (const name of [
    'chartTab',
    'scenarios',
    'foreignScenarios',
    'merges',
    'links',
    'inputRules',
    'formatRules',
    'filter',
    'notes',
    'view',
    'page',
    'protection',
    'drawings',
    'sparklines',
    'standardWidth',
    'standardHeight',
    'oldFormulaRules',
    'codeName',
  ] as const)
    sheet.putPart(name, parts[name])
  return said === undefined ? [] : readThreads(said, sheet.id, people)
}
function outsideBook(file: OpenedFile, part: string | undefined, number: number): OutsideBook {
  const from =
    part === undefined
      ? undefined
      : file.parts.relations(part).find((r) => r.external && relationKind(r).startsWith('externalLink'))
  const path = from === undefined ? '' : decoded(from.target),
    name = path.slice(Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\')) + 1)
  return readOutsideBook({ number, name, ...given('part', part) })
}
const decoded = (text: string): string =>
  /%(?![0-9A-Fa-f]{2})/.test(text)
    ? text
    : text.replace(/(?:%[0-9A-Fa-f]{2})+/g, (run) => {
        const bytes = run
          .split('%')
          .slice(1)
          .map((h) => Number.parseInt(h, 16))
        return bytes.every((b) => b < 128) ? bytes.map((b) => String.fromCharCode(b)).join('') : run
      })

export function keptParts(file: OpenedFile, original: Uint8Array | undefined): ReadonlyMap<string, Uint8Array> {
  if (original === undefined) return new Map()
  const owned: ReadonlySet<string> = new Set(ownedByModel),
    skip = new Set(['[Content_Types].xml', relationsPath(file.workbook), relationsPath('')]),
    kinds = file.everyPart(),
    kept = new Map<string, Uint8Array>([[originalFile, original]])
  for (const [path, kind] of kinds)
    if (owned.has(kind)) {
      skip.add(path)
      if (!file.parts.relations(path).some((r) => r.type.endsWith('/pivotTable'))) skip.add(relationsPath(path))
    }
  for (const path of file.parts.paths) {
    const bytes = file.parts.bytes(path)
    if (bytes !== undefined && !skip.has(path)) kept.set(path, bytes)
  }
  return kept
}
function notesOn(file: OpenedFile, book: Workbook, unreadable: readonly string[]): readonly string[] {
  const said: string[] = []
  if (isSigned(file)) said.push('This file is digitally signed. Editing it breaks the signature')
  if (hasMacros(file))
    said.push('This file has macros. We keep them and never run them. A macro may expect a layout that an edit changes')
  const vendors = vendorNote(book)
  if (vendors !== undefined) said.push(vendors)
  if (book.originalDoubt !== undefined) said.push(book.originalDoubt)
  const others = book.sheets.filter((s) => !holdsCells(book, s) && s.parts.drawings.length === 0).length
  if (others > 0)
    said.push(
      `This file has ${others} sheets of another kind, such as macro sheets. We keep them and cannot show or change them`,
    )
  if (book.outside.length > 0)
    said.push(`This file reads ${book.outside.length} other workbooks. Their numbers are the ones that were saved`)
  if (unreadable.length > 0) said.push('Some formulas cannot be read. They keep their saved results')
  return said
}
