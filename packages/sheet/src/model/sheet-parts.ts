import { RangePolicy } from './range-policy.ts'
import { Schema } from 'effect'
import { Amount, ArtifactId, KeptXml, UserText, lastingId, listOf, record, type LastingIdSchema } from '@office/core'
import { Area, FontChange, StoredFormula } from './cell.ts'
import { ColumnKey, RowKey, RuleId, SheetId, TableId } from './ids.ts'
import { Borders, Colour, FixedColour, Fill } from './style.ts'

export const DrawingId: LastingIdSchema<'DrawingId', 'g_'> = lastingId('DrawingId', 'g_')
export type DrawingId = typeof DrawingId.Type

export const CellLink = record({ area: Area, to: UserText, inside: Schema.Boolean, tip: Schema.optional(UserText) })
const CheckboxValue = Schema.Union([UserText, Amount, Schema.Boolean])
export const CheckboxValues = record({ checked: CheckboxValue, unchecked: CheckboxValue })
export const InputRule = record({
  checkbox: Schema.optional(CheckboxValues),
  id: RuleId,
  areas: listOf(Area),
  kind: Schema.Literals(['none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom']),
  compare: Schema.Literals([
    'between',
    'notBetween',
    'equal',
    'notEqual',
    'lessThan',
    'lessThanOrEqual',
    'greaterThan',
    'greaterThanOrEqual',
  ]),
  first: Schema.optional(StoredFormula),
  second: Schema.optional(StoredFormula),
  blankAllowed: Schema.Boolean,
  dropdown: Schema.Boolean,
  strict: Schema.Literals(['stop', 'warning', 'information']),
  silent: Schema.optional(Schema.Boolean),
  promptHidden: Schema.optional(Schema.Boolean),
  errorTitle: Schema.optional(UserText),
  errorText: Schema.optional(UserText),
  promptTitle: Schema.optional(UserText),
  promptText: Schema.optional(UserText),
})
export type InputRule = typeof InputRule.Type
const Stop = record({
  at: Schema.Literals(['min', 'max', 'num', 'percent', 'percentile', 'formula']),
  value: Schema.optional(StoredFormula),
  colour: Schema.optional(Colour),
  inclusive: Schema.optional(Schema.Boolean),
})
export const RuleStyle = record({
  font: Schema.optional(FontChange),
  fontColour: Schema.optional(Colour),
  fill: Schema.optional(Fill),
  borders: Schema.optional(Borders),
  numberFormat: Schema.optional(UserText),
})
export const FormatRule = record({
  id: RuleId,
  areas: listOf(Area),
  priority: Amount,
  stop: Schema.Boolean,
  kind: Schema.Literals([
    'expression',
    'cellIs',
    'top10',
    'aboveAverage',
    'duplicateValues',
    'uniqueValues',
    'containsText',
    'notContainsText',
    'beginsWith',
    'endsWith',
    'containsBlanks',
    'notContainsBlanks',
    'containsErrors',
    'notContainsErrors',
    'timePeriod',
    'colorScale',
    'dataBar',
    'iconSet',
  ]),
  compare: Schema.optional(UserText),
  formulas: listOf(StoredFormula),
  text: Schema.optional(UserText),
  rank: Schema.optional(Amount),
  percent: Schema.optional(Schema.Boolean),
  bottom: Schema.optional(Schema.Boolean),
  below: Schema.optional(Schema.Boolean),
  equalAverage: Schema.optional(Schema.Boolean),
  deviations: Schema.optional(Amount),
  period: Schema.optional(UserText),
  stops: listOf(Stop),
  icons: Schema.optional(UserText),
  reversed: Schema.optional(Schema.Boolean),
  valueShown: Schema.optional(Schema.Boolean),
  signedBar: Schema.optional(Schema.Literal(true)),
  bar: Schema.optional(
    record({
      solid: Schema.optional(Schema.Literal(true)),
      negative: Schema.optional(Colour),
      outline: Schema.optional(Colour),
      axis: Schema.optional(Schema.Literals(['middle', 'none'])),
      fromRight: Schema.optional(Schema.Literal(true)),
    }),
  ),
  style: Schema.optional(RuleStyle),
  kept: Schema.optional(KeptXml),
})
export type FormatRule = typeof FormatRule.Type
const Condition = record({
  compare: Schema.Literals(['equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual']),
  value: UserText,
})
export const FilterColumn = record({
  column: ColumnKey,
  fill: Schema.optional(FixedColour),
  font: Schema.optional(FixedColour),
  values: Schema.optional(listOf(UserText)),
  blanks: Schema.optional(Schema.Boolean),
  conditions: Schema.optional(listOf(Condition)),
  both: Schema.optional(Schema.Boolean),
  top: Schema.optional(Amount),
  kept: Schema.optional(KeptXml),
})
export const Filter = record({ area: Area, columns: listOf(FilterColumn), kept: Schema.optional(KeptXml) })
export type Filter = typeof Filter.Type
export const TableColumn = record({
  column: ColumnKey,
  name: UserText,
  total: Schema.optional(UserText),
  totalFormula: Schema.optional(StoredFormula),
  formula: Schema.optional(StoredFormula),
})
export const Table = record({
  id: TableId,
  name: UserText,
  area: Area,
  headings: Schema.Boolean,
  totals: Schema.Boolean,
  columns: listOf(TableColumn),
  filter: Schema.optional(Filter),
  look: Schema.optional(UserText),
  firstColumn: Schema.Boolean,
  lastColumn: Schema.Boolean,
  rowStripes: Schema.Boolean,
  columnStripes: Schema.Boolean,
  part: Schema.optional(UserText),
})
export type Table = typeof Table.Type
export const Note = record({
  row: RowKey,
  column: ColumnKey,
  text: UserText,
  by: UserText,
  ours: Schema.optional(Schema.Boolean),
  from: Schema.optional(ArtifactId),
})
export type Note = typeof Note.Type
export const View = record({
  watches: Schema.optional(listOf(Area)),
  foreignWatches: Schema.optional(Schema.Boolean),
  summaryAbove: Schema.optional(Schema.Literal(true)),
  summaryLeft: Schema.optional(Schema.Literal(true)),
  frozenRows: Amount,
  frozenColumns: Amount,
  gridLines: Schema.Boolean,
  headings: Schema.Boolean,
  zeros: Schema.Boolean,
  formulas: Schema.Boolean,
  zoom: Amount,
  fromRight: Schema.Boolean,
  tabColour: Schema.optional(Colour),
})
export type View = typeof View.Type
export const Page = record({
  landscape: Schema.Boolean,
  paper: Amount,
  scale: Schema.optional(Amount),
  fitWide: Schema.optional(Amount),
  fitTall: Schema.optional(Amount),
  margins: record({ left: Amount, right: Amount, top: Amount, bottom: Amount, header: Amount, footer: Amount }),
  header: Schema.optional(UserText),
  footer: Schema.optional(UserText),
  printAreas: listOf(Area),
  repeatRows: Schema.optional(Area),
  repeatColumns: Schema.optional(Area),
  rowBreaks: listOf(RowKey),
  columnBreaks: listOf(ColumnKey),
  centredAcross: Schema.Boolean,
  centredDown: Schema.Boolean,
  gridLines: Schema.Boolean,
  headings: Schema.Boolean,
  overThenDown: Schema.Boolean,
})
export type Page = typeof Page.Type
export const protections = [
  'selectLockedCells',
  'selectUnlockedCells',
  'formatCells',
  'formatColumns',
  'formatRows',
  'insertColumns',
  'insertRows',
  'insertHyperlinks',
  'deleteColumns',
  'deleteRows',
  'sort',
  'autoFilter',
  'pivotTables',
  'objects',
  'scenarios',
] as const
export const Protection = record({ allowed: listOf(Schema.Literals(protections)), kept: Schema.optional(KeptXml) })
export type Protection = typeof Protection.Type
const Corner = record({ row: RowKey, column: ColumnKey, right: Amount, down: Amount })
export const Anchor = record({
  from: Corner,
  to: Schema.optional(Corner),
  width: Schema.optional(Amount),
  height: Schema.optional(Amount),
  follows: Schema.Literals(['both', 'place', 'nothing']),
})
export type Anchor = typeof Anchor.Type
export const isLoose = ({ to, follows }: { readonly to?: unknown; readonly follows: Anchor['follows'] }): boolean =>
  to === undefined && follows === 'nothing'
export const Drawing = record({
  id: DrawingId,
  anchor: Anchor,
  kind: Schema.Literals(['picture', 'chart', 'kept']),
  name: UserText,
  about: Schema.optional(UserText),
  part: Schema.optional(UserText),
  chart: Schema.optional(KeptXml),
  overlay: Schema.optional(KeptXml),
  kept: Schema.optional(KeptXml),
})
export type Drawing = typeof Drawing.Type
export const Sparkline = record({
  group: Schema.optional(UserText),
  empty: Schema.optional(Schema.Literals(['zero', 'span'])),
  kind: Schema.Literals(['line', 'column', 'stacked']),
  at: Area,
  source: StoredFormula,
  colour: Schema.optional(Colour),
  negative: Schema.optional(Colour),
  markers: Schema.Boolean,
  axis: Schema.Boolean,
  least: Schema.optional(Amount),
  most: Schema.optional(Amount),
  width: Schema.optional(Amount),
  backwards: Schema.optional(Schema.Literal(true)),
  points: Schema.optional(
    record({
      first: Schema.optional(Colour),
      last: Schema.optional(Colour),
      highest: Schema.optional(Colour),
      lowest: Schema.optional(Colour),
    }),
  ),
})
export type Sparkline = typeof Sparkline.Type
export const LineSize = record({
  size: Schema.optional(Amount),
  measured: Schema.optional(Schema.Literal(true)),
  hidden: Schema.Boolean,
  filtered: Schema.optional(Schema.Boolean),
  manuallyHidden: Schema.optional(Schema.Literal(true)),
  closedLevels: Schema.optional(Amount),
  level: Amount,
  folded: Schema.Boolean,
  style: Schema.optional(Amount),
})
export type LineSize = typeof LineSize.Type

export const aggregations = ['sum', 'count', 'average', 'min', 'max', 'countNumbers'] as const
export const timelineUnits = ['day', 'month', 'quarter', 'year'] as const
export type TimelineUnit = (typeof timelineUnits)[number]
export const dateGroups = ['none', 'month', 'quarter', 'year', 'monthOfYear'] as const
export const pivotOrders = ['label', 'largest', 'smallest'] as const
export const pivotDisplays = ['value', 'runningTotal', 'shareOfRow', 'shareOfColumn', 'shareOfTotal', 'rank'] as const
const selection = record({
  column: ColumnKey,
  members: listOf(Schema.Union([Amount, UserText, Schema.Boolean, Schema.Null])),
})
export const pivotLayouts = ['tabular', 'compact'] as const
const PivotValue = record({
  column: ColumnKey,
  aggregate: Schema.Literals(aggregations),
  name: Schema.optional(UserText),
})
export type PivotValue = typeof PivotValue.Type
export const pivotGrouping = {
  showAs: Schema.optional(Schema.Literals(pivotDisplays)),
  rowDates: Schema.optional(Schema.Literals(dateGroups)),
  columnDates: Schema.optional(Schema.Literals(dateGroups)),
  rowOrder: Schema.optional(Schema.Literals(pivotOrders)),
} as const
const operand = Schema.Union([
  record({ column: ColumnKey }),
  record({ value: Amount }),
  Schema.Literals(['+', '-', '*', '/']),
])
export const pivotScopes = ['row', 'group'] as const
export const PivotExpression = record({ name: UserText, scope: Schema.Literals(pivotScopes), program: listOf(operand) })
export type PivotExpression = typeof PivotExpression.Type
export const Pivot = record({
  sourceArea: Schema.optional(Area),
  chart: Schema.optional(DrawingId),
  expression: Schema.optional(PivotExpression),
  ...pivotGrouping,
  filtersFrom: Schema.optional(record({ sheet: SheetId, row: RowKey, column: ColumnKey })),
  filter: Schema.optional(selection),
  dateWindow: Schema.optional(
    record({
      column: ColumnKey,
      from: UserText,
      through: UserText,
      granularity: Schema.optional(Schema.Literals(timelineUnits)),
    }),
  ),
  area: Area,
  source: SheetId,
  table: TableId,
  rows: ColumnKey,
  moreRows: Schema.optional(listOf(ColumnKey)),
  columns: Schema.optional(ColumnKey),
  values: ColumnKey,
  aggregate: Schema.Literals(aggregations),
  valueName: Schema.optional(UserText),
  moreValues: Schema.optional(listOf(PivotValue)),
  layout: Schema.optional(Schema.Literals(pivotLayouts)),
})
export type Pivot = typeof Pivot.Type

const ScenarioInput = record({
  row: RowKey,
  column: ColumnKey,
  value: Schema.Union([Amount, UserText, Schema.Boolean, Schema.Null]),
})
export const Scenario = record({ name: UserText, inputs: listOf(ScenarioInput) })
export type Scenario = typeof Scenario.Type

export const SavedRowReport = record({
  area: Area,
  field: UserText,
  measure: UserText,
  caption: UserText,
  members: Amount,
  total: Schema.Boolean,
})
export type SavedRowReport = typeof SavedRowReport.Type

export const SheetParts = record({
  rangePolicies: Schema.optional(listOf(RangePolicy)),
  chartTab: Schema.optional(Schema.Literal(true)),
  savedRowReports: Schema.optional(listOf(SavedRowReport)),
  scenarios: Schema.optional(listOf(Scenario)),
  foreignScenarios: Schema.optional(Schema.Boolean),
  merges: listOf(Area),
  links: listOf(CellLink),
  inputRules: listOf(InputRule),
  formatRules: listOf(FormatRule),
  tables: listOf(Table),
  pivots: Schema.optional(listOf(Pivot)),
  filter: Schema.NullOr(Filter),
  notes: listOf(Note),
  view: View,
  page: Page,
  protection: Schema.NullOr(Protection),
  drawings: listOf(Drawing),
  sparklines: listOf(Sparkline),
  standardWidth: Amount,
  standardHeight: Amount,
  oldFormulaRules: Schema.optional(Schema.Boolean),
  codeName: Schema.optional(UserText),
})
export type SheetParts = typeof SheetParts.Type
export type SheetPartName = keyof SheetParts
export const emptyParts = (): SheetParts =>
  Schema.decodeUnknownSync(SheetParts)({
    merges: [],
    links: [],
    inputRules: [],
    formatRules: [],
    tables: [],
    filter: null,
    notes: [],
    view: {
      frozenRows: 0,
      frozenColumns: 0,
      gridLines: true,
      headings: true,
      zeros: true,
      formulas: false,
      zoom: 100,
      fromRight: false,
    },
    page: {
      landscape: false,
      paper: 9,
      margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
      printAreas: [],
      rowBreaks: [],
      columnBreaks: [],
      centredAcross: false,
      centredDown: false,
      gridLines: false,
      headings: false,
      overThenDown: false,
    },
    protection: null,
    drawings: [],
    sparklines: [],
    standardWidth: 8.43,
    standardHeight: 15,
  })
