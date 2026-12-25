import { RangePolicy } from './range-policy.ts'
import { z } from 'zod'
import { Amount, ArtifactId, KeptXml, UserText, lastingId, listOf, record, type LastingIdSchema } from '@office/core'
import { Area, FontChange, StoredFormula } from './cell.ts'
import { ColumnKey, RowKey, RuleId, SheetId, TableId } from './ids.ts'
import { Borders, Colour, FixedColour, Fill } from './style.ts'

export const DrawingId: LastingIdSchema<'DrawingId', 'g_'> = lastingId('DrawingId', 'g_')
export type DrawingId = z.infer<typeof DrawingId>

export const CellLink = record({ area: Area, to: UserText, inside: z.boolean(), tip: UserText.optional() })
const CheckboxValue = z.union([UserText, Amount, z.boolean()])
export const CheckboxValues = record({ checked: CheckboxValue, unchecked: CheckboxValue })
export const InputRule = record({
  checkbox: CheckboxValues.optional(),
  id: RuleId,
  areas: listOf(Area),
  kind: z.enum(['none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom']),
  compare: z.enum([
    'between',
    'notBetween',
    'equal',
    'notEqual',
    'lessThan',
    'lessThanOrEqual',
    'greaterThan',
    'greaterThanOrEqual',
  ]),
  first: StoredFormula.optional(),
  second: StoredFormula.optional(),
  blankAllowed: z.boolean(),
  dropdown: z.boolean(),
  strict: z.enum(['stop', 'warning', 'information']),
  silent: z.boolean().optional(),
  promptHidden: z.boolean().optional(),
  errorTitle: UserText.optional(),
  errorText: UserText.optional(),
  promptTitle: UserText.optional(),
  promptText: UserText.optional(),
})
export type InputRule = z.infer<typeof InputRule>
const Stop = record({
  at: z.enum(['min', 'max', 'num', 'percent', 'percentile', 'formula']),
  value: StoredFormula.optional(),
  colour: Colour.optional(),
  inclusive: z.boolean().optional(),
})
export const RuleStyle = record({
  font: FontChange.optional(),
  fontColour: Colour.optional(),
  fill: Fill.optional(),
  borders: Borders.optional(),
  numberFormat: UserText.optional(),
})
export const FormatRule = record({
  id: RuleId,
  areas: listOf(Area),
  priority: Amount,
  stop: z.boolean(),
  kind: z.enum([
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
  compare: UserText.optional(),
  formulas: listOf(StoredFormula),
  text: UserText.optional(),
  rank: Amount.optional(),
  percent: z.boolean().optional(),
  bottom: z.boolean().optional(),
  below: z.boolean().optional(),
  equalAverage: z.boolean().optional(),
  deviations: Amount.optional(),
  period: UserText.optional(),
  stops: listOf(Stop),
  icons: UserText.optional(),
  reversed: z.boolean().optional(),
  valueShown: z.boolean().optional(),
  signedBar: z.literal(true).optional(),
  bar: record({
    solid: z.literal(true).optional(),
    negative: Colour.optional(),
    outline: Colour.optional(),
    axis: z.enum(['middle', 'none']).optional(),
    fromRight: z.literal(true).optional(),
  }).optional(),
  style: RuleStyle.optional(),
  kept: KeptXml.optional(),
})
export type FormatRule = z.infer<typeof FormatRule>
const Condition = record({
  compare: z.enum(['equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual']),
  value: UserText,
})
export const FilterColumn = record({
  column: ColumnKey,
  fill: FixedColour.optional(),
  font: FixedColour.optional(),
  values: listOf(UserText).optional(),
  blanks: z.boolean().optional(),
  conditions: listOf(Condition).optional(),
  both: z.boolean().optional(),
  top: Amount.optional(),
  kept: KeptXml.optional(),
})
export const Filter = record({ area: Area, columns: listOf(FilterColumn), kept: KeptXml.optional() })
export type Filter = z.infer<typeof Filter>
export const TableColumn = record({
  column: ColumnKey,
  name: UserText,
  total: UserText.optional(),
  totalFormula: StoredFormula.optional(),
  formula: StoredFormula.optional(),
})
export const Table = record({
  id: TableId,
  name: UserText,
  area: Area,
  headings: z.boolean(),
  totals: z.boolean(),
  columns: listOf(TableColumn),
  filter: Filter.optional(),
  look: UserText.optional(),
  firstColumn: z.boolean(),
  lastColumn: z.boolean(),
  rowStripes: z.boolean(),
  columnStripes: z.boolean(),
  part: UserText.optional(),
})
export type Table = z.infer<typeof Table>
export const Note = record({
  row: RowKey,
  column: ColumnKey,
  text: UserText,
  by: UserText,
  ours: z.boolean().optional(),
  from: ArtifactId.optional(),
})
export type Note = z.infer<typeof Note>
export const View = record({
  watches: listOf(Area).optional(),
  foreignWatches: z.boolean().optional(),
  summaryAbove: z.literal(true).optional(),
  summaryLeft: z.literal(true).optional(),
  frozenRows: Amount,
  frozenColumns: Amount,
  gridLines: z.boolean(),
  headings: z.boolean(),
  zeros: z.boolean(),
  formulas: z.boolean(),
  zoom: Amount,
  fromRight: z.boolean(),
  tabColour: Colour.optional(),
})
export type View = z.infer<typeof View>
export const Page = record({
  landscape: z.boolean(),
  paper: Amount,
  scale: Amount.optional(),
  fitWide: Amount.optional(),
  fitTall: Amount.optional(),
  margins: record({ left: Amount, right: Amount, top: Amount, bottom: Amount, header: Amount, footer: Amount }),
  header: UserText.optional(),
  footer: UserText.optional(),
  printAreas: listOf(Area),
  repeatRows: Area.optional(),
  repeatColumns: Area.optional(),
  rowBreaks: listOf(RowKey),
  columnBreaks: listOf(ColumnKey),
  centredAcross: z.boolean(),
  centredDown: z.boolean(),
  gridLines: z.boolean(),
  headings: z.boolean(),
  overThenDown: z.boolean(),
})
export type Page = z.infer<typeof Page>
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
export const Protection = record({ allowed: listOf(z.enum(protections)), kept: KeptXml.optional() })
export type Protection = z.infer<typeof Protection>
const Corner = record({ row: RowKey, column: ColumnKey, right: Amount, down: Amount })
export const Anchor = record({
  from: Corner,
  to: Corner.optional(),
  width: Amount.optional(),
  height: Amount.optional(),
  follows: z.enum(['both', 'place', 'nothing']),
})
export type Anchor = z.infer<typeof Anchor>
export const isLoose = ({ to, follows }: { readonly to?: unknown; readonly follows: Anchor['follows'] }): boolean =>
  to === undefined && follows === 'nothing'
export const Drawing = record({
  id: DrawingId,
  anchor: Anchor,
  kind: z.enum(['picture', 'chart', 'kept']),
  name: UserText,
  about: UserText.optional(),
  part: UserText.optional(),
  chart: KeptXml.optional(),
  overlay: KeptXml.optional(),
  kept: KeptXml.optional(),
})
export type Drawing = z.infer<typeof Drawing>
export const Sparkline = record({
  group: UserText.optional(),
  empty: z.enum(['zero', 'span']).optional(),
  kind: z.enum(['line', 'column', 'stacked']),
  at: Area,
  source: StoredFormula,
  colour: Colour.optional(),
  negative: Colour.optional(),
  markers: z.boolean(),
  axis: z.boolean(),
  least: Amount.optional(),
  most: Amount.optional(),
  width: Amount.optional(),
  backwards: z.literal(true).optional(),
  points: record({
    first: Colour.optional(),
    last: Colour.optional(),
    highest: Colour.optional(),
    lowest: Colour.optional(),
  }).optional(),
})
export type Sparkline = z.infer<typeof Sparkline>
export const LineSize = record({
  size: Amount.optional(),
  measured: z.literal(true).optional(),
  hidden: z.boolean(),
  filtered: z.boolean().optional(),
  manuallyHidden: z.literal(true).optional(),
  closedLevels: Amount.optional(),
  level: Amount,
  folded: z.boolean(),
  style: Amount.optional(),
})
export type LineSize = z.infer<typeof LineSize>

export const aggregations = ['sum', 'count', 'average', 'min', 'max', 'countNumbers'] as const
export const timelineUnits = ['day', 'month', 'quarter', 'year'] as const
export type TimelineUnit = (typeof timelineUnits)[number]
export const dateGroups = ['none', 'month', 'quarter', 'year', 'monthOfYear'] as const
export const pivotOrders = ['label', 'largest', 'smallest'] as const
export const pivotDisplays = ['value', 'runningTotal', 'shareOfRow', 'shareOfColumn', 'shareOfTotal', 'rank'] as const
const selection = record({ column: ColumnKey, members: listOf(z.union([Amount, UserText, z.boolean(), z.null()])) })
export const pivotLayouts = ['tabular', 'compact'] as const
const PivotValue = record({ column: ColumnKey, aggregate: z.enum(aggregations), name: UserText.optional() })
export type PivotValue = z.infer<typeof PivotValue>
export const pivotGrouping = {
  showAs: z.enum(pivotDisplays).optional(),
  rowDates: z.enum(dateGroups).optional(),
  columnDates: z.enum(dateGroups).optional(),
  rowOrder: z.enum(pivotOrders).optional(),
} as const
const operand = z.union([record({ column: ColumnKey }), record({ value: Amount }), z.enum(['+', '-', '*', '/'])])
export const pivotScopes = ['row', 'group'] as const
export const PivotExpression = record({ name: UserText, scope: z.enum(pivotScopes), program: listOf(operand) })
export type PivotExpression = z.infer<typeof PivotExpression>
export const Pivot = record({
  sourceArea: Area.optional(),
  chart: DrawingId.optional(),
  expression: PivotExpression.optional(),
  ...pivotGrouping,
  filtersFrom: record({ sheet: SheetId, row: RowKey, column: ColumnKey }).optional(),
  filter: selection.optional(),
  dateWindow: record({
    column: ColumnKey,
    from: UserText,
    through: UserText,
    granularity: z.enum(timelineUnits).optional(),
  }).optional(),
  area: Area,
  source: SheetId,
  table: TableId,
  rows: ColumnKey,
  moreRows: listOf(ColumnKey).optional(),
  columns: ColumnKey.optional(),
  values: ColumnKey,
  aggregate: z.enum(aggregations),
  valueName: UserText.optional(),
  moreValues: listOf(PivotValue).optional(),
  layout: z.enum(pivotLayouts).optional(),
})
export type Pivot = z.infer<typeof Pivot>

const ScenarioInput = record({
  row: RowKey,
  column: ColumnKey,
  value: z.union([Amount, UserText, z.boolean(), z.null()]),
})
export const Scenario = record({ name: UserText, inputs: listOf(ScenarioInput) })
export type Scenario = z.infer<typeof Scenario>

export const SavedRowReport = record({
  area: Area,
  field: UserText,
  measure: UserText,
  caption: UserText,
  members: Amount,
  total: z.boolean(),
})
export type SavedRowReport = z.infer<typeof SavedRowReport>

export const SheetParts = record({
  rangePolicies: listOf(RangePolicy).optional(),
  chartTab: z.literal(true).optional(),
  savedRowReports: listOf(SavedRowReport).optional(),
  scenarios: listOf(Scenario).optional(),
  foreignScenarios: z.boolean().optional(),
  merges: listOf(Area),
  links: listOf(CellLink),
  inputRules: listOf(InputRule),
  formatRules: listOf(FormatRule),
  tables: listOf(Table),
  pivots: listOf(Pivot).optional(),
  filter: Filter.nullable(),
  notes: listOf(Note),
  view: View,
  page: Page,
  protection: Protection.nullable(),
  drawings: listOf(Drawing),
  sparklines: listOf(Sparkline),
  standardWidth: Amount,
  standardHeight: Amount,
  oldFormulaRules: z.boolean().optional(),
  codeName: UserText.optional(),
})
export type SheetParts = z.infer<typeof SheetParts>
export type SheetPartName = keyof SheetParts
export const emptyParts = (): SheetParts =>
  SheetParts.parse({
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
