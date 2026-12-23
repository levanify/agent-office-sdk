import { whyNotRestoreCells } from './inverse-protection.ts'
import { same } from './same.ts'
import { whyStructure } from './sheet-names.ts'
import type { Area } from '../model/cell.ts'
import type { Run } from '../model/axis.ts'
import type { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { Step, Steps } from './step.ts'

export interface Why {
  readonly reason: 'deleted' | 'exists' | 'not_allowed'
  readonly message: string
}
const gone = (message: string): Why => ({ reason: 'deleted', message }),
  there = (message: string): Why => ({ reason: 'exists', message })

function areasBack(step: Step): readonly Area[] {
  switch (step.do) {
    case 'merges':
      return step.items.flatMap(({ to }) => to ?? [])
    case 'links':
    case 'pivots':
    case 'tables':
      return step.items.flatMap(({ to }) => to?.area ?? [])
    case 'inputRules':
    case 'formatRules':
      return step.items.flatMap(({ to }) => to?.areas ?? [])
    case 'sparklines':
      return step.items.flatMap(({ to }) => to?.at ?? [])
    case 'notes':
      return step.items.flatMap(({ to }) =>
        to === undefined ? [] : [{ fromRow: to.row, toRow: to.row, fromColumn: to.column, toColumn: to.column }],
      )
    case 'rangePolicies':
      return step.to.map((rule) => rule.area)
    case 'scenarios':
    case 'structure':
    case 'calculation':
    case 'cells':
    case 'citedLinks':
    case 'columnSizes':
    case 'columnsIn':
    case 'columnsOut':
    case 'comments':
    case 'drawings':
    case 'filter':
    case 'picture':
    case 'kept':
    case 'names':
    case 'outside':
    case 'page':
    case 'protection':
    case 'results':
    case 'rowSizes':
    case 'rowsIn':
    case 'rowsOut':
    case 'self':
    case 'sheetIn':
    case 'sheetMoved':
    case 'sheetOut':
    case 'sources':
    case 'standard':
    case 'title':
    case 'view':
    case 'went':
      return []
  }
}
const lineNames = (sheet: SheetId, way: 'rows' | 'columns', runs: readonly Run<string>[]): readonly string[] =>
  runs.flatMap(({ first, count }) => Array.from({ length: count }, (_, i) => `${sheet}/${way}/${first + i}`))
export function whyNotBack(book: WorkbookReader, stored: Steps): Why | undefined {
  const { steps } = stored
  const coming = new Set<string>(),
    leaving = new Set<SheetId>(),
    sheets = new Set<SheetId>(book.sheets.map((s) => s.id))
  const known = (sheet: SheetId, way: 'rows' | 'columns', key: number): boolean =>
    coming.has(`${sheet}/${way}/${key}`) || coming.has(sheet)
  const arriving = new Set(
    steps.flatMap((step) =>
      step.do === 'sheetIn'
        ? [step.sheet.id]
        : step.do === 'rowsIn'
          ? lineNames(step.sheet, 'rows', step.rows)
          : step.do === 'columnsIn'
            ? lineNames(step.sheet, 'columns', step.columns)
            : [],
    ),
  )
  const located = (sheet: SheetId, { fromRow, toRow, fromColumn, toColumn }: Area): boolean => {
    const on = book.sheet(sheet)
    return (
      arriving.has(sheet) ||
      (on !== undefined &&
        [fromRow, toRow].every((r) => on.rows.positionOf(r) !== undefined || arriving.has(`${sheet}/rows/${r}`)) &&
        [fromColumn, toColumn].every(
          (c) => on.columns.positionOf(c) !== undefined || arriving.has(`${sheet}/columns/${c}`),
        ))
    )
  }
  let policy = book.structure
  for (const step of steps) {
    if (step.do === 'structure') {
      if (policy?.managed === true)
        return { reason: 'not_allowed', message: 'The workbook structure is protected in Excel' }
      policy = step.to ?? undefined
    }
    const denied =
      step.do === 'sheetIn'
        ? whyStructure(policy, step.copied === true ? 'copy' : 'add')
        : step.do === 'sheetOut'
          ? whyStructure(policy, 'delete')
          : step.do === 'sheetMoved'
            ? whyStructure(policy, 'move')
            : step.do === 'self'
              ? ((step.from.name === step.to.name ? undefined : whyStructure(policy, 'rename')) ??
                (step.from.visibility === step.to.visibility ? undefined : whyStructure(policy, 'visibility')))
              : undefined
    if (denied !== undefined) return denied
    if (step.do === 'sheetIn') {
      if (sheets.has(step.sheet.id)) return there(`The sheet ${step.sheet.name} is there already`)
      if (book.sheets.some((s) => !leaving.has(s.id) && s.name.toLowerCase() === step.sheet.name.toLowerCase()))
        return there(`Another sheet is called ${step.sheet.name} now. Rename that one first`)
      sheets.add(step.sheet.id)
      coming.add(step.sheet.id)
      continue
    }
    if (!('sheet' in step) || step.do === 'went') continue
    if (!sheets.has(step.sheet)) return gone('That sheet is not there any more')
    const sheet = book.sheet(step.sheet)
    if (step.do === 'rangePolicies' && !same(sheet?.parts.rangePolicies ?? [], step.from))
      return { reason: 'not_allowed', message: 'The range rules have changed since then' }
    if (step.do === 'sheetOut') {
      if (book.sheets.filter((s) => s.id !== step.sheet && s.visibility === 'visible').length === 0)
        return gone('That is the last sheet that can be seen')
      sheets.delete(step.sheet)
      leaving.add(step.sheet)
      continue
    }
    if (
      step.do === 'self' &&
      step.from.name !== step.to.name &&
      book.sheets.some((s) => s.id !== step.sheet && s.name.toLowerCase() === step.to.name.toLowerCase())
    )
      return there(`Another sheet is called ${step.to.name} now`)
    if (sheet === undefined) continue
    if (step.do === 'rowsIn')
      for (const run of step.rows) {
        if (sheet.rows.positionOf(run.first) !== undefined) return there('Those rows are there already')
        if (sheet.rows.orderOf(run.first) === undefined && sheet.rows.orderOf(step.before) === undefined)
          return gone('The place of those rows is not there any more')
        for (let i = 0; i < run.count; i++) coming.add(`${step.sheet}/rows/${run.first + i}`)
      }
    if (step.do === 'columnsIn')
      for (const run of step.columns) {
        if (sheet.columns.positionOf(run.first) !== undefined) return there('Those columns are there already')
        if (sheet.columns.orderOf(run.first) === undefined && sheet.columns.orderOf(step.before) === undefined)
          return gone('The place of those columns is not there any more')
        for (let i = 0; i < run.count; i++) coming.add(`${step.sheet}/columns/${run.first + i}`)
      }
    if (step.do === 'rowsOut' && step.rows.some((run) => sheet.rows.positionOf(run.first) === undefined))
      return gone('Those rows are not there any more')
    if (step.do === 'columnsOut' && step.columns.some((run) => sheet.columns.positionOf(run.first) === undefined))
      return gone('Those columns are not there any more')
    if (areasBack(step).some((area) => !located(step.sheet, area)))
      return gone('Cells that this belongs to are not there any more')
    if (
      step.do === 'cells' &&
      step.cells.some(
        (c) =>
          (sheet.rows.positionOf(c.row) === undefined && !known(step.sheet, 'rows', c.row)) ||
          (sheet.columns.positionOf(c.column) === undefined && !known(step.sheet, 'columns', c.column)),
      )
    )
      return gone('A cell is not there any more')
  }
  return whyNotRestoreCells(book, stored)
}
