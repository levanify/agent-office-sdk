import { inheritedStyle } from '../model/inherited-style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Step, Steps } from './step.ts'
import { same } from './same.ts'
import { whyProtected, whyGuarded, type WhyNot } from './writing.ts'

type Denied = WhyNot<'not_allowed'>
type Cells = Extract<Step, { readonly do: 'cells' }>

function restoreCells(
  book: WorkbookReader,
  sheet: SheetReader,
  step: Cells,
  origin: Steps['origin'],
): Denied | undefined {
  for (const { row, column, content, style, absent } of step.cells) {
    const inherited = inheritedStyle(sheet, row, column)
    const current = book.style(sheet.cell(row, column)?.style ?? inherited)
    if ((content !== undefined || absent === 'content' || absent === 'both') && current.locked)
      return whyGuarded(sheet, 'restoring locked cells')
    if (style === undefined && absent !== 'style' && absent !== 'both') continue
    const next = style === undefined ? book.style(inherited) : step.styles[style]
    if (next === undefined || next.locked !== current.locked || next.hidden !== current.hidden)
      return whyGuarded(sheet, 'restoring cell protection flags')
    if (!same(current, next)) {
      const blocked =
        origin === 'setHyperlink'
          ? whyProtected(sheet, 'insertHyperlinks', 'restoring hyperlink appearance')
          : whyProtected(sheet, 'formatCells', 'restoring cell formats')
      if (blocked !== undefined) return blocked
    }
  }
  return undefined
}
function restoreParts(
  book: WorkbookReader,
  sheet: SheetReader,
  step: Step,
  origin: Steps['origin'],
): Denied | undefined {
  switch (step.do) {
    case 'cells':
      return restoreCells(book, sheet, step, origin)
    case 'formatRules':
      return whyProtected(sheet, 'formatCells', 'restoring formatting rules')
    case 'notes':
      return whyProtected(sheet, 'objects', 'restoring notes')
    case 'links':
      return whyProtected(sheet, 'insertHyperlinks', 'restoring links')
    case 'merges':
      return whyGuarded(sheet, 'restoring merged cells')
    case 'inputRules':
      return whyGuarded(sheet, 'restoring input rules')
    case 'rowsIn':
    case 'rowsOut':
    case 'columnsIn':
    case 'columnsOut':
    case 'sheetIn':
    case 'sheetOut':
    case 'self':
    case 'went':
    case 'calculation':
    case 'citedLinks':
    case 'columnSizes':
    case 'rowSizes':
    case 'comments':
    case 'drawings':
    case 'filter':
    case 'picture':
    case 'kept':
    case 'names':
    case 'outside':
    case 'page':
    case 'pivots':
    case 'protection':
    case 'rangePolicies':
    case 'results':
    case 'scenarios':
    case 'sheetMoved':
    case 'sources':
    case 'sparklines':
    case 'standard':
    case 'structure':
    case 'tables':
    case 'title':
    case 'view':
      return undefined
  }
}

export function whyNotRestoreCells(book: WorkbookReader, { steps, origin }: Steps): Denied | undefined {
  const transitions = new Set(steps.flatMap((step) => (step.do === 'protection' ? [step.sheet] : [])))
  for (const step of steps)
    if (step.do === 'protection' && !same(book.sheet(step.sheet)?.parts.protection, step.from))
      return { reason: 'not_allowed', message: 'The sheet protection has changed since then' }
  const structural = steps.some(
    (step) =>
      step.do === 'rowsIn' ||
      step.do === 'rowsOut' ||
      step.do === 'columnsIn' ||
      step.do === 'columnsOut' ||
      step.do === 'sheetIn' ||
      step.do === 'sheetOut' ||
      step.do === 'self' ||
      step.do === 'went',
  )
  if (structural) return undefined
  for (const step of steps) {
    if (!('sheet' in step) || step.do === 'sheetIn' || transitions.has(step.sheet)) continue
    const sheet = book.sheet(step.sheet)
    if (sheet === undefined || sheet.parts.protection === null) continue
    const denied = restoreParts(book, sheet, step, origin)
    if (denied !== undefined) return denied
  }
  return undefined
}
