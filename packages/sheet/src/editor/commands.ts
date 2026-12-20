import type { IconName } from '@office/draw/editor'
import type { CellStyle } from '../model/style.ts'
import { wordsOfCell } from './cell-words.ts'
import { addressesOf, deleteHere, deleteLines, digits, fillFrom, freeze, groupLines, insertHere, insertLines, moveLines, quickTotals, refont, restyle, showLines, sortBy, sumHere, toggleFilter } from './command-edits.ts'
import { copyFrom, pasteHere } from './copying.ts'
import { regionAround } from './moves.ts'
import { clearCells, mergeCells, recalculate, setReferences } from './raw-edits.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, currentPick } from './states/choosing.ts'
import { fieldOf } from './states/sheet-editor.ts'

export interface Command { readonly says: string; readonly icon?: IconName; readonly keys?: readonly string[]; readonly on?: (style: CellStyle) => boolean; readonly looksOnly?: true; readonly needs?: string; readonly run: (view: SheetView) => void }
const wholeSheet = (view: SheetView): void => {
  const box = boxOfPick(currentPick(view.state.choice)), region = regionAround(view.ground, view.state.choice.active), inside = region.fromRow < region.toRow || region.fromColumn < region.toColumn, same = box.fromRow === region.fromRow && box.toRow === region.toRow && box.fromColumn === region.fromColumn && box.toColumn === region.toColumn
  if (inside && !same && currentPick(view.state.choice).whole === 'cells') { view.send({ kind: 'choose', with: { kind: 'replace', choice: { active: view.state.choice.active, picks: [{ from: { row: region.fromRow, column: region.fromColumn }, to: { row: region.toRow, column: region.toColumn }, whole: 'cells' }], current: 0 } } }); return }
  selectAll(view)
}
export const selectAll = (view: SheetView): void => { view.choose({ from: { row: 1, column: 1 }, to: { row: view.ground.rows, column: view.ground.columns }, whole: 'sheet' }, { reveal: false }) }
const beside = (view: SheetView, by: 1 | -1): void => { const seen = view.book.sheets.filter((s) => s.visibility === 'visible'), next = seen[seen.findIndex((s) => s.id === view.sheet.id) + by]; if (next !== undefined) view.showSheet(next.id) }
const stamp = (view: SheetView, what: 'day' | 'time'): void => {
  const now = new Date()
  view.typing.typeIn(what === 'day' ? new Intl.DateTimeFormat().format(now) : `${now.getHours()}:${String(now.getMinutes()).padStart(2, '0')}`, 'cell')
}
const total = (view: SheetView): void => {
  const edits = quickTotals(view)
  if (edits.length > 0) { view.edit(edits, 'Add totals'); return }
  const text = sumHere(view) ?? '=SUM()'
  view.typing.typeIn(text, 'cell', text.length - (text === '=SUM()' ? 1 : 0))
}
const above = (view: SheetView): void => {
  const { active } = view.state.choice
  if (active.row > 1) view.typing.typeIn(wordsOfCell(view.book, view.sheet, { row: active.row - 1, column: active.column }), 'cell')
}
const undoRedo = (view: SheetView, way: 'undo' | 'redo'): void => {
  const report = (): void => { view.say(way === 'undo' ? 'That could not be undone' : 'That could not be done again') }
  view.host[way]().catch(report)
}
export const commands = {
  undo: { says: 'Undo', icon: 'undo', keys: ['Mod+Z'], run: (v: SheetView) => { undoRedo(v, 'undo') } },
  redo: { says: 'Redo', icon: 'redo', keys: ['Mod+Y', 'Mod+Shift+Z'], run: (v: SheetView) => { undoRedo(v, 'redo') } },
  cut: { says: 'Cut', run: (v: SheetView) => { copyFrom(v, true) } },
  copy: { says: 'Copy', looksOnly: true, run: (v: SheetView) => { copyFrom(v, false) } },
  paste: { says: 'Paste', run: (v: SheetView) => { pasteHere(v, {}) } },
  pasteValues: { says: 'Paste values only', keys: ['Mod+Shift+V'], run: (v: SheetView) => { pasteHere(v, { what: 'values' }) } },
  pasteFormulas: { says: 'Paste formulas only', run: (v: SheetView) => { pasteHere(v, { what: 'formulas' }) } },
  pasteFormats: { says: 'Paste formats only', run: (v: SheetView) => { pasteHere(v, { what: 'formats' }) } },
  pasteTurned: { says: 'Paste with rows and columns swapped', run: (v: SheetView) => { pasteHere(v, { swap: true }) } },
  pasteSpecial: { says: 'Paste in another way', keys: ['Mod+Alt+V'], run: (v: SheetView) => { v.openDialog('pasteSpecial') } },
  bold: { says: 'Bold', icon: 'bold', keys: ['Mod+B'], on: (s: CellStyle) => s.font.bold, run: (v: SheetView) => { refont(v, { bold: !v.look.style.font.bold }, 'Bold') } },
  italic: { says: 'Italic', icon: 'italic', keys: ['Mod+I'], on: (s: CellStyle) => s.font.italic, run: (v: SheetView) => { refont(v, { italic: !v.look.style.font.italic }, 'Italic') } },
  underline: { says: 'Underline', icon: 'underline', keys: ['Mod+U'], on: (s: CellStyle) => s.font.underline !== 'none', run: (v: SheetView) => { refont(v, { underline: v.look.style.font.underline === 'none' ? 'single' : 'none' }, 'Underline') } },
  strike: { says: 'Strike through', icon: 'strike', keys: ['Mod+5'], on: (s: CellStyle) => s.font.strike, run: (v: SheetView) => { refont(v, { strike: !v.look.style.font.strike }, 'Strike through') } },
  left: { says: 'Align left', icon: 'alignLeft', on: (s: CellStyle) => s.alignment.across === 'left', run: (v: SheetView) => { restyle(v, { alignment: { across: v.look.style.alignment.across === 'left' ? 'general' : 'left' } }, 'Align left') } },
  centre: { says: 'Align centre', icon: 'alignCentre', on: (s: CellStyle) => s.alignment.across === 'center', run: (v: SheetView) => { restyle(v, { alignment: { across: v.look.style.alignment.across === 'center' ? 'general' : 'centre' } }, 'Align centre') } },
  right: { says: 'Align right', icon: 'alignRight', on: (s: CellStyle) => s.alignment.across === 'right', run: (v: SheetView) => { restyle(v, { alignment: { across: v.look.style.alignment.across === 'right' ? 'general' : 'right' } }, 'Align right') } },
  top: { says: 'Align to the top', icon: 'top', on: (s: CellStyle) => s.alignment.down === 'top', run: (v: SheetView) => { restyle(v, { alignment: { down: 'top' } }, 'Align to the top') } },
  middle: { says: 'Align to the middle', icon: 'middle', on: (s: CellStyle) => s.alignment.down === 'center', run: (v: SheetView) => { restyle(v, { alignment: { down: 'middle' } }, 'Align to the middle') } },
  bottom: { says: 'Align to the bottom', icon: 'bottom', on: (s: CellStyle) => s.alignment.down === 'bottom', run: (v: SheetView) => { restyle(v, { alignment: { down: 'bottom' } }, 'Align to the bottom') } },
  wrap: { says: 'Wrap text', icon: 'wrap', on: (s: CellStyle) => s.alignment.wrap, run: (v: SheetView) => { restyle(v, { alignment: { wrap: !v.look.style.alignment.wrap } }, 'Wrap text') } },
  indent: { says: 'More indent', icon: 'indent', run: (v: SheetView) => { restyle(v, { alignment: { indent: v.look.style.alignment.indent + 1 } }, 'More indent') } },
  outdent: { says: 'Less indent', icon: 'outdent', run: (v: SheetView) => { restyle(v, { alignment: { indent: Math.max(0, v.look.style.alignment.indent - 1) } }, 'Less indent') } },
  merge: { says: 'Merge cells', icon: 'merge', run: (v: SheetView) => { const merged = v.ground.mergeAt(v.state.choice.active) !== undefined; v.edit(addressesOf(v).map((range) => mergeCells(range, !merged)), merged ? 'Split cells' : 'Merge cells') } },
  percent: { says: 'Percent', icon: 'percent', keys: ['Ctrl+Shift+5'], run: (v: SheetView) => { restyle(v, { numberFormat: '0%' }, 'Percent') } },
  thousands: { says: 'Thousands', icon: 'thousands', keys: ['Ctrl+Shift+1'], run: (v: SheetView) => { restyle(v, { numberFormat: '#,##0.00' }, 'Thousands') } },
  currency: { says: 'Currency', keys: ['Ctrl+Shift+4'], run: (v: SheetView) => { restyle(v, { numberFormat: '"$"#,##0.00' }, 'Currency') } },
  general: { says: 'General', keys: ['Ctrl+Shift+`'], run: (v: SheetView) => { restyle(v, { numberFormat: 'General' }, 'General') } },
  dateFormat: { says: 'Date', keys: ['Ctrl+Shift+3'], run: (v: SheetView) => { restyle(v, { numberFormat: 'd mmm yyyy' }, 'Date') } },
  moreDigits: { says: 'Show more digits', icon: 'moreDigits', run: (v: SheetView) => { digits(v, 1) } },
  fewerDigits: { says: 'Show fewer digits', icon: 'fewerDigits', run: (v: SheetView) => { digits(v, -1) } },
  clear: { says: 'Clear what is in the cells', keys: ['Delete', 'Backspace'], run: (v: SheetView) => { v.edit(addressesOf(v).map((range) => clearCells(range, 'content')), 'Clear cells') } },
  clearFormats: { says: 'Clear formats', run: (v: SheetView) => { v.edit(addressesOf(v).map((range) => clearCells(range, 'formats')), 'Clear formats') } },
  clearAll: { says: 'Clear everything', run: (v: SheetView) => { v.edit(addressesOf(v).map((range) => clearCells(range, 'everything')), 'Clear everything') } },
  fillDown: { says: 'Fill down', keys: ['Mod+D'], run: (v: SheetView) => { fillFrom(v, 'down') } },
  fillRight: { says: 'Fill right', keys: ['Mod+R'], run: (v: SheetView) => { fillFrom(v, 'right') } },
  selectAll: { says: 'Select everything', keys: ['Mod+A'], looksOnly: true, run: wholeSheet },
  rowsUp: { says: 'Move rows up', run: (v: SheetView) => { moveLines(v, 'rows', -1) } },
  rowsDown: { says: 'Move rows down', run: (v: SheetView) => { moveLines(v, 'rows', 1) } },
  columnsLeft: { says: 'Move columns left', run: (v: SheetView) => { moveLines(v, 'columns', -1) } },
  columnsRight: { says: 'Move columns right', run: (v: SheetView) => { moveLines(v, 'columns', 1) } },
  insertRows: { says: 'Insert rows above', run: (v: SheetView) => { insertLines(v, 'rows') } },
  insertColumns: { says: 'Insert columns before', run: (v: SheetView) => { insertLines(v, 'columns') } },
  insertCellsDown: { says: 'Insert cells and move the others down', keys: ['Mod+Shift+='], run: (v: SheetView) => { insertHere(v, 'down') } },
  insertCellsRight: { says: 'Insert cells and move the others right', run: (v: SheetView) => { insertHere(v, 'right') } },
  deleteRows: { says: 'Delete rows', run: (v: SheetView) => { deleteLines(v, 'rows') } },
  deleteColumns: { says: 'Delete columns', run: (v: SheetView) => { deleteLines(v, 'columns') } },
  deleteCellsUp: { says: 'Delete cells and move the others up', keys: ['Mod+-'], run: (v: SheetView) => { deleteHere(v, 'up') } },
  deleteCellsLeft: { says: 'Delete cells and move the others left', run: (v: SheetView) => { deleteHere(v, 'left') } },
  hideRows: { says: 'Hide rows', keys: ['Mod+9'], run: (v: SheetView) => { showLines(v, 'rows', true) } },
  showRows: { says: 'Show hidden rows', keys: ['Ctrl+Shift+9'], run: (v: SheetView) => { showLines(v, 'rows', false) } },
  hideColumns: { says: 'Hide columns', keys: ['Mod+0'], run: (v: SheetView) => { showLines(v, 'columns', true) } },
  showColumns: { says: 'Show hidden columns', keys: ['Ctrl+Shift+0'], run: (v: SheetView) => { showLines(v, 'columns', false) } },
  groupRows: { says: 'Group rows', run: (v: SheetView) => { groupLines(v, 'rows', 1) } },
  groupColumns: { says: 'Group columns', run: (v: SheetView) => { groupLines(v, 'columns', 1) } },
  ungroupRows: { says: 'Ungroup rows', run: (v: SheetView) => { groupLines(v, 'rows', -1) } },
  ungroupColumns: { says: 'Ungroup columns', run: (v: SheetView) => { groupLines(v, 'columns', -1) } },
  size: { says: 'Set the size', run: (v: SheetView) => { v.openDialog('size') } },
  freezeHere: { says: 'Freeze above and left of this cell', icon: 'freeze', run: (v: SheetView) => { const { active } = v.state.choice; freeze(v, { rows: active.row - 1, columns: active.column - 1 }) } },
  freezeRow: { says: 'Freeze the first row', run: (v: SheetView) => { freeze(v, { rows: 1, columns: 0 }) } },
  freezeColumn: { says: 'Freeze the first column', run: (v: SheetView) => { freeze(v, { rows: 0, columns: 1 }) } },
  unfreeze: { says: 'Unfreeze', run: (v: SheetView) => { freeze(v, { rows: 0, columns: 0 }) } },
  sortUp: { says: 'Sort from small to large', needs: 'sort', icon: 'sort', run: (v: SheetView) => { sortBy(v, 'up') } },
  sortDown: { says: 'Sort from large to small', needs: 'sort', run: (v: SheetView) => { sortBy(v, 'down') } },
  duplicates: { says: 'Remove duplicates', needs: 'deleteRows', run: (v: SheetView) => { v.openDialog('duplicates') } },
  sparklines: { says: 'Sparklines', needs: 'setSparkline', run: (v: SheetView) => { v.openDialog('sparklines') } },
  personal: { says: 'Personal filters', looksOnly: true, run: (v: SheetView) => { v.openDialog('personal') } },
  splitText: { says: 'Split text into columns', needs: 'splitText', run: (v: SheetView) => { v.openDialog('splitText') } },
  sortMore: { says: 'Sort by several columns', needs: 'sort', run: (v: SheetView) => { v.openDialog('sort') } },
  filter: { says: 'Filter', needs: 'setFilter', icon: 'filter', keys: ['Mod+Shift+L'], run: toggleFilter },
  total: { says: 'Sum', icon: 'sum', keys: ['Alt+='], run: total },
  functions: { says: 'Functions', keys: ['Shift+F3'], run: (v: SheetView) => { v.openDialog('functions') } },
  today: { says: 'Today', keys: ['Mod+;'], run: (v: SheetView) => { stamp(v, 'day') } },
  now: { says: 'The time now', keys: ['Mod+Shift+;'], run: (v: SheetView) => { stamp(v, 'time') } },
  above: { says: 'Copy the cell above', keys: ['Ctrl+\''], run: above },
  edit: { says: 'Type in this cell', keys: ['F2'], run: (v: SheetView) => { if (fieldOf(v.state) === undefined) v.typing.typeIn(undefined, 'cell') } },
  find: { says: 'Find and replace', icon: 'search', keys: ['Mod+F', 'Ctrl+H'], looksOnly: true, run: (v: SheetView) => { v.openPanel('find') } },
  format: { says: 'Format cells', icon: 'settings', keys: ['Mod+1'], run: (v: SheetView) => { v.openPanel('format') } },
  rules: { says: 'Conditional formats', looksOnly: true, run: (v: SheetView) => { v.openPanel('rules') } },
  input: { says: 'Rules for typing', looksOnly: true, run: (v: SheetView) => { v.openPanel('input') } },
  names: { says: 'Names', keys: ['Mod+F3'], looksOnly: true, run: (v: SheetView) => { v.openPanel('names') } },
  comment: { says: 'Comment', icon: 'comment', keys: ['Mod+Shift+M', 'Shift+F2', 'Mod+Alt+M'], looksOnly: true, run: (v: SheetView) => { v.openPanel('comments') } },
  link: { says: 'Link', needs: 'setHyperlink', icon: 'link', keys: ['Mod+K'], run: (v: SheetView) => { v.openDialog('link') } },
  chart: { says: 'Chart', needs: 'addChart', icon: 'chart', run: (v: SheetView) => { v.openDialog('chart') } },
  table: { says: 'Table', needs: 'setTable', icon: 'table', keys: ['Ctrl+T'], run: (v: SheetView) => { v.openPanel('tables') } },
  fileLink: { says: 'Number from another file', needs: 'linkTo', run: (v: SheetView) => { v.openDialog('fileLink') } },
  source: { says: 'Source of this number', needs: 'citeSource', icon: 'source', run: (v: SheetView) => { v.openDialog('source') } },
  files: { says: 'Links and sources', looksOnly: true, run: (v: SheetView) => { v.openPanel('files') } },
  fixedArray: { says: 'Fixed array formula', needs: 'setArrayFormula', run: (v: SheetView) => { v.openDialog('fixedArray') } },
  sensitivity: { says: 'Sensitivity table', needs: 'setSensitivityTable', run: (v: SheetView) => { v.openDialog('sensitivity') } },
  calculation: { says: 'How this file calculates', needs: 'setCalculation', run: (v: SheetView) => { v.openDialog('calculation') } },
  structure: { says: 'Workbook structure', needs: 'protectWorkbook', run: (v: SheetView) => { v.openDialog('structure') } },
  protect: { says: 'Protect this sheet', needs: 'protectSheet', run: (v: SheetView) => { v.openDialog('protect') } },
  trace: { says: 'Trace this cell', icon: 'source', looksOnly: true, run: (v: SheetView) => { v.openPanel('trace') } },
  checks: { says: 'Check the sheet', icon: 'check', looksOnly: true, run: (v: SheetView) => { v.openPanel('checks') } },
  page: { says: 'Page setup', needs: 'setPageSetup', icon: 'pageBreak', run: (v: SheetView) => { v.openPanel('page') } },
  goalSeek: { says: 'Find an input for a result', needs: 'goalSeek', run: (v: SheetView) => { v.openDialog('goalSeek') } },
  recalculate: { says: 'Calculate again', needs: 'recalculate', keys: ['F9'], run: (v: SheetView) => { v.edit([recalculate()], 'Calculate again') } },
  fixReferences: { says: 'Fix the references with $', run: (v: SheetView) => { v.edit(addressesOf(v).map((range) => setReferences(range, 'all')), 'Fix references') } },
  freeReferences: { says: 'Let the references move', run: (v: SheetView) => { v.edit(addressesOf(v).map((range) => setReferences(range, 'none')), 'Let references move') } },
  nextSheet: { says: 'Next sheet', keys: ['Ctrl+PageDown', 'Alt+ArrowRight'], looksOnly: true, run: (v: SheetView) => { beside(v, 1) } },
  previousSheet: { says: 'Sheet before', keys: ['Ctrl+PageUp', 'Alt+ArrowLeft'], looksOnly: true, run: (v: SheetView) => { beside(v, -1) } },
  zoomIn: { says: 'Zoom in', keys: ['Mod+Alt+='], looksOnly: true, run: (v: SheetView) => { v.setZoom(v.zoom + 0.1) } },
  zoomOut: { says: 'Zoom out', keys: ['Mod+Alt+-'], looksOnly: true, run: (v: SheetView) => { v.setZoom(v.zoom - 0.1) } },
} as const
export type CommandName = keyof typeof commands
export const command = (name: CommandName): Command => commands[name]
export const isThere = (view: SheetView, name: CommandName): boolean => { const { needs } = command(name); return needs === undefined || view.can(needs) }
export const run = (view: SheetView, name: CommandName): void => { runCommand(view, command(name)) }
export function runCommand(view: SheetView, { run: go, looksOnly, needs, says }: Command): void {
  if (needs !== undefined && !view.can(needs)) { view.say(`${says}: this is not possible here yet`); return }
  if (looksOnly !== true && !view.canEdit) { view.say('You can look at this file, and not change it'); return }
  go(view)
}
