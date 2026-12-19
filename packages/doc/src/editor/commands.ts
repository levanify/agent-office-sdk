import type { IconName } from '@office/draw/editor'
import { breakHere, capitals, copyByMenu, deleteChosen, lines, makeList, merge, moveParagraphs, numberFrom, pasteByMenu, plain, raise, size, turn } from './command-edits.ts'
import type { DocView, PanelName } from './doc-view.ts'
import type { Look } from './look.ts'
import { editAndChooseChart } from './new-drawing.ts'
import { copyChart, deleteBlocks, setParagraphStyle, updateContents } from './raw-edits.ts'

export type Needs = 'nothing' | 'edit' | 'say' | 'chosen' | 'table' | 'cells' | 'picture' | 'chart' | 'body' | 'text' | 'list'
export interface Command { readonly says: string; readonly icon?: IconName; readonly keys?: readonly string[]; readonly on?: (look: Look) => boolean; readonly needs: Needs; readonly uses?: string; readonly run: (view: DocView) => void }

const align = (view: DocView, to: 'left' | 'centre' | 'right' | 'justified'): void => { view.restyleParagraphs({ align: to }, 'Align text') }
const style = (view: DocView, named: string): void => { view.edit([setParagraphStyle(view.chosenParagraphs, { named })], `Style ${named}`) }
const open = (view: DocView, panel: PanelName): void => { if (view.panel !== panel) view.openPanel(panel) }
export const commands = {
  undo: { says: 'Undo', icon: 'undo', keys: ['Mod+Z'], needs: 'nothing', run: (view: DocView) => { view.turnBack('undo') } },
  redo: { says: 'Redo', icon: 'redo', keys: ['Mod+Shift+Z', 'Mod+Y'], needs: 'nothing', run: (view: DocView) => { view.turnBack('redo') } },
  cut: { says: 'Cut', needs: 'chosen', keys: ['Mod+X'], run: (view: DocView) => { copyByMenu(view, true) } },
  copy: { says: 'Copy', needs: 'nothing', keys: ['Mod+C'], run: (view: DocView) => { copyByMenu(view, false) } },
  paste: { says: 'Paste', needs: 'edit', keys: ['Mod+V'], run: (view: DocView) => { pasteByMenu(view, false) } },
  pasteText: { says: 'Paste as plain text', needs: 'edit', keys: ['Mod+Shift+V'], run: (view: DocView) => { pasteByMenu(view, true) } },
  selectAll: { says: 'Select all', needs: 'nothing', keys: ['Mod+A'], run: (view: DocView) => { view.writing.writer.chooseAll() } },
  delete: { says: 'Delete', icon: 'bin', needs: 'edit', run: (view: DocView) => { deleteChosen(view) } },
  bold: { says: 'Bold', icon: 'bold', keys: ['Mod+B'], needs: 'text', on: (look: Look) => look.text.bold, run: (view: DocView) => { turn(view, 'bold', 'Bold') } },
  italic: { says: 'Italic', icon: 'italic', keys: ['Mod+I'], needs: 'text', on: (look: Look) => look.text.italic, run: (view: DocView) => { turn(view, 'italic', 'Italic') } },
  underline: { says: 'Underline', icon: 'underline', keys: ['Mod+U'], needs: 'text', on: (look: Look) => look.text.underline, run: (view: DocView) => { turn(view, 'underline', 'Underline') } },
  strike: { says: 'Strike through', icon: 'strike', keys: ['Mod+Shift+X'], needs: 'text', on: (look: Look) => look.text.strike, run: (view: DocView) => { turn(view, 'strike', 'Strike through') } },
  raised: { says: 'Raised, as in x\u00B2', keys: ['Mod+.'], needs: 'text', on: (look: Look) => look.text.raised === 'super', run: (view: DocView) => { raise(view, 'super', 'Raised text') } },
  lowered: { says: 'Lowered, as in H\u2082O', keys: ['Mod+,'], needs: 'text', on: (look: Look) => look.text.raised === 'sub', run: (view: DocView) => { raise(view, 'sub', 'Lowered text') } },
  allCapitals: { says: 'All capitals', needs: 'text', on: (look: Look) => look.text.capitals === 'all', run: (view: DocView) => { capitals(view, 'all', 'All capitals') } },
  smallCapitals: { says: 'Small capitals', needs: 'text', on: (look: Look) => look.text.capitals === 'small', run: (view: DocView) => { capitals(view, 'small', 'Small capitals') } },
  larger: { says: 'Larger text', keys: ['Mod+Shift+.'], needs: 'text', run: (view: DocView) => { size(view, 1) } },
  smaller: { says: 'Smaller text', keys: ['Mod+Shift+,'], needs: 'text', run: (view: DocView) => { size(view, -1) } },
  plain: { says: 'Clear the look', keys: ['Mod+\\'], needs: 'text', run: (view: DocView) => { plain(view) } },
  left: { says: 'Align left', icon: 'alignLeft', keys: ['Mod+L'], needs: 'text', on: (look: Look) => look.paragraph.align === 'left', run: (view: DocView) => { align(view, 'left') } },
  centre: { says: 'Centre', icon: 'alignCentre', keys: ['Mod+E'], needs: 'text', on: (look: Look) => look.paragraph.align === 'centre', run: (view: DocView) => { align(view, 'centre') } },
  right: { says: 'Align right', icon: 'alignRight', keys: ['Mod+R'], needs: 'text', on: (look: Look) => look.paragraph.align === 'right', run: (view: DocView) => { align(view, 'right') } },
  justify: { says: 'Justify', icon: 'justify', keys: ['Mod+J'], needs: 'text', on: (look: Look) => look.paragraph.align === 'justified', run: (view: DocView) => { align(view, 'justified') } },
  bullets: { says: 'Bullets', icon: 'bullets', keys: ['Mod+Shift+8'], needs: 'text', on: (look: Look) => look.paragraph.list === 'bullet', run: (view: DocView) => { makeList(view, 'bullet', 'bullet', true) } },
  numbers: { says: 'Numbers', icon: 'numbers', keys: ['Mod+Shift+7'], needs: 'text', on: (look: Look) => look.paragraph.list === 'numbers', run: (view: DocView) => { makeList(view, { numbers: '1.' }, 'numbers', true) } },
  restart: { says: 'Begin at 1 again', needs: 'list', run: (view: DocView) => { numberFrom(view, 'again') } },
  continue: { says: 'Go on with the numbers above', needs: 'list', run: (view: DocView) => { numberFrom(view, 'on') } },
  indent: { says: 'More indent', icon: 'indent', keys: ['Mod+]'], needs: 'text', run: (view: DocView) => { view.level(1) } },
  outdent: { says: 'Less indent', icon: 'outdent', keys: ['Mod+['], needs: 'text', run: (view: DocView) => { view.level(-1) } },
  normal: { says: 'Plain text', keys: ['Mod+Alt+0'], needs: 'text', on: (look: Look) => look.paragraph.heading === undefined && !look.chosen, run: (view: DocView) => { style(view, 'Normal') } },
  heading1: { says: 'Heading 1', keys: ['Mod+Alt+1'], needs: 'text', on: (look: Look) => look.paragraph.heading === 1, run: (view: DocView) => { style(view, 'Heading 1') } },
  heading2: { says: 'Heading 2', keys: ['Mod+Alt+2'], needs: 'text', on: (look: Look) => look.paragraph.heading === 2, run: (view: DocView) => { style(view, 'Heading 2') } },
  heading3: { says: 'Heading 3', keys: ['Mod+Alt+3'], needs: 'text', on: (look: Look) => look.paragraph.heading === 3, run: (view: DocView) => { style(view, 'Heading 3') } },
  moveUp: { says: 'Move up', keys: ['Alt+Shift+ArrowUp'], needs: 'text', run: (view: DocView) => { moveParagraphs(view, -1) } },
  moveDown: { says: 'Move down', keys: ['Alt+Shift+ArrowDown'], needs: 'text', run: (view: DocView) => { moveParagraphs(view, 1) } },
  pageBreak: { says: 'Page break', icon: 'pageBreak', keys: ['Mod+Enter'], needs: 'body', run: (view: DocView) => { breakHere(view, 'page') } },
  columnBreak: { says: 'Column break', keys: ['Mod+Shift+Enter'], needs: 'body', run: (view: DocView) => { breakHere(view, 'column') } },
  sectionBreak: { says: 'Section break', needs: 'body', run: (view: DocView) => { view.openDialog('section') } },
  table: { says: 'Table', icon: 'table', needs: 'edit', run: (view: DocView) => { view.openDialog('table') } },
  picture: { says: 'Picture', icon: 'picture', needs: 'edit', run: (view: DocView) => { view.openDialog('picture') } },
  chart: { says: 'Chart', icon: 'chart', needs: 'edit', uses: 'addChart', run: (view: DocView) => { view.openDialog('chart') } },
  copyChart: { says: 'Duplicate the chart', icon: 'duplicate', needs: 'chart', uses: 'copyChart', run: (view: DocView) => { const { picture } = view.state; if (picture !== undefined) editAndChooseChart(view, copyChart(picture, { after: picture.split('/')[0] ?? picture }), 'Copy a chart') } },
  footnote: { says: 'Footnote', keys: ['Mod+Alt+F'], needs: 'body', run: (view: DocView) => { view.openDialog('footnote') } },
  publication: { says: 'Publication citation', needs: 'edit', run: (view: DocView) => { view.openDialog('publication') } },
  reference: { says: 'Reference', needs: 'edit', run: (view: DocView) => { view.openDialog('reference') } },
  caption: { says: 'Caption', needs: 'edit', run: (view: DocView) => { view.openDialog('caption') } },
  contents: { says: 'Table of contents', needs: 'body', run: (view: DocView) => { view.openDialog('contents') } },
  updateContents: { says: 'Update the table of contents', needs: 'edit', run: (view: DocView) => { view.edit([updateContents()], 'Update the table of contents') } },
  special: { says: 'Special sign', needs: 'edit', run: (view: DocView) => { view.openDialog('special') } },
  webLink: { says: 'Link', icon: 'link', keys: ['Mod+K'], needs: 'edit', run: (view: DocView) => { view.openDialog('link') } },
  fileLink: { says: 'Number from a spreadsheet', icon: 'sheet', needs: 'edit', uses: 'linkTo', run: (view: DocView) => { view.openDialog('numberLink') } },
  source: { says: 'Source of this', icon: 'source', needs: 'edit', uses: 'citeSource', run: (view: DocView) => { view.openDialog('source') } },
  comment: { says: 'Comment', icon: 'comment', keys: ['Mod+Alt+M'], needs: 'nothing', run: (view: DocView) => { open(view, 'comments') } },
  outline: { says: 'Outline', icon: 'menu', needs: 'nothing', run: (view: DocView) => { view.openPanel('outline') } },
  links: { says: 'Linked numbers', icon: 'link', needs: 'nothing', run: (view: DocView) => { view.openPanel('links') } },
  sources: { says: 'Sources', icon: 'source', needs: 'nothing', run: (view: DocView) => { view.openPanel('sources') } },
  changes: { says: 'Tracked changes', icon: 'history', needs: 'nothing', run: (view: DocView) => { view.openPanel('changes') } },
  checks: { says: 'Check the document', icon: 'check', needs: 'nothing', run: (view: DocView) => { view.openPanel('checks') } },
  notes: { says: 'Footnotes', needs: 'nothing', run: (view: DocView) => { view.openPanel('notes') } },
  find: { says: 'Find and replace', icon: 'search', keys: ['Mod+F'], needs: 'nothing', run: (view: DocView) => { open(view, 'find') } },
  styles: { says: 'Styles', needs: 'nothing', run: (view: DocView) => { view.openPanel('styles') } },
  paragraph: { says: 'Paragraph', icon: 'settings', needs: 'nothing', run: (view: DocView) => { view.openPanel('paragraph') } },
  page: { says: 'Page and sections', needs: 'nothing', run: (view: DocView) => { view.openPanel('page') } },
  edges: { says: 'Header, footer and page numbers', needs: 'nothing', run: (view: DocView) => { view.openPanel('edges') } },
  tableLook: { says: 'Table', icon: 'table', needs: 'table', run: (view: DocView) => { view.openPanel('table') } },
  pictureLook: { says: 'Picture', icon: 'picture', needs: 'picture', run: (view: DocView) => { view.openPanel('picture') } },
  rowAbove: { says: 'Insert rows above', needs: 'cells', run: (view: DocView) => { lines(view, 'rows', 'before') } },
  rowBelow: { says: 'Insert rows below', needs: 'cells', run: (view: DocView) => { lines(view, 'rows', 'after') } },
  columnLeft: { says: 'Insert columns left', needs: 'cells', run: (view: DocView) => { lines(view, 'columns', 'before') } },
  columnRight: { says: 'Insert columns right', needs: 'cells', run: (view: DocView) => { lines(view, 'columns', 'after') } },
  deleteRows: { says: 'Delete rows', needs: 'cells', run: (view: DocView) => { lines(view, 'rows', 'delete') } },
  deleteColumns: { says: 'Delete columns', needs: 'cells', run: (view: DocView) => { lines(view, 'columns', 'delete') } },
  deleteTable: { says: 'Delete the table', icon: 'bin', needs: 'cells', run: (view: DocView) => { const { table } = view.look; if (table !== undefined) view.edit([deleteBlocks([table.table])], 'Delete a table') } },
  merge: { says: 'Merge or split cells', icon: 'merge', needs: 'cells', run: (view: DocView) => { merge(view) } },
  zoomIn: { says: 'Zoom in', keys: ['Mod+='], needs: 'nothing', run: (view: DocView) => { view.setZoom(view.zoom * 1.2) } },
  zoomOut: { says: 'Zoom out', keys: ['Mod+-'], needs: 'nothing', run: (view: DocView) => { view.setZoom(view.zoom / 1.2) } },
  zoomWhole: { says: '100%', keys: ['Mod+0'], needs: 'nothing', run: (view: DocView) => { view.setZoom(1) } },
} as const
export type CommandName = keyof typeof commands
export const command = (name: CommandName): Command => commands[name]

export function mayRun({ canEdit, canSay, chosen, table, picture, chart, where, paragraph }: Look, { needs }: Command): boolean {
  switch (needs) {
    case 'nothing': return true
    case 'say': return canSay
    case 'edit': case 'text': return canEdit
    case 'chosen': return canEdit && chosen
    case 'table': return table !== undefined
    case 'cells': return canEdit && table !== undefined
    case 'picture': return picture !== undefined
    case 'chart': return canEdit && chart
    case 'body': return canEdit && where === 'body' && table === undefined
    case 'list': return canEdit && paragraph.list !== undefined
  }
}
export const isThere = (view: DocView, name: CommandName): boolean => { const { uses } = command(name); return uses === undefined || view.can(uses) }
export function runCommand(view: DocView, one: Command): void {
  if (!mayRun(view.look, one)) { if (one.needs !== 'nothing' && !view.canEdit) view.say('You can look at this file, and not change it'); return }
  view.writing.writer.settle()
  one.run(view)
}
export const run = (view: DocView, name: CommandName): void => { runCommand(view, command(name)) }
