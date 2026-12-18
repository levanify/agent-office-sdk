import type { IconName } from '@office/draw/editor'
import { addressOfCells, tableSize } from './chosen-cells.ts'
import { cellBox, lines, lineUp, relevel, reparagraph, restyle, spread } from './command-edits.ts'
import { copyByMenu, pasteByMenu } from './copying.ts'
import type { DeckView } from './deck-view.ts'
import type { Look } from './look.ts'
import { arrangeShapes, copyShapes, deleteShapes, deleteSlides, duplicateSlide, groupShapes, mergeTableCells, setSlide, setTableCells, type Align } from './raw-edits.ts'

export type Needs = 'edit' | 'shapes' | 'two' | 'three' | 'group' | 'picture' | 'text' | 'cells' | 'slide' | 'nothing'
export interface Command { readonly says: string; readonly icon?: IconName; readonly keys?: readonly string[]; readonly on?: (look: Look) => boolean; readonly needs: Needs; readonly uses?: string; readonly run: (view: DeckView) => void }

function turn(view: DeckView, name: 'bold' | 'italic' | 'underline' | 'strike', says: string): void { const on = view.look.text?.[name] !== true; restyle(view, { [name]: on }, { [name]: on }, says) }
function raise(view: DeckView, to: 'super' | 'sub', says: string): void { const next = view.look.text?.raised === to ? 'none' : to; restyle(view, { raised: next === 'none' ? null : next }, { raised: next }, says) }
function align(view: DeckView, to: 'left' | 'centre' | 'right' | 'justified'): void { reparagraph(view, { align: to }, 'Align text') }
function size(view: DeckView, by: 1 | -1): void { const now = view.look.text?.size ?? 18, next = Math.max(1, Math.min(4000, now + by * (now < 12 ? 1 : now < 28 ? 2 : now < 48 ? 4 : 6))); restyle(view, { size: next }, { size: next }, 'Change the font size') }
function order(view: DeckView, to: 'front' | 'forward' | 'backward' | 'back', says: string): void { view.edit([arrangeShapes(view.addresses, { order: to })], says) }
function toEdge(view: DeckView, to: Align): void { lineUp(view, to) }
const hidden = (view: DeckView): boolean => view.entry !== undefined && view.deck.tree(view.entry.path)?.attributes['show'] === '0'
function bullets(view: DeckView, kind: 'sign' | 'numbers'): void {
  const now = view.look.text?.bullet, numbered = now !== undefined && /^[\w(]+[.)]$/.test(now), on = kind === 'sign' ? now !== undefined && !numbered : numbered
  reparagraph(view, on ? { bullet: 'none', indent: 0, hanging: 0 } : { bullet: kind === 'sign' ? { sign: '\u2022' } : { numbers: '1.' }, ...(now === undefined ? { indent: 18, hanging: 18 } : {}) }, kind === 'sign' ? 'Bullets' : 'Numbers')
}
export function deleteChosen(view: DeckView): void {
  const { writing, choice: { cells, shapes: [only] } } = view, box = cellBox(view)
  if (writing !== undefined) { writing.writer.eraseChosen(); return }
  if (cells !== undefined && only !== undefined && box !== undefined) {
    const content = Array.from({ length: box.toRow - box.fromRow + 1 }, () => Array.from({ length: box.toColumn - box.fromColumn + 1 }, () => ''))
    if (box.fromRow !== box.toRow || box.fromColumn !== box.toColumn || (view.look.text !== undefined)) { view.edit([setTableCells(view.addressOf(only), addressOfCells(box), { content })], 'Clear cells'); return }
  }
  view.edit([deleteShapes(view.addresses)], view.addresses.length > 1 ? 'Delete shapes' : 'Delete a shape')
}
const selectAll = (view: DeckView): void => { if (view.writing !== undefined) { view.writing.writer.chooseAll(); return } view.choose(view.page?.spots.filter((s) => s.groups.length === 0).map((s) => s.id) ?? []) }
const merge = (view: DeckView): void => {
  const box = cellBox(view), [id] = view.choice.shapes
  if (box === undefined || id === undefined) return
  const joined = box.fromRow !== box.toRow || box.fromColumn !== box.toColumn, whole = joined && view.chosen[0]?.drawn?.cells?.some((c) => c.row === box.fromRow && c.column === box.fromColumn && c.row + c.rows > box.toRow && c.column + c.columns > box.toColumn) === true
  view.edit([mergeTableCells(view.addressOf(id), addressOfCells(box), joined && !whole)], joined && !whole ? 'Merge cells' : 'Split cells')
}
const copySlides = (view: DeckView): void => {
  const { slides } = view.deck, chosen = slides.filter((s) => view.choice.slides.includes(s.id)), last = chosen.at(-1)
  if (last !== undefined) view.editNew([...chosen].reverse().map((s) => duplicateSlide(s.id, { after: last.id })), chosen.length > 1 ? 'Duplicate slides' : 'Duplicate a slide')
}
export const commands = {
  undo: { says: 'Undo', icon: 'undo', keys: ['Mod+Z'], needs: 'nothing', run: (view: DeckView) => { view.turnBack('undo') } },
  redo: { says: 'Redo', icon: 'redo', keys: ['Mod+Shift+Z', 'Mod+Y'], needs: 'nothing', run: (view: DeckView) => { view.turnBack('redo') } },
  cut: { says: 'Cut', needs: 'shapes', keys: ['Mod+X'], uses: 'copyShapes', run: (view: DeckView) => { copyByMenu(view, true) } },
  copy: { says: 'Copy', needs: 'nothing', keys: ['Mod+C'], run: (view: DeckView) => { copyByMenu(view, false) } },
  paste: { says: 'Paste', needs: 'edit', keys: ['Mod+V'], uses: 'copyShapes', run: (view: DeckView) => { pasteByMenu(view, false) } },
  pasteText: { says: 'Paste as plain text', needs: 'edit', keys: ['Mod+Shift+V'], run: (view: DeckView) => { pasteByMenu(view, true) } },
  duplicate: { says: 'Duplicate', icon: 'duplicate', keys: ['Mod+D'], needs: 'shapes', uses: 'copyShapes', run: (view: DeckView) => { view.editNew([copyShapes(view.addresses, view.choice.slide)], 'Duplicate') } },
  delete: { says: 'Delete', icon: 'bin', keys: ['Delete'], needs: 'shapes', uses: 'deleteShapes', run: (view: DeckView) => { deleteChosen(view) } },
  selectAll: { says: 'Select all', needs: 'nothing', keys: ['Mod+A'], run: (view: DeckView) => { selectAll(view) } },
  bold: { says: 'Bold', icon: 'bold', keys: ['Mod+B'], needs: 'text', on: (look: Look) => look.text?.bold === true, run: (view: DeckView) => { turn(view, 'bold', 'Bold') } },
  italic: { says: 'Italic', icon: 'italic', keys: ['Mod+I'], needs: 'text', on: (look: Look) => look.text?.italic === true, run: (view: DeckView) => { turn(view, 'italic', 'Italic') } },
  underline: { says: 'Underline', icon: 'underline', keys: ['Mod+U'], needs: 'text', on: (look: Look) => look.text?.underline === true, run: (view: DeckView) => { turn(view, 'underline', 'Underline') } },
  strike: { says: 'Strike through', icon: 'strike', needs: 'text', on: (look: Look) => look.text?.strike === true, run: (view: DeckView) => { turn(view, 'strike', 'Strike through') } },
  above: { says: 'Above the line', needs: 'text', on: (look: Look) => look.text?.raised === 'super', run: (view: DeckView) => { raise(view, 'super', 'Above the line') } },
  below: { says: 'Below the line', needs: 'text', on: (look: Look) => look.text?.raised === 'sub', run: (view: DeckView) => { raise(view, 'sub', 'Below the line') } },
  larger: { says: 'Larger text', keys: ['Mod+Shift+.'], needs: 'text', run: (view: DeckView) => { size(view, 1) } },
  smaller: { says: 'Smaller text', keys: ['Mod+Shift+,'], needs: 'text', run: (view: DeckView) => { size(view, -1) } },
  left: { says: 'Align left', icon: 'alignLeft', keys: ['Mod+L'], needs: 'text', on: (look: Look) => look.text?.align === 'left', run: (view: DeckView) => { align(view, 'left') } },
  centre: { says: 'Centre', icon: 'alignCentre', keys: ['Mod+E'], needs: 'text', on: (look: Look) => look.text?.align === 'center', run: (view: DeckView) => { align(view, 'centre') } },
  right: { says: 'Align right', icon: 'alignRight', keys: ['Mod+R'], needs: 'text', on: (look: Look) => look.text?.align === 'right', run: (view: DeckView) => { align(view, 'right') } },
  justify: { says: 'Justify', icon: 'justify', keys: ['Mod+J'], needs: 'text', on: (look: Look) => look.text?.align === 'justify', run: (view: DeckView) => { align(view, 'justified') } },
  bullets: { says: 'Bullets', icon: 'bullets', needs: 'text', on: (look: Look) => look.text?.bullet !== undefined && !/^[\w(]+[.)]$/.test(look.text.bullet), run: (view: DeckView) => { bullets(view, 'sign') } },
  numbers: { says: 'Numbers', icon: 'numbers', needs: 'text', on: (look: Look) => look.text?.bullet !== undefined && /^[\w(]+[.)]$/.test(look.text.bullet), run: (view: DeckView) => { bullets(view, 'numbers') } },
  indent: { says: 'Indent', icon: 'indent', needs: 'text', run: (view: DeckView) => { relevel(view, 1) } },
  outdent: { says: 'Less indent', icon: 'outdent', needs: 'text', run: (view: DeckView) => { relevel(view, -1) } },
  front: { says: 'Bring to the front', icon: 'front', keys: ['Mod+Shift+]'], needs: 'shapes', run: (view: DeckView) => { order(view, 'front', 'Bring to the front') } },
  forward: { says: 'Bring forward', keys: ['Mod+]'], needs: 'shapes', run: (view: DeckView) => { order(view, 'forward', 'Bring forward') } },
  backward: { says: 'Send backward', keys: ['Mod+['], needs: 'shapes', run: (view: DeckView) => { order(view, 'backward', 'Send backward') } },
  back: { says: 'Send to the back', icon: 'back', keys: ['Mod+Shift+['], needs: 'shapes', run: (view: DeckView) => { order(view, 'back', 'Send to the back') } },
  group: { says: 'Group', icon: 'group', keys: ['Mod+G'], needs: 'two', run: (view: DeckView) => { view.editNew([groupShapes(view.addresses, true)], 'Group') } },
  ungroup: { says: 'Ungroup', keys: ['Mod+Shift+G'], needs: 'group', run: (view: DeckView) => { const inside = view.page?.spots.filter((s) => view.choice.shapes.includes(s.groups.at(-1) ?? '')).map((s) => s.id) ?? []; if (view.edit([groupShapes(view.addresses, false)], 'Ungroup')) view.choose(inside) } },
  edgeLeft: { says: 'Line up left sides', icon: 'alignLeft', needs: 'shapes', run: (view: DeckView) => { toEdge(view, 'left') } },
  edgeCentre: { says: 'Line up middles across', icon: 'alignCentre', needs: 'shapes', run: (view: DeckView) => { toEdge(view, 'centre') } },
  edgeRight: { says: 'Line up right sides', icon: 'alignRight', needs: 'shapes', run: (view: DeckView) => { toEdge(view, 'right') } },
  edgeTop: { says: 'Line up tops', icon: 'top', needs: 'shapes', run: (view: DeckView) => { toEdge(view, 'top') } },
  edgeMiddle: { says: 'Line up middles down', icon: 'middle', needs: 'shapes', run: (view: DeckView) => { toEdge(view, 'middle') } },
  edgeBottom: { says: 'Line up bottoms', icon: 'bottom', needs: 'shapes', run: (view: DeckView) => { toEdge(view, 'bottom') } },
  spreadAcross: { says: 'Spread evenly across', needs: 'shapes', run: (view: DeckView) => { spread(view, 'across') } },
  spreadDown: { says: 'Spread evenly down', needs: 'shapes', run: (view: DeckView) => { spread(view, 'down') } },
  crop: { says: 'Crop', needs: 'picture', run: (view: DeckView) => { const [shape] = view.choice.shapes; if (shape !== undefined) view.send({ kind: 'crop', shape }) } },
  rowAbove: { says: 'Insert rows above', needs: 'cells', run: (view: DeckView) => { lines(view, 'rows', 'before') } },
  rowBelow: { says: 'Insert rows below', needs: 'cells', run: (view: DeckView) => { lines(view, 'rows', 'after') } },
  columnLeft: { says: 'Insert columns left', needs: 'cells', run: (view: DeckView) => { lines(view, 'columns', 'before') } },
  columnRight: { says: 'Insert columns right', needs: 'cells', run: (view: DeckView) => { lines(view, 'columns', 'after') } },
  deleteRows: { says: 'Delete rows', needs: 'cells', run: (view: DeckView) => { lines(view, 'rows', 'delete') } },
  deleteColumns: { says: 'Delete columns', needs: 'cells', run: (view: DeckView) => { lines(view, 'columns', 'delete') } },
  merge: { says: 'Merge or split cells', icon: 'merge', needs: 'cells', run: (view: DeckView) => { merge(view) } },
  chooseTable: { says: 'Choose the whole table', needs: 'cells', run: (view: DeckView) => { const [id] = view.choice.shapes; if (id !== undefined && tableSize(view.elementOf(id)).rows > 0) view.choose([id]) } },
  textBox: { says: 'Text box', icon: 'textBox', needs: 'slide', run: (view: DeckView) => { view.send({ kind: 'place', what: 'text' }) } },
  picture: { says: 'Picture', icon: 'picture', needs: 'slide', run: (view: DeckView) => { view.openDialog('picture') } },
  table: { says: 'Table', icon: 'table', needs: 'slide', run: (view: DeckView) => { view.openDialog('table') } },
  chart: { says: 'Chart', icon: 'chart', needs: 'slide', run: (view: DeckView) => { view.openDialog('chart') } },
  newSlide: { says: 'New slide', icon: 'plus', keys: ['Mod+M'], needs: 'edit', uses: 'addSlide', run: (view: DeckView) => { view.addSlide() } },
  copySlide: { says: 'Duplicate', icon: 'duplicate', needs: 'slide', uses: 'duplicateSlide', run: (view: DeckView) => { copySlides(view) } },
  deleteSlide: { says: 'Delete', icon: 'bin', needs: 'slide', uses: 'deleteSlides', run: (view: DeckView) => { view.edit([deleteSlides(view.choice.slides)], view.choice.slides.length > 1 ? 'Delete slides' : 'Delete a slide') } },
  hideSlide: { says: 'Leave out when presenting', needs: 'slide', run: (view: DeckView) => { const to = !hidden(view); view.edit(view.choice.slides.map((s) => setSlide(s, { hidden: to })), to ? 'Leave a slide out' : 'Show a slide again') } },
  section: { says: 'Begin a section here', needs: 'slide', run: (view: DeckView) => { view.openDialog('section') } },
  comment: { says: 'Comment', icon: 'comment', keys: ['Mod+Alt+M'], needs: 'nothing', run: (view: DeckView) => { if (view.panel !== 'comments') view.openPanel('comments') } },
  webLink: { says: 'Web link', icon: 'link', keys: ['Mod+K'], needs: 'shapes', run: (view: DeckView) => { view.openDialog('webLink') } },
  fileLink: { says: 'Link to a spreadsheet', icon: 'sheet', needs: 'edit', uses: 'linkTo', run: (view: DeckView) => { view.openDialog('fileLink') } },
  source: { says: 'Source of this', icon: 'source', needs: 'shapes', uses: 'citeSource', run: (view: DeckView) => { view.openDialog('source') } },
  links: { says: 'Links', icon: 'link', needs: 'nothing', run: (view: DeckView) => { view.openPanel('links') } },
  sources: { says: 'Sources', icon: 'source', needs: 'nothing', run: (view: DeckView) => { view.openPanel('sources') } },
  checks: { says: 'Check the deck', icon: 'check', needs: 'nothing', run: (view: DeckView) => { view.openPanel('checks') } },
  find: { says: 'Find and replace', icon: 'search', keys: ['Mod+F'], needs: 'nothing', run: (view: DeckView) => { if (view.panel !== 'find') view.openPanel('find') } },
  format: { says: 'Format', icon: 'settings', keys: ['Mod+1'], needs: 'nothing', run: (view: DeckView) => { view.openPanel('format') } },
  slide: { says: 'Slide settings', needs: 'nothing', run: (view: DeckView) => { view.choose([]); if (view.panel !== 'format') view.openPanel('format') } },
  present: { says: 'Present', icon: 'play', keys: ['Mod+Enter'], needs: 'nothing', run: (view: DeckView) => { view.present(view.choice.slide) } },
  presentFirst: { says: 'Present from the first slide', icon: 'play', needs: 'nothing', run: (view: DeckView) => { view.present(view.deck.slides.find((s) => view.deck.tree(s.path)?.attributes['show'] !== '0')?.id) } },
  zoomIn: { says: 'Zoom in', keys: ['Mod+='], needs: 'nothing', run: (view: DeckView) => { view.setZoom(view.zoom * 1.2) } },
  zoomOut: { says: 'Zoom out', keys: ['Mod+-'], needs: 'nothing', run: (view: DeckView) => { view.setZoom(view.zoom / 1.2) } },
  zoomFit: { says: 'Fit the slide', keys: ['Mod+0'], needs: 'nothing', run: (view: DeckView) => { view.setZoom('fit') } },
} as const
export type CommandName = keyof typeof commands
export const command = (name: CommandName): Command => commands[name]

export function mayRun(look: Look, { needs }: Command): boolean {
  const { canEdit, shapes, cells } = look
  switch (needs) {
    case 'nothing': return true
    case 'edit': return canEdit
    case 'slide': return canEdit && look.slides > 0
    case 'shapes': return canEdit && shapes.length > 0
    case 'two': return canEdit && shapes.length > 1
    case 'three': return canEdit && shapes.length > 2
    case 'group': return canEdit && shapes.some((s) => s.kind === 'group')
    case 'picture': return canEdit && shapes.length === 1 && shapes[0]?.kind === 'picture'
    case 'text': return canEdit && (look.writing || look.text !== undefined)
    case 'cells': return canEdit && cells !== undefined
  }
}
export const isThere = (view: DeckView, name: CommandName): boolean => { const { uses } = command(name); return uses === undefined || view.can(uses) }
export function runCommand(view: DeckView, command: Command): void { if (mayRun(view.look, command)) { view.writing?.writer.settle(); command.run(view) } }
export const run = (view: DeckView, name: CommandName): void => { runCommand(view, command(name)) }
