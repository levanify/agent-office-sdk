import { skippedSlide } from '../model/slide-visibility.ts'
import { tableSize } from './chosen-cells.ts'
import { lines, relevel, spread } from './command-edits.ts'
import { copyByMenu, pasteByMenu } from './copying.ts'
import type { DeckView } from './deck-view.ts'
import { copyShapes, deleteSlides, groupShapes, setSlide } from './raw-edits.ts'
import {
  size,
  order,
  toEdge,
  hidden,
  deleteChosen,
  selectAll,
  merge,
  copySlides,
  isBold,
  setBold,
  isItalic,
  setItalic,
  isUnderline,
  setUnderline,
  isStrike,
  setStrike,
  isAbove,
  setAbove,
  isBelow,
  setBelow,
  isLeft,
  setLeft,
  isCentre,
  setCentre,
  isRight,
  setRight,
  isJustify,
  setJustify,
  isBullets,
  setBullets,
  isNumbers,
  setNumbers,
} from './command-handlers.ts'
export { deleteChosen } from './command-handlers.ts'
import { mayRun, type Command } from './command-scope.ts'
export { mayRun, type Command, type Needs } from './command-scope.ts'
export const commands = {
  undo: {
    says: 'Undo',
    icon: 'undo',
    keys: ['Mod+Z'],
    needs: 'nothing',
    run: (view: DeckView) => view.turnBack('undo'),
  },
  redo: {
    says: 'Redo',
    icon: 'redo',
    keys: ['Mod+Shift+Z', 'Mod+Y'],
    needs: 'nothing',
    run: (view: DeckView) => view.turnBack('redo'),
  },
  cut: {
    says: 'Cut',
    needs: 'shapes',
    keys: ['Mod+X'],
    uses: 'copyShapes',
    run: (view: DeckView) => copyByMenu(view, true),
  },
  copy: { says: 'Copy', needs: 'nothing', keys: ['Mod+C'], run: (view: DeckView) => copyByMenu(view, false) },
  paste: {
    says: 'Paste',
    needs: 'edit',
    keys: ['Mod+V'],
    uses: 'copyShapes',
    run: (view: DeckView) => pasteByMenu(view, false),
  },
  pasteText: {
    says: 'Paste as plain text',
    needs: 'edit',
    keys: ['Mod+Shift+V'],
    run: (view: DeckView) => pasteByMenu(view, true),
  },
  duplicate: {
    says: 'Duplicate',
    icon: 'duplicate',
    keys: ['Mod+D'],
    needs: 'shapes',
    uses: 'copyShapes',
    run: (view: DeckView) => {
      view.editNew([copyShapes(view.addresses, view.choice.slide)], 'Duplicate')
    },
  },
  delete: { says: 'Delete', icon: 'bin', keys: ['Delete'], needs: 'shapes', uses: 'deleteShapes', run: deleteChosen },
  selectAll: { says: 'Select all', needs: 'nothing', keys: ['Mod+A'], run: selectAll },
  bold: { says: 'Bold', icon: 'bold', keys: ['Mod+B'], needs: 'text', on: isBold, run: setBold },
  italic: { says: 'Italic', icon: 'italic', keys: ['Mod+I'], needs: 'text', on: isItalic, run: setItalic },
  underline: {
    says: 'Underline',
    icon: 'underline',
    keys: ['Mod+U'],
    needs: 'text',
    on: isUnderline,
    run: setUnderline,
  },
  strike: { says: 'Strike through', icon: 'strike', needs: 'text', on: isStrike, run: setStrike },
  above: { says: 'Above the line', needs: 'text', on: isAbove, run: setAbove },
  below: { says: 'Below the line', needs: 'text', on: isBelow, run: setBelow },
  larger: { says: 'Larger text', keys: ['Mod+Shift+.'], needs: 'text', run: (view: DeckView) => size(view, 1) },
  smaller: { says: 'Smaller text', keys: ['Mod+Shift+,'], needs: 'text', run: (view: DeckView) => size(view, -1) },
  left: { says: 'Align left', icon: 'alignLeft', keys: ['Mod+L'], needs: 'text', on: isLeft, run: setLeft },
  centre: { says: 'Centre', icon: 'alignCentre', keys: ['Mod+E'], needs: 'text', on: isCentre, run: setCentre },
  right: { says: 'Align right', icon: 'alignRight', keys: ['Mod+R'], needs: 'text', on: isRight, run: setRight },
  justify: { says: 'Justify', icon: 'justify', keys: ['Mod+J'], needs: 'text', on: isJustify, run: setJustify },
  bullets: { says: 'Bullets', icon: 'bullets', needs: 'text', on: isBullets, run: setBullets },
  numbers: { says: 'Numbers', icon: 'numbers', needs: 'text', on: isNumbers, run: setNumbers },
  indent: { says: 'Indent', icon: 'indent', needs: 'text', run: (view: DeckView) => relevel(view, 1) },
  outdent: { says: 'Less indent', icon: 'outdent', needs: 'text', run: (view: DeckView) => relevel(view, -1) },
  front: {
    says: 'Bring to the front',
    icon: 'front',
    keys: ['Mod+Shift+]'],
    needs: 'shapes',
    run: (view: DeckView) => order(view, 'front', 'Bring to the front'),
  },
  forward: {
    says: 'Bring forward',
    keys: ['Mod+]'],
    needs: 'shapes',
    run: (view: DeckView) => order(view, 'forward', 'Bring forward'),
  },
  backward: {
    says: 'Send backward',
    keys: ['Mod+['],
    needs: 'shapes',
    run: (view: DeckView) => order(view, 'backward', 'Send backward'),
  },
  back: {
    says: 'Send to the back',
    icon: 'back',
    keys: ['Mod+Shift+['],
    needs: 'shapes',
    run: (view: DeckView) => order(view, 'back', 'Send to the back'),
  },
  group: {
    says: 'Group',
    icon: 'group',
    keys: ['Mod+G'],
    needs: 'two',
    run: (view: DeckView) => {
      view.editNew([groupShapes(view.addresses, true)], 'Group')
    },
  },
  ungroup: {
    says: 'Ungroup',
    keys: ['Mod+Shift+G'],
    needs: 'group',
    run: (view: DeckView) => {
      const inside =
        view.page?.spots.filter((s) => view.choice.shapes.includes(s.groups.at(-1) ?? '')).map((s) => s.id) ?? []
      if (view.edit([groupShapes(view.addresses, false)], 'Ungroup')) view.choose(inside)
    },
  },
  edgeLeft: {
    says: 'Line up left sides',
    icon: 'alignLeft',
    needs: 'shapes',
    run: (view: DeckView) => toEdge(view, 'left'),
  },
  edgeCentre: {
    says: 'Line up middles across',
    icon: 'alignCentre',
    needs: 'shapes',
    run: (view: DeckView) => toEdge(view, 'centre'),
  },
  edgeRight: {
    says: 'Line up right sides',
    icon: 'alignRight',
    needs: 'shapes',
    run: (view: DeckView) => toEdge(view, 'right'),
  },
  edgeTop: { says: 'Line up tops', icon: 'top', needs: 'shapes', run: (view: DeckView) => toEdge(view, 'top') },
  edgeMiddle: {
    says: 'Line up middles down',
    icon: 'middle',
    needs: 'shapes',
    run: (view: DeckView) => toEdge(view, 'middle'),
  },
  edgeBottom: {
    says: 'Line up bottoms',
    icon: 'bottom',
    needs: 'shapes',
    run: (view: DeckView) => toEdge(view, 'bottom'),
  },
  spreadAcross: { says: 'Spread evenly across', needs: 'shapes', run: (view: DeckView) => spread(view, 'across') },
  spreadDown: { says: 'Spread evenly down', needs: 'shapes', run: (view: DeckView) => spread(view, 'down') },
  crop: {
    says: 'Crop',
    needs: 'picture',
    run: (view: DeckView) => {
      const [shape] = view.choice.shapes
      if (shape !== undefined) view.send({ kind: 'crop', shape })
    },
  },
  rowAbove: { says: 'Insert rows above', needs: 'cells', run: (view: DeckView) => lines(view, 'rows', 'before') },
  rowBelow: { says: 'Insert rows below', needs: 'cells', run: (view: DeckView) => lines(view, 'rows', 'after') },
  columnLeft: {
    says: 'Insert columns left',
    needs: 'cells',
    run: (view: DeckView) => lines(view, 'columns', 'before'),
  },
  columnRight: {
    says: 'Insert columns right',
    needs: 'cells',
    run: (view: DeckView) => lines(view, 'columns', 'after'),
  },
  deleteRows: { says: 'Delete rows', needs: 'cells', run: (view: DeckView) => lines(view, 'rows', 'delete') },
  deleteColumns: { says: 'Delete columns', needs: 'cells', run: (view: DeckView) => lines(view, 'columns', 'delete') },
  merge: { says: 'Merge or split cells', icon: 'merge', needs: 'cells', run: merge },
  chooseTable: {
    says: 'Choose the whole table',
    needs: 'cells',
    run: (view: DeckView) => {
      const [id] = view.choice.shapes
      if (id !== undefined && tableSize(view.elementOf(id)).rows > 0) view.choose([id])
    },
  },
  textBox: {
    says: 'Text box',
    icon: 'textBox',
    needs: 'slide',
    run: (view: DeckView) => view.send({ kind: 'place', what: 'text' }),
  },
  picture: { says: 'Picture', icon: 'picture', needs: 'slide', run: (view: DeckView) => view.openDialog('picture') },
  table: { says: 'Table', icon: 'table', needs: 'slide', run: (view: DeckView) => view.openDialog('table') },
  chart: { says: 'Chart', icon: 'chart', needs: 'slide', run: (view: DeckView) => view.openDialog('chart') },
  newSlide: {
    says: 'New slide',
    icon: 'plus',
    keys: ['Mod+M'],
    needs: 'edit',
    uses: 'addSlide',
    run: (view: DeckView) => view.addSlide(),
  },
  copySlide: { says: 'Duplicate', icon: 'duplicate', needs: 'slide', uses: 'duplicateSlide', run: copySlides },
  deleteSlide: {
    says: 'Delete',
    icon: 'bin',
    needs: 'slide',
    uses: 'deleteSlides',
    run: (view: DeckView) => {
      view.edit([deleteSlides(view.choice.slides)], view.choice.slides.length > 1 ? 'Delete slides' : 'Delete a slide')
    },
  },
  hideSlide: {
    says: 'Leave out when presenting',
    needs: 'slide',
    run: (view: DeckView) => {
      const to = !hidden(view)
      view.edit(
        view.choice.slides.map((s) => setSlide(s, { hidden: to })),
        to ? 'Leave a slide out' : 'Show a slide again',
      )
    },
  },
  section: { says: 'Begin a section here', needs: 'slide', run: (view: DeckView) => view.openDialog('section') },
  comment: {
    says: 'Comment',
    icon: 'comment',
    keys: ['Mod+Alt+M'],
    needs: 'nothing',
    run: (view: DeckView) => {
      if (view.panel !== 'comments') view.openPanel('comments')
    },
  },
  webLink: {
    says: 'Web link',
    icon: 'link',
    keys: ['Mod+K'],
    needs: 'shapes',
    run: (view: DeckView) => view.openDialog('webLink'),
  },
  fileLink: {
    says: 'Link to a spreadsheet',
    icon: 'sheet',
    needs: 'edit',
    uses: 'linkTo',
    run: (view: DeckView) => view.openDialog('fileLink'),
  },
  source: {
    says: 'Source of this',
    icon: 'source',
    needs: 'shapes',
    uses: 'citeSource',
    run: (view: DeckView) => view.openDialog('source'),
  },
  links: { says: 'Links', icon: 'link', needs: 'nothing', run: (view: DeckView) => view.openPanel('links') },
  sources: { says: 'Sources', icon: 'source', needs: 'nothing', run: (view: DeckView) => view.openPanel('sources') },
  checks: {
    says: 'Check the deck',
    icon: 'check',
    needs: 'nothing',
    run: (view: DeckView) => view.openPanel('checks'),
  },
  find: {
    says: 'Find and replace',
    icon: 'search',
    keys: ['Mod+F'],
    needs: 'nothing',
    run: (view: DeckView) => {
      if (view.panel !== 'find') view.openPanel('find')
    },
  },
  format: {
    says: 'Format',
    icon: 'settings',
    keys: ['Mod+1'],
    needs: 'nothing',
    run: (view: DeckView) => view.openPanel('format'),
  },
  slide: {
    says: 'Slide settings',
    needs: 'nothing',
    run: (view: DeckView) => {
      view.choose([])
      if (view.panel !== 'format') view.openPanel('format')
    },
  },
  present: {
    says: 'Present',
    icon: 'play',
    keys: ['Mod+Enter'],
    needs: 'nothing',
    run: (view: DeckView) => view.present(view.choice.slide),
  },
  presentFirst: {
    says: 'Present from the first slide',
    icon: 'play',
    needs: 'nothing',
    run: (view: DeckView) => view.present(view.deck.slides.find((s) => !skippedSlide(view.deck.tree(s.path)))?.id),
  },
  zoomIn: {
    says: 'Zoom in',
    keys: ['Mod+='],
    needs: 'nothing',
    run: (view: DeckView) => view.setZoom(view.zoom * 1.2),
  },
  zoomOut: {
    says: 'Zoom out',
    keys: ['Mod+-'],
    needs: 'nothing',
    run: (view: DeckView) => view.setZoom(view.zoom / 1.2),
  },
  zoomFit: { says: 'Fit the slide', keys: ['Mod+0'], needs: 'nothing', run: (view: DeckView) => view.setZoom('fit') },
} as const
export type CommandName = keyof typeof commands
export const command = (name: CommandName): Command => commands[name]

export const isThere = (view: DeckView, name: CommandName): boolean => {
  const { uses } = command(name)
  return uses === undefined || view.can(uses)
}
export function runCommand(view: DeckView, command: Command): void {
  if (mayRun(view.look, command)) {
    view.writing?.writer.settle()
    command.run(view)
  }
}
export const run = (view: DeckView, name: CommandName): void => {
  runCommand(view, command(name))
}
