import { isApple, type MenuItem } from '@office/draw/editor'
import { readingAt } from './cell-words.ts'
import { command, isThere, run, type CommandName } from './commands.ts'
import { shownKeys } from './grid-keys.ts'
import { InputRules } from '../calculator/input-rules.ts'
import { checkboxText } from '../model/checkbox-state.ts'
import { letHold, mayHold } from './old-numbers.ts'
import { copySheet, deleteSheet, setCells, setSheetView } from './raw-edits.ts'
import type { Look, MenuShown, SheetView } from './sheet-view.ts'
import { boxOfPick, oneCell } from './states/choosing.ts'
import { readTyped } from '../changing/typed-text.ts'

export function itemsOf(
  view: SheetView,
  { style, canEdit }: Pick<Look, 'style' | 'canEdit'>,
  asked: readonly (CommandName | 'line')[],
): readonly MenuItem[] {
  const apple = isApple(),
    names = asked.filter((name) => name === 'line' || isThere(view, name))
  return names.flatMap((name, i): readonly MenuItem[] => {
    if (name === 'line') return []
    const { says, icon, looksOnly, on } = command(name),
      keys = shownKeys(name, apple)
    return [
      {
        says,
        onPress: () => {
          run(view, name)
        },
        ...(on?.(style) === true ? { on: true } : {}),
        off: looksOnly !== true && !canEdit,
        lineAbove: i > 1 && names[i - 1] === 'line',
        ...(icon === undefined ? {} : { icon }),
        ...(keys === undefined ? {} : { keys }),
      },
    ]
  })
}
const tabColours = [
  ['Red', '#C00000'],
  ['Orange', '#ED7D31'],
  ['Yellow', '#FFC000'],
  ['Green', '#70AD47'],
  ['Blue', '#4472C4'],
  ['Purple', '#7030A0'],
] as const
const clips = ['cut', 'copy', 'paste', 'pasteValues', 'pasteSpecial', 'line'] as const
function tabItems(view: SheetView, id: string): readonly MenuItem[] {
  const sheet = view.sheetOf(id),
    { sheets } = view.book,
    at = sheets.findIndex((s) => s.id === sheet.id),
    off = !view.canEdit,
    alone = sheets.filter((s) => s.visibility === 'visible').length < 2
  const name = `${sheet.name.slice(0, 25)} copy`,
    free = view.book.sheetNamed(name) === undefined ? name : `${sheet.name.slice(0, 20)} copy ${sheets.length}`
  const beside = (): void => {
    const other = sheets.filter((s) => s.visibility === 'visible' && s.id !== sheet.id),
      next = other.find((s) => sheets.indexOf(s) > at) ?? other.at(-1)
    if (next !== undefined) view.showSheet(next.id)
  }
  return [
    {
      says: 'Rename',
      off,
      onPress: () => {
        view.rename(sheet.id)
      },
    },
    {
      says: 'Duplicate',
      icon: 'duplicate',
      off,
      onPress: () => {
        if (view.edit([copySheet(sheet.name, free, at + 2)], 'Duplicate a sheet')) {
          const made = view.book.sheetNamed(free)
          if (made !== undefined) view.showSheet(made.id)
        }
      },
    },
    {
      says: 'Hide',
      off: off || alone,
      onPress: () => {
        if (view.edit([setSheetView(sheet.name, { hidden: true })], 'Hide a sheet')) beside()
      },
    },
    ...tabColours.map(([says, colour], i): MenuItem => ({
      says: `${says} tab`,
      off,
      lineAbove: i === 0,
      onPress: () => {
        view.edit([setSheetView(sheet.name, { tabColour: colour })], 'Colour a tab')
      },
    })),
    {
      says: 'No colour',
      off,
      onPress: () => {
        view.edit([setSheetView(sheet.name, { tabColour: null })], 'Remove the colour of a tab')
      },
    },
    {
      says: sheet.parts.protection === null ? 'Protect' : 'Take the protection off',
      off,
      lineAbove: true,
      onPress: () => {
        view.showSheet(sheet.id)
        view.openDialog('protect')
      },
    },
    {
      says: 'Delete',
      icon: 'bin',
      danger: true,
      lineAbove: true,
      off: off || alone,
      onPress: () => {
        view.edit([deleteSheet(sheet.name)], 'Delete a sheet')
      },
    },
  ]
}
function listItems(view: SheetView, { since }: MenuShown): readonly MenuItem[] {
  const { active } = view.state.choice,
    rule = view.listAt(active),
    choices = rule === undefined ? undefined : new InputRules(view.book, view.sheet).choices(rule, active),
    [pick] = oneCell(active).picks
  const { checked, unchecked } = rule?.checkbox ?? {}
  if (checked !== undefined && unchecked !== undefined)
    return [checked, unchecked].map((value) => ({
      says: checkboxText(value),
      onPress: () => {
        view.edit(
          [setCells(view.addressOf(pick), [[typeof value === 'string' ? { kind: 'text', text: value } : value]])],
          'Choose from a list',
          { since },
        )
      },
    }))
  if (choices === undefined)
    return [{ says: 'We cannot read the choices of this list', off: true, onPress: () => undefined }]
  return [...new Set(choices)].map((text) => ({
    says: text,
    onPress: () => {
      view.edit(
        [setCells(view.addressOf(pick), [[readTyped(text, readingAt(view.book, view.sheet, active)).value]])],
        'Choose from a list',
        { since },
      )
    },
  }))
}
function drawingItems(view: SheetView): readonly MenuItem[] {
  const off = !view.canEdit,
    isChart = view.drawings.chosen?.drawing.kind === 'chart'
  return [
    {
      says: isChart ? 'Change the chart' : 'Size and description',
      icon: isChart ? 'chart' : 'settings',
      onPress: () => {
        if (view.panel !== 'drawing') view.openPanel('drawing')
      },
    },
    ...(isChart
      ? [
          {
            says: 'Duplicate',
            icon: 'duplicate',
            off,
            onPress: () => {
              view.drawings.duplicate()
            },
          } as const,
        ]
      : []),
    {
      says: 'Delete',
      icon: 'bin',
      danger: true,
      lineAbove: true,
      off,
      onPress: () => {
        view.drawings.remove()
      },
    },
  ]
}
function holdItems(view: SheetView, { since }: MenuShown): readonly MenuItem[] {
  const picks = view.canEdit
      ? view.state.choice.picks
          .map((pick) => ({ pick, count: mayHold(view, [boxOfPick(pick)]).length }))
          .filter(({ count }) => count > 0)
      : [],
    count = picks.reduce((sum, p) => sum + p.count, 0)
  return count === 0
    ? []
    : [
        {
          says:
            count === 1
              ? 'This number still holds'
              : `These ${new Intl.NumberFormat('en').format(count)} numbers still hold`,
          icon: 'check',
          onPress: () => {
            letHold(
              view,
              picks.map(({ pick }) => view.addressOf(pick)),
              since,
            )
          },
        },
      ]
}
export function itemsFor(view: SheetView, menu: MenuShown): readonly MenuItem[] {
  switch (menu.of) {
    case 'cells':
      return [
        ...holdItems(view, menu),
        ...itemsOf(view, view.look, [
          ...clips,
          'insertCellsDown',
          'insertCellsRight',
          'deleteCellsUp',
          'deleteCellsLeft',
          'clear',
          'line',
          'comment',
          'link',
          'source',
          'line',
          'sortUp',
          'sortDown',
          'filter',
          'line',
          'rules',
          'input',
          'trace',
          'format',
        ]),
      ]
    case 'rows':
      return [
        ...holdItems(view, menu),
        ...itemsOf(view, view.look, [
          ...clips,
          'insertRows',
          'deleteRows',
          'clear',
          'line',
          'size',
          'hideRows',
          'showRows',
          'line',
          'groupRows',
          'ungroupRows',
          'line',
          'format',
        ]),
      ]
    case 'columns':
      return [
        ...holdItems(view, menu),
        ...itemsOf(view, view.look, [
          ...clips,
          'insertColumns',
          'deleteColumns',
          'clear',
          'line',
          'size',
          'hideColumns',
          'showColumns',
          'line',
          'groupColumns',
          'ungroupColumns',
          'line',
          'sortUp',
          'sortDown',
          'format',
        ]),
      ]
    case 'tab':
      return tabItems(view, menu.id)
    case 'list':
      return listItems(view, menu)
    case 'drawing':
      return drawingItems(view)
    case 'filter':
      return []
  }
}
