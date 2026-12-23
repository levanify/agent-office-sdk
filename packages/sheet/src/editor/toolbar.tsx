import { HistoryControls } from './history-controls.tsx'
import type { MouseEvent, ReactNode } from 'react'
import type { CellReply } from '@office/core'
import { BarGap, Press, Menu, usePart, useRead, type MenuItem } from '@office/draw/editor'
import { cellReply } from '../read/cell-reply.ts'
import { checkboxText } from '../model/checkbox-state.ts'
import { setCells } from './raw-edits.ts'
import { oneCell } from './states/choosing.ts'
import { PictureFile, Shapes } from './drawing-panel.tsx'
import { Do, Looks } from './look-tools.tsx'
import { itemsOf } from './menu-choices.ts'
import type { SheetView } from './sheet-view.ts'

interface Open {
  readonly view: SheetView
}
function CurrentFilter({ view }: Open): ReactNode {
  const active = usePart(view.followers, 'state', () => view.personal.active(view.sheet))
  return active === undefined ? null : (
    <Press
      says={'Clear my filter · ' + active.view.name}
      look="plain"
      onPress={() => {
        view.applyView(undefined)
      }}
    />
  )
}
function checkboxSays({ checked, unchecked, state }: NonNullable<CellReply['checkbox']>): string {
  if (state === 'checked') return checkboxText(checked)
  if (state === 'unchecked') return checkboxText(unchecked)
  return state === 'blank' ? 'Empty' : `Not ${checkboxText(checked)} or ${checkboxText(unchecked)}`
}
function Checkbox({ view }: Open): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look)
  const active = look.choice.active
  const cell = useRead(view.host, ({ reader }) => cellReply(reader, { sheet: view.sheet, ...active }))
  const box = cell.checkbox
  if (box === undefined) return null
  const toggle = (): void => {
    const at = view.addressOf(oneCell(active).picks[0])
    const next = box.on ? box.unchecked : box.checked
    view.edit([setCells(at, [[typeof next === 'string' ? { kind: 'text', text: next } : next]])], 'Toggle checkbox')
  }
  return (
    <label className="ao-field">
      <input
        type="checkbox"
        checked={box.on}
        disabled={!look.canEdit || (cell.state !== 'typed' && cell.state !== 'empty')}
        onChange={toggle}
      />
      {checkboxSays(box)}
    </label>
  )
}
const moved = [
  { until: 1, names: ['strike', 'wrap', 'merge'] },
  { until: 2, names: ['percent', 'thousands', 'fewerDigits', 'moreDigits'] },
  { until: 3, names: ['left', 'centre', 'right', 'line', 'top', 'middle', 'bottom', 'line', 'indent', 'outdent'] },
] as const
export function Toolbar({ view }: Open): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look),
    breaks = usePart(view.followers, 'state', () => view.breaksShown),
    { gridLines, headings, frozenRows, frozenColumns, formulas } = look.parts.view
  const keep = (event: MouseEvent): void => {
    if (!(event.target instanceof HTMLSelectElement) && !(event.target instanceof HTMLInputElement))
      event.preventDefault()
  }
  const show = (says: string, on: boolean, change: Readonly<Record<string, boolean>>): MenuItem => ({
    says,
    on,
    off: !look.canEdit,
    onPress: () => {
      view.edit([{ edit: 'setSheetView', sheet: look.sheetName, ...change }], says)
    },
  })
  const analysis = (needs: 'setPivot' | 'setScenario', says: string): readonly MenuItem[] =>
    view.can(needs) ? [{ says, off: !look.canEdit, onPress: () => view.openPanel('tables') }] : []
  const chart = usePart(view.followers, 'state', () =>
    view.sheet.parts.chartTab === true ? view.measured().marks.drawings[0]?.drawing.id : undefined,
  )
  if (look.parts.chartTab === true) {
    return (
      <div data-round="bar" className="ao-bar ao-sheet-bar" role="toolbar" aria-label="Chart tab" onMouseDown={keep}>
        <HistoryControls view={view} />
        <BarGap />
        {chart === undefined ? (
          <span>This chart cannot be displayed</span>
        ) : (
          <Press
            says="Chart settings"
            onPress={() => {
              view.chooseDrawing(chart)
              view.openPanel('drawing')
            }}
          />
        )}
      </div>
    )
  }
  const still = frozenRows > 0 || frozenColumns > 0
  return (
    <div data-round="bar" className="ao-bar ao-sheet-bar" role="toolbar" aria-label="Formatting" onMouseDown={keep}>
      <CurrentFilter view={view} />
      <Checkbox view={view} />
      <HistoryControls view={view} />
      <BarGap />
      <Looks view={view} />
      <BarGap />
      <Shapes view={view} off={!look.canEdit} />
      <PictureFile view={view} off={!look.canEdit} />
      <PictureFile view={view} off={!look.canEdit} inCell />
      <Menu
        says="Insert and delete"
        shown="Insert"
        items={[
          ...itemsOf(view, look, [
            'insertRows',
            'insertColumns',
            'insertCellsDown',
            'insertCellsRight',
            'line',
            'rowsUp',
            'rowsDown',
            'columnsLeft',
            'columnsRight',
            'line',
            'deleteRows',
            'deleteColumns',
            'deleteCellsUp',
            'deleteCellsLeft',
            'line',
            'chart',
            'sparklines',
            'table',
          ]),
          ...analysis('setPivot', 'Pivot table'),
          ...itemsOf(view, look, ['link', 'comment', 'fileLink', 'source']),
        ]}
      />
      <Menu
        says="Formulas"
        shown="Formulas"
        items={[
          ...itemsOf(view, look, [
            'total',
            'functions',
            'names',
            'line',
            'trace',
            'checks',
            'line',
            'goalSeek',
            'fixedArray',
            'sensitivity',
          ]),
          ...analysis('setScenario', 'Scenarios'),
          ...itemsOf(view, look, ['calculation', 'line', 'fixReferences', 'freeReferences', 'recalculate']),
        ]}
      />
      <Menu
        says="Data"
        shown="Data"
        items={itemsOf(view, look, [
          'sortUp',
          'sortDown',
          'sortMore',
          'splitText',
          'cleanSpaces',
          'duplicates',
          'personal',
          'filter',
          'line',
          'rules',
          'input',
          'files',
          'protect',
          'structure',
          'line',
          'groupRows',
          'ungroupRows',
          'groupColumns',
          'ungroupColumns',
          'line',
          'clear',
          'clearFormats',
          'clearAll',
        ])}
      />
      <Menu
        says="View"
        shown="View"
        items={[
          ...itemsOf(view, look, still ? ['unfreeze'] : ['freezeHere', 'freezeRow', 'freezeColumn']),
          { ...show('Grid lines', gridLines, { gridLines: !gridLines }), lineAbove: true },
          show('Headings', headings, { headings: !headings }),
          show('Formulas in place of results', formulas, { formulas: !formulas }),
          {
            says: 'Page breaks',
            on: breaks,
            onPress: () => {
              view.showBreaks(!breaks)
            },
          },
          ...itemsOf(view, look, ['line', 'page', 'zoomIn', 'zoomOut']),
        ]}
      />
      <BarGap />
      <Do view={view} name="find" />
      <Do view={view} name="format" />
      <span className="ao-bar-more">
        <Menu
          says="More"
          icon="more"
          items={moved.flatMap(({ until, names }, i) =>
            itemsOf(view, look, names).map((item, k) => ({
              ...item,
              until,
              ...(i > 0 && k === 0 ? { lineAbove: true } : {}),
            })),
          )}
        />
      </span>
    </div>
  )
}
