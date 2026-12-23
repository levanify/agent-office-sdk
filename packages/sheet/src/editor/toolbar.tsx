import { HistoryControls } from './history-controls.tsx'
import type { MouseEvent, ReactNode } from 'react'
import type { CellReply } from '@office/core'
import {
  BarGap,
  Press,
  Choice,
  Colours,
  IconPress,
  Menu,
  isApple,
  usePart,
  useRead,
  type MenuItem,
} from '@office/draw/editor'
import { command, run, type CommandName } from './commands.ts'
import { recolour, refont, restyle } from './command-edits.ts'
import { cellReply } from '../read/cell-reply.ts'
import { checkboxText } from '../model/checkbox-state.ts'
import { setCells } from './raw-edits.ts'
import { oneCell } from './states/choosing.ts'
import { PictureFile, Shapes } from './drawing-panel.tsx'
import { shownKeys } from './grid-keys.ts'
import { itemsOf } from './menu-choices.ts'
import { fontNames, fontSizes, numberFormats } from './number-formats.data.ts'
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
function Do({ view, name }: Open & { readonly name: CommandName }): ReactNode {
  const on = usePart(view.followers, 'state', () => command(name).on?.(view.look.style)),
    may = usePart(view.followers, 'state', () => view.canEdit),
    { says, icon, looksOnly } = command(name),
    keys = shownKeys(name, isApple())
  return (
    <IconPress
      says={keys === undefined ? says : `${says} (${keys})`}
      icon={icon ?? 'more'}
      {...(on === undefined ? {} : { on })}
      off={looksOnly !== true && !may}
      onPress={() => {
        run(view, name)
      }}
    />
  )
}
const lines = [
  { says: 'All borders', borders: { all: 'thin' } },
  { says: 'Around the outside', borders: { outline: 'thin' } },
  { says: 'Thick around the outside', borders: { outline: 'medium' } },
  { says: 'Above', borders: { top: 'thin' } },
  { says: 'Below', borders: { bottom: 'thin' } },
  { says: 'Double below', borders: { bottom: 'double' } },
  { says: 'Above, and double below', borders: { top: 'thin', bottom: 'double' } },
  { says: 'Left', borders: { left: 'thin' } },
  { says: 'Right', borders: { right: 'thin' } },
  { says: 'No borders', borders: { all: null } },
] as const
function Looks({ view }: Open): ReactNode {
  const { style, canEdit } = usePart(view.followers, 'state', () => view.look),
    { font, numberFormat } = style,
    off = !canEdit,
    { theme, ink, paper } = useRead(view.host, ({ reader }) => {
      const { looks } = view.measured().metrics
      return {
        theme: reader.theme.colours.map((c) => `#${c.slice(-6).toUpperCase()}`),
        ink: looks.colour(font.colour),
        paper: style.fill.pattern === 'solid' ? looks.colour(style.fill.colour) : undefined,
      }
    }),
    names = [...new Set([font.name, ...fontNames])],
    sizes = [...new Set<number>([font.size, ...fontSizes])].sort((a, b) => a - b)
  const format = numberFormats.find((f) => f.code === numberFormat),
    formats =
      format === undefined
        ? [{ value: 'own', says: 'Own format' }, ...numberFormats.map((f) => ({ value: f.id, says: f.says }))]
        : numberFormats.map((f) => ({ value: f.id, says: f.says }))
  const setFormat = (id: string): void => {
    const chosen = numberFormats.find((f) => f.id === id)
    if (chosen !== undefined) restyle(view, { numberFormat: chosen.code }, chosen.says)
  }
  return (
    <>
      <span className="ao-bar-part" data-until="4">
        <Choice
          says="Font"
          value={font.name}
          options={names.map((n) => ({ value: n, says: n }))}
          off={off}
          width={112}
          onChoose={(name) => {
            refont(view, { name }, 'Change the font')
          }}
        />
        <Choice
          says="Font size"
          value={String(font.size)}
          options={sizes.map((n) => ({ value: String(n), says: String(n) }))}
          off={off}
          width={56}
          onChoose={(size) => {
            refont(view, { size: Number(size) }, 'Change the font size')
          }}
        />
      </span>
      <Do view={view} name="bold" />
      <Do view={view} name="italic" />
      <Do view={view} name="underline" />
      <span className="ao-bar-part" data-until="1">
        <Do view={view} name="strike" />
      </span>
      <Colours
        says="Text colour"
        icon="textColour"
        value={ink}
        none="Automatic"
        off={off}
        theme={theme}
        onChoose={(colour) => {
          recolour(view, 'font', colour)
        }}
      />
      <Colours
        says="Fill colour"
        icon="fill"
        value={paper}
        none="No fill"
        off={off}
        theme={theme}
        onChoose={(fill) => {
          recolour(view, 'fill', fill)
        }}
      />
      <Menu
        says="Borders"
        icon="borders"
        off={off}
        items={lines.map(({ says, borders }) => ({
          says,
          onPress: () => {
            restyle(view, { borders }, says)
          },
        }))}
      />
      <span className="ao-bar-part" data-until="3">
        <BarGap />
        <Menu
          says="Align"
          icon={
            style.alignment.across === 'center'
              ? 'alignCentre'
              : style.alignment.across === 'right'
                ? 'alignRight'
                : 'alignLeft'
          }
          off={off}
          items={itemsOf(view, { style, canEdit }, ['left', 'centre', 'right'])}
        />
        <Menu
          says="Up, down and indent"
          icon={style.alignment.down === 'top' ? 'top' : style.alignment.down === 'center' ? 'middle' : 'bottom'}
          off={off}
          items={itemsOf(view, { style, canEdit }, ['top', 'middle', 'bottom', 'line', 'indent', 'outdent'])}
        />
      </span>
      <span className="ao-bar-part" data-until="1">
        <Do view={view} name="wrap" />
        <Do view={view} name="merge" />
      </span>
      <span className="ao-bar-part" data-until="3">
        <BarGap />
        <Choice
          says="Number format"
          value={format?.id ?? 'own'}
          options={formats}
          off={off}
          width={116}
          onChoose={setFormat}
        />
      </span>
      <span className="ao-bar-part" data-until="2">
        <Do view={view} name="percent" />
        <Do view={view} name="thousands" />
        <Do view={view} name="fewerDigits" />
        <Do view={view} name="moreDigits" />
      </span>
    </>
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
