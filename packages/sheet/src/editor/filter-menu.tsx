import { useState, type ReactNode } from 'react'
import { Chosen, Entry, openAt, Press, Tick, usePart, useRead } from '@office/draw/editor'
import { columnLetters, quotedSheet, writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { asksOf, compares, conditionOf, mostValues, readCondition, valuesUnder } from './filter-asks.ts'
import { shownLimits, typedLimits } from './filter-limits.ts'
import { setFilter, sort, type FilterAsk } from './raw-edits.ts'
import type { FilterButton } from './sheet-marks.ts'
import type { MenuShown, SheetView } from './sheet-view.ts'

interface Open {
  readonly view: SheetView
  readonly menu: MenuShown
  readonly onClose: () => void
}
interface Asking {
  readonly off: boolean
  readonly onClose: () => void
  readonly old: FilterAsk | undefined
  readonly column: string
  readonly onApply: (ask: FilterAsk | undefined) => void
}
const mostShown = 400
function ByValue({
  off,
  button,
  old,
  column,
  view,
  onApply,
  onClose,
}: Asking & { readonly view: SheetView; readonly button: FilterButton }): ReactNode {
  const [values] = useState(() => valuesUnder(view, button)),
    [search, setSearch] = useState(''),
    [chosen, setChosen] = useState<ReadonlySet<string>>(() => {
      const kept = new Set((old?.values ?? []).map((v) => v.trim().toLowerCase()))
      return new Set(
        old?.values === undefined
          ? values
          : values.filter((v) => (v === '' ? old.blanks === true : kept.has(v.toLowerCase()))),
      )
    })
  const shown = values.filter((v) => v.toLowerCase().includes(search.toLowerCase())),
    all = shown.every((v) => chosen.has(v)),
    turn = (list: readonly string[], on: boolean): void => {
      const next = new Set(chosen)
      for (const v of list)
        if (on) next.add(v)
        else next.delete(v)
      setChosen(next)
    }
  const kept = (search === '' ? values : shown).filter((v) => chosen.has(v)),
    apply = (): void => {
      onApply(
        kept.length === values.length
          ? undefined
          : { column, values: kept.filter((v) => v !== ''), ...(kept.includes('') ? { blanks: true } : {}) },
      )
    }
  return (
    <>
      <input
        className="ao-input ao-filter-search"
        type="search"
        aria-label="Search these values"
        placeholder="Search"
        value={search}
        onChange={(event) => {
          setSearch(event.currentTarget.value)
        }}
      />
      <Tick
        says={search === '' ? 'Everything' : 'Everything found'}
        on={all}
        onTurn={(on) => {
          turn(shown, on)
        }}
      />
      <div className="ao-filter-values">
        {shown.slice(0, mostShown).map((v) => (
          <Tick
            key={v}
            says={v === '' ? 'Empty cells' : v}
            on={chosen.has(v)}
            onTurn={(on) => {
              turn([v], on)
            }}
          />
        ))}
      </div>
      {shown.length > mostShown || values.length >= mostValues ? (
        <p className="ao-quiet ao-filter-more">There are more values. Search to find them</p>
      ) : null}
      <div className="ao-filter-buttons">
        <Press says="Cancel" look="plain" onPress={onClose} />
        <Press says="Apply" look="main" off={off || kept.length === 0} onPress={apply} />
      </div>
    </>
  )
}
function ByRule({ off, old, column, onApply, onClose }: Asking): ReactNode {
  const [first, setFirst] = useState(() => readCondition(old?.conditions?.[0])),
    [second, setSecond] = useState(() => readCondition(old?.conditions?.[1])),
    [both, setBoth] = useState<'both' | 'one'>(old?.both === true || old?.conditions === undefined ? 'both' : 'one'),
    list = [first, second].filter((c) => c.value !== '')
  return (
    <div className="ao-filter-rule">
      <Chosen
        says="The value"
        value={first.is}
        options={compares}
        onChoose={(is) => {
          setFirst({ ...first, is })
        }}
      />
      <Entry
        says="What"
        value={first.value}
        onChange={(value) => {
          setFirst({ ...first, value })
        }}
      />
      <Chosen
        says="And then"
        value={both}
        options={[
          { value: 'both', says: 'This must hold too' },
          { value: 'one', says: 'Or this is enough' },
        ]}
        onChoose={setBoth}
      />
      <Chosen
        says="The value"
        value={second.is}
        options={compares}
        onChoose={(is) => {
          setSecond({ ...second, is })
        }}
      />
      <Entry
        says="What"
        value={second.value}
        hint="Leave empty to use one rule"
        onChange={(value) => {
          setSecond({ ...second, value })
        }}
      />
      <div className="ao-filter-buttons">
        <Press says="Cancel" look="plain" onPress={onClose} />
        <Press
          says="Apply"
          look="main"
          off={off || list.length === 0}
          onPress={() => {
            onApply({
              column,
              conditions: list.map((c) => conditionOf(c.is, c.value)),
              ...(both === 'both' && list.length === 2 ? { both: true } : {}),
            })
          }}
        />
      </div>
    </div>
  )
}
function ByTop({ off, old, column, onApply, onClose }: Asking): ReactNode {
  const [text, setText] = useState(String(old?.top ?? 10)),
    top = Number(text)
  return (
    <div className="ao-filter-rule">
      <Entry says="How many of the largest numbers" kind="number" value={text} onChange={setText} />
      <div className="ao-filter-buttons">
        <Press says="Cancel" look="plain" onPress={onClose} />
        <Press
          says="Apply"
          look="main"
          off={off || !Number.isInteger(top) || top < 1 || top > 500}
          onPress={() => {
            onApply({ column, top })
          }}
        />
      </div>
    </div>
  )
}
function ByColour({
  off,
  initialColour,
  column,
  onApply,
  part,
}: Asking & { readonly initialColour: string; readonly part: 'fill' | 'font' }): ReactNode {
  const [colour, setColour] = useState(initialColour)
  return (
    <div className="ao-stack">
      <label className="ao-field">
        Match colour
        <input
          type="color"
          disabled={off}
          value={colour}
          onChange={(event) => {
            setColour(event.currentTarget.value)
          }}
        />
      </label>
      <Press
        says="Apply colour"
        look="main"
        off={off}
        onPress={() => {
          onApply(part === 'fill' ? { column, fill: colour } : { column, font: colour })
        }}
      />
    </div>
  )
}
const ways = [
  { value: 'fill', says: 'Displayed fill colour' },
  { value: 'font', says: 'Displayed font colour' },
  { value: 'values', says: 'The values you choose' },
  { value: 'rule', says: 'Values that fit a rule' },
  { value: 'top', says: 'The largest numbers' },
] as const
function Choices({
  view,
  button,
  onClose,
}: {
  readonly view: SheetView
  readonly button: FilterButton
  readonly onClose: () => void
}): ReactNode {
  const { spot, filter, table } = button,
    column = columnLetters(spot.column),
    asks = useRead(view.host, () => asksOf(view.sheet, filter)),
    old = useRead(view.host, () => {
      const ask = asksOf(view.sheet, filter).find((a) => a.column === column),
        box = boxIn(view.sheet, filter.area)
      return ask?.conditions === undefined || box === undefined
        ? ask
        : { ...ask, conditions: shownLimits(view, box, column, ask.conditions) }
    }),
    [way, setWay] = useState<(typeof ways)[number]['value']>(
      old?.fill !== undefined
        ? 'fill'
        : old?.font !== undefined
          ? 'font'
          : old?.top !== undefined
            ? 'top'
            : old?.conditions !== undefined
              ? 'rule'
              : 'values',
    )
  const range = useRead(view.host, () => {
      const box = boxIn(view.sheet, filter.area)
      return table ?? (box === undefined ? view.sheet.name : `${quotedSheet(view.sheet.name)}!${writeBox(box)}`)
    }),
    off = !usePart(view.followers, 'state', () => view.canEdit)
  const apply = (typed: FilterAsk | undefined): void => {
      const box = boxIn(view.sheet, filter.area),
        ask =
          typed?.conditions === undefined || box === undefined
            ? typed
            : { ...typed, conditions: typedLimits(view, box, column, typed.conditions) }
      onClose()
      view.edit(
        [setFilter(range, [...asks.filter((a) => a.column !== column), ...(ask === undefined ? [] : [ask])])],
        ask === undefined ? 'Show every row' : 'Filter',
      )
    },
    order = (descending: boolean): void => {
      onClose()
      view.edit([sort(range, [{ column, descending }], true)], 'Sort')
    },
    asking = { off, old, column, onApply: apply, onClose }
  return (
    <>
      <button
        type="button"
        className="ao-item"
        disabled={off}
        onClick={() => {
          order(false)
        }}
      >
        Sort from small to large
      </button>
      <button
        type="button"
        className="ao-item"
        disabled={off}
        onClick={() => {
          order(true)
        }}
      >
        Sort from large to small
      </button>
      <button
        type="button"
        className="ao-item"
        disabled={off || old === undefined}
        onClick={() => {
          apply(undefined)
        }}
      >
        Show every value
      </button>
      <div className="ao-line" />
      <div className="ao-filter-way">
        <Chosen says="Show" value={way} options={ways} onChoose={setWay} />
      </div>
      {way === 'fill' || way === 'font' ? (
        <ByColour key={way} {...asking} part={way} initialColour={old?.[way] ?? '#ffc000'} />
      ) : way === 'values' ? (
        <ByValue {...asking} view={view} button={button} />
      ) : way === 'rule' ? (
        <ByRule {...asking} />
      ) : (
        <ByTop {...asking} />
      )}
    </>
  )
}
export function FilterMenu({ view, menu, onClose }: Open): ReactNode {
  const button = useRead(view.host, () => view.measured().marks.filters.get(menu.id)),
    [open] = useState(() => openAt(menu.x, menu.y))
  return button === undefined ? null : (
    <div
      ref={open}
      popover="auto"
      role="dialog"
      aria-label="Filter"
      className="ao-over ao-at-point ao-filter"
      onToggle={(event) => {
        if (event.newState === 'closed') onClose()
      }}
    >
      <Choices view={view} button={button} onClose={onClose} />
    </div>
  )
}
