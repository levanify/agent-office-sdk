import type { ReactNode } from 'react'
import { BarGap, Choice, Colours, IconPress, Menu, isApple, usePart, useRead } from '@office/draw/editor'
import { command, run, type CommandName } from './commands.ts'
import { recolour, refont, restyle } from './command-edits.ts'
import { shownKeys } from './grid-keys.ts'
import { itemsOf } from './menu-choices.ts'
import { fontNames, fontSizes, numberFormats } from './number-formats.data.ts'
import type { SheetView } from './sheet-view.ts'

interface Open {
  readonly view: SheetView
}
export function Do({ view, name }: Open & { readonly name: CommandName }): ReactNode {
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
export function Looks({ view }: Open): ReactNode {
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
