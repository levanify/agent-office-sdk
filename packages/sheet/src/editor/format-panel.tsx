import { useState, type ReactNode } from 'react'
import {
  Chosen,
  Colours,
  IconPress,
  Part,
  Press,
  Tick,
  usePart,
  usePartOfFile,
  useRead,
  Written,
} from '@office/draw/editor'
import { acrossSaid, downSaid } from '../model/alignment-words.ts'
import { addressesOf, recolour, refont, restyle } from './command-edits.ts'
import { run } from './commands.ts'
import { borderSides, fontNames, lineNames, numberCodes, numberFormats } from './number-formats.data.ts'
import type { Open } from './panel-fields.tsx'
import { isOneCell } from './states/choosing.ts'
import { setStyle, setTextStyle } from './raw-edits.ts'
import { inkSaid } from './rule-ink.ts'
import { shownText } from './read-aloud.ts'

const across = [
  { value: 'general', says: 'Automatic' },
  { value: 'left', says: 'Left' },
  { value: 'centre', says: 'Centre' },
  { value: 'right', says: 'Right' },
  { value: 'fill', says: 'Repeat to fill the cell' },
  { value: 'justify', says: 'Both sides' },
  { value: 'centreAcross', says: 'Centre across the selection' },
  { value: 'distributed', says: 'Spread out' },
] as const
const down = [
  { value: 'top', says: 'Top' },
  { value: 'middle', says: 'Middle' },
  { value: 'bottom', says: 'Bottom' },
  { value: 'justify', says: 'Top and bottom' },
  { value: 'distributed', says: 'Spread out' },
] as const
const under = [
  { value: 'none', says: 'None' },
  { value: 'single', says: 'Single' },
  { value: 'double', says: 'Double' },
  { value: 'singleAccounting', says: 'Single, the width of the cell' },
  { value: 'doubleAccounting', says: 'Double, the width of the cell' },
] as const
const raised = [
  { value: 'none', says: 'On the line' },
  { value: 'superscript', says: 'Raised' },
  { value: 'subscript', says: 'Lowered' },
] as const
function BorderPart({ view }: Open): ReactNode {
  const [kind, setKind] = useState<(typeof lineNames)[number]['value']>('thin'),
    [colour, setColour] = useState<string>('#000000')
  const theme = usePartOfFile(view.host, (file) => file.reader.theme.colours),
    off = !usePart(view.followers, 'state', () => view.canEdit),
    put = (says: string, side: string, line: string | null): void => {
      view.edit(
        addressesOf(view).map((range) =>
          setStyle(range, {
            borders: { [side]: line === null ? null : { kind: line, colour: inkSaid(view.book, colour) } },
          }),
        ),
        says,
      )
    }
  return (
    <Part title="Borders">
      <div className="ao-pair">
        <Chosen says="Line" value={kind} options={lineNames} off={off} onChoose={setKind} />
        <div className="ao-field">
          Colour
          <Colours
            says="Colour of the line"
            icon="line"
            value={colour}
            off={off}
            theme={theme}
            onChoose={(c) => {
              if (c !== null) setColour(c)
            }}
          />
        </div>
      </div>
      <div className="ao-sides">
        {borderSides.map(({ side, says }) => (
          <Press
            key={side}
            says={says}
            look="plain"
            off={off}
            onPress={() => {
              put(`Borders: ${says.toLowerCase()}`, side, kind)
            }}
          />
        ))}
        <Press
          says="None"
          look="plain"
          off={off}
          onPress={() => {
            put('No borders', 'all', null)
          }}
        />
      </div>
    </Part>
  )
}
function TextSelection({ view, at, text }: Open & { readonly at: string; readonly text: string }): ReactNode {
  const [range, setRange] = useState({ from: 0, to: 0 })
  const off = range.from === range.to
  const apply = (font: Readonly<Record<string, unknown>> | null) => {
    if (!off) view.edit([setTextStyle(at, range.from, range.to, font)], 'Format selected text')
  }
  return (
    <Part title="Part of this cell">
      <label className="ao-stack">
        Select the text to format
        <textarea
          readOnly
          rows={3}
          value={text}
          onSelect={(event) => {
            const { selectionStart, selectionEnd } = event.currentTarget
            setRange({ from: selectionStart, to: selectionEnd })
          }}
        />
      </label>
      <div className="ao-sides">
        <Press
          says="Bold selection"
          look="plain"
          off={off}
          onPress={() => {
            apply({ bold: true })
          }}
        />
        <Press
          says="Italic selection"
          look="plain"
          off={off}
          onPress={() => {
            apply({ italic: true })
          }}
        />
        <Press
          says="Underline selection"
          look="plain"
          off={off}
          onPress={() => {
            apply({ underline: 'single' })
          }}
        />
        <Press
          says="Clear selection style"
          look="plain"
          off={off}
          onPress={() => {
            apply(null)
          }}
        />
      </div>
    </Part>
  )
}
export function FormatPanel({ view }: Open): ReactNode {
  const { style, canEdit, choice } = usePart(view.followers, 'state', () => view.look),
    { font, alignment, fill, numberFormat } = style,
    off = !canEdit,
    { theme, ink, paper, sample } = useRead(view.host, ({ reader }) => {
      const { looks } = view.measured().metrics
      return {
        theme: reader.theme.colours,
        ink: looks.colour(font.colour),
        paper: fill.pattern === 'solid' ? looks.colour(fill.colour) : undefined,
        sample: shownText(view, choice.active.row, choice.active.column),
      }
    })
  const align = (change: Readonly<Record<string, unknown>>, says: string): void => {
      restyle(view, { alignment: change }, says)
    },
    number = (text: string, from: number, to: number): number | undefined => {
      const n = Math.round(Number(text))
      return text.trim() === '' || !Number.isFinite(n) ? undefined : Math.min(to, Math.max(from, n))
    }
  const value = useRead(view.host, () => {
    if (!canEdit || !isOneCell(choice)) return undefined
    const cell = view.measured().ground.cellAt(choice.active.row, choice.active.column)
    return typeof cell?.typed === 'string' && cell.formula === undefined && cell.spilledFrom === undefined
      ? cell.typed
      : undefined
  })
  const at = view.addressOf(choice.picks[0])
  const named = numberFormats.find((f) => f.code === numberFormat)
  return (
    <>
      <Part title="Number">
        <p className="ao-sample" aria-label="How the cell looks">
          {sample}
        </p>
        <div className="ao-format-names">
          {numberFormats.map((f) => (
            <button
              key={f.id}
              type="button"
              className="ao-item"
              disabled={off}
              aria-pressed={named?.id === f.id}
              onClick={() => {
                restyle(view, { numberFormat: f.code }, f.says)
              }}
            >
              {f.says}
            </button>
          ))}
        </div>
        <Written
          says="Format code"
          value={numberFormat}
          off={off}
          suggestions={numberCodes}
          onDone={(code) => {
            restyle(view, { numberFormat: code.trim() === '' ? null : code }, 'Number format')
          }}
        />
        <div className="ao-row">
          <span>Digits after the point</span>
          <IconPress
            says="Show fewer digits"
            icon="fewerDigits"
            off={off}
            onPress={() => {
              run(view, 'fewerDigits')
            }}
          />
          <IconPress
            says="Show more digits"
            icon="moreDigits"
            off={off}
            onPress={() => {
              run(view, 'moreDigits')
            }}
          />
        </div>
      </Part>
      <Part title="Alignment">
        <div className="ao-pair">
          <Chosen
            says="Across"
            value={acrossSaid(alignment.across)}
            options={across}
            off={off}
            onChoose={(to) => {
              align({ across: to }, 'Align')
            }}
          />
          <Chosen
            says="Up and down"
            value={downSaid(alignment.down)}
            options={down}
            off={off}
            onChoose={(to) => {
              align({ down: to }, 'Align')
            }}
          />
        </div>
        <div className="ao-pair">
          <Written
            says="Indent"
            kind="number"
            value={String(alignment.indent)}
            off={off}
            onDone={(text) => {
              const indent = number(text, 0, 250)
              if (indent !== undefined) align({ indent }, 'Indent')
            }}
          />
          <Written
            says="Turn, in degrees"
            kind="number"
            value={alignment.turn === 255 ? '' : String(alignment.turn > 90 ? 90 - alignment.turn : alignment.turn)}
            off={off}
            hint="Stacked"
            onDone={(text) => {
              const turn = number(text, -90, 90)
              if (turn !== undefined) align({ turn: turn < 0 ? 90 - turn : turn }, 'Turn the text')
            }}
          />
        </div>
        <div>
          <Tick
            says="Wrap text"
            on={alignment.wrap}
            off={off}
            onTurn={(wrap) => {
              align({ wrap }, 'Wrap text')
            }}
          />
          <Tick
            says="Shrink to fit"
            on={alignment.shrink}
            off={off}
            onTurn={(shrink) => {
              align({ shrink }, 'Shrink to fit')
            }}
          />
          <Tick
            says="Stack the letters"
            on={alignment.turn === 255}
            off={off}
            onTurn={(on) => {
              align({ turn: on ? 255 : 0 }, 'Stack the letters')
            }}
          />
        </div>
      </Part>
      {value === undefined ? null : <TextSelection key={at + '/' + value} view={view} at={at} text={value} />}
      <Part title="Font">
        <Written
          says="Name"
          value={font.name}
          off={off}
          suggestions={fontNames}
          onDone={(name) => {
            if (name.trim() !== '') refont(view, { name: name.trim() }, 'Change the font')
          }}
        />
        <div className="ao-pair">
          <Written
            says="Size"
            kind="number"
            value={String(font.size)}
            off={off}
            onDone={(text) => {
              const size = Math.round(Number(text) * 2) / 2
              if (size >= 1 && size <= 409) refont(view, { size }, 'Change the font size')
            }}
          />
          <Chosen
            says="Place"
            value={font.raised}
            options={raised}
            off={off}
            onChoose={(to) => {
              refont(view, { raised: to }, 'Raise or lower')
            }}
          />
        </div>
        <Chosen
          says="Underline"
          value={font.underline}
          options={under}
          off={off}
          onChoose={(underline) => {
            refont(view, { underline }, 'Underline')
          }}
        />
        <div className="ao-row">
          <span>Colour</span>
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
        </div>
        <div className="ao-row">
          <span>Fill</span>
          <Colours
            says="Fill colour"
            icon="fill"
            value={paper}
            none="No fill"
            off={off}
            theme={theme}
            onChoose={(to) => {
              recolour(view, 'fill', to)
            }}
          />
        </div>
      </Part>
      <BorderPart view={view} />
      <Part title="Protection">
        <Tick
          says="Locked"
          on={style.locked}
          off={off}
          onTurn={(locked) => {
            restyle(view, { locked }, 'Lock cells')
          }}
        />
        <Tick
          says="Hide the formula"
          on={style.hidden}
          off={off}
          onTurn={(hidden) => {
            restyle(view, { hidden }, 'Hide formulas')
          }}
        />
        <p className="ao-quiet">These matter only while the sheet is protected</p>
      </Part>
    </>
  )
}
