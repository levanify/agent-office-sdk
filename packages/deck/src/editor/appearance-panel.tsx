import type { ReactNode } from 'react'
import { Amount, Chosen, Colours, Part, Press, Tick, usePart, type Pick } from '@office/draw/editor'
import { run } from './commands.ts'
import type { Open } from './panel-fields.tsx'
import { cropPicture, setShapeStyle } from './raw-edits.ts'
import type { ArrowEnd, Dash } from './shape-facts.ts'
import { inkFor, useTheme } from './theme-ink.ts'

const dashes: readonly Pick<Dash>[] = [
  { value: 'solid', says: 'Solid' },
  { value: 'dashed', says: 'Dashed' },
  { value: 'dotted', says: 'Dotted' },
  { value: 'dashDot', says: 'Dash and dot' },
  { value: 'longDash', says: 'Long dashes' },
]
const arrows: readonly Pick<ArrowEnd>[] = [
  { value: 'none', says: 'None' },
  { value: 'arrow', says: 'Arrow' },
  { value: 'open', says: 'Open arrow' },
  { value: 'stealth', says: 'Sharp arrow' },
  { value: 'circle', says: 'Circle' },
  { value: 'diamond', says: 'Diamond' },
]
export function Looks({ view }: Open): ReactNode {
  const facts = usePart(view.followers, 'state', () => view.facts.shape),
    { canEdit, shapes } = usePart(view.followers, 'state', () => view.look),
    theme = useTheme(view),
    swatches = theme.map((t) => t.colour)
  if (facts === undefined || !shapes.every((s) => ['text', 'shape', 'picture', 'line'].includes(s.kind))) return null
  const set = (look: Readonly<Record<string, unknown>>, says: string): void => {
      view.edit([setShapeStyle(view.addresses, look)], says)
    },
    { fill, line, shadow } = facts,
    off = !canEdit,
    onlyLines = shapes.every((s) => s.kind === 'line'),
    now =
      line ??
      ({
        colour: theme.find((t) => t.name === 'dark1')?.colour ?? '#000000',
        width: 1,
        dash: 'solid',
        start: 'none',
        end: 'none',
      } as const)
  return (
    <Part title="Fill and line">
      {shapes.some((s) => s.kind === 'line') ? null : (
        <div className="ao-row">
          <span>Fill{fill === 'other' ? ', a gradient or a picture' : ''}</span>
          <Colours
            says="Fill colour"
            icon="fill"
            value={fill === 'other' ? undefined : fill}
            none="No fill"
            off={off}
            theme={swatches}
            onChoose={(colour) => {
              set({ fill: colour === null ? 'none' : inkFor(theme, colour) }, 'Fill colour')
            }}
          />
        </div>
      )}
      <div className="ao-row">
        <span>Line{line === undefined ? ', none' : ''}</span>
        <Colours
          says="Line colour"
          icon="borders"
          value={line?.colour}
          {...(onlyLines ? {} : { none: 'No line' })}
          off={off}
          theme={swatches}
          onChoose={(colour) => {
            set(
              {
                line:
                  colour === null
                    ? 'none'
                    : { colour: inkFor(theme, colour), ...(line === undefined ? { width: 1 } : {}) },
              },
              'Line colour',
            )
          }}
        />
      </div>
      {line === undefined ? null : (
        <div className="ao-pair">
          <Amount
            says="Line width"
            unit="pt"
            value={now.width}
            least={0}
            most={1584}
            off={off}
            onDone={(width) => {
              set({ line: { width } }, 'Line width')
            }}
          />
          <Chosen
            says="Line style"
            value={now.dash}
            options={dashes}
            off={off}
            onChoose={(dash) => {
              set({ line: { dash } }, 'Line style')
            }}
          />
        </div>
      )}
      {onlyLines ? (
        <div className="ao-pair">
          <Chosen
            says="Begins with"
            value={now.start}
            options={arrows}
            off={off}
            onChoose={(start) => {
              set({ line: { start } }, 'Line end')
            }}
          />
          <Chosen
            says="Ends with"
            value={now.end}
            options={arrows}
            off={off}
            onChoose={(end) => {
              set({ line: { end } }, 'Line end')
            }}
          />
        </div>
      ) : null}
      <Tick
        says="Shadow"
        on={shadow}
        off={off}
        onTurn={(on) => {
          set({ shadow: on ? {} : 'none' }, 'Shadow')
        }}
      />
    </Part>
  )
}
export function PicturePart({ view }: Open): ReactNode {
  const crop = usePart(view.followers, 'state', () => view.facts.shape?.crop),
    { shapes, canEdit } = usePart(view.followers, 'state', () => view.look),
    cropping = usePart(view.followers, 'state', () => view.state.doing.kind === 'cropping'),
    [only] = shapes
  if (crop === undefined || shapes.length !== 1 || only === undefined) return null
  const cropped = crop.left !== 0 || crop.top !== 0 || crop.right !== 0 || crop.bottom !== 0,
    shares = (side: keyof typeof crop, n: number): void => {
      view.edit([cropPicture(view.addressOf(only.id), { ...crop, [side]: n / 100 })], 'Crop')
    }
  return (
    <Part title="Picture">
      <div className="ao-sides">
        <Press
          says={cropping ? 'Done' : 'Crop'}
          look={cropping ? 'main' : 'plain'}
          off={!canEdit}
          onPress={() => {
            if (cropping) {
              view.send({ kind: 'stop' })
              view.takeKeys()
            } else {
              run(view, 'crop')
              view.takeKeys()
            }
          }}
        />
        <Press
          says="Show all of it"
          look="plain"
          off={!canEdit || !cropped}
          onPress={() => {
            view.edit(
              [cropPicture(view.addressOf(only.id), { left: 0, top: 0, right: 0, bottom: 0 })],
              'Show all of a picture',
            )
          }}
        />
        <Press
          says="Replace"
          look="plain"
          off={!canEdit}
          onPress={() => {
            view.openDialog('picture')
          }}
        />
      </div>
      <div className="ao-fourths">
        {(['left', 'top', 'right', 'bottom'] as const).map((side) => (
          <Amount
            key={side}
            says={`Off the ${side}`}
            unit="%"
            value={crop[side] * 100}
            least={-400}
            most={99}
            off={!canEdit}
            onDone={(n) => {
              shares(side, n)
            }}
          />
        ))}
      </div>
    </Part>
  )
}
