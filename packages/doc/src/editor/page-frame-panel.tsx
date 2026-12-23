import { useState, type ReactNode } from 'react'
import { Colours, usePart } from '@office/draw/editor'
import type { bindingOf } from '../model/measures.ts'
import { frameEdges, type frameOf } from '../model/page-frame.ts'
import { Amount, Chosen, Part, type Open } from './panel-fields.tsx'
import { inkFor } from './style-names.ts'

const styles = [
  { value: 'none', says: 'None' },
  { value: 'solid', says: 'Solid' },
  { value: 'double', says: 'Double' },
  { value: 'triple', says: 'Triple' },
  { value: 'dotDash', says: 'Dot and dash' },
  { value: 'dotDotDash', says: 'Two dots and dash' },
  { value: 'dashSmallGap', says: 'Short dashes' },
  { value: 'dotted', says: 'Dotted' },
  { value: 'dashed', says: 'Dashed' },
] as const
interface Settings extends Open {
  readonly binding: ReturnType<typeof bindingOf>
  readonly frame: ReturnType<typeof frameOf>
  readonly off: boolean
  readonly set: (change: Readonly<Record<string, unknown>>, says: string) => void
}
export function PageFramePanel({ view, binding, frame, off, set }: Settings): ReactNode {
  const [edge, select] = useState<(typeof frameEdges)[number]>('top'),
    palette = usePart(view.followers, 'state', () => view.styles),
    current = frame.edges[edge],
    value = current?.kind === 'single' ? 'solid' : (current?.kind ?? 'none'),
    style = styles.find((option) => option.value === value),
    disabled = off || current === undefined || style === undefined,
    change = (
      line: Readonly<Record<string, unknown>>,
      space?: number,
      offsetFrom?: typeof frame.offsetFrom,
      settings?: Readonly<Record<string, string>>,
    ) => {
      set(
        {
          border: {
            edge,
            line: {
              width: current?.width ?? 0.5,
              dash: style?.value === 'none' ? 'solid' : style?.value,
              colour: current?.colour,
              ...line,
            },
            space: space ?? current?.space ?? 0,
            offsetFrom: offsetFrom ?? frame.offsetFrom,
            ...settings,
          },
        },
        'Page border',
      )
    }
  return (
    <>
      <Part title="Binding">
        <div className="ao-pair">
          <Amount
            says="Gutter"
            value={binding.gutter}
            unit="pt"
            off={off}
            least={0}
            most={1584}
            onDone={(gutter) => {
              set({ gutter }, 'Binding space')
            }}
          />
          <Chosen
            says="Binding side"
            off={off}
            value={binding.gutterSide}
            options={[
              { value: 'left', says: 'Left' },
              { value: 'right', says: 'Right' },
            ]}
            onChoose={(gutterSide) => {
              set({ gutterSide }, 'Binding side')
            }}
          />
        </div>
      </Part>
      <Part title="Page border">
        <div className="ao-pair">
          <Chosen
            says="Edge"
            value={edge}
            options={frameEdges.map((value) => ({ value, says: value.slice(0, 1).toUpperCase() + value.slice(1) }))}
            onChoose={select}
          />
          <Chosen
            says="Border style"
            off={off}
            value={value}
            options={style === undefined ? [...styles, { value, says: 'Imported style' }] : styles}
            onChoose={(dash) => {
              if (dash === 'none') set({ border: { edge, line: 'none' } }, 'Remove page border')
              else change({ dash })
            }}
          />
        </div>
        <div className="ao-pair">
          <Amount
            says="Line width"
            value={current?.width}
            unit="pt"
            off={disabled}
            least={0.25}
            most={12}
            onDone={(width) => {
              change({ width })
            }}
          />
          <Amount
            says="Border gap"
            value={current?.space}
            unit="pt"
            off={disabled}
            least={0}
            most={31}
            onDone={(space) => {
              change({}, Math.round(space))
            }}
          />
        </div>
        <Chosen
          says="Border pages"
          off={disabled}
          value={frame.display}
          options={[
            { value: 'allPages', says: 'All pages' },
            { value: 'firstPage', says: 'First page only' },
            { value: 'notFirstPage', says: 'All except first' },
          ]}
          onChoose={(display) => {
            change({}, current?.space, frame.offsetFrom, { display })
          }}
        />
        <Chosen
          says="Border layer"
          off={disabled}
          value={frame.zOrder}
          options={[
            { value: 'front', says: 'In front of text' },
            { value: 'back', says: 'Behind text' },
          ]}
          onChoose={(zOrder) => {
            change({}, current?.space, frame.offsetFrom, { zOrder })
          }}
        />
        <Chosen
          says="Measure borders from"
          off={disabled}
          value={frame.offsetFrom}
          options={[
            { value: 'text', says: 'Text margins' },
            { value: 'page', says: 'Page edges' },
          ]}
          onChoose={(origin) => {
            change({}, current?.space, origin)
          }}
        />
        <div className="ao-row">
          <span>Line colour</span>
          <Colours
            says="Border colour"
            icon="textColour"
            value={current?.colour}
            none="Automatic"
            off={disabled}
            theme={palette.swatches}
            onChoose={(colour) => {
              change({ colour: colour === null ? undefined : inkFor(palette, colour) })
            }}
          />
        </div>
      </Part>
    </>
  )
}
