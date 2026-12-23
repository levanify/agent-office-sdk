import { WarpPanel } from './warp-panel.tsx'
import { FitPanel } from './fit-panel.tsx'
import { writingMode } from '../model/writing-mode.ts'
import { FormatPanel } from './format-panel.tsx'
import { Looks, PicturePart } from './appearance-panel.tsx'
import { ParagraphPanel } from './paragraph-panel.tsx'
import type { ReactNode } from 'react'
import { Amount, Chosen, IconPress, Part, Press, Tick, usePart, WritingBox } from '@office/draw/editor'
import { restyle, reparagraph } from './command-edits.ts'
import { command, mayRun, run, type CommandName } from './commands.ts'
import { firstText, type ChosenShape } from './look.ts'
import { fontNames } from './font-names.data.ts'
import { useLength } from './lengths.ts'
import type { Open } from './panel-fields.tsx'
import { setPosition, setShapeStyle, type Placing } from './raw-edits.ts'
import { ReadingOrderRow } from './reading-order-row.tsx'
const orders = [
  { name: 'front', says: 'To the front' },
  { name: 'forward', says: 'Forward' },
  { name: 'back', says: 'To the back' },
  { name: 'backward', says: 'Backward' },
] as const
export function Keys({ view, names }: Open & { readonly names: readonly CommandName[] }): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look)
  return names.map((name) => {
    const { says, icon } = command(name),
      off = !mayRun(look, command(name))
    return icon === undefined ? (
      <Press
        key={name}
        says={says}
        look="plain"
        off={off}
        onPress={() => {
          run(view, name)
        }}
      />
    ) : (
      <IconPress
        key={name}
        says={says}
        icon={icon}
        off={off}
        onPress={() => {
          run(view, name)
        }}
      />
    )
  })
}
function Place({ view }: Open): ReactNode {
  const { shapes, canEdit } = usePart(view.followers, 'state', () => view.look),
    [first] = shapes,
    { sign, points } = useLength()
  if (first === undefined) return null
  const off = !canEdit || shapes.some((s) => s.still),
    noSize = off || shapes.some((s) => !s.sizes),
    noTurn = off || shapes.some((s) => !s.turns),
    same = (read: (s: ChosenShape) => number): number | undefined =>
      shapes.every((s) => Math.abs(read(s) - read(first)) < 0.005) ? read(first) : undefined
  const long = (n: number | undefined): number | undefined => (n === undefined ? undefined : n / points),
    set = (to: Placing, says: string): void => {
      view.edit([setPosition(view.addresses, to)], says)
    },
    across = same((s) => s.position.width),
    down = same((s) => s.position.height)
  return (
    <Part title="Place and size">
      <div className="ao-pair">
        <Amount
          says="From the left"
          unit={sign}
          value={long(same((s) => s.position.x))}
          off={off}
          onDone={(n) => {
            set({ x: n * points }, 'Move')
          }}
        />
        <Amount
          says="From the top"
          unit={sign}
          value={long(same((s) => s.position.y))}
          off={off}
          onDone={(n) => {
            set({ y: n * points }, 'Move')
          }}
        />
      </div>
      <div className="ao-pair">
        <Amount
          says="Width"
          unit={sign}
          value={long(across)}
          off={noSize}
          least={0}
          onDone={(n) => {
            set({ width: n * points }, 'Resize')
          }}
        />
        <Amount
          says="Height"
          unit={sign}
          value={long(down)}
          off={noSize}
          least={0}
          onDone={(n) => {
            set({ height: n * points }, 'Resize')
          }}
        />
      </div>
      <div className="ao-pair">
        <Amount
          says="Turned"
          unit="°"
          value={same((s) => s.position.rotation)}
          off={noTurn}
          onDone={(n) => {
            set({ rotation: n }, 'Turn')
          }}
        />
      </div>
      <div className="ao-halves">
        <Press
          says="Flip across"
          look="plain"
          off={noTurn}
          onPress={() => {
            set({ flipH: !first.position.flipH }, 'Flip')
          }}
        />
        <Press
          says="Flip down"
          look="plain"
          off={noTurn}
          onPress={() => {
            set({ flipV: !first.position.flipV }, 'Flip')
          }}
        />
      </div>
      <div className="ao-row ao-tools" role="group" aria-label="Line up">
        <Keys view={view} names={['edgeLeft', 'edgeCentre', 'edgeRight', 'edgeTop', 'edgeMiddle', 'edgeBottom']} />
      </div>
      {shapes.length > 2 ? (
        <div className="ao-row ao-tools">
          <Keys view={view} names={['spreadAcross', 'spreadDown']} />
        </div>
      ) : null}
      <div className="ao-halves">
        {orders.map(({ says, name }) => (
          <Press
            key={name}
            says={says}
            look="plain"
            off={!canEdit}
            onPress={() => {
              run(view, name)
            }}
          />
        ))}
      </div>
      <ReadingOrderRow view={view} />
    </Part>
  )
}
const anchors = [
  { value: 'top', says: 'Top' },
  { value: 'middle', says: 'Middle' },
  { value: 'bottom', says: 'Bottom' },
] as const
const fits = [
  { value: 'none', says: 'Leave it as it is' },
  { value: 'shrink', says: 'Make the text smaller' },
  { value: 'grow', says: 'Make the box taller' },
] as const
const spacings = [
  { value: '0', says: 'Fixed' },
  { value: '0.9', says: '0.9' },
  { value: '1', says: 'Single' },
  { value: '1.15', says: '1.15' },
  { value: '1.5', says: '1.5' },
  { value: '2', says: 'Double' },
] as const
const directions = [
  { value: 'horizontal', says: 'Horizontal' },
  { value: 'vertical', says: 'Rotate 90° clockwise' },
  { value: 'vertical270', says: 'Rotate 90° counterclockwise' },
] as const
export function TextPart({ view }: Open): ReactNode {
  const mode = usePart(view.followers, 'state', () => writingMode(firstText(view.chosen, undefined)?.settings))
  const { text, body, shapes, cells, canEdit } = usePart(view.followers, 'state', () => view.look),
    off = !canEdit,
    { sign, points } = useLength()
  if (text === undefined) return null
  const box = (textBox: Readonly<Record<string, unknown>>, says: string): void => {
      view.edit([setShapeStyle(view.addresses, { textBox })], says)
    },
    boxed = body !== undefined && cells === undefined && shapes.every((s) => s.kind === 'shape' || s.kind === 'text'),
    spacing = spacings.find((s) => s.value === String(text.spacing)),
    options = spacing === undefined ? [{ value: 'own', says: String(text.spacing) }, ...spacings] : spacings
  return (
    <Part title="Text">
      <div className="ao-pair">
        <Chosen
          says="Font"
          value={text.font}
          options={[...new Set([text.font, ...fontNames])].map((value) => ({ value, says: value }))}
          off={off}
          onChoose={(font) => {
            restyle(view, { font }, { font }, 'Change the font')
          }}
        />
        <Amount
          says="Font size"
          unit="pt"
          value={text.size}
          off={off}
          least={1}
          most={400}
          onDone={(size) => {
            restyle(view, { size }, { size }, 'Change the font size')
          }}
        />
      </div>
      <div className="ao-pair">
        <Chosen
          says="Between lines"
          value={spacing?.value ?? 'own'}
          options={options}
          off={off}
          onChoose={(value) => {
            if (value !== 'own' && value !== '0') reparagraph(view, { lineSpacing: Number(value) }, 'Line spacing')
          }}
        />
        <Amount
          says="Between letters"
          unit="pt"
          value={undefined}
          off={off}
          least={-100}
          most={100}
          onDone={(n) => {
            restyle(view, { spacing: n }, {}, 'Letter spacing')
          }}
        />
      </div>
      <ParagraphPanel view={view} />
      <div className="ao-sides">
        <Press
          says="All capitals"
          look="plain"
          off={off}
          onPress={() => {
            restyle(view, { capitals: 'all' }, {}, 'All capitals')
          }}
        />
        <Press
          says="Small capitals"
          look="plain"
          off={off}
          onPress={() => {
            restyle(view, { capitals: 'small' }, {}, 'Small capitals')
          }}
        />
        <Press
          says="As typed"
          look="plain"
          off={off}
          onPress={() => {
            restyle(view, { capitals: 'none' }, {}, 'As typed')
          }}
        />
      </div>
      <div className="ao-sides">
        <Keys view={view} names={['above', 'below']} />
        <Press
          says="Right to left"
          look="plain"
          off={off}
          onPress={() => {
            reparagraph(view, { rightToLeft: true }, 'Right to left')
          }}
        />
        <Press
          says="Left to right"
          look="plain"
          off={off}
          onPress={() => {
            reparagraph(view, { rightToLeft: false }, 'Left to right')
          }}
        />
      </div>
      {boxed ? (
        <>
          <div className="ao-pair">
            <Chosen
              says="Text stands at the"
              value={body.anchor}
              options={anchors}
              off={off}
              onChoose={(anchor) => {
                box({ anchor }, 'Place of the text')
              }}
            />
            <Chosen
              says="When it does not fit"
              value={body.fit}
              options={fits}
              off={off}
              onChoose={(fit) => {
                box({ fit }, 'How text fits')
              }}
            />
          </div>
          <FitPanel view={view} />
          <WarpPanel view={view} />
          <Chosen
            says="Writing mode"
            value={mode}
            options={
              mode === 'stacked' ? [{ value: 'stacked', says: 'Upright stack (imported)' }, ...directions] : directions
            }
            off={off}
            onChoose={(value) => {
              if (value !== 'stacked') box({ writingMode: value }, 'Writing mode')
            }}
          />
          <Tick
            says="Wrap text at the side"
            on={body.wrap}
            off={off}
            onTurn={(wrap) => {
              box({ wrap }, 'Wrap text')
            }}
          />
          <div className="ao-fourths">
            {(['left', 'top', 'right', 'bottom'] as const).map((side) => (
              <Amount
                key={side}
                says={`${side.slice(0, 1).toUpperCase()}${side.slice(1)}`}
                unit={sign}
                value={body.insets[side] / points}
                least={0}
                most={35}
                off={off}
                onDone={(n) => {
                  box({ inset: { [side]: n * points } }, 'Room around the text')
                }}
              />
            ))}
          </div>
        </>
      ) : null}
    </Part>
  )
}
function About({ view }: Open): ReactNode {
  const description = usePart(view.followers, 'state', () => view.facts.shape?.description),
    { shapes, canEdit } = usePart(view.followers, 'state', () => view.look),
    [only] = shapes
  if (description === undefined || shapes.length !== 1 || only === undefined) return null
  return (
    <Part title="What it shows">
      <WritingBox
        key={`${only.id} ${description}`}
        says="Say it for people who cannot see it"
        button="Save"
        initialText={description}
        off={!canEdit}
        onSave={(text) => view.edit([setShapeStyle(view.addresses, { description: text })], 'Describe a shape')}
      />
    </Part>
  )
}
export function ShapePanel({ view }: Open): ReactNode {
  return (
    <>
      <FormatPanel view={view} />
      <PicturePart view={view} />
      <Place view={view} />
      <Looks view={view} />
      <TextPart view={view} />
      <About view={view} />
    </>
  )
}
