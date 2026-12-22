import type { DocumentCanvas } from '@office/core'
import { Press, usePart } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { drawingDetails } from '../model/word-drawing.ts'
import { close } from './dialog-buttons.tsx'
import { addAndSelectPicture } from './new-drawing.ts'
import { Amount, Chosen, Entry, Part, Tick, type Open } from './panel-fields.tsx'
type Shape = DocumentCanvas['nodes'][number]
type Link = DocumentCanvas['connectors'][number]
type Side = Link['from']['side']
type Drawing = NonNullable<ReturnType<typeof drawingDetails>>
interface Selected extends Open {
  readonly picture: string
  readonly off: boolean
}
const kinds = [
  { value: 'textBox', says: 'Text box' },
  { value: 'rect', says: 'Rectangle' },
  { value: 'roundRect', says: 'Rounded rectangle' },
  { value: 'ellipse', says: 'Ellipse' },
] as const
const sides = [
  { value: 'top', says: 'Top' },
  { value: 'right', says: 'Right' },
  { value: 'bottom', says: 'Bottom' },
  { value: 'left', says: 'Left' },
] as const
const colour = /^[A-Fa-f0-9]{6}$/
const nextId = (canvas: DocumentCanvas) => {
  const used = new Set([...canvas.nodes, ...canvas.connectors].map((n) => n.id))
  let id = 1
  while (used.has(id)) id++
  return id
}
const initial = (id: number, index: number): Shape => ({
  id,
  kind: 'textBox',
  box: { x: 6 + (index % 3) * 124, y: 6 + Math.floor(index / 3) * 60, width: 100, height: 40 },
  text: 'Text ' + String(id),
  stroke: '21548B',
  fill: 'E4F0FF',
})
export function InsertDrawing({ view }: Open): ReactNode {
  const off = usePart(view.followers, 'state', () => !view.canEdit || !view.can('drawing'))
  return (
    <Press
      says="Add drawing"
      look="plain"
      off={off}
      onPress={(): void => {
        const at = view.over.from.block
        close(view)
        addAndSelectPicture(
          view,
          { edit: 'drawing', at, change: { kind: 'create', canvas: { nodes: [initial(1, 0)], connectors: [] } } },
          'Drawing canvas',
          'Add drawing',
        )
      }}
    />
  )
}
function ShapeForm({
  initialNode,
  off,
  save,
}: {
  readonly initialNode: Shape
  readonly off: boolean
  readonly save: (next: Shape) => void
}): ReactNode {
  const [value, setValue] = useState(initialNode)
  const { box, text, kind, stroke, fill } = value
  const sizes = [
    ['x', 'Left'],
    ['y', 'Top'],
    ['width', 'Width'],
    ['height', 'Height'],
  ] as const
  const valid = (stroke === null || colour.test(stroke)) && (fill === null || colour.test(fill))
  return (
    <fieldset disabled={off}>
      <Chosen says="Shape kind" value={kind} options={kinds} onChoose={(kind) => setValue({ ...value, kind })} />
      <Entry says="Shape text" value={text} onChange={(text) => setValue({ ...value, text })} />
      <div className="ao-pair">
        {sizes.map(([key, says]) => (
          <Amount
            key={key}
            says={says}
            unit="pt"
            least={key === 'x' || key === 'y' ? 0 : 12}
            most={1584}
            value={box[key]}
            onDone={(n) => setValue({ ...value, box: { ...box, [key]: n } })}
          />
        ))}
      </div>
      <Entry
        says="Fill RGB"
        value={fill ?? ''}
        onChange={(hex) => setValue({ ...value, fill: hex === '' ? null : hex })}
      />
      <Entry
        says="Outline RGB"
        value={stroke ?? ''}
        onChange={(hex) => setValue({ ...value, stroke: hex === '' ? null : hex })}
      />
      <p className="ao-quiet">Enter six hexadecimal digits or leave blank for no color.</p>
      <Press says="Save shape" look="main" off={off || !valid} onPress={() => save(value)} />
    </fieldset>
  )
}
const options = (nodes: readonly Shape[]) =>
  nodes.map((n) => ({ value: String(n.id), says: String(n.id) + ' · ' + (n.text === '' ? n.kind : n.text) }))
function Connection({
  canvas,
  source,
  off,
  save,
}: {
  readonly canvas: DocumentCanvas
  readonly source: number
  readonly off: boolean
  readonly save: (next: DocumentCanvas) => void
}): ReactNode {
  const targets = canvas.nodes.filter((n) => n.id !== source)
  const [selected, setSelected] = useState(''),
    [start, setStart] = useState<Side>('right'),
    [end, setEnd] = useState<Side>('left'),
    [arrow, setArrow] = useState(true),
    [ink, setInk] = useState('21548B')
  const target = targets.find((n) => String(n.id) === selected) ?? targets[0]
  const connect = () => {
    if (!target) return
    const link = {
      id: nextId(canvas),
      from: { node: source, side: start },
      to: { node: target.id, side: end },
      colour: ink,
      arrow,
    }
    save({ ...canvas, connectors: [...canvas.connectors, link] })
  }
  if (!target) return null
  return (
    <Part title="Connections">
      <fieldset disabled={off}>
        <Chosen says="Connect to" value={String(target.id)} options={options(targets)} onChoose={setSelected} />
        <Chosen says="From side" value={start} options={sides} onChoose={setStart} />
        <Chosen says="To side" value={end} options={sides} onChoose={setEnd} />
        <Tick says="Arrowhead" on={arrow} onTurn={setArrow} />
        <Entry says="Line RGB" value={ink} onChange={setInk} />
        <Press
          says="Connect shapes"
          look="plain"
          off={off || !colour.test(ink) || canvas.connectors.length === 128}
          onPress={connect}
        />
      </fieldset>
      {canvas.connectors.map((link) => (
        <Press
          key={link.id}
          says={
            'Remove connector ' +
            String(link.id) +
            ' (' +
            String(link.from.node) +
            ' ' +
            link.from.side +
            ' to ' +
            String(link.to.node) +
            ' ' +
            link.to.side +
            ')'
          }
          look="plain"
          off={off}
          onPress={() => save({ ...canvas, connectors: canvas.connectors.filter((e) => e !== link) })}
        />
      ))}
    </Part>
  )
}
function CanvasPanel({ picture, canvas, view, off }: Selected & { readonly canvas: DocumentCanvas }): ReactNode {
  const [choice, setChoice] = useState('')
  const node = canvas.nodes.find((n) => String(n.id) === choice) ?? canvas.nodes[0]
  if (!node) return null
  const save = (next: DocumentCanvas) =>
    view.edit([{ edit: 'drawing', at: picture, change: { kind: 'replace', canvas: next } }], 'Edit drawing')
  const add = () => {
    const id = nextId(canvas)
    if (save({ ...canvas, nodes: [...canvas.nodes, initial(id, canvas.nodes.length)] })) setChoice(String(id))
  }
  const remove = () =>
    save({
      nodes: canvas.nodes.filter((n) => n !== node),
      connectors: canvas.connectors.filter((link) => link.from.node !== node.id && link.to.node !== node.id),
    })
  return (
    <>
      <Part title="Drawing">
        <Chosen says="Selected shape" value={String(node.id)} options={options(canvas.nodes)} onChoose={setChoice} />
        <ShapeForm
          key={JSON.stringify(node)}
          initialNode={node}
          off={off}
          save={(next) => save({ ...canvas, nodes: canvas.nodes.map((n) => (n === node ? next : n)) })}
        />
        <Press says="Add shape" look="plain" off={off || canvas.nodes.length >= 64} onPress={add} />
        <Press
          says="Remove shape and its connectors"
          look="plain"
          off={off || canvas.nodes.length === 1}
          onPress={remove}
        />
      </Part>
      <Connection canvas={canvas} source={node.id} off={off} save={save} />
    </>
  )
}
function TextBoxPanel({ view, picture, off, initialText }: Selected & { readonly initialText: string }): ReactNode {
  const [text, setText] = useState(initialText)
  return (
    <Part title="Word text box">
      <fieldset disabled={off}>
        <Entry says="Shape text" value={text} onChange={setText} />
        <Press
          says="Save text"
          look="main"
          off={off || text === initialText}
          onPress={() => {
            view.edit([{ edit: 'drawing', at: picture, change: { kind: 'text', text } }], 'Edit text box')
          }}
        />
      </fieldset>
    </Part>
  )
}
export function DrawingPanel({ item, ...selected }: Selected & { readonly item: Drawing }): ReactNode {
  return item.kind === 'canvas' ? (
    <CanvasPanel {...selected} canvas={item.canvas} />
  ) : (
    <TextBoxPanel {...selected} key={item.text} initialText={item.text} />
  )
}
