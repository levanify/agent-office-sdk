import type { ReactNode } from 'react'
import { textInShape } from '../model/shape-text.ts'
import {
  Menu,
  Amount,
  ChartPanel,
  ChooseFiles,
  Chosen,
  Empty,
  Part,
  Press,
  usePart,
  useRead,
  WritingBox,
  type MenuEntry,
} from '@office/draw/editor'
import { asked, beginWith } from '@office/draw/editor/effect'
import { ChartCells } from './chart-cells.tsx'
import { isStill, type Open } from './panel-fields.tsx'
import { oneCell } from './states/choosing.ts'
import { freeName } from './new-sheet.ts'
import { moveChartToSheet, addShape, addPicture, placeOnSheet } from './raw-edits.ts'
import type { SheetView } from './sheet-view.ts'

function uploadPicture(
  { view }: Open,
  file: File,
  label: string,
  { replace, inCell }: { readonly replace?: string; readonly inCell?: boolean },
): void {
  const begun = view.begun,
    target = replace === undefined ? { at: view.addressOf(oneCell(view.state.choice.active).picks[0]) } : { replace }
  const description = replace === undefined ? '' : (view.drawings.chosen?.drawing.about ?? '')
  const report = (): void => {
    view.say('Could not upload this picture. Check the connection and try again')
  }
  const sent = asked(() =>
    view.host.sendFile({
      name: file.name,
      size: file.size,
      bytes: async () => new Uint8Array(await file.arrayBuffer()),
    }),
  )
  beginWith(
    sent,
    (upload) => {
      view.edit([addPicture(target, upload, description, inCell)], label, begun)
    },
    report,
  )
}
const pictureKinds = 'image/png,image/jpeg,image/gif,image/bmp'
export const pictureEntries = (view: SheetView, off: boolean): readonly MenuEntry[] =>
  [false, true].map((inCell) => {
    const says = inCell ? 'Add picture in cell' : 'Add picture'
    return {
      says,
      off,
      accept: pictureKinds,
      onFiles: ([file]) => {
        if (file !== undefined) uploadPicture({ view }, file, says, { inCell })
      },
    }
  })
const shapes = [
  ['rect', 'Rectangle'],
  ['roundRect', 'Rounded rectangle'],
  ['ellipse', 'Ellipse'],
  ['diamond', 'Diamond'],
] as const
export function Shapes({ view, off }: Open & { readonly off: boolean }): ReactNode {
  const insert = (kind: (typeof shapes)[number][0]): void => {
    const at = view.addressOf(oneCell(view.state.choice.active).picks[0])
    view.edit([addShape({ at, kind })], 'Insert shape')
  }
  return (
    <Menu
      says="Shapes"
      shown="Shapes"
      items={shapes.map(([kind, says]) => ({
        says,
        off,
        onPress: () => {
          insert(kind)
        },
      }))}
    />
  )
}
const follows = [
  { value: 'both', says: 'It moves and grows with them' },
  { value: 'place', says: 'It moves with them' },
  { value: 'nothing', says: 'It stays where it is' },
] as const
function PlacePart({ view, off }: Open & { readonly off: boolean }): ReactNode {
  const chosen = useRead(view.host, () => view.drawings.chosen)
  const targets = useRead(view.host, () =>
    view.sheet.parts.drawings
      .filter((d) => d.id !== chosen?.drawing.id && textInShape(d) !== undefined)
      .map(({ id, name }) => ({ id, name })),
  )
  if (chosen === undefined) return null
  const text = textInShape(chosen.drawing)
  const {
      drawing: { id, name, about, anchor },
      frame,
    } = chosen,
    set = (to: Readonly<Record<string, unknown>>, says: string): void => {
      view.edit([placeOnSheet(id, to)], says)
    }
  return (
    <Part title="Place">
      <div className="ao-pair">
        <Amount
          says="Width"
          unit="pt"
          value={frame.width}
          off={off}
          least={1}
          most={5_000}
          onDone={(width) => {
            set({ width }, 'Resize a drawing')
          }}
        />
        <Amount
          says="Height"
          unit="pt"
          value={frame.height}
          off={off}
          least={1}
          most={5_000}
          onDone={(height) => {
            set({ height }, 'Resize a drawing')
          }}
        />
      </div>
      {text === undefined ? null : (
        <>
          <WritingBox
            key={id}
            says="Shape text"
            button="Apply text"
            initialText={text}
            off={off}
            onSave={(next, was) =>
              isStill(view, 'Change shape text', was, text) &&
              view.edit([placeOnSheet(id, { text: next })], 'Change shape text')
            }
          />
          {targets.length === 0 ? null : (
            <Menu
              says="Connect to"
              shown="Connect to"
              items={targets.map((d) => ({
                says: d.name,
                off,
                onPress: () => {
                  view.edit([addShape({ kind: 'connector', from: id, to: d.id })], 'Connect shapes')
                },
              }))}
            />
          )}
        </>
      )}
      <Chosen
        says="When rows and columns change"
        value={anchor.follows}
        options={follows}
        off={off}
        onChoose={(to) => {
          set({ follows: to }, 'How a drawing follows the cells')
        }}
      />
      <label className="ao-field">What it shows, for people who cannot see it</label>
      <WritingBox
        key={id}
        says={`Describe ${name}`}
        button="Save"
        initialText={about ?? ''}
        off={off}
        onSave={(description, was) =>
          isStill(view, 'Describe a drawing', was, about) &&
          view.edit([placeOnSheet(id, { description })], 'Describe a drawing')
        }
      />
      {chosen.drawing.kind === 'picture' ? (
        <ChooseFiles
          says="Replace picture"
          accept={pictureKinds}
          off={off}
          onFiles={([file]) => {
            if (file !== undefined) uploadPicture({ view }, file, 'Replace picture', { replace: id })
          }}
        />
      ) : null}
      <div className="ao-sides">
        <Press
          says="Delete"
          look="plain"
          off={off}
          onPress={() => {
            view.drawings.remove()
          }}
        />
      </div>
    </Part>
  )
}
export function DrawingPanel({ view }: Open): ReactNode {
  const picked = usePart(view.followers, 'state', () => view.chartMark)
  const chart = usePart(view.followers, 'state', () => view.drawings.chosen?.drawing.id),
    off = !usePart(view.followers, 'state', () => view.canEdit),
    { facts, theme } = useRead(view.host, () => ({ facts: view.drawings.facts, theme: view.drawings.theme }))
  const onTab = usePart(view.followers, 'state', () => view.sheet.parts.chartTab === true)
  if (chart === undefined) return <Empty>Click a chart or a picture to change it</Empty>
  const move = (): void => {
    const name = freeName(view, 'Chart')
    if (!view.edit([moveChartToSheet(chart, name)], 'Move to chart tab')) return
    const tab = view.book.sheetNamed(name)
    if (tab !== undefined) {
      view.showSheet(tab.id)
      view.chooseDrawing(chart)
    }
  }
  return (
    <>
      {!onTab && facts !== undefined && view.can('moveChartToSheet') ? (
        <Press says="Move to chart tab" off={off} onPress={move} />
      ) : null}
      {facts === undefined ? null : (
        <ChartPanel
          picked={picked}
          facts={facts}
          chart={chart}
          off={off}
          theme={theme}
          send={(edits, says) => view.edit(edits, says)}
          numbers={<ChartCells key={chart} view={view} facts={facts} chart={chart} off={off} />}
        />
      )}
      {onTab ? null : <PlacePart key={`${chart} place`} view={view} off={off} />}
    </>
  )
}
