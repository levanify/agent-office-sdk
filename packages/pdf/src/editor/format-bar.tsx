import { Effect, Result } from 'effect'
import { readAs } from '@office/core'
import { BarGap, Choice, Colours, IconPress, Press, usePart } from '@office/draw/editor'
import { asked, beginWith, type Asked } from '@office/draw/editor/effect'
import type { ReactNode } from 'react'
import { Family } from '../model/page-content.ts'
import { CropChoice } from './crop-choice.tsx'
import { send, wraps, type Desk, type TextDraft } from './desk.ts'
import { PickPicture } from './pick-picture.tsx'
import { pictureAt } from './picture-layer.tsx'
import type { Picture } from './page-reads.ts'

const keepName = 'keep'

export function upload({ host }: Desk, file: File): Asked<string> {
  return Effect.gen(function* () {
    const bytes = new Uint8Array(yield* asked(() => file.arrayBuffer()))
    return yield* asked(() => host.sendFile({ name: file.name, size: bytes.length, bytes: async () => bytes }))
  })
}

function Size({ value, change }: { readonly value: number; readonly change: (size: number) => void }): ReactNode {
  return (
    <input
      type="number"
      className="pdf-size"
      aria-label="Text size"
      title="Text size"
      min={1}
      max={400}
      step="any"
      value={Math.round(value * 10) / 10}
      onChange={(event) => {
        const size = Number(event.currentTarget.value)
        if (size >= 1 && size <= 1000) change(size)
      }}
    />
  )
}

function TextTools({ desk, draft }: { readonly desk: Desk; readonly draft: TextDraft }): ReactNode {
  const { write, finish } = desk
  const { line, font, size, color, bold, italic, align } = draft
  const set = (change: Partial<TextDraft>): void => write({ ...draft, ...change })
  const families = Family.literals.map((value) => ({ value, says: value }))
  const options =
    line === undefined
      ? families
      : [{ value: keepName, says: line.font === '' ? 'Its own font' : line.font }, ...families]
  return (
    <>
      <Choice
        says="Font"
        width={150}
        value={font ?? (line === undefined ? 'Liberation Sans' : keepName)}
        options={options}
        onChoose={(value) => set({ font: Result.getOrUndefined(readAs(Family, value)) })}
      />
      <Size value={size} change={(next) => set({ size: next })} />
      <Colours
        says="Text colour"
        icon="textColour"
        value={color}
        onChoose={(next) => set({ color: (next ?? '#000000').toUpperCase() })}
      />
      <IconPress says="Bold" icon="bold" on={bold} onPress={() => set({ bold: !bold })} />
      <IconPress says="Italic" icon="italic" on={italic} onPress={() => set({ italic: !italic })} />
      {wraps(draft) ? (
        <>
          <BarGap />
          <IconPress says="Align left" icon="alignLeft" on={align === 'left'} onPress={() => set({ align: 'left' })} />
          <IconPress
            says="Align centre"
            icon="alignCentre"
            on={align === 'center'}
            onPress={() => set({ align: 'center' })}
          />
          <IconPress
            says="Align right"
            icon="alignRight"
            on={align === 'right'}
            onPress={() => set({ align: 'right' })}
          />
        </>
      ) : null}
      {line === undefined ? null : (
        <>
          <BarGap />
          <IconPress says="Delete text" icon="bin" onPress={() => finish({ ...draft, text: '' })} />
        </>
      )}
      <BarGap />
      <Press says="Done" look="main" onPress={() => finish()} />
      <Press says="Cancel" onPress={() => write(undefined)} />
    </>
  )
}

function PictureTools({
  desk,
  page,
  picture,
}: {
  readonly desk: Desk
  readonly page: number
  readonly picture: Picture
}): ReactNode {
  const { report } = desk
  const change = (says: string, fields: Readonly<Record<string, unknown>>): void => {
    const { revision } = desk.host.view()
    send(desk, says, [{ edit: 'editPagePictures', revision, page, pictures: [{ id: picture.id, ...fields }] }])
  }
  const turn = (by: number) => () => change('Turn a picture in a PDF', { angle: (picture.angle + by + 360) % 360 })
  return (
    <>
      <span className="pdf-hint">
        {picture.pixels.width} × {picture.pixels.height}
      </span>
      <IconPress says="Turn clockwise" icon="rotate" onPress={turn(90)} />
      <CropChoice crop={(crop) => change('Crop a picture in a PDF', { crop })} />
      <IconPress
        says="Bring to front"
        icon="front"
        onPress={() => change('Bring a picture to the front', { order: 'front' })}
      />
      <IconPress
        says="Send to back"
        icon="back"
        onPress={() => change('Send a picture to the back', { order: 'back' })}
      />
      <PickPicture
        says="Replace picture"
        shown="Replace"
        picked={(file) => {
          beginWith(
            upload(desk, file),
            (asset) => change('Replace a picture in a PDF', { asset }),
            ({ message }) => report(message),
          )
        }}
      />
      <BarGap />
      <IconPress
        says="Delete picture"
        icon="bin"
        onPress={() => {
          change('Remove a picture from a PDF', { remove: true })
          desk.choose(undefined)
        }}
      />
    </>
  )
}

export function FormatBar({ desk }: { readonly desk: Desk }): ReactNode {
  const { reads, chosen, draft, pen, mode, draw } = desk
  const key = String(chosen?.page ?? 1)
  const { value } = usePart(reads.contents, key, () => reads.contents.read(key))
  const picture = chosen?.kind === 'picture' ? pictureAt(value, chosen.at) : undefined
  if (mode === 'select') return null
  return (
    <div className="ao-bar pdf-format" role="toolbar" aria-label="Formatting">
      {draft !== undefined ? <TextTools desk={desk} draft={draft} /> : null}
      {draft === undefined && picture !== undefined && chosen !== undefined ? (
        <PictureTools desk={desk} page={chosen.page} picture={picture} />
      ) : null}
      {draft === undefined && picture === undefined && mode === 'edit' ? (
        <span className="pdf-hint">
          Click text to change it, drag to move it. Click a picture to move, resize or turn it.
        </span>
      ) : null}
      {draft === undefined && mode === 'text' ? (
        <span className="pdf-hint">Click where the new text should start.</span>
      ) : null}
      {mode === 'draw' ? (
        <>
          <Colours
            says="Pen colour"
            icon="pen"
            value={pen.color}
            onChoose={(color) => draw({ ...pen, color: color ?? pen.color })}
          />
          <Choice
            says="Pen width"
            value={String(pen.width)}
            options={Array.from(new Set(['1', '2', '4', '8', String(pen.width)]), (width) => ({
              value: width,
              says: `${width} pt`,
            }))}
            onChoose={(width) => draw({ ...pen, width: Number(width) })}
          />
          <Press
            says="Remove last stroke"
            off={pen.paths.length === 0}
            onPress={() => draw({ ...pen, paths: pen.paths.slice(0, -1) })}
          />
          <Press says="Save drawing" look="main" off={pen.paths.length === 0} onPress={() => desk.finish()} />
          <Press
            says="Discard drawing"
            off={pen.paths.length === 0}
            onPress={() => draw({ ...pen, id: undefined, page: undefined, paths: [] })}
          />
          <span className="pdf-hint">Draw on the page. The strokes are kept together as one drawing.</span>
        </>
      ) : null}
    </div>
  )
}
