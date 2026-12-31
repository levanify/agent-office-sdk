import { Result } from 'effect'
import { readAs } from '@office/core'
import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Part, Press, usePart, useRead } from '@office/draw/editor'
import { MorphMatch } from '../model/pair-shapes.ts'
import { compatiblePair, morphable, morphPairs } from '../model/morph.ts'
import { shapesOn, type ShapeView } from '../model/shapes.ts'
import type { Open } from './panel-fields.tsx'
import { setSlide } from './raw-edits.ts'

function options(shapes: readonly ShapeView[]) {
  const seen = new Set<string>(),
    repeated = new Set<string>()
  for (const shape of shapes) {
    if (seen.has(shape.name)) repeated.add(shape.name)
    seen.add(shape.name)
  }
  return shapes.map(({ name, id, kind }) => ({
    value: String(id),
    says: name === '' || repeated.has(name) ? (name === '' ? kind : name) + ' (' + id + ')' : name,
  }))
}
export function MorphPanel({ view }: Open): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look)
  const [source, chooseSource] = useState(''),
    [target, chooseTarget] = useState(''),
    [name, rename] = useState('')
  const { entry: slide } = view,
    previous = view.deck.slides[look.number - 2]
  const { before, current } = useRead(view.host, ({ reader }) => ({
    before: previous === undefined ? undefined : reader.tree(previous.path),
    current: slide === undefined ? undefined : reader.tree(slide.path),
  }))
  if (
    !look.canEdit ||
    !view.can('setSlide') ||
    slide === undefined ||
    previous === undefined ||
    look.chosenSlides !== 1
  )
    return null
  const origins = shapesOn(before).filter(morphable)
  const from = origins.find((s) => s.id === source) ?? origins[0]
  if (from === undefined)
    return (
      <Part title="Match objects">
        <p>The previous slide has no visible objects to match.</p>
      </Part>
    )
  const destinations = shapesOn(current).filter((shape) => compatiblePair(from, shape))
  const to = destinations.find((s) => s.id === target) ?? destinations[0]
  const matched = to === undefined ? undefined : morphPairs(before, current).get(to.id)
  const valid = Result.isSuccess(readAs(MorphMatch.fields.renameBoth, name))
  return (
    <Part title="Match objects">
      <Chosen
        says="From the previous slide"
        value={String(from.id)}
        options={options(origins)}
        onChoose={chooseSource}
      />
      {to === undefined ? (
        <p>No compatible object on this slide.</p>
      ) : (
        <>
          <Chosen says="On this slide" value={String(to.id)} options={options(destinations)} onChoose={chooseTarget} />
          <p>
            {matched === undefined
              ? 'This object currently fades in.'
              : 'Currently paired with ' + matched.origin.name + '.'}{' '}
            Give both objects the same unique name beginning with !!.
          </p>
          <Entry says="Rename both objects" value={name} onChange={rename} hint="!!Revenue" />
          <Press
            says="Pair objects"
            look="plain"
            off={!valid}
            onPress={() => {
              const matches = [{ from: previous.id + '/' + from.id, to: slide.id + '/' + to.id, renameBoth: name }]
              if (view.edit([setSlide(slide.id, { transition: 'morph', matches })], 'Pair objects for morph'))
                rename('')
            }}
          />
        </>
      )}
    </Part>
  )
}
