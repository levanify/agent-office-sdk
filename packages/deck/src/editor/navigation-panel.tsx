import { setNavigation } from './raw-edits.ts'
import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Part, Press, usePart } from '@office/draw/editor'
import { navigationFor, type NavigationAction } from '../model/navigation.ts'
import { findPlace } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import type { Open } from './panel-fields.tsx'

interface ActionField extends Open {
  readonly deck: DeckReader
  readonly at: string
  readonly trigger: 'click' | 'hover'
  readonly current: NavigationAction | undefined
  readonly slides: number
  readonly off: boolean
}
function Trigger({ view, deck, at, trigger, current, slides, off }: ActionField): ReactNode {
  const initial =
    current === undefined ? 'none' : 'slide' in current ? current.slide : 'return' in current ? 'return' : 'sequence'
  const [editing, setEditing] = useState(initial === 'sequence')
  const [text, setText] = useState(
    current !== undefined && 'sequence' in current ? current.sequence.map((s) => s.slice(6)).join(', ') : '',
  )
  const values = text.split(',').map((s) => s.trim())
  const valid = values.length <= 1000 && values.every((s) => /^[1-9]\d*$/.test(s) && Number(s) <= slides)
  const save = (action: NavigationAction | null): void => {
    view.edit([setNavigation(at, trigger, action)], 'Set ' + trigger + ' action')
  }
  const choose = (choice: string): void => {
    setEditing(choice === 'sequence')
    if (choice !== 'sequence' && choice !== initial)
      save(choice === 'none' ? null : choice === 'return' ? { return: true } : { slide: choice })
  }
  const options = [
    { value: 'none', says: 'No slide action' },
    { value: 'return', says: 'Return to previous slide' },
    { value: 'sequence', says: 'Play a sequence' },
    ...deck.slides.map((slide, index) => {
      const value = 'Slide ' + (index + 1)
      const hidden = deck.tree(slide.path)?.attributes['show']
      return { value, says: hidden === '0' || hidden === 'false' ? value + ' (hidden)' : value }
    }),
  ]
  return (
    <>
      <Chosen
        says={'On ' + trigger}
        options={options}
        value={editing ? 'sequence' : initial}
        off={off}
        onChoose={choose}
      />
      {editing && !off ? (
        <>
          <Entry
            says={trigger === 'click' ? 'Click sequence' : 'Hover sequence'}
            value={text}
            hint="4, 2, 5"
            onChange={setText}
          />
          <p className="ao-quiet">List slide numbers separated by commas. The show returns here at the end.</p>
          <Press
            says={'Save ' + trigger + ' sequence'}
            look="plain"
            off={!valid}
            onPress={() => save({ sequence: values.map((n) => 'Slide ' + n) })}
          />
        </>
      ) : null}
    </>
  )
}
export function NavigationPanel({ view }: Open): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look)
  const [chosen] = look.shapes
  if (chosen === undefined || look.shapes.length !== 1 || !view.can('setNavigation')) return null
  const { deck } = view,
    at = look.slide + '/' + chosen.id,
    shape = findPlace(deck, at)?.shape?.shown
  if (shape === undefined) return null
  const { navigation } = navigationFor(deck, shape)
  return (
    <Part title="Slide actions">
      {(['click', 'hover'] as const).map((trigger) => (
        <Trigger
          key={at + trigger + JSON.stringify(navigation?.[trigger])}
          view={view}
          deck={deck}
          at={at}
          trigger={trigger}
          current={navigation?.[trigger]}
          off={!look.canEdit}
          slides={look.slides}
        />
      ))}
    </Part>
  )
}
