import { useState, type KeyboardEvent, type MouseEvent, type ReactNode } from 'react'
import { IconPress, Menu, letterAt, usePart, useRead } from '@office/draw/editor'
import { CellCheckbox } from './cell-checkbox.tsx'
import { wordsOfCell } from './cell-words.ts'
import { nameOfChoice } from './choice-name.ts'
import { run } from './commands.ts'
import { Words } from './field-paint.tsx'
import { visibleNames } from './named-cells.ts'
import { findPlace } from './find-place.ts'
import type { SheetView } from './sheet-view.ts'
import { fieldOf } from './states/sheet-editor.ts'

interface Open {
  readonly view: SheetView
}
function NameBox({ view }: Open): ReactNode {
  const name = usePart(view.followers, 'state', () => nameOfChoice(view)),
    [typed, setTyped] = useState<string>()
  const sheet = usePart(view.followers, 'state', () => view.sheet.id)
  const names = useRead(view.host, ({ reader }) => visibleNames(reader, sheet).slice(0, 200)),
    press = (event: KeyboardEvent<HTMLInputElement>): void => {
      if (event.key === 'Escape') {
        setTyped(undefined)
        view.takeKeys()
      }
      if (event.key !== 'Enter') return
      event.preventDefault()
      const wrong = findPlace(view, event.currentTarget.value)
      setTyped(undefined)
      if (wrong !== undefined) view.say(wrong)
      view.takeKeys()
    }
  return (
    <div className="ao-name-box">
      <input
        aria-label="Go to a cell or a name"
        spellCheck={false}
        value={typed ?? name}
        onFocus={(event) => {
          event.currentTarget.select()
        }}
        onChange={(event) => {
          setTyped(event.currentTarget.value)
        }}
        onBlur={() => {
          setTyped(undefined)
        }}
        onKeyDown={press}
      />
      <Menu
        says="Names in this file"
        icon="down"
        items={[
          ...names.map((n) => ({
            says: n.name,
            onPress: () => {
              const wrong = findPlace(view, n.name)
              if (wrong !== undefined) view.say(wrong)
            },
          })),
          {
            says: 'Manage names',
            icon: 'settings',
            lineAbove: names.length > 0,
            onPress: () => {
              run(view, 'names')
            },
          },
        ]}
      />
    </div>
  )
}
export function FormulaBar({ view }: Open): ReactNode {
  const field = usePart(view.followers, 'state', () => fieldOf(view.state)),
    look = usePart(view.followers, 'state', () => view.look),
    written = usePart(view.followers, 'state', () => wordsOfCell(view.book, view.sheet, view.look.choice.active)),
    text = field?.text ?? written,
    protectedHere = field === undefined && look.style.hidden && look.parts.protection !== null
  const begin = (event: MouseEvent<HTMLElement>): void => {
    event.preventDefault()
    const caret = letterAt(event.currentTarget, event) ?? text.length
    if (field === undefined) view.typing.typeIn(undefined, 'bar', Math.min(caret, text.length))
    else {
      view.send({ kind: 'type', with: { kind: 'place', place: 'bar' } })
      view.send({
        kind: 'type',
        with: { kind: 'caret', from: Math.min(caret, text.length), to: Math.min(caret, text.length) },
      })
      view.takeKeys()
    }
  }
  const keep = (event: MouseEvent): void => {
    event.preventDefault()
  }
  return (
    <div data-round="bar" className="ao-formula-bar">
      <NameBox view={view} />
      <div className="ao-formula-keys" onMouseDown={keep}>
        {field === undefined ? (
          <IconPress
            says="Functions"
            icon="sum"
            off={!look.canEdit}
            onPress={() => {
              run(view, 'functions')
            }}
          />
        ) : (
          <>
            <IconPress
              says="Leave it as it was"
              icon="close"
              onPress={() => {
                view.send({ kind: 'cancel' })
              }}
            />
            <IconPress
              says="Put it in the cell"
              icon="check"
              onPress={() => {
                view.typing.finish()
              }}
            />
          </>
        )}
      </div>
      <CellCheckbox view={view} />
      <div className="ao-formula-room">
        <div
          className="ao-formula"
          data-typing={field === undefined ? 'no' : field.place === 'bar' ? 'here' : 'cell'}
          onMouseDown={look.canEdit ? begin : undefined}
        >
          {protectedHere ? '' : <Words text={text} caret={field?.to ?? -1} />}
          {'\u200b'}
        </div>
      </div>
    </div>
  )
}
