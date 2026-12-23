import type { ClipboardEvent, ReactNode } from 'react'
import { leavesMenu, usePart, wayRound } from '@office/draw/editor'
import { writeBox } from '../model/address.ts'
import { spaceTurnsCheckbox } from './checkbox-here.ts'
import { pasteClip, takeCopy } from './copying.ts'
import { Words } from './field-paint.tsx'
import { callAt, inputNow, wordsIn } from './formula-words.ts'
import { openCellMenu, pressed } from './grid-keys.ts'
import { cellId } from './reader-copy.tsx'
import type { SheetView } from './sheet-view.ts'
import { fieldOf } from './states/sheet-editor.ts'

interface Open {
  readonly view: SheetView
  readonly id: string
}
const none = '\u200b'
export function CellText({ view }: { readonly view: SheetView }): ReactNode {
  const place = usePart(view.followers, 'frame', () => view.place),
    field = usePart(view.followers, 'state', () => fieldOf(view.state))
  if (place === undefined) return null
  const { x, y, width, height, room, seen, style } = place
  return (
    <div
      className="ao-cell-text"
      data-typing={field === undefined ? 'no' : seen ? 'yes' : 'away'}
      data-here={field?.place === 'bar' ? 'no' : 'yes'}
      style={{ ...style, left: x, top: y, minWidth: width - 1, maxWidth: room, minHeight: height }}
      aria-hidden="true"
    >
      {field === undefined ? null : <Words text={field.text} caret={field.to} />}
      {none}
    </div>
  )
}
export function Field({ view, id }: Open): ReactNode {
  const typing = usePart(view.followers, 'state', () => fieldOf(view.state)),
    choice = usePart(view.followers, 'state', () => view.state.choice),
    place = usePart(view.followers, 'frame', () => view.place),
    listed = usePart(view.followers, 'state', () => view.typing.suggestions?.index),
    { active } = choice,
    canEdit = usePart(view.followers, 'state', () => view.canEdit),
    name = writeBox({ fromRow: active.row, toRow: active.row, fromColumn: active.column, toColumn: active.column }),
    bar = typing?.place === 'bar' || place === undefined,
    { field } = view.typing
  const take = (event: ClipboardEvent, cut: boolean): void => {
    if (typing !== undefined) return
    event.preventDefault()
    const clip = takeCopy(view, cut)
    if (clip === undefined) return
    event.clipboardData.setData('text/plain', clip.text)
    event.clipboardData.setData('text/html', clip.html)
  }
  const paste = (event: ClipboardEvent): void => {
    if (typing !== undefined) return
    event.preventDefault()
    pasteClip(
      view,
      { text: event.clipboardData.getData('text/plain'), html: event.clipboardData.getData('text/html') },
      {},
    )
  }
  return (
    <textarea
      ref={field}
      className="ao-sheet-field"
      data-typing={typing === undefined ? 'no' : bar || place.seen ? 'yes' : 'away'}
      data-bar={bar ? 'yes' : 'no'}
      style={bar ? undefined : place.style}
      aria-label={`Cell ${name}`}
      aria-description={wayRound}
      aria-activedescendant={
        typing === undefined ? cellId(id, active) : listed === undefined ? undefined : `${id}-choice-${listed}`
      }
      aria-controls={listed === undefined ? `${id}-cells` : `${id}-choices`}
      readOnly={!canEdit}
      spellCheck={false}
      autoComplete="off"
      autoCorrect="off"
      autoCapitalize="off"
      rows={1}
      onKeyDown={(event) => {
        if (!leavesMenu(event) && !spaceTurnsCheckbox(view, event)) pressed(view, event)
      }}
      onContextMenu={(event) => {
        if (typing === undefined) {
          event.preventDefault()
          openCellMenu(view)
        }
      }}
      onCompositionStart={() => {
        view.typing.composes(true)
      }}
      onCompositionEnd={() => {
        view.typing.composes(false)
      }}
      onInput={view.typing.fieldChanged}
      onSelect={view.typing.caretMoved}
      onCopy={(event) => {
        take(event, false)
      }}
      onCut={(event) => {
        take(event, view.canEdit)
      }}
      onPaste={paste}
    />
  )
}
export function Help({ view, id }: Open): ReactNode {
  const typing = usePart(view.followers, 'state', () => fieldOf(view.state))
  const found = usePart(view.followers, 'state', () => view.typing.suggestions)
  if (typing === undefined || !/^[=+-]/.test(typing.text)) return null
  const call = callAt(wordsIn(typing.text), typing.to)
  if (found !== undefined)
    return (
      <div className="ao-sheet-help" role="listbox" id={`${id}-choices`} aria-label="Functions and names">
        {found.list.map((one, i) => (
          <button
            key={one.text}
            type="button"
            role="option"
            id={`${id}-choice-${i}`}
            aria-selected={i === found.index}
            className="ao-suggestion"
            onMouseDown={(event) => {
              event.preventDefault()
            }}
            onClick={() => {
              view.typing.accept(one)
            }}
          >
            <b>{one.text}</b>
            {i === found.index ? <span>{one.says}</span> : null}
          </button>
        ))}
      </div>
    )
  if (call === undefined) return null
  const now = inputNow(call)
  return (
    <div className="ao-sheet-help ao-inputs" role="note">
      <p>
        <b>{call.help.name}</b>(
        {call.help.inputs.map((input, i) => (
          <span key={`${i} ${input}`}>
            {i === 0 ? '' : ', '}
            <span data-now={i === now ? 'yes' : undefined}>{input}</span>
          </span>
        ))}
        )
      </p>
      <p className="ao-quiet">{call.help.says}</p>
    </div>
  )
}
