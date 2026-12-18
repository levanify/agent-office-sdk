import type { ClipboardEvent, KeyboardEvent, ReactNode } from 'react'
import type { Frame } from '../../model/drawing.ts'
import { wayRound } from '../hooks/go-round.ts'
import { usePart } from '../hooks/use-part.ts'
import type { Writer } from './writer.ts'

interface Open { readonly writer: Writer; readonly says: string; readonly mayWrite: boolean; readonly onKeys?: (event: KeyboardEvent<HTMLTextAreaElement>) => boolean }
export function WritingField({ writer, says, mayWrite, onKeys }: Open): ReactNode {
  const mark = usePart(writer.followers, 'frame', () => writer.mark), { field } = writer
  const take = (event: ClipboardEvent, cut: boolean): void => {
    event.preventDefault()
    const clip = writer.copy()
    if (clip === undefined) return
    event.clipboardData.setData('text/plain', clip.text)
    if (clip.html !== '') event.clipboardData.setData('text/html', clip.html)
    if (cut) writer.eraseChosen()
  }
  const paste = (event: ClipboardEvent): void => { event.preventDefault(); writer.paste({ text: event.clipboardData.getData('text/plain'), html: event.clipboardData.getData('text/html') }, [...event.clipboardData.files]) }
  const press = (event: KeyboardEvent<HTMLTextAreaElement>): void => { if (event.nativeEvent.isComposing || onKeys?.(event) !== true) writer.pressed(event) }
  return <>
    <textarea ref={field} className="ao-writing-field" style={mark === undefined ? undefined : { left: mark.x, top: mark.y, height: mark.height }} aria-label={says} aria-description={wayRound} aria-multiline="true" readOnly={!mayWrite} spellCheck={false} autoComplete="off" autoCorrect="off" autoCapitalize="off" rows={1}
      onKeyDown={press} onInput={writer.fieldChanged} onSelect={writer.selected} onCompositionStart={writer.composeBegan} onCompositionEnd={writer.composeEnded} onCopy={(event) => { take(event, false) }} onCut={(event) => { take(event, mayWrite) }} onPaste={paste} />
    {mayWrite ? <><Caret writer={writer} /><Composed writer={writer} /></> : null}
  </>
}
function Caret({ writer }: { readonly writer: Writer }): ReactNode {
  const mark = usePart(writer.followers, 'frame', () => writer.mark), state = usePart(writer.followers, 'state', () => writer.state), shown = usePart(writer.followers, 'state', () => writer.focused && writer.nothingChosen)
  return mark === undefined || !shown ? null : <div key={`${state.head.block} ${state.head.at} ${state.draft?.text ?? ''}`} className="ao-caret" style={{ left: mark.x, top: mark.y, height: mark.height }} aria-hidden="true" />
}
function Composed({ writer }: { readonly writer: Writer }): ReactNode {
  const mark = usePart(writer.followers, 'frame', () => writer.mark), text = usePart(writer.followers, 'state', () => writer.composed)
  return mark === undefined || text === '' ? null : <div className="ao-composed" style={{ left: mark.x, top: mark.y, fontSize: mark.height * 0.8, lineHeight: `${mark.height}px` }} aria-hidden="true">{text}</div>
}
export interface OtherCaretShown { readonly key: string; readonly name: string; readonly colour: string; readonly frame: Frame }
export function OtherCarets({ carets }: { readonly carets: readonly OtherCaretShown[] }): ReactNode {
  return carets.map(({ key, name, colour, frame }) => <div key={key} className="ao-other-caret" style={{ left: frame.x, top: frame.y, height: frame.height, background: colour }}><span key={`${frame.x} ${frame.y}`} style={{ background: colour }}>{name}</span></div>)
}
