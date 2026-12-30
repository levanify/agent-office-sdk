import type { CSSProperties, ReactNode } from 'react'
import { bringInSight } from '../host/keys-taken.ts'
import type { ChatSession } from '../session/chat-session.ts'
import { standing } from '../session/edits-typed.ts'
import type { Frame, Look, Part, TextSpot, Viewing } from '../states/viewing.ts'
import { Field } from './field.tsx'

const percent = (part: number, whole: number): string => `${(part / whole) * 100}%`,
  sides: Readonly<Record<string, 'left' | 'center' | 'right' | 'justify'>> = {
    left: 'left',
    centre: 'center',
    right: 'right',
    justify: 'justify',
  },
  heights: Readonly<Record<string, 'center' | 'end'>> = { middle: 'center', bottom: 'end' }
const placed = ({ x, y, width, height }: Frame, { width: wide, height: high }: Part): CSSProperties => ({
  left: percent(x, wide),
  top: percent(y, high),
  width: percent(width, wide),
  height: percent(height, high),
})
function fieldStyle({ frame, wording }: TextSpot, { width, height }: Part): CSSProperties {
  const left = Math.max(0, frame.x / width) * 100,
    wide = Math.min(100 - left, (frame.width / width) * 100)
  return {
    left: `min(${left}%, 100% - 230px)`,
    top: percent(frame.y, height),
    width: `max(${wide}%, 220px)`,
    minHeight: percent(frame.height, height),
    fontSize: `max(14px, ${(wording.size / width) * 100}cqw)`,
    fontWeight: wording.bold ? 700 : 400,
    textAlign: sides[wording.align] ?? 'left',
    alignContent: heights[wording.anchor ?? ''],
  }
}

interface PageProps {
  readonly session: ChatSession
  readonly viewing: Viewing
  readonly look: Look
}
export function PageShown({ session, viewing, look }: PageProps): ReactNode {
  const { part, mayEdit, title, type } = look,
    { chosen, field, waiting } = viewing,
    its = field === undefined ? undefined : part.spots.find((s) => s.id === field.spot),
    marked = part.spots.find((s) => s.id === chosen)
  const press = (spot: TextSpot): void => {
    if (field !== undefined) return
    const now = standing(part, spot.id)
    if (chosen === spot.id && mayEdit && now !== undefined && spot.why === undefined)
      session.does({ kind: 'begin', spot: spot.id, text: now.text, before: now.text })
    else session.does({ kind: 'choose', spot: spot.id })
  }
  return (
    <div className="chat-scroll" data-scrolls="yes" data-kind={type}>
      <div
        className="chat-page"
        style={{ aspectRatio: part.width / part.height, maxWidth: `calc(var(--tall) * ${part.width / part.height})` }}
      >
        <img className="chat-drawing" src={part.picture} alt={`${title}, ${part.name}`} />
        {part.spots.map((spot) => (
          <button
            key={spot.id}
            type="button"
            className="chat-spot"
            data-may={mayEdit && spot.why === undefined ? 'yes' : undefined}
            aria-pressed={spot.id === chosen}
            aria-label={`${spot.kind}: ${spot.text === '' ? 'empty' : spot.text}`}
            style={placed(spot.frame, part)}
            onClick={() => {
              press(spot)
            }}
          />
        ))}
        {waiting.map((typed) => {
          const at = part.spots.find((s) => s.id === typed.spot)
          return at === undefined ? null : (
            <span
              key={typed.number}
              className="chat-typed"
              data-lines="yes"
              data-asks={typed.asks === undefined ? undefined : 'yes'}
              style={{ ...fieldStyle(at, part), minHeight: percent(at.frame.height, part.height) }}
            >
              {typed.text}
            </span>
          )
        })}
        {marked === undefined || field !== undefined ? null : (
          <span
            key={marked.id}
            ref={bringInSight}
            className="chat-chosen"
            data-may={mayEdit && marked.why === undefined ? 'yes' : undefined}
            style={placed(marked.frame, part)}
          />
        )}
        {its === undefined || field === undefined ? null : (
          <Field
            session={session}
            text={field.text}
            says={`New text for ${its.kind}`}
            lines
            style={fieldStyle(its, part)}
          />
        )}
      </div>
    </div>
  )
}
