import { useState, type ReactNode } from 'react'
import { Icon } from '@office/draw/editor'
import { takesKeys } from '../host/keys-taken.ts'
import type { ChatSession } from '../session/chat-session.ts'
import { standing } from '../session/edits-typed.ts'
import type { Look, Typed, Viewing } from '../states/viewing.ts'

const short = (text: string): string => (text.length > 80 ? `${text.slice(0, 79)}…` : text),
  quoted = (text: string): string => (text === '' ? 'empty' : `“${short(text)}”`)
function Waits({
  session,
  typed,
  where,
}: {
  readonly session: ChatSession
  readonly typed: Typed
  readonly where: string
}): ReactNode {
  const { asks, number, text } = typed
  if (asks === undefined) return null
  const says =
    asks.kind === 'changed'
      ? `Somebody changed ${where} while you were typing. It is ${quoted(asks.now)} now. You typed ${quoted(text)}.`
      : asks.kind === 'link'
        ? `This text holds a number that comes from another file. Your text would cut that link.`
        : asks.message
  const yes =
      asks.kind === 'changed'
        ? 'Use mine'
        : asks.kind === 'link'
          ? 'Change it anyway'
          : asks.again
            ? 'Send again'
            : undefined,
    no = asks.kind === 'changed' ? 'Keep theirs' : 'Leave it'
  return (
    <div className="chat-asks" role="alertdialog" aria-label={where} aria-describedby={`asks-${number}`}>
      <p id={`asks-${number}`}>{says}</p>
      <span className="chat-answers">
        <button
          type="button"
          className="chat-press"
          onClick={() => {
            session.answer(number, false)
          }}
        >
          {no}
        </button>
        {yes === undefined ? null : (
          <button
            type="button"
            className="chat-press"
            data-look="main"
            onClick={() => {
              session.answer(number, true)
            }}
          >
            {yes}
          </button>
        )}
      </span>
    </div>
  )
}
function Question({
  session,
  where,
  done,
}: {
  readonly session: ChatSession
  readonly where: string
  readonly done: () => void
}): ReactNode {
  const [text, setText] = useState('')
  return (
    <form
      className="chat-question"
      onSubmit={(event) => {
        event.preventDefault()
        if (text.trim() !== '') {
          void session.ask(text.trim())
          done()
        }
      }}
    >
      <input
        ref={takesKeys}
        className="chat-input"
        aria-label={`Your question about ${where}`}
        placeholder={`Ask about ${where}`}
        value={text}
        maxLength={2_000}
        onChange={(event) => {
          setText(event.target.value)
        }}
        onKeyDown={(event) => {
          if (event.key === 'Escape') done()
        }}
      />
      <button type="submit" className="chat-press" data-look="main" disabled={text.trim() === ''}>
        Send
      </button>
    </form>
  )
}

interface StripProps {
  readonly session: ChatSession
  readonly viewing: Viewing
  readonly look: Look
  readonly canAsk: boolean
}
export function ChoiceStrip({ session, viewing, look, canAsk }: StripProps): ReactNode {
  const [isAsking, setAsking] = useState(false),
    { chosen, field, waiting } = viewing,
    { part, mayEdit } = look,
    here = chosen === undefined ? undefined : standing(part, chosen),
    isGrid = part.grid !== undefined
  const name =
      chosen === undefined || here === undefined
        ? part.name
        : isGrid
          ? chosen
          : here.place.slice(here.place.indexOf('/') + 1),
    hint = mayEdit
      ? isGrid
        ? 'Choose a cell to change it'
        : 'Choose a text to change it'
      : 'You can look at this file, not change it'
  const meanwhile =
    field !== undefined && here !== undefined && here.text !== field.before
      ? `Changed meanwhile. It is ${quoted(here.shown)} now.`
      : undefined
  const isSending = waiting.some((w) => w.asks === undefined),
    asking = waiting.filter((w) => w.asks !== undefined)
  return (
    <div className="chat-strip">
      {asking.map((typed) => (
        <Waits
          key={typed.number}
          session={session}
          typed={typed}
          where={isGrid ? typed.spot : (standing(typed.look.part, typed.spot)?.place ?? 'this text')}
        />
      ))}
      {isAsking ? (
        <Question
          session={session}
          where={name}
          done={() => {
            setAsking(false)
          }}
        />
      ) : (
        <div className="chat-choice">
          {here === undefined || chosen === undefined ? (
            <span className="chat-soft">{hint}</span>
          ) : (
            <>
              <b className="chat-name" title={here.place}>
                {name}
              </b>
              <span className="chat-content" data-formula={isGrid && here.text.startsWith('=') ? 'yes' : undefined}>
                {meanwhile ??
                  here.why ??
                  (field === undefined
                    ? here.text
                    : isGrid
                      ? 'Enter saves it, Escape leaves it'
                      : 'Click beside it to save, Escape leaves it')}
              </span>
            </>
          )}
          {isSending ? (
            <span className="chat-soft" role="status">
              Saving
            </span>
          ) : null}
          {field === undefined ? null : (
            <button type="button" className="chat-press" data-look="main" onClick={session.send}>
              Save
            </button>
          )}
          {field !== undefined ||
          here === undefined ||
          chosen === undefined ||
          !mayEdit ||
          here.why !== undefined ? null : (
            <button
              type="button"
              className="chat-press"
              onClick={() => {
                session.does({ kind: 'begin', spot: chosen, text: here.text, before: here.text })
              }}
            >
              Change
            </button>
          )}
          {!canAsk || field !== undefined ? null : (
            <button
              type="button"
              className="chat-press"
              aria-label={`Ask about ${name}`}
              onClick={() => {
                setAsking(true)
              }}
            >
              <Icon name="comment" />
              <span className="chat-wide">Ask about this</span>
            </button>
          )}
        </div>
      )}
    </div>
  )
}
