import type { ReactNode } from 'react'
import { Icon, type IconName } from '@office/draw/editor'
import { useStore } from '../hooks/use-store.ts'
import type { ChatSession } from './session/chat-session.ts'
import { ChoiceStrip } from './shown/choice-strip.tsx'
import { PageShown } from './shown/page-shown.tsx'
import { SheetShown } from './shown/sheet-shown.tsx'
import type { Look, Viewing } from './states/viewing.ts'

const kinds: Readonly<Record<string, IconName>> = { spreadsheet: 'sheet', deck: 'deck', document: 'doc' },
  arrows = [
    ['above', 'up', 'Rows above'],
    ['below', 'down', 'Rows below'],
    ['left', 'left', 'Columns to the left'],
    ['right', 'right', 'Columns to the right'],
  ] as const
const turnWords: Readonly<Record<string, string>> = { spreadsheet: 'Sheet', deck: 'Slide', document: 'Page' },
  outwards = 'M9 3h4v4M13 3 7.500 8.500M11 9.500V13H3V5h3.500',
  larger = 'M9.500 2.500h4v4M6.500 13.500h-4v-4M13.500 2.500 9 7M2.500 13.500 7 9',
  smaller = 'M13 7H9V3M3 9h4v4M9 7l4.500-4.500M7 9l-4.500 4.500'
function Mark({ path }: { readonly path: string }): ReactNode {
  return (
    <svg className="ao-icon" viewBox="0 0 16 16" aria-hidden="true">
      <path d={path} />
    </svg>
  )
}

function Foot({
  session,
  look,
  viewing,
}: {
  readonly session: ChatSession
  readonly look: Look
  readonly viewing: Viewing
}): ReactNode {
  const {
      type,
      part: { turns, further, name, notExact, grid },
      old,
    } = look,
    word = turnWords[type] ?? 'Page'
  const turn = (says: string, icon: IconName, place: string | undefined, needed: boolean): ReactNode =>
    !needed ? null : (
      <button
        key={says}
        type="button"
        className="chat-press"
        data-look="icon"
        aria-label={says}
        title={says}
        disabled={place === undefined || viewing.isTurning}
        onClick={() => {
          if (place !== undefined) session.turnTo(place)
        }}
      >
        <Icon name={icon} />
      </button>
    )
  if (
    turns.of === 1 &&
    old.length + notExact.length === 0 &&
    !viewing.isBehind &&
    arrows.every(([way]) => further[way] === undefined)
  )
    return null
  return (
    <footer className="chat-foot">
      <nav aria-label={`${word}s`}>
        {turn(`${word} before`, 'left', turns.before, turns.of > 1)}
        <span className="chat-turn" aria-live="polite">
          {grid === undefined ? `${word} ${turns.number}` : name.length > 28 ? `${name.slice(0, 27)}…` : name}
          {turns.of > 1 ? (
            <span className="chat-soft">
              {grid === undefined ? ` of ${turns.of}` : ` ${turns.number} of ${turns.of}`}
            </span>
          ) : null}
        </span>
        {turn(`${word} after`, 'right', turns.after, turns.of > 1)}
      </nav>
      {arrows.some(([way]) => further[way] !== undefined) ? (
        <nav className="chat-further" aria-label="More of this sheet">
          {arrows.map(([way, icon, says]) => turn(says, icon, further[way], true))}
        </nav>
      ) : null}
      <span className="chat-spread" />
      {old.length === 0 ? null : (
        <span
          className="chat-note"
          data-bad="yes"
          title={old
            .slice(0, 20)
            .map((o) => o.place)
            .join(', ')}
        >
          {old.length === 1 ? '1 number is not current' : `${old.length} numbers are not current`}
        </span>
      )}
      {notExact.length === 0 ? null : (
        <span className="chat-note" title={notExact.join('. ')}>
          Drawn simpler than in Office
        </span>
      )}
      {viewing.isBehind ? (
        <span className="chat-note" data-bad="yes" role="status">
          Not up to date{' '}
          <button type="button" className="chat-link" onClick={session.tryAgain}>
            Try again
          </button>
        </span>
      ) : null}
    </footer>
  )
}

export function FileInChat({ session }: { readonly session: ChatSession }): ReactNode {
  const { viewing, address, canOpen, canAsk, canFill, mode, isDraft } = useStore(session.now),
    { stage, says, done } = viewing,
    look = stage.kind === 'shown' ? stage.look : undefined,
    isFull = mode === 'fullscreen',
    kind = kinds[look?.type ?? '']
  return (
    <main
      ref={session.sized}
      className="chat"
      data-mode={isFull ? 'full' : 'inline'}
      aria-busy={stage.kind === 'starting' || viewing.isTurning}
    >
      <header className="chat-head">
        <span className="chat-kind" data-kind={look?.type}>
          <Icon name={kind ?? 'file'} />
        </span>
        <h1 className="chat-title" title={look?.title}>
          {look === undefined ? 'Agent Office' : look.title}
        </h1>
        {isDraft ? <span className="chat-tag">Draft</span> : null}
        {done.length === 0 ? null : (
          <button type="button" className="chat-press" aria-label="Undo" onClick={session.undo}>
            <Icon name="undo" />
            <span className="chat-wide">Undo</span>
          </button>
        )}
        {!canFill ? null : (
          <button
            type="button"
            className="chat-press"
            data-look="icon"
            aria-label={isFull ? 'Back to the chat' : 'Full screen'}
            title={isFull ? 'Back to the chat' : 'Full screen'}
            onClick={() => void session.fill()}
          >
            <Mark path={isFull ? smaller : larger} />
          </button>
        )}
        {!canOpen || address === undefined ? null : (
          <button
            type="button"
            className="chat-press"
            data-look="plain"
            onClick={session.open}
            aria-label="Open in Agent Office"
          >
            <Mark path={outwards} />
            <span className="chat-wide">Open in Agent Office</span>
          </button>
        )}
      </header>
      {stage.kind === 'starting' ? (
        <div className="chat-empty" role="status">
          <span className="chat-soft">Opening the file</span>
          <i />
          <i />
          <i />
        </div>
      ) : null}
      {stage.kind === 'said' ? (
        <div className="chat-empty" role="alert">
          <p>{stage.says}</p>
          {stage.mayTry ? (
            <button type="button" className="chat-press" data-look="plain" onClick={session.tryAgain}>
              Try again
            </button>
          ) : null}
        </div>
      ) : null}
      {look === undefined ? null : look.part.grid === undefined ? (
        <PageShown key={look.part.place} session={session} viewing={viewing} look={look} />
      ) : (
        <SheetShown key={look.part.place} session={session} viewing={viewing} look={look} grid={look.part.grid} />
      )}
      {look === undefined ? null : <ChoiceStrip session={session} viewing={viewing} look={look} canAsk={canAsk} />}
      {says === undefined ? null : (
        <p className="chat-says" data-bad={says.isBad === true ? 'yes' : undefined} role="status">
          {says.text}
          {says.link === undefined ? null : canOpen && says.isBad !== true ? (
            <button
              type="button"
              className="chat-link"
              onClick={() => {
                if (says.link !== undefined) void session.openAt(says.link)
              }}
            >
              Open
            </button>
          ) : (
            <span className="chat-address">{says.link}</span>
          )}
        </p>
      )}
      {look === undefined ? null : <Foot session={session} look={look} viewing={viewing} />}
      {canOpen || address === undefined ? null : (
        <p className="chat-says">
          To open it in Agent Office, copy this address: <span className="chat-address">{address}</span>
        </p>
      )}
    </main>
  )
}
