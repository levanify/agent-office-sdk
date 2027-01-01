import { type ReactNode } from 'react'
import { readAs, isRefusal, refuse } from '@office/core'
import { Part, Press, usePart, useRead } from '@office/draw/editor'
import { Result, Schema } from 'effect'
import { inspectFormatting, replayInput } from '../changing/formatting-recipe.ts'
import { locate } from '../changing/where.ts'
import { whyProtected } from '../changing/writing.ts'
import { quotedSheet } from '../model/address.ts'
import { boxIn, crosses } from '../model/boxes.ts'
import type { FormatRecorder } from './format-recorder.ts'
import type { Open } from './panel-fields.tsx'
import { recordOperations } from './raw-edits.ts'
import type { WorkbookReader } from '../model/workbook.ts'

function imported(text: string): unknown {
  try {
    return Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(text))
  } catch {
    return refuse('invalid', 'Enter a JSON list of formatting steps')
  }
}
function permission(book: WorkbookReader, me: string | undefined, range: string): string | undefined {
  const found = locate(book, range)
  if (isRefusal(found)) return found.message
  const { sheet, box } = found
  for (const policy of sheet.parts.rangePolicies ?? []) {
    const held = boxIn(sheet, policy.area)
    if (
      held === undefined ||
      held.toRow < held.fromRow ||
      held.toColumn < held.fromColumn ||
      (crosses(held, box) && !policy.grants.some((id) => id === me))
    )
      return 'A range rule prevents this change'
  }
  return whyProtected(sheet, 'formatCells', 'replaying recorded formatting')?.message
}
function Preview({ view, text }: Open & { readonly text: string }): ReactNode {
  const { sheetName, address } = usePart(view.followers, 'state', () => view.look)
  const target = quotedSheet(sheetName) + '!' + address
  const parsed = readAs(replayInput, { action: 'replay', steps: imported(text), parameters: { target } })
  const actual = Result.isSuccess(parsed) ? inspectFormatting(parsed.success.steps, target) : undefined
  const { shown, begun } = useRead(view.host, ({ reader, me }) => ({
    shown:
      actual === undefined || isRefusal(actual)
        ? []
        : actual.map(({ range, edit: _edit, ...style }) => ({
            range,
            style: JSON.stringify(style),
            issue: permission(reader, me?.id, range),
          })),
    begun: view.begun,
  }))
  if (Result.isFailure(parsed) || actual === undefined)
    return <p role="alert">Use a list of 1 to 64 visual formatting steps with relative addresses such as A1.</p>
  if (isRefusal(actual)) return <p role="alert">{actual.message}</p>
  return (
    <>
      <ol aria-label="Formats to replay">
        {shown.map(({ range, style, issue }, index) => (
          <li key={String(index) + range}>
            <strong>{range}</strong>
            <div>{style}</div>
            {issue === undefined ? null : <div role="alert">{issue}</div>}
          </li>
        ))}
      </ol>
      <Press
        says="Replay formatting"
        off={shown.some((step) => step.issue !== undefined)}
        onPress={() => {
          view.edit([recordOperations(parsed.success.steps, target)], 'Replay formatting', begun)
        }}
      />
    </>
  )
}
export function RecorderPanel({ view, recorder }: Open & { readonly recorder: FormatRecorder }): ReactNode {
  const state = usePart(recorder.followers, 'recording', () => recorder.state)
  const enabled = usePart(
    view.followers,
    'state',
    () => view.canEdit && view.can('recordOperations') && view.can('setStyle'),
  )
  if (!enabled) return null
  return (
    <Part title="Formatting recorder">
      {state.kind === 'recording' ? (
        <>
          <div role="status">Recording formats · {state.edits.length} steps</div>
          {state.message === undefined ? null : <p role="alert">Step skipped. {state.message}</p>}
          <Press says="Stop recording" onPress={recorder.stop} />
        </>
      ) : (
        <>
          {state.text === '' ? (
            <Press says="Record formatting" onPress={recorder.start} />
          ) : (
            <Preview view={view} text={state.text} />
          )}
          <label className="ao-stack">
            Formatting steps
            <textarea
              className="ao-input"
              rows={state.text === '' ? 2 : 5}
              spellCheck={false}
              value={state.text}
              maxLength={262144}
              onChange={(event) => {
                recorder.replace(event.currentTarget.value)
              }}
            />
          </label>
        </>
      )}
      {state.kind === 'recording' || state.text !== '' ? (
        <Press
          says="Discard recording"
          look="plain"
          onPress={() => {
            recorder.replace('')
          }}
        />
      ) : null}
    </Part>
  )
}

export function RecordingStatus({ view, recorder }: Open & { readonly recorder: FormatRecorder }): ReactNode {
  const state = usePart(recorder.followers, 'recording', () => recorder.state)
  const notice = usePart(view.followers, 'state', () => view.panel !== 'format' && view.canEdit)
  return notice && state.kind === 'recording' ? (
    <Press
      says={'Recording formats · ' + String(state.edits.length)}
      onPress={() => {
        view.openPanel('format')
      }}
    />
  ) : null
}
