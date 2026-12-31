import { readAs, type FileHost, type RawEdit } from '@office/core'
import { useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { Result, Schema } from 'effect'
import type { PdfDocument } from '../model/pdf-document.ts'
import { Frame, Story, StoryText, fits } from '../model/text-box.ts'
import { Target } from '../model/outline.ts'
import { Styles } from '../model/text-style.ts'

interface Props {
  readonly host: FileHost<PdfDocument>
  readonly page: number
  readonly revision: number
}
const metadata = Schema.Struct({
  box: Frame,
  size: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(144)),
  text: StoryText,
  font: Schema.Literal('Courier'),
  fit: Schema.Literals(['strict', 'wrap']),
  styles: Schema.Union([Styles, Schema.Array(Schema.Never).check(Schema.isMaxLength(0))]),
  lines: Schema.Array(Schema.Struct({ start: Schema.Finite, baseline: Schema.Finite, width: Schema.Finite })).check(
    Schema.isMinLength(1),
    Schema.isMaxLength(128),
  ),
})
const detail = Schema.Struct({
  id: Target,
  kind: Schema.Literals(['textSlot', 'story']),
  pdf: Schema.Struct({
    page: Schema.Int.check(Schema.isGreaterThan(0)),
    width: Schema.Finite.check(Schema.isGreaterThan(0)),
    height: Schema.Finite.check(Schema.isGreaterThan(0)),
    warnings: Schema.Array(Schema.String),
    story: Schema.optional(metadata),
  }),
})
const reply = Schema.Struct({ revision: Schema.Int, objects: Schema.Array(detail).check(Schema.isBetweenLength(1, 1)) })
type Item = typeof detail.Type
function Form({ host, page, revision, item: { id, pdf } }: Props & { readonly item: Item }): ReactNode {
  const { story } = pdf
  const { role, ready } = useRead(host, (v) => ({
    role: v.role,
    ready: v.waiting === 0 && v.connected && v.revision === revision,
  }))
  const writable = role === 'editor' || role === 'owner'
  const canText = writable && host.canDo?.('setTextBox')
  const canPosition = writable && host.canDo?.('setTextBounds')
  const canStyle = writable && host.canDo?.('setTextStyle')
  const [error, report] = useState<string>()
  const [text, type] = useState(story?.text ?? '')
  const [size, resize] = useState(String(story?.size ?? 12))
  const [box, move] = useState({
    x: String(story?.box.x ?? 0),
    y: String(story?.box.y ?? 0),
    width: String(story?.box.width ?? Math.floor(pdf.width)),
    height: String(story?.box.height ?? Math.floor(pdf.height)),
  })
  const [fit, flow] = useState(story?.fit ?? 'strict')
  const [start, from] = useState('0')
  const [end, to] = useState(String(story?.text.split('\n')[0]?.length ?? 0))
  const [color, ink] = useState('#000000')
  const [weight, bold] = useState('normal')
  const active = story?.styles.length !== undefined && story.styles.length > 0
  const changed = story !== undefined && text !== story.text
  const send = (action: RawEdit) => {
    const problem = host.edit([action], 'Edit PDF text box', revision)
    report(problem?.refusal.message)
  }
  const submit = (bounds: boolean) => {
    const frame = { x: Number(box.x), y: Number(box.y), width: Number(box.width), height: Number(box.height) }
    const area = story !== undefined && !bounds ? story.box : frame
    const parsed = readAs(Story, {
      text,
      box: area,
      size: Number(size),
      ...(fit === 'wrap' ? { fit } : {}),
      ...(active ? { styles: story.styles } : {}),
    })
    if (Result.isFailure(parsed)) {
      report('Use printable ASCII text, line breaks and positive whole dimensions.')
      return
    }
    if (!fits(pdf, parsed.success)) {
      report('These bounds would clip the text or extend outside the visible page.')
      return
    }
    if (bounds) send({ edit: 'setTextBounds', revision, id, box: frame, fit })
    else if (story === undefined) send({ edit: 'setTextBox', revision, page, box: frame, size: Number(size), text })
    else send({ edit: 'setTextBox', revision, id, text })
  }
  const style = () => {
    const first = Number(start),
      last = Number(end)
    if (
      !Number.isInteger(first) ||
      !Number.isInteger(last) ||
      first < 0 ||
      last <= first ||
      last > text.length ||
      text.slice(first, last).includes('\n')
    ) {
      report('Choose one line of text. The end position is excluded.')
      return
    }
    if (!/^#[0-9A-Fa-f]{6}$/.test(color)) {
      report('Enter a color such as #225588.')
      return
    }
    send({ edit: 'setTextStyle', revision, id, start: first, end: last, font: 'Courier', weight, color })
  }
  if (!canText && story === undefined) return <p>No text box on this page.</p>
  const editing = story === undefined ? canText : canPosition
  return (
    <>
      {error === undefined ? null : <p role="alert">{error}</p>}
      <div>
        <label>
          Story text{' '}
          <textarea
            rows={3}
            maxLength={4096}
            value={text}
            readOnly={!canText || active || !ready}
            onChange={(event) => type(event.currentTarget.value)}
          />
        </label>
        <label>
          Point size{' '}
          <input
            type="number"
            min={1}
            max={144}
            value={size}
            disabled={!ready || !canText || story !== undefined}
            onChange={(event) => resize(event.currentTarget.value)}
          />
        </label>
        {canText && story !== undefined ? (
          <button type="button" disabled={!ready || !changed || active} onClick={() => submit(false)}>
            Save text
          </button>
        ) : null}
      </div>
      <div>
        {(
          [
            ['x', 'Left'],
            ['y', 'Top'],
            ['width', 'Width'],
            ['height', 'Height'],
          ] as const
        ).map(([key, label]) => (
          <label key={key}>
            {label}{' '}
            <input
              type="number"
              min={key === 'x' || key === 'y' ? 0 : 1}
              value={box[key]}
              disabled={!ready || !editing || changed}
              onChange={(event) => move({ ...box, [key]: event.currentTarget.value })}
            />
          </label>
        ))}
        {story === undefined ? null : (
          <label>
            Text fit{' '}
            <select
              value={fit}
              disabled={!ready || !canPosition || changed}
              onChange={(event) => flow(event.currentTarget.value === 'wrap' ? 'wrap' : 'strict')}
            >
              <option value="strict">Strict</option>
              <option value="wrap">Wrap</option>
            </select>
          </label>
        )}
        {editing ? (
          <button type="button" disabled={!ready || changed} onClick={() => submit(story !== undefined)}>
            {story === undefined ? 'Insert text' : 'Move or resize'}
          </button>
        ) : null}
      </div>
      {story === undefined ? (
        <p>Courier · printable ASCII and line breaks. Measure in points from the top left.</p>
      ) : (
        <>
          <p>
            {story.lines.length} {story.lines.length === 1 ? 'line' : 'lines'} · baselines{' '}
            {story.lines.map((line) => line.baseline).join(', ')} pt
          </p>
          {story.styles.map((run) => (
            <p key={run.start}>
              {run.start}–{run.end} · {run.font} {run.weight} · {run.color}
            </p>
          ))}
          {canStyle ? (
            <>
              <div>
                <label>
                  Range start{' '}
                  <input
                    type="number"
                    min={0}
                    max={text.length - 1}
                    disabled={!ready || changed}
                    value={start}
                    onChange={(event) => from(event.currentTarget.value)}
                  />
                </label>
                <label>
                  Range end{' '}
                  <input
                    type="number"
                    min={1}
                    max={text.length}
                    disabled={!ready || changed}
                    value={end}
                    onChange={(event) => to(event.currentTarget.value)}
                  />
                </label>
                <label>
                  Font weight{' '}
                  <select
                    disabled={!ready || changed}
                    value={weight}
                    onChange={(event) => bold(event.currentTarget.value)}
                  >
                    <option value="normal">Courier</option>
                    <option value="bold">Courier Bold</option>
                  </select>
                </label>
                <label>
                  Text color{' '}
                  <input
                    type="text"
                    maxLength={7}
                    disabled={!ready || changed}
                    value={color}
                    onChange={(event) => ink(event.currentTarget.value)}
                  />
                </label>
                <button type="button" disabled={!ready || changed} onClick={style}>
                  Apply style
                </button>
              </div>
              <p>
                Count from zero and exclude the end.{' '}
                {active ? 'Apply normal black to every styled range before replacing the text.' : ''}
              </p>
            </>
          ) : null}
          {pdf.warnings.map((note) => (
            <p key={note}>{note}</p>
          ))}
        </>
      )}
    </>
  )
}
function Panel(props: Props): ReactNode {
  const { host, page, revision } = props
  const [loaded, show] = useState<Item>()
  const [error, fail] = useState<string>()
  const [load] = useState(() => () => {
    let current = true
    const report = (reason: unknown): void => {
      if (current) fail(reason instanceof Error ? reason.message : 'Unable to inspect this page.')
    }
    void host.ask('fetch', { id: host.view().id, what: 'object', place: 'pdf.text ' + page }, reply).then((result) => {
      if (!current) return
      const item = result.objects[0]
      if (
        result.revision !== revision ||
        item?.pdf.page !== page ||
        (item.kind === 'story') !== (item.pdf.story !== undefined)
      )
        fail('The page changed. Reopen this panel.')
      else show(item)
    }, report)
    return () => {
      current = false
    }
  })
  return (
    <section className="pdf-story" aria-label="PDF text box" ref={load}>
      {error !== undefined ? (
        <span role="alert">{error}</span>
      ) : loaded === undefined ? (
        <span role="status">Loading text…</span>
      ) : (
        <Form {...props} item={loaded} />
      )}
    </section>
  )
}
export function StoryControls(props: Props): ReactNode {
  const [open, toggle] = useState(false)
  return (
    <>
      <button type="button" aria-expanded={open} onClick={() => toggle(!open)}>
        Text box
      </button>
      {open ? <Panel key={props.page + '/' + props.revision} {...props} /> : null}
    </>
  )
}
