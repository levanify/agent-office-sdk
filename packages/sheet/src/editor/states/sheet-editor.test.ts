import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { ColumnKey, RowKey } from '../../model/ids.ts'
import { oneCell, type Spot, type SpotKeys } from './choosing.ts'
import { keyboardIn, questionShown, sheetEditor, type EditorEvent, type SheetEditor } from './sheet-editor.ts'

type Step = (s: SheetEditor, e: EditorEvent) => SheetEditor
interface Text {
  readonly where: 'field' | 'sent' | 'question'
  readonly at: string
  readonly text: string
}
interface Meant {
  readonly texts: readonly Text[]
  readonly at: string
  readonly asks: number
}
interface Case {
  readonly event: EditorEvent
  readonly next?: EditorEvent
  readonly says: string
  readonly meant: (m: Meant, s: SheetEditor) => Meant
}
const spots = [
    { row: 1, column: 1 },
    { row: 1, column: 2 },
  ] as const,
  sheets = ['one', 'two'] as const
const name = (sheet: string, at: Spot): string => `${sheet} ${at.row}:${at.column}`
const keysOf = ({ row, column }: Spot): SpotKeys => ({
  row: Schema.decodeUnknownSync(RowKey)(row),
  column: Schema.decodeUnknownSync(ColumnKey)(column),
})
const spotOf = ({ row, column }: SpotKeys): Spot => ({ row: row ?? 0, column: column ?? 0 })
const fieldIn = (m: Meant): Text | undefined => m.texts.find((t) => t.where === 'field')
const instead = (m: Meant, old: Text, now?: Text): Meant => ({
  ...m,
  texts: [...m.texts.filter((t) => t !== old), ...(now === undefined ? [] : [now])],
})
const typed = (m: Meant, text: string): Meant => {
  const f = fieldIn(m)
  return f === undefined ? m : instead(m, f, { ...f, text })
}
const nothing = (m: Meant): Meant => m

function possible(s: SheetEditor): readonly Case[] {
  const list: Case[] = [],
    { doing } = s,
    asked = questionShown(s)
  for (const at of spots)
    list.push({
      event: { kind: 'choose', with: { kind: 'pick', at } },
      says: 'pick',
      meant: (m) => (doing.kind === 'typing' || asked !== undefined ? m : { ...m, at: name(s.sheet, at) }),
    })
  for (const sheet of sheets)
    list.push({
      event: { kind: 'show', sheet, choice: oneCell(spots[0]) },
      says: 'show',
      meant: (m) =>
        doing.kind === 'looking' && asked === undefined && sheet !== s.sheet ? { ...m, at: name(sheet, spots[0]) } : m,
    })
  for (const letter of ['a', '='])
    list.push({
      event:
        doing.kind === 'typing'
          ? {
              kind: 'type',
              with: {
                kind: 'change',
                text: doing.field.text + letter,
                from: doing.field.text.length + 1,
                to: doing.field.text.length + 1,
              },
            }
          : {
              kind: 'begin',
              field: {
                sheet: s.sheet,
                at: s.choice.active,
                cell: keysOf(s.choice.active),
                text: letter,
                original: 'old',
                way: 'quick',
                place: 'cell',
              },
            },
      says: 'letter',
      meant: (m) => {
        const f = fieldIn(m)
        return f !== undefined
          ? typed(m, f.text + letter)
          : doing.kind === 'dragging' || asked !== undefined
            ? m
            : { ...m, texts: [...m.texts, { where: 'field', at: m.at, text: letter }] }
      },
    })
  if (doing.kind === 'typing') {
    const { text } = doing.field,
      send =
        (choice: Spot) =>
        (m: Meant): Meant => {
          const f = fieldIn(m)
          return f === undefined
            ? m
            : { ...instead(m, f, { ...f, where: 'sent' }), at: name(doing.field.sheet, choice) }
        }
    if (text !== '')
      list.push({
        event: {
          kind: 'type',
          with: { kind: 'change', text: text.slice(0, -1), from: text.length - 1, to: text.length - 1 },
        },
        says: 'erase',
        meant: (m) => typed(m, text.slice(0, -1)),
      })
    list.push({
      event: { kind: 'point', from: spots[1], reference: 'B1' },
      says: 'point',
      meant: (m) =>
        /^=(.*=)?$/.test(text)
          ? typed(m, `${text}B1`)
          : doing.field.pointed !== undefined && doing.field.to === text.length
            ? typed(m, text.replace(/B\d$/, 'B1'))
            : m,
    })
    for (const at of spots)
      list.push({ event: { kind: 'finish', choice: oneCell(at) }, says: 'finish', meant: send(at) })
    const home = (m: Meant): Meant => ({ ...m, at: name(doing.field.sheet, s.choice.active) })
    for (const late of [false, true])
      list.push({
        event: { kind: 'taken', attempt: doing.attempt - (late ? 1 : 0), message: '' },
        says: 'taken',
        meant: (m) => {
          const f = fieldIn(m)
          return late || f === undefined ? m : home(instead(m, f, { ...f, where: 'question' }))
        },
      })
    list.push({
      event: { kind: 'moved', sheet: s.sheet, choice: s.choice, field: undefined, pointing: undefined, message: '' },
      says: 'deleted',
      meant: (m) => {
        const f = fieldIn(m)
        return f === undefined ? m : home(instead(m, f, { ...f, where: 'question' }))
      },
    })
  }
  if (doing.kind === 'typing' && doing.field.text === '=B1')
    list.push({
      event: {
        kind: 'moved',
        sheet: s.sheet,
        choice: s.choice,
        field: { ...doing.field, text: '=B2' },
        pointing: doing.pointing,
        message: '',
      },
      says: 'rows moved',
      meant: (m) => typed(m, '=B2'),
    })
  list.push({
    event: { kind: 'cancel' },
    says: 'cancel',
    meant: (m) => {
      const f = fieldIn(m)
      return f === undefined || doing.kind !== 'typing'
        ? m
        : { ...instead(m, f), at: name(doing.field.sheet, s.choice.active) }
    },
  })
  list.push(
    { event: { kind: 'drag', drag: { kind: 'select', from: spots[0], to: spots[0] } }, says: 'drag', meant: nothing },
    { event: { kind: 'dragOn', with: { kind: 'over', spot: spots[1] } }, says: 'drag', meant: nothing },
    { event: { kind: 'drop' }, says: 'drop', meant: nothing },
  )
  for (const t of s.sending) {
    const of = (m: Meant): Text | undefined =>
      m.texts.find((x) => x.where === 'sent' && x.at === name(t.sheet, t.at) && x.text === t.text)
    list.push({
      event: { kind: 'saved', id: t.id },
      says: 'saved',
      meant: (m) => {
        const x = of(m)
        return x === undefined ? m : instead(m, x)
      },
    })
    list.push({
      event: { kind: 'saved', id: t.id },
      next: {
        kind: 'ask',
        question: {
          kind: 'notSaved',
          sheet: t.sheet,
          cell: t.cell,
          text: t.text,
          draft: t.draft,
          why: 'refused',
          message: '',
        },
      },
      says: 'refused',
      meant: (m) => {
        const x = of(m)
        return x === undefined ? m : instead(m, x, { ...x, where: 'question' })
      },
    })
  }
  if (s.questions.length < 2)
    list.push({
      event: { kind: 'ask', question: { kind: 'refused', says: '', message: '' } },
      says: 'ask',
      meant: (m) => ({ ...m, asks: m.asks + 1 }),
    })
  for (const q of s.questions) {
    const of = (m: Meant): Text | undefined =>
      q.kind === 'notSaved'
        ? m.texts.find((x) => x.where === 'question' && x.at === name(q.sheet, spotOf(q.cell)) && x.text === q.text)
        : undefined
    list.push({
      event: { kind: 'answered', id: q.id },
      says: 'leave it out',
      meant: (m) => {
        const x = of(m)
        return asked !== q ? m : x === undefined ? { ...m, asks: m.asks - 1 } : instead(m, x)
      },
    })
    if (q.kind === 'notSaved' && q.why !== 'deleted')
      list.push({
        event: { kind: 'typeAgain', id: q.id, at: undefined, text: q.text, message: '' },
        says: 'type it again, and the cell is gone',
        meant: nothing,
      })
    list.push({
      event: {
        kind: 'typeAgain',
        id: q.id,
        at: q.kind === 'notSaved' ? spotOf(q.cell) : spots[0],
        text: q.kind === 'notSaved' ? q.text : '',
        message: '',
      },
      says: 'type it again',
      meant: (m) => {
        const x = of(m)
        return asked !== q || x === undefined ? m : { ...instead(m, x, { ...x, where: 'field' }), at: x.at }
      },
    })
  }
  return list
}
const sorted = (texts: readonly Text[]): string =>
  texts
    .map((t) => `${t.where} ${t.at} ${t.text}`)
    .sort((a, b) => (a < b ? -1 : 1))
    .join('|')
function broken(s: SheetEditor, m: Meant): string | undefined {
  const { doing } = s,
    asked = questionShown(s)
  const have: Text[] = [
    ...s.sending.map((t) => ({ where: 'sent', at: name(t.sheet, t.at), text: t.text }) as const),
    ...s.questions.flatMap((q) =>
      q.kind === 'notSaved' ? [{ where: 'question', at: name(q.sheet, spotOf(q.cell)), text: q.text } as const] : [],
    ),
  ]
  if (doing.kind === 'typing')
    have.push({ where: 'field', at: name(doing.field.sheet, doing.field.at), text: doing.field.text })
  if (sorted(have) !== sorted(m.texts)) return 'a text is lost, changed or in two places'
  if (s.questions.filter((q) => q.kind !== 'notSaved').length !== m.asks) return 'a question is lost'
  if (doing.kind !== 'typing' && name(s.sheet, s.choice.active) !== m.at)
    return 'the chosen cell is not the one that was chosen'
  if (doing.kind !== 'looking' && asked !== undefined) return 'a question while somebody works'
  if (keyboardIn(s) === 'question' && asked === undefined) return 'the keyboard is nowhere'
  if (doing.kind === 'typing' && doing.field.text === '' && doing.field.from !== 0)
    return 'the caret is outside the text'
  return undefined
}
const short = (s: SheetEditor): string => {
  const ids = new Map([...s.sending, ...s.questions].map((x, i) => [x.id, i]))
  const drafts = [...new Set([...s.sending, ...s.questions].flatMap((x) => ('draft' in x ? [x.draft] : [])))]
  return JSON.stringify([
    s.sheet,
    s.choice,
    s.doing.kind === 'typing' ? { ...s.doing, attempt: 0 } : s.doing,
    s.sending.map((t) => ({ ...t, id: ids.get(t.id), draft: drafts.indexOf(t.draft) })),
    s.questions.map((q) => ({
      ...q,
      ...(q.kind === 'notSaved' ? { why: q.why === 'deleted' } : {}),
      id: ids.get(q.id),
      draft: 'draft' in q ? drafts.indexOf(q.draft) : 0,
    })),
  ])
}
function walk(
  step: Step,
  longest: number,
  mostTexts: number,
): { readonly states: number; readonly steps: number; readonly wrong: string | undefined } {
  const first = sheetEditor.start({ sheet: 'one', choice: oneCell(spots[0]) }),
    meant: Meant = { texts: [], at: name('one', spots[0]), asks: 0 }
  const seen = new Set([short(first)]),
    queue: { readonly s: SheetEditor; readonly m: Meant; readonly path: string }[] = [{ s: first, m: meant, path: '' }]
  let steps = 0
  for (let here = queue.pop(); here !== undefined; here = queue.pop()) {
    let ways = 0
    for (const { event, next, says, meant: means } of possible(here.s)) {
      const once = step(here.s, event),
        after = next === undefined ? once : step(once, next),
        m = means(here.m, here.s),
        wrong = broken(after, m)
      steps++
      if (wrong !== undefined) return { states: seen.size, steps, wrong: `${wrong}, after ${here.path} ${says}` }
      if (after !== here.s) ways++
      if ((after.doing.kind === 'typing' && after.doing.field.text.length > longest) || m.texts.length > mostTexts)
        continue
      const key = short(after)
      if (!seen.has(key)) {
        seen.add(key)
        queue.push({ s: after, m, path: `${here.path} ${says}`.slice(-200) })
      }
    }
    if (ways === 0) return { states: seen.size, steps, wrong: `there is no way on, after ${here.path}` }
  }
  return { states: seen.size, steps, wrong: undefined }
}

it('S01 keeps every promise in every state of a small version of the editor', () => {
  const wide = walk(sheetEditor.step, 1, 2),
    long = walk(sheetEditor.step, 4, 1)
  expect([wide.wrong, long.wrong]).toEqual([undefined, undefined])
  expect(wide.states).toBeGreaterThan(20_000)
}, 120_000)

const mistakes: readonly (readonly [string, Step])[] = [
  [
    'Escape saves the text',
    (s, e) =>
      e.kind === 'cancel' && s.doing.kind === 'typing'
        ? sheetEditor.step(s, { kind: 'finish', choice: s.choice })
        : sheetEditor.step(s, e),
  ],
  [
    'Enter loses the text',
    (s, e) => (e.kind === 'finish' ? sheetEditor.step(s, { kind: 'cancel' }) : sheetEditor.step(s, e)),
  ],
  [
    'a late lock takes the next attempt',
    (s, e) =>
      e.kind === 'taken' && s.doing.kind === 'typing'
        ? sheetEditor.step(s, { ...e, attempt: s.doing.attempt })
        : sheetEditor.step(s, e),
  ],
  [
    'a click chooses behind a question',
    (s, e) =>
      e.kind === 'choose'
        ? { ...sheetEditor.step({ ...s, questions: [] }, e), questions: s.questions }
        : sheetEditor.step(s, e),
  ],
  [
    'a refused text disappears',
    (s, e) => (e.kind === 'ask' && e.question.kind === 'notSaved' ? s : sheetEditor.step(s, e)),
  ],
  [
    'a refused text goes to another cell',
    (s, e) =>
      e.kind === 'typeAgain'
        ? ((after) =>
            after.doing.kind === 'typing'
              ? { ...after, doing: { ...after.doing, field: { ...after.doing.field, at: spots[0] } } }
              : after)(sheetEditor.step(s, e))
        : sheetEditor.step(s, e),
  ],
  [
    'a letter is swallowed',
    (s, e) =>
      e.kind === 'type' && e.with.kind === 'change' && e.with.text.endsWith('a') && e.with.text.length > 2
        ? s
        : sheetEditor.step(s, e),
  ],
  [
    'the text lands on the sheet that is shown',
    (s, e) =>
      e.kind === 'finish' && s.doing.kind === 'typing'
        ? sheetEditor.step({ ...s, doing: { ...s.doing, field: { ...s.doing.field, sheet: s.sheet } } }, e)
        : sheetEditor.step(s, e),
  ],
  [
    'a deleted cell takes the text with it',
    (s, e) =>
      e.kind === 'moved' && e.field === undefined ? sheetEditor.step(s, { kind: 'cancel' }) : sheetEditor.step(s, e),
  ],
  [
    'an answer closes the question behind it',
    (s, e) =>
      e.kind === 'answered' && s.questions.length > 1
        ? { ...s, questions: s.questions.slice(0, 1) }
        : sheetEditor.step(s, e),
  ],
  [
    'the same text is sent twice',
    (s, e) => {
      const after = sheetEditor.step(s, e),
        [last] = after.sending.slice(-1)
      return e.kind === 'finish' && last !== undefined && after !== s
        ? { ...after, sending: [...after.sending, { ...last, id: last.id + 1000 }] }
        : after
    },
  ],
  [
    'a cell that was pointed at replaces the formula',
    (s, e) =>
      e.kind === 'point' && s.doing.kind === 'typing' && s.doing.field.text === '='
        ? { ...s, doing: { ...s.doing, field: { ...s.doing.field, text: 'B1', from: 2, to: 2 } } }
        : sheetEditor.step(s, e),
  ],
]
for (const [what, step] of mistakes)
  it(`S01 notices when ${what}`, () => {
    expect(walk(step, 3, 1).wrong ?? walk(step, 1, 2).wrong).toBeDefined()
  })
