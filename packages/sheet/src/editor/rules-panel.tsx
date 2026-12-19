import { useState, type CSSProperties, type ReactNode } from 'react'
import { Empty, IconPress, Part, Press, Tick, usePart, useRead } from '@office/draw/editor'
import { writeBox, type Box } from '../model/address.ts'
import { FormatRuleForm } from './format-rule-form.tsx'
import { draftOf } from './format-draft.ts'
import { IconSet } from './icon-set.tsx'
import { InputRules } from '../calculator/input-rules.ts'
import { InputRuleForm } from './input-rule-form.tsx'
import type { Open } from './panel-fields.tsx'
import { setConditionalFormats, setInputRule } from './raw-edits.ts'
import { boxesOf, formatNumber, groundOfRule, inputNumber, rulesInOrder } from './rule-cells.ts'
import { lookStyle, scaleStyle } from './rule-ink.ts'
import { saysFormatRule } from './rule-words.ts'
import { boxOfPick, type Choice } from './states/choosing.ts'

const most = 200
interface Listed { readonly key: string; readonly says: string; readonly boxes: readonly Box[]; readonly sample?: CSSProperties | undefined; readonly icons?: { readonly name: string; readonly reversed: boolean } | undefined }
const cornerOf = ([first]: readonly Box[]): { readonly row: number; readonly column: number } => ({ row: first?.fromRow ?? 1, column: first?.fromColumn ?? 1 })
const meets = (a: Box, b: Box): boolean => a.fromRow <= b.toRow && b.fromRow <= a.toRow && a.fromColumn <= b.toColumn && b.fromColumn <= a.toColumn
const touching = (boxes: readonly Box[], { picks }: Choice): boolean => picks.some((pick) => boxes.some((box) => meets(box, boxOfPick(pick))))
interface Given extends Open { readonly list: readonly Listed[]; readonly off: boolean; readonly ranked: boolean; readonly onChange: (key: string) => void; readonly onDelete: (key: string) => void; readonly onMove?: (key: string, by: 1 | -1) => void }
function Rules({ view, list, off, ranked, onChange, onDelete, onMove }: Given): ReactNode {
  const choice = usePart(view.followers, 'state', () => view.state.choice), [here, setHere] = useState(false), shown = here ? list.filter((l) => touching(l.boxes, choice)) : list
  const go = (box: Box): void => { view.goTo(view.sheet.id, { from: { row: box.fromRow, column: box.fromColumn }, to: { row: box.toRow, column: box.toColumn }, whole: 'cells' }) }
  return <Part title={here ? 'For the chosen cells' : 'On this sheet'}>
    <Tick says="Only for the chosen cells" on={here} onTurn={setHere} />
    {shown.length === 0 ? <p className="ao-quiet">No rule for these cells</p> : <ul className="ao-list">{shown.slice(0, most).map(({ key, says, boxes, sample, icons }) => { const at = list.findIndex((l) => l.key === key), [first, ...others] = boxes; return <li key={key} className="ao-rule">
      <button type="button" className="ao-jump" disabled={first === undefined} onClick={() => { if (first !== undefined) go(first) }}><b>{first === undefined ? 'Its cells are gone' : `${writeBox(first)}${others.length === 0 ? '' : ` and ${others.length} more`}`}</b><span>{says}</span></button>
      {icons === undefined ? sample === undefined ? null : <i className="ao-rule-sample" style={sample}>{ranked && sample.background?.toString().startsWith('linear') !== true ? 'Ab' : ''}</i> : <IconSet name={icons.name} reversed={icons.reversed} />}
      <span className="ao-rule-keys">{onMove === undefined ? null : <><IconPress says="More important" icon="up" off={off || at === 0} onPress={() => { onMove(key, -1) }} /><IconPress says="Less important" icon="down" off={off || at === list.length - 1} onPress={() => { onMove(key, 1) }} /></>}<IconPress says="Change this rule" icon="settings" off={off} onPress={() => { onChange(key) }} /><IconPress says="Delete this rule" icon="bin" off={off} onPress={() => { onDelete(key) }} /></span>
    </li> })}</ul>}
    {shown.length > most ? <p className="ao-quiet">And {shown.length - most} more. Choose cells to see only their rules</p> : null}
  </Part>
}
export function RulesPanel({ view }: Open): ReactNode {
  const on = usePart(view.followers, 'state', () => view.sheet.id), off = !usePart(view.followers, 'state', () => view.canEdit), [form, setForm] = useState<string>(), rules = useRead(view.host, () => rulesInOrder(view.sheetOf(on))), chosen = rules.find((r) => r.id === form)
  const list = useRead(view.host, ({ reader }) => rules.map((rule): Listed => { const sheet = view.sheetOf(on), boxes = boxesOf(sheet, rule.areas); return { key: rule.id, boxes, says: saysFormatRule(reader, sheet, rule, cornerOf(boxes)), sample: scaleStyle(view, rule) ?? (rule.style === undefined ? undefined : lookStyle(view, draftOf(groundOfRule(view, []), rule).look)), icons: rule.kind === 'iconSet' ? { name: rule.icons ?? '3TrafficLights1', reversed: rule.reversed === true } : undefined } }))
  const send = (key: string, more: Readonly<Record<string, unknown>>, says: string): void => { const rule = formatNumber(view.sheet, key); if (rule !== undefined) view.edit([setConditionalFormats({ only: { sheet: view.sheet.name, rule }, ...more })], says) }
  if (form !== undefined && (form === 'new' || chosen !== undefined)) return <FormatRuleForm key={`${on} ${form}`} view={view} initialRule={chosen} onDone={() => { setForm(undefined) }} />
  return <>
    <div className="ao-panel-part"><Press says="Add a rule for the chosen cells" look="plain" off={off} onPress={() => { setForm('new') }} /></div>
    {list.length === 0 ? <Empty>No cells on this sheet change their look by a rule</Empty> : <Rules view={view} list={list} off={off} ranked onChange={setForm} onDelete={(key) => { send(key, { rules: null }, 'Delete a conditional format') }} onMove={(key, by) => { const at = formatNumber(view.sheet, key); if (at !== undefined) send(key, { place: at + by }, 'Change the order of the rules') }} />}
  </>
}
export function InputPanel({ view }: Open): ReactNode {
  const on = usePart(view.followers, 'state', () => view.sheet.id), off = !usePart(view.followers, 'state', () => view.canEdit), [form, setForm] = useState<string>(), rules = useRead(view.host, () => view.sheetOf(on).parts.inputRules), chosen = rules.find((r) => r.id === form)
  const list = useRead(view.host, ({ reader }) => { const sheet = view.sheetOf(on); return rules.map((rule): Listed => { const boxes = boxesOf(sheet, rule.areas); return { key: rule.id, boxes, says: rule.kind === 'none' ? 'Takes anything, and shows help' : `Takes ${new InputRules(reader, sheet).says(rule, cornerOf(boxes))}` } }) })
  const remove = (key: string): void => { const rule = inputNumber(view.sheet, key); if (rule !== undefined) view.edit([setInputRule({ only: { sheet: view.sheet.name, rule }, rule: null })], 'Delete a rule for typing') }
  if (form !== undefined && (form === 'new' || chosen !== undefined)) return <InputRuleForm key={`${on} ${form}`} view={view} initialRule={chosen} onDone={() => { setForm(undefined) }} />
  return <>
    <div className="ao-panel-part"><Press says="Add a rule for the chosen cells" look="plain" off={off} onPress={() => { setForm('new') }} /></div>
    {list.length === 0 ? <Empty>Any value may be typed in the cells of this sheet</Empty> : <Rules view={view} list={list} off={off} ranked={false} onChange={setForm} onDelete={remove} />}
  </>
}
