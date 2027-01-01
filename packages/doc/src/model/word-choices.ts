import { taking, readAs, refuse } from '@office/core'
import {
  child,
  childrenOf,
  element,
  elementsOf,
  everyElement,
  mapElements,
  textOf,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import { Result, Schema } from 'effect'
import { runOf } from './text-changes.ts'
import type { Invalid } from './targets.ts'
import { put, setting, valueOf } from './tree.ts'

export const OptionKey = Schema.String.check(Schema.isPattern(/^[A-Za-z0-9][A-Za-z0-9_.-]{0,39}$/))
export const option = taking({
  value: OptionKey,
  label: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(80)),
})
export type Option = typeof option.Type
export interface WordChoice {
  readonly options: readonly Option[]
  readonly selected: string
  readonly status: boolean
}
export function validChoices(options: readonly Option[]): boolean {
  if (options.length < 2 || options.length > 32) return false
  const values = new Set<string>(),
    labels = new Set<string>()
  for (const item of options) {
    if (
      Result.isFailure(readAs(option, item)) ||
      item.label.trim() !== item.label ||
      /[\p{Cc}\p{Cs}\p{Zl}\p{Zp}\uFFFC]/u.test(item.label)
    )
      return false
    const label = item.label.toLowerCase()
    if (values.has(item.value) || labels.has(label)) return false
    values.add(item.value)
    labels.add(label)
  }
  return true
}
function singleChoice(p: Element) {
  const controls = [...everyElement(p)].filter((node) => node.name === 'w:sdt')
  const [control] = controls
  if (controls.length !== 1 || !control || !p.children.includes(control)) return
  const props = child(control, 'w:sdtPr'),
    content = child(control, 'w:sdtContent')
  const list = child(props, 'w:dropDownList')
  if (
    !props ||
    !list ||
    !content ||
    child(props, 'w:lock') ||
    child(props, 'w:dataBinding') ||
    child(props, 'w:showingPlcHdr')
  )
    return
  const run = child(content, 'w:r'),
    words = child(run, 'w:t')
  if (
    !run ||
    !words ||
    elementsOf(content).length !== 1 ||
    childrenOf(run, 'w:t').length !== 1 ||
    elementsOf(run).some((e) => e.name !== 'w:rPr' && e.name !== 'w:t')
  )
    return
  const options = childrenOf(list, 'w:listItem').map(({ attributes: a }) => ({
    value: a['w:value'] ?? '',
    label: a['w:displayText'] ?? a['w:value'] ?? '',
  }))
  if (!validChoices(options)) return
  const display = textOf(words)
  const selected = options.find((item) => item.label === display)?.value
  if (selected === undefined) return
  const choice: WordChoice = { options, selected, status: valueOf(props, 'w:alias') === 'Status' }
  return { control, props, run, words, list, choice }
}
export const choiceOf = (p: Element): WordChoice | undefined => singleChoice(p)?.choice
interface Change {
  readonly options?: readonly Option[] | undefined
  readonly selected: string | null
  readonly status?: boolean | undefined
}
export function withChoice(p: Element, identity: string, change: Change): Element | Invalid {
  const existing = singleChoice(p)
  if (!existing && [...everyElement(p)].some((e) => e.name === 'w:sdt'))
    return refuse('invalid', 'Choose one unlocked dropdown or a paragraph without other controls')
  if (change.selected === null) {
    if (!existing || change.options !== undefined || change.status !== undefined)
      return refuse('invalid', 'Choose a dropdown and send null alone to keep its words')
    return withChildren(
      p,
      p.children.map((c) => (c === existing.control ? existing.run : c)),
    )
  }
  const options = change.options ?? existing?.choice.options
  if (!options || !validChoices(options)) return refuse('invalid', 'Supply 2 to 32 different values and labels')
  const picked = options.find((o) => o.value === change.selected)
  if (!picked) return refuse('invalid', 'Select one of the listed values')
  const kind = (change.status ?? existing?.choice.status) === true ? 'Status' : 'Choice'
  const items = options.map(({ value, label }) => element('w:listItem', { 'w:displayText': label, 'w:value': value }))
  if (!existing) {
    const list = element('w:dropDownList', { 'w:lastValue': picked.value }, items)
    const props = element('w:sdtPr', {}, [setting('w:alias', kind), setting('w:id', identity), list])
    const control = element('w:sdt', {}, [props, element('w:sdtContent', {}, [runOf(picked.label, undefined)])])
    return withChildren(p, [...p.children, control])
  }
  return mapElements(p, (e) => {
    if (e === existing.words) return withChildren(e, [picked.label])
    if (e === existing.props && change.status !== undefined && change.status !== existing.choice.status)
      return put(e, setting('w:alias', kind))
    if (e !== existing.list) return e
    const list = withAttributes(e, { 'w:lastValue': picked.value })
    return change.options === undefined ? list : withChildren(list, items)
  })
}
