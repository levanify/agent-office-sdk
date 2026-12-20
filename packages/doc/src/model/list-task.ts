import { refuse } from '@office/core'
import { child, childrenOf, element, elementsOf, everyElement, mapElements, textOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import type { BlockId } from './ids.ts'
import type { Invalid } from './targets.ts'
import { runOf } from './text-changes.ts'
import { setting, valueOf } from './tree.ts'

export interface Task { readonly checked: boolean; readonly label: string }
interface Box { readonly flag: Element; readonly text: Element; readonly checked: boolean }
const font = 'DejaVu Sans'
const sign = (checked: boolean): string => checked ? '☒' : '☐'
function boxIn(control: Element): Box | undefined {
  const props = child(control, 'w:sdtPr'), box = child(props, 'w14:checkbox'), flag = child(box, 'w14:checked'), value = flag?.attributes['w14:val']
  if (valueOf(props, 'w:tag') !== 'list-task' || flag === undefined || (value !== '0' && value !== '1')) return undefined
  const checked = value === '1', content = child(control, 'w:sdtContent'), run = child(content, 'w:r'), text = child(run, 'w:t')
  if (content === undefined || run === undefined || text === undefined || textOf(text) !== sign(checked)) return undefined
  if (elementsOf(content).length !== 1 || childrenOf(run, 'w:t').length !== 1 || elementsOf(run).some((part) => part.name !== 'w:rPr' && part.name !== 'w:t')) return undefined
  if (child(box, 'w14:checkedState')?.attributes['w14:val'] !== '2612' || child(box, 'w14:uncheckedState')?.attributes['w14:val'] !== '2610') return undefined
  return { flag, text, checked }
}
export function taskOf(p: Element, text: string): Task | undefined {
  const first = elementsOf(p).find((c) => c.name !== 'w:pPr'), box = first?.name === 'w:sdt' ? boxIn(first) : undefined
  return box === undefined || !text.startsWith(sign(box.checked)) ? undefined : { checked: box.checked, label: text.slice(1).trim() }
}
function controlFor(id: BlockId, checked: boolean): Element {
  const box = element('w14:checkbox', {}, [
    element('w14:checked', { 'w14:val': checked ? '1' : '0' }),
    element('w14:checkedState', { 'w14:val': '2612', 'w14:font': font }),
    element('w14:uncheckedState', { 'w14:val': '2610', 'w14:font': font }),
  ])
  const props = element('w:sdtPr', {}, [setting('w:alias', 'Task'), setting('w:tag', 'list-task'), setting('w:id', `task${id}`), box])
  const look = element('w:rPr', {}, [element('w:rFonts', { 'w:ascii': font, 'w:hAnsi': font })])
  return element('w:sdt', {}, [props, element('w:sdtContent', {}, [runOf(sign(checked), look)])])
}
export function withTask(p: Element, id: BlockId, checked: boolean): Element | Invalid {
  const controls = [...everyElement(p)].filter((e) => e.name === 'w:sdt'), [control] = controls
  if (control === undefined) {
    const start = child(p, 'w:pPr')
    return withChildren(p, [...(start === undefined ? [] : [start]), controlFor(id, checked), ...p.children.filter((c) => c !== start)])
  }
  const box = boxIn(control), props = child(control, 'w:sdtPr')
  if (controls.length !== 1 || elementsOf(p).find((e) => e.name !== 'w:pPr') !== control || box === undefined || child(props, 'w:lock') !== undefined || child(props, 'w:dataBinding') !== undefined) return refuse('invalid', 'Choose an item with a single unlocked task checkbox')
  if (box.checked === checked) return p
  return mapElements(p, (e) => e === box.flag ? withAttributes(e, { 'w14:val': checked ? '1' : '0' }) : e === box.text ? withChildren(e, [sign(checked)]) : e)
}
