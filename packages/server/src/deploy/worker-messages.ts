import type { TaskName } from '../artifacts/file-tasks.ts'

const tasks: Readonly<Record<TaskName, true>> = {
  begin: true,
  pdfFiles: true,
  mergeFiles: true,
  save: true,
  send: true,
  read: true,
  compare: true,
  compareFiles: true,
  links: true,
  cites: true,
  cellHistory: true,
  whoWrote: true,
  entries: true,
  marks: true,
  write: true,
  pdf: true,
  picture: true,
  view: true,
  calculate: true,
  goBack: true,
  comeBack: true,
  cut: true,
  signatures: true,
  countPages: true,
  password: true,
}
export const wrongMessage = 'Invalid worker message shape'
type Fields = ReadonlyMap<string, unknown>
interface Setup {
  readonly entry: string
  readonly gives: unknown
  readonly megabytes: number
}
interface Task {
  readonly name: string
  readonly takes: unknown
  readonly pdfPages?: true
}
type Response =
  | { readonly kind: 'ready' }
  | { readonly kind: 'made'; readonly reports: readonly string[]; readonly made: unknown }
  | { readonly kind: 'failed'; readonly reports: readonly string[] }
  | {
      readonly kind: 'refused'
      readonly reports: readonly string[]
      readonly refused: string
      readonly message: string
    }

function fieldsOf(value: unknown, names: readonly string[]): Fields | undefined {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined
  const its: Fields = new Map<string, unknown>(Object.entries(value))
  return [...its.keys()].every((name) => names.includes(name)) ? its : undefined
}
function textIn(its: Fields | undefined, name: string): string | undefined {
  const text = its?.get(name)
  return typeof text === 'string' ? text : undefined
}
function reportsIn(its: Fields | undefined): readonly string[] | undefined {
  const reports: unknown = its?.get('reports')
  if (!Array.isArray(reports)) return undefined
  const texts = reports.filter((one: unknown) => typeof one === 'string')
  return texts.length === reports.length ? texts : undefined
}

export function setupIn(value: unknown): Setup | undefined {
  const its = fieldsOf(value, ['entry', 'gives', 'megabytes']),
    entry = textIn(its, 'entry'),
    megabytes = its?.get('megabytes')
  if (entry === undefined || URL.parse(entry)?.protocol !== 'file:') return undefined
  return typeof megabytes === 'number' && Number.isFinite(megabytes) && megabytes > 0
    ? { entry, gives: its?.get('gives'), megabytes }
    : undefined
}
export function taskIn(value: unknown): Task | undefined {
  const its = fieldsOf(value, ['name', 'takes', 'pdfPages']),
    name = textIn(its, 'name'),
    pdfPages = its?.get('pdfPages')
  return name === undefined || name === '' || (pdfPages !== undefined && pdfPages !== true)
    ? undefined
    : { name, takes: its?.get('takes'), ...(pdfPages === true ? { pdfPages } : {}) }
}
export function requestIn(value: unknown): Task | undefined {
  const task = taskIn(value)
  return task !== undefined && Object.hasOwn(tasks, task.name) && typeof task.takes === 'object' && task.takes !== null
    ? task
    : undefined
}
export function responseIn(value: unknown, phase: 'opening' | 'working'): Response | undefined {
  if (phase === 'opening') return textIn(fieldsOf(value, ['kind']), 'kind') === 'ready' ? { kind: 'ready' } : undefined
  const its = fieldsOf(value, ['kind', 'reports', 'made', 'refused', 'message']),
    kind = its?.get('kind'),
    reports = reportsIn(its)
  if (reports === undefined) return undefined
  if (kind === 'made') return fieldsOf(value, ['kind', 'reports', 'made']) && { kind, reports, made: its?.get('made') }
  if (kind === 'failed') return fieldsOf(value, ['kind', 'reports']) && { kind, reports }
  const refused = textIn(fieldsOf(value, ['kind', 'reports', 'refused', 'message']), 'refused'),
    message = textIn(its, 'message')
  return kind !== 'refused' || refused === undefined || message === undefined
    ? undefined
    : { kind, reports, refused, message }
}
export function memoryIsFull(value: unknown): boolean {
  return typeof value === 'object' && value !== null && 'kind' in value && value.kind === 'memory'
}
export function socketIn(value: unknown): string | undefined {
  const socket = textIn(fieldsOf(value, ['socket']), 'socket')
  return socket?.startsWith('/') === true ? socket : undefined
}
