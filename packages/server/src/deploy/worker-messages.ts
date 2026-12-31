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
export class WrongMessage extends Error {
  constructor() {
    super('Invalid worker message shape')
  }
}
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

function fieldsOf(value: unknown, names: readonly string[]): Fields {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) throw new WrongMessage()
  const its: Fields = new Map<string, unknown>(Object.entries(value))
  for (const name of its.keys()) if (!names.includes(name)) throw new WrongMessage()
  return its
}
function textIn(its: Fields, name: string): string {
  const text = its.get(name)
  if (typeof text !== 'string') throw new WrongMessage()
  return text
}
function reportsIn(its: Fields): readonly string[] {
  const reports = its.get('reports')
  if (!Array.isArray(reports)) throw new WrongMessage()
  return reports.map((one: unknown) => {
    if (typeof one !== 'string') throw new WrongMessage()
    return one
  })
}

export function setupIn(value: unknown): Setup {
  const its = fieldsOf(value, ['entry', 'gives', 'megabytes']),
    entry = textIn(its, 'entry'),
    megabytes = its.get('megabytes')
  if (URL.parse(entry)?.protocol !== 'file:' || typeof megabytes !== 'number') throw new WrongMessage()
  if (!Number.isFinite(megabytes) || megabytes <= 0) throw new WrongMessage()
  return { entry, gives: its.get('gives'), megabytes }
}
export function taskIn(value: unknown): Task {
  const its = fieldsOf(value, ['name', 'takes', 'pdfPages']),
    name = textIn(its, 'name'),
    pdfPages = its.get('pdfPages')
  if (name === '' || (pdfPages !== undefined && pdfPages !== true)) throw new WrongMessage()
  return { name, takes: its.get('takes'), ...(pdfPages === true ? { pdfPages } : {}) }
}
export function requestIn(value: unknown): Task {
  const task = taskIn(value)
  if (!Object.hasOwn(tasks, task.name) || typeof task.takes !== 'object' || task.takes === null)
    throw new WrongMessage()
  return task
}
export function responseIn(value: unknown, phase: 'opening' | 'working'): Response {
  if (phase === 'opening') {
    if (textIn(fieldsOf(value, ['kind']), 'kind') !== 'ready') throw new WrongMessage()
    return { kind: 'ready' }
  }
  const its = fieldsOf(value, ['kind', 'reports', 'made', 'refused', 'message']),
    reports = reportsIn(its),
    kind = its.get('kind')
  if (kind === 'made') {
    fieldsOf(value, ['kind', 'reports', 'made'])
    return { kind, reports, made: its.get('made') }
  }
  if (kind === 'failed') {
    fieldsOf(value, ['kind', 'reports'])
    return { kind, reports }
  }
  if (kind !== 'refused') throw new WrongMessage()
  fieldsOf(value, ['kind', 'reports', 'refused', 'message'])
  return { kind, reports, refused: textIn(its, 'refused'), message: textIn(its, 'message') }
}
export function memoryIsFull(value: unknown): boolean {
  return typeof value === 'object' && value !== null && 'kind' in value && value.kind === 'memory'
}
export function socketIn(value: unknown): string {
  const socket = textIn(fieldsOf(value, ['socket']), 'socket')
  if (!socket.startsWith('/')) throw new WrongMessage()
  return socket
}
