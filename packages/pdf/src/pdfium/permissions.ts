import type { Transition } from '../model/page-arrangement.ts'

export type Permission = 'arrange' | 'content' | 'fill' | 'mark' | 'undo'

const modify = 8
const annotate = 32
const fillForms = 256
const assemble = 1024
const granting = {
  arrange: modify | assemble,
  content: modify,
  fill: annotate | fillForms,
  mark: annotate,
} as const

export function allows(granted: number, permission: Permission): boolean {
  return permission === 'undo' || (granted & granting[permission]) !== 0
}

export function permissionFor(step: Transition): Permission {
  if ('parts' in step) return 'undo'
  if ('fieldId' in step) return 'fill'
  return 'edits' in step || 'widgets' in step ? 'content' : 'arrange'
}
