import { defineStates } from '@office/core'

interface Words { readonly was: string; readonly text: string }
export type Drafted =
  | Words & { readonly doing: 'typing' }
  | Words & { readonly doing: 'sent'; readonly change: string }
  | Words & { readonly doing: 'refused'; readonly message: string }
  | { readonly doing: 'ended'; readonly how: 'saved' | 'left' }
export type DraftedEvent =
  | { readonly kind: 'typed'; readonly text: string }
  | { readonly kind: 'sent'; readonly change: string }
  | { readonly kind: 'saved' }
  | { readonly kind: 'refused'; readonly message: string }
  | { readonly kind: 'cancelled' }

export const isUnfinished = (d: Drafted): boolean => d.doing === 'refused' || d.doing === 'typing' && d.text !== d.was
export const holdsPlace = (d: Drafted): boolean => d.doing === 'typing' || d.doing === 'sent'
const left = { doing: 'ended', how: 'left' } as const
export const drafting = defineStates({
  name: 'drafting',
  start: (begin: { readonly was: string }): Drafted => ({ doing: 'typing', was: begin.was, text: begin.was }),
  step: (d: Drafted, event: DraftedEvent): Drafted => {
    if (d.doing === 'ended') return d
    const { was, text } = d
    switch (event.kind) {
      case 'typed': return d.doing !== 'typing' || d.text === event.text ? d : { ...d, text: event.text }
      case 'sent': return d.doing === 'sent' ? d : { doing: 'sent', was, text, change: event.change }
      case 'saved': return d.doing === 'sent' ? { doing: 'ended', how: 'saved' } : d
      case 'refused': return d.doing === 'typing' && text === was ? left : { doing: 'refused', was, text, message: event.message }
      case 'cancelled': return d.doing === 'sent' ? d : left
    }
  },
})
