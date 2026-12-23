import type { FromServer, Refusal } from '@office/core'

export type Closing = Omit<Extract<FromServer, { readonly kind: 'closed' }>, 'kind'>
export function closingFor({ refused }: Refusal): Closing {
  if (['moved', 'again', 'took_too_long'].includes(refused)) return { why: 'maintenance' }
  if (refused === 'deleted') return { why: 'deleted' }
  return refused === 'too_large' ? { why: 'no_access', tooLarge: true } : { why: 'no_access' }
}
