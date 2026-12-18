import type { RawEdit } from '@office/core'

export const commentEdits = {
  add: (at: string, text: string): RawEdit => ({ edit: 'addComment', at, text }),
  reply: (comment: string, text: string): RawEdit => ({ edit: 'replyToComment', comment, text }),
  change: (comment: string, text: string): RawEdit => ({ edit: 'editComment', comment, text }),
  resolve: (comment: string, resolved: boolean): RawEdit => ({ edit: 'resolveComment', comment, open: !resolved }),
  remove: (comment: string): RawEdit => ({ edit: 'deleteComment', comment }),
} as const
