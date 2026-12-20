import { defineEditLike } from '@office/core'
import { addComment as onAnyFile } from '@office/draw'

export const addComment = defineEditLike({ name: 'addComment', like: onAnyFile, example: { at: 'b_1/0.25/0.5', text: 'Review this item' } })
