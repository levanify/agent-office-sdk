import { defineEditLike } from '@office/core'
import { addComment as onAnyFile } from '@office/draw'

export const addComment = defineEditLike({ name: 'addComment', like: onAnyFile, example: { at: 't_1/r_2', text: 'Review this item' } })
