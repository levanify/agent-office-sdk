import { defineEditLike } from '@office/core'
import { addComment as onAnyFile } from '@office/draw'

export const addComment = defineEditLike({ name: 'addComment', like: onAnyFile, example: { at: 'Slide 1/Title 1', text: 'Does this include the new region?' } })
