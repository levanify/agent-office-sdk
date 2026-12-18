import { defineEditLike } from '@office/core'
import { removeSource as onAnyFile } from '@office/draw'

export const removeSource = defineEditLike({ name: 'removeSource', like: onAnyFile, example: { at: 'Slide 1/Title 1' } })
