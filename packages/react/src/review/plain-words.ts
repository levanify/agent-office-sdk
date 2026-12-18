import { plainMessage } from '@office/draw/editor'

export const plainWords = (message: string): string => plainMessage(message).replace(/: [a-z]+[A-Z]\w*$/, '')
