import type { FileSent } from '../actions/moving-files.ts'
import { bytesAnswered } from './answers.ts'

export const named = (how: 'attachment' | 'inline', name: string): string =>
  `${how}; filename="${name.replace(/[^\w .()-]/g, '_')}"; filename*=UTF-8''${encodeURIComponent(name).replace(/['()*]/g, (x) => `%${x.charCodeAt(0).toString(16).toUpperCase()}`)}`
export const attached = ({ bytes, type, name }: FileSent): Response =>
  bytesAnswered(bytes, { 'content-type': type, 'content-disposition': named('attachment', name) })
