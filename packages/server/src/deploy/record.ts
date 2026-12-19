import { join, resolve } from 'node:path'
import type { OutsidePlace } from '../store/db/outside-list.ts'

export interface RecordPlace { readonly folder: string; readonly outside: OutsidePlace; readonly generationFile: string; readonly announced: string }
export const recordOf = ({ files, record = `${resolve(files)}-record` }: { readonly files: string; readonly record?: string | undefined }): RecordPlace =>
  ({ folder: record, outside: { list: join(record, 'taken-away.txt'), number: join(files, 'last-taken-away') }, generationFile: join(record, 'generation'), announced: join(record, 'announced.txt') })
