import { join, resolve } from 'node:path'
import type { Bucket } from '../store/db/bucket.ts'
import type { OutsidePlace } from '../store/db/outside-list.ts'

export interface RecordPlace {
  readonly folder: string
  readonly outside: OutsidePlace
  readonly generationFile: string
  readonly announced: string
}
export interface OwnRecord extends RecordPlace {
  readonly outside: Omit<OutsidePlace, 'bucket'>
}
export const recordOf = ({
  files,
  record = `${resolve(files)}-record`,
}: {
  readonly files: string
  readonly record?: string | undefined
}): OwnRecord => ({
  folder: record,
  outside: { list: join(record, 'taken-away.txt'), number: join(files, 'last-taken-away') },
  generationFile: join(record, 'generation'),
  announced: join(record, 'announced.txt'),
})
export const recordIn = (bucket: Bucket): Omit<RecordPlace, 'generationFile'> => ({
  folder: `record/ of the bucket ${bucket.name}`,
  outside: { bucket, list: 'record/taken-away/', number: 'last-taken-away' },
  announced: 'record/announced.txt',
})
