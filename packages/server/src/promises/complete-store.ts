import type { FileStore } from './storage.ts'

const methods = ['put', 'putAt', 'get', 'writtenBefore', 'remove', 'removeAll'] as const
export function completeStore(files: string | FileStore | null | undefined): string | FileStore {
  if (typeof files === 'string') return files
  if (typeof files !== 'object' || files === null || methods.some((name) => typeof files[name] !== 'function'))
    throw new TypeError('Provide a folder path or a complete FileStore')
  return files
}
