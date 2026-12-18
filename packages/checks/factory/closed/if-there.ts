import { access, readdir, readFile } from 'node:fs/promises'

const missing = (error: unknown): boolean => /ENOENT|ENOTDIR/.test(String(error))
export const isThere = (path: string): Promise<boolean> => access(path).then(() => true, (error: unknown) => { if (missing(error)) return false; throw error })
export const readIfThere = (path: string): Promise<string | undefined> => readFile(path, 'utf8').catch((error: unknown) => { if (missing(error)) return undefined; throw error })
export const namesIn = (folder: string): Promise<readonly string[]> => readdir(folder).catch((error: unknown) => { if (missing(error)) return []; throw error })
