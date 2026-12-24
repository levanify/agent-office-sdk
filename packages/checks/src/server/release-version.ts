import { readFile } from 'node:fs/promises'

const owner = await readFile(new URL('../../../../packaging/image-tag.mjs', import.meta.url), 'utf8')
const [, found] = /^export const version = '([0-9]+\.[0-9]+\.[0-9]+)'$/m.exec(owner) ?? []
if (found === undefined) throw new Error('Missing version in packaging/image-tag.mjs')
export const version = found
