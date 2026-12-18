import { randomBytes } from 'node:crypto'
import { writeFile } from 'node:fs/promises'

await writeFile('/secrets/database-password', randomBytes(32).toString('hex'), { mode: 0o600, flag: 'wx' }).catch((error) => { if (error.code !== 'EEXIST') throw error })
