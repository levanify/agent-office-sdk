import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { startExampleChat } from './example-chat.ts'
import { OfficeKey } from './example-people.ts'
import { report, tell } from './run.ts'

async function start(file: string | undefined, office = 'http://localhost:4100'): Promise<void> {
  if (file === undefined) {
    tell('Say where the signing key is: bun --no-env-file --no-install app/src/server/start-example-chat.ts office-key.json http://localhost:4100\nAn administrator makes it in Settings, under "Keys for your own application"')
    process.exitCode = 1
    return
  }
  const { address } = await startExampleChat({ office, key: OfficeKey.parse(JSON.parse(await readFile(file, 'utf8'))), port: 4300, folder: fileURLToPath(new URL('../../dist-chat/', import.meta.url)), person: { id: 'user-7', name: 'Nia', email: 'nia@customer.example' }, report })
  tell(`Open ${address}\nThe server has to know this address: OFFICE_OTHER_ADDRESSES=${address}`)
}
await start(process.argv[2], process.argv[3])
