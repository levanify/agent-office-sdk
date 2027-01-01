import { Effect } from 'effect'
import { fileURLToPath } from 'node:url'
import { startExampleChat } from './example-chat.ts'
import { environment } from './environment.ts'
import { command, report, tell } from './run.ts'

const start = Effect.fn('start')(function* (secret: string | undefined, office: string = 'http://localhost:4100') {
  if (secret === undefined) {
    tell(
      'Set HOST_APP_SECRET to the secret that Office was started with, then run: bun --no-env-file --no-install app/src/server/start-example-chat.ts http://localhost:4100',
    )
    process.exitCode = 1
    return
  }
  const { address } = yield* startExampleChat({
    office,
    key: { address: office, secret, organisation: { id: 'customer', name: 'Customer' } },
    port: 4300,
    folder: fileURLToPath(new URL('../../dist-chat/', import.meta.url)),
    person: { id: 'user-7', name: 'Nia' },
    report,
  })
  tell(`Open ${address}\nThe server has to know this address: OFFICE_OTHER_ADDRESSES=${address}`)
})
command(
  Effect.flatMap(environment, (here) => start(here['HOST_APP_SECRET'], process.argv[2])),
  report,
)
