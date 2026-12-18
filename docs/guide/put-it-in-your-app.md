# Put it in your app

The workspace is a React component. It shows files with tabs, editors, comments, history and sharing, next to whatever your app has, such as a chat. It talks to our server, which you run yourself. See [run-it.md](run-it.md).

You need React 19.2 or newer and a bundler, such as Vite.

## Get the packages

The packages are not on npm yet. They are archives, made in this repository with:

```sh
pnpm --filter @office/app build
node packaging/packages.mjs
```

Copy `packaging/dist/archives` into your project. Your own code needs two of the packages, and those need the others. Because they do not come from npm, pnpm has to be told where the others are, in `pnpm-workspace.yaml`:

```yaml
overrides:
  "@office/core": file:archives/office-core-0.1.0.tgz
  "@office/ooxml": file:archives/office-ooxml-0.1.0.tgz
  "@office/draw": file:archives/office-draw-0.1.0.tgz
  "@office/sheet": file:archives/office-sheet-0.1.0.tgz
  "@office/deck": file:archives/office-deck-0.1.0.tgz
  "@office/doc": file:archives/office-doc-0.1.0.tgz
```

This is `package.json`:

```json
{
  "name": "customer",
  "private": true,
  "type": "module",
  "dependencies": {
    "@office/react": "file:archives/office-react-0.1.0.tgz",
    "@office/server": "file:archives/office-server-0.1.0.tgz",
    "jose": "6.3.1",
    "react": "19.3.1",
    "react-dom": "19.3.1"
  },
  "devDependencies": {
    "@types/node": "22.19.3",
    "@types/react": "19.3.4",
    "@types/react-dom": "19.3.0",
    "typescript": "7.1.2",
    "vite": "8.4.4"
  }
}
```

Then run `pnpm install`. Leave out `@office/server` if you run the server as a container.

## Run the server from your own code

You need an empty Postgres 16 database, and its owner. This is the whole server:

```ts
import { startServer } from '@office/server'

const password = process.env['DATABASE_PASSWORD']
if (password === undefined) throw new Error('Set DATABASE_PASSWORD')

const { office, address, firstLink } = await startServer({
  address: 'http://localhost:4200',
  port: 4200,
  files: './files',
  database: { owner: `postgres://office_owner:${password}@localhost:55433/office`, password },
  alsoFrom: ['http://localhost:4300'],
})
console.log(firstLink ?? address)

process.once('SIGTERM', () => {
  void office.close()
})
```

`address` is what the browser uses. `alsoFrom` lists the addresses of your own pages. Without it the browser may not talk to the server from there. `firstLink` is there until the first account is made. Open it once, and make an account and an organisation.

`startServer` also takes `signInWith`, `appFolder`, `licence` and `report`. It serves our own app too, at its address.

## Sign people in

Your users do not need another password. Your own server says who they are.

1. An administrator of the organisation makes a signing key. It asks for an email address and a password:

```sh
pnpm exec office-signing-key http://localhost:4200 ./office-key.json "Customer app"
```

`office-key.json` can sign in as anybody in the organisation. Keep it on your server, and out of your repository.

2. Your server signs a short message about the person who is signed in to your app, and gets a token for it. This is a whole small server. In your app, only `officeToken` matters:

```ts
import { randomUUID } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { createServer } from 'node:http'
import { importPKCS8, SignJWT } from 'jose'

const { id, algorithm, issuer, audience, privateKey } = JSON.parse(await readFile('office-key.json', 'utf8'))
const key = await importPKCS8(privateKey, algorithm), office = 'http://localhost:4200'

async function officeToken(person: { id: string; name: string; email: string }): Promise<string> {
  const message = await new SignJWT({ name: person.name, email: person.email })
    .setProtectedHeader({ alg: algorithm, kid: id })
    .setIssuer(issuer).setAudience(audience).setSubject(person.id).setJti(randomUUID())
    .setIssuedAt().setExpirationTime('1m').sign(key)
  const answer = await fetch(`${office}/v1/sign-in`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ message }) })
  if (!answer.ok) throw new Error(await answer.text())
  const { token } = await answer.json()
  return token
}

createServer((request, response) => {
  const signedIn = { id: 'user-7', name: 'Nia', email: 'nia@customer.example' }
  if (request.method !== 'POST' || request.url !== '/office-token') { response.writeHead(404).end(); return }
  officeToken(signedIn).then(
    (token) => { response.writeHead(200, { 'content-type': 'text/plain', 'cache-control': 'no-store' }).end(token) },
    (error: unknown) => { console.error(error); response.writeHead(500).end() },
  )
}).listen(4301, '127.0.0.1')
```

A person who comes for the first time becomes a member of the organisation, with a space for own files. `setSubject` is your own ID of the person and must never change. Give an email address only if you have checked it. A message works once and for at most five minutes. If your app has several customers, make an organisation and a key for each.

## Show the workspace

```tsx
import { ArtifactCard, OfficeProvider, OfficeWorkspace } from '@office/react'
import '@office/react/look.css'
import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './page.css'

async function signIn(): Promise<string> {
  const answer = await fetch('/office-token', { method: 'POST' })
  if (!answer.ok) throw new Error('Sign in again')
  return answer.text()
}
const file = new URLSearchParams(location.search).get('file')
const page = document.getElementById('page')
if (page !== null) {
  createRoot(page).render(
    <StrictMode>
      <OfficeProvider server="http://localhost:4200" signIn={signIn}>
        <div className="beside">
          <section className="chat">
            <p>The budget is ready.</p>
            {file === null ? null : <ArtifactCard id={file} kind="spreadsheet" title="Budget" />}
          </section>
          <OfficeWorkspace files={false} />
        </div>
      </OfficeProvider>
    </StrictMode>,
  )
}
```

with this in `page.css`:

```css
body { margin: 0; }
.beside { display: grid; grid-template-columns: 320px 1fr; height: 100dvh; }
.chat { padding: 16px; font: 15px/1.5 system-ui, sans-serif; }
```

and, while you develop, this in `vite.config.ts`, so that the page reaches your server:

```ts
import { defineConfig } from 'vite'

export default defineConfig({ server: { port: 4300, strictPort: true, proxy: { '/office-token': 'http://127.0.0.1:4301' } } })
```

- `signIn` is called when there is no token yet and when the old one has ended. You can also give a first `token`. Without `token` the browser notes one refused request at the start. That is normal.
- The workspace fills the element around it. Give that element a height.
- `files={false}` leaves out the list of files at the side. Files open as tabs.
- `ArtifactCard` opens a file when it is clicked. `kind` is `spreadsheet`, `deck` or `document`, and `place` goes to a range, a slide or a heading.
- Your page stays small. The editors load when a file is opened.

## Tell your chat what the person looks at

Inside `OfficeProvider` there are two hooks:

```tsx
import { useOffice, useOfficeNow } from '@office/react'

export function Ask({ send }: { send: (text: string) => void }) {
  const office = useOffice(), now = useOfficeNow()
  const ask = (): void => {
    const selected = now.selection()
    send(selected === undefined ? 'Nothing is selected' : `${selected.file} ${selected.place} at revision ${selected.revision}`)
  }
  return <><button onClick={ask}>Ask about the selection</button><button onClick={() => { office.show({ at: 'files' }) }}>Files</button></>
}
```

`office.open(id, place)` opens a file. `office.offer(id, place)` is for a file that the agent has just changed: it opens the file, or only marks its tab while the person works in another one. `now.open` has the IDs of the open files, and `now.shown` is the one in front.

## Let your agent work in the files

Give the agent a key of its own for each person. Your server makes it once, with a token from `officeToken`, and keeps it:

```ts
async function agentKey(token: string): Promise<string> {
  const answer = await fetch('http://localhost:4200/v1/keys', {
    method: 'POST',
    headers: { 'content-type': 'application/json', authorization: `Bearer ${token}` },
    body: JSON.stringify({ name: 'Assistant', onlyReads: false }),
  })
  if (!answer.ok) throw new Error(await answer.text())
  const { key } = await answer.json()
  return key
}
```

The agent then works with the rights of that person, its changes carry its own name, and the person sees each of them as it happens. Do not give it the token of the person: its work would look like the person's own. The person can end the key in Settings. [agents.md](agents.md) has the actions.

Answers of the server to the agent carry a `request`. Send it along with the next changes of the same request. Then one button takes back everything the agent did for it, over several files:

```ts
const done = await office.takeBack(request)
```

It gives `done`, `needs_review` when somebody has worked on the same places since and the workspace shows the choice, or `left` when the person said no.

To talk about what the person has selected, send `now.selection()` with the message. The agent reads it with `fetch`, the same `place` and the same `revision`, and finds the right cells even when somebody has added a row above them. For a chart, ask for `"what": "outline"`.

## See all of it work

`app/src/web/chat` is a small chat beside the workspace, and `app/src/server/example-agent.ts` is a script that plays its agent, so it needs no model. An administrator makes a key in Settings, under "Keys for your own application", and saves it as `office-key.json`. Start the server with `OFFICE_OTHER_ADDRESSES=http://localhost:4300`, then:

```sh
cd app && OFFICE_PAGE=chat pnpm build && cd ..
node app/src/server/start-example-chat.ts office-key.json http://localhost:4100
```

## If your page has a content policy

The workspace needs these, where `https://office.example.com` is your server:

```
script-src 'self' 'wasm-unsafe-eval'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:;
worker-src 'self' blob:; frame-src blob:; connect-src 'self' https://office.example.com wss://office.example.com
```

`frame-src blob:` is for the filings behind numbers. The browser shows those itself.

## Styling

Colours, corners and fonts are CSS variables on the element with the class `ao`. Set them in your own CSS:

```css
.beside .ao {
  --accent: #7c3aed;
  --accent-soft: #f1eaff;
  --radius: 4px;
}
```

The variables are `--ink`, `--ink-2`, `--ink-3` for text, `--line`, `--line-2` for lines, `--paper` and `--desk` for surfaces, `--hover` and `--press`, `--accent`, `--accent-ink` and `--accent-soft`, `--radius` and `--radius-s`, and `--text` for the font. Cells, slides and pages keep the look that their file gives them.

## What is not possible yet

- Getting the packages from npm.
- A dark look.
- Rendering on the server. The workspace begins in the browser.
- Other languages than English in the workspace.
