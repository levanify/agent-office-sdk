# Put it in your app

**Beta.** Spreadsheets, documents and slide decks work and are tested here, but not every feature has been compared with Microsoft Office. Keep the original of every file that matters. [What version 1 has](../release-1.md) lists the rest.

The workspace is a React component. It shows files with tabs, editors, comments, history and sharing, next to whatever your app has, such as a chat. It talks to our server, which you run yourself. See [run-it.md](run-it.md).

The example starts an Office server, a local sign-in service and a React app that shows a spreadsheet beside a chat. Install Bun 1.5.0 and Docker before you start.

Four ports must be free: 4200 for the Office server, 4310 for the page, 4311 for the sign-in service and 55433 for the database.

## Get the packages

If you downloaded the archives with a release, make an empty folder, put them into it as `archives`, and go on with `package.json` below.

If you have the source, build them from the root of the repository:

```
bun --bun run --filter @office/app build
bun --no-env-file --no-install packaging/packages.mjs
```

Then make an empty folder and copy `packaging/dist/archives` into it as `archives`. With third-party dependencies already cached, you can check the archives offline from the root of the repository with `bun --no-env-file --no-install packaging/follow-guide.mjs --install-only`. This installs the example in a temporary folder, checks its types and removes the folder. It does not start the server or test sign-in.

Run the remaining commands from the new folder. The overrides below tell Bun to resolve each indirect Office dependency from those same archives.

Save this as `package.json`:

```json
{
  "name": "customer",
  "engines": { "bun": "1.5.0" },
  "overrides": {
    "@office/core": "file:archives/office-core-0.1.0.tgz",
    "@office/ooxml": "file:archives/office-ooxml-0.1.0.tgz",
    "@office/draw": "file:archives/office-draw-0.1.0.tgz",
    "@office/sheet": "file:archives/office-sheet-0.1.0.tgz",
    "@office/deck": "file:archives/office-deck-0.1.0.tgz",
    "@office/doc": "file:archives/office-doc-0.1.0.tgz",
    "@office/board": "file:archives/office-board-0.1.0.tgz",
    "@office/table": "file:archives/office-table-0.1.0.tgz",
    "@office/pdf": "file:archives/office-pdf-0.1.0.tgz"
  },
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

Save this as `tsconfig.json`:

```json
{
  "compilerOptions": {
    "target": "es2023",
    "lib": ["es2023", "dom", "dom.iterable"],
    "module": "nodenext",
    "jsx": "react-jsx",
    "strict": true,
    "noEmit": true,
    "allowImportingTsExtensions": true,
    "types": ["node", "vite/client"]
  }
}
```

Then:

```sh
bun install --ignore-scripts
```

## Run our server

If you run our container, skip this part. Set `OFFICE_OTHER_ADDRESSES=http://localhost:4310` in its `.env`, and write the address of your container, such as `http://localhost:4100`, wherever this page has `http://localhost:4200`.

The server needs an empty Postgres 16 database. Choose your own password in place of `choose-a-password`, and write the same one here and in the `docker run` command. Use only letters, digits and `-`, because it becomes part of an address. Save this as `.env`:

```
DATABASE_PASSWORD=choose-a-password
```

```sh
docker run --detach --name customer-database --env POSTGRES_USER=office_owner --env POSTGRES_DB=office --env POSTGRES_PASSWORD=choose-a-password --publish 127.0.0.1:55433:5432 --volume customer-database:/var/lib/postgresql/data postgres:16
```

This is the whole server. Save this as `office.ts`:

```ts
import { startServer } from '@office/server'

const password = process.env['DATABASE_PASSWORD']
if (password === undefined) throw new Error('Set DATABASE_PASSWORD')

const { office, address, firstLink } = await startServer({
  address: 'http://localhost:4200',
  port: 4200,
  files: './files',
  database: { owner: `postgres://office_owner:${password}@localhost:55433/office`, password },
  alsoFrom: ['http://localhost:4310'],
})
console.log(firstLink ?? address)

process.once('SIGTERM', () => {
  void office.close()
})
```

Start it in a terminal window of its own, and leave it running:

```sh
bun --env-file=.env office.ts
```

The first time it prints a link. Open it once, and make an account and an organisation. The password needs at least 12 characters. Later starts print only the address of the server.

`address` is what the browser uses. `alsoFrom` lists the addresses of your own pages. Without it the browser may not talk to the server from there. It serves our own app too, at its address.

You can leave out the other options of `startServer`. You need no `licence` unless we gave you one.

| Option | What it is for |
| --- | --- |
| `signInWith` | Signing in to our own app through your company's service |
| `appFolder` | Another folder for the pages of our own app |
| `licence` | A licence file that came with your copy |
| `record` | Another folder for the record of changes. Without it: the name of `files` with `-record` |
| `report` | A function that gets each error of the server |

## Sign people in

Your users do not need another password. Your own server says who they are.

An administrator of the organisation makes a signing key. The command asks for the email address and the password of the account that you have just made:

```sh
bun run office-signing-key http://localhost:4200 ./office-key.json "Customer app"
```

With the container, the same command is in the folder of the bundle: `bun tools/signing-key.mjs http://localhost:4100 ./office-key.json "Customer app"`. Copy `office-key.json` into this folder then.

`office-key.json` can sign in as anybody in the organisation. Keep it on your server. Keep it, `.env`, `files` and `files-record` out of your repository.

Your server signs a short message about the person who is signed in to your app, and gets a token for it. Save this as `office-token.ts`:

```ts
import { randomUUID } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { importPKCS8, SignJWT } from 'jose'

export const office = 'http://localhost:4200'
export interface Person { id: string; name: string; email: string }
const { id, algorithm, issuer, audience, privateKey } = JSON.parse(await readFile('office-key.json', 'utf8'))
const key = await importPKCS8(privateKey, algorithm)

export async function officeToken(person: Person, agent?: { name: string; onlyReads: boolean }): Promise<string> {
  const message = await new SignJWT({ name: person.name, email: person.email, agent })
    .setProtectedHeader({ alg: algorithm, kid: id })
    .setIssuer(issuer).setAudience(audience).setSubject(person.id).setJti(randomUUID())
    .setIssuedAt().setExpirationTime('1m').sign(key)
  const answer = await fetch(`${office}/v1/sign-in`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ message }) })
  if (!answer.ok) throw new Error(await answer.text())
  const { token } = await answer.json()
  return token
}
```

A person who comes for the first time becomes a member of the organisation, with a space for own files. `setSubject` is your own ID of the person and must never change. Give an email address only if you have checked it. A message works once and for at most five minutes. If your app has several customers, make an organisation and a key for each.

The page asks your server for that token. In your app, take the person from your own session. Here it is always Nia. Save this as `app-server.ts`:

```ts
import { createServer } from 'node:http'
import { officeToken } from './office-token.ts'

createServer((request, response) => {
  const signedIn = { id: 'user-7', name: 'Nia', email: 'nia@customer.example' }
  if (request.method !== 'POST' || request.url !== '/office-token') { response.writeHead(404).end(); return }
  officeToken(signedIn).then(
    (token) => { response.writeHead(200, { 'content-type': 'text/plain', 'cache-control': 'no-store' }).end(token) },
    (error: unknown) => { console.error(error); response.writeHead(500).end() },
  )
}).listen(4311, '127.0.0.1')
```

Start it in a terminal window of its own, and leave it running:

```sh
bun app-server.ts
```

## Make the first spreadsheet

Usually an agent or a person makes files. Here a script does it for Nia. Save this as `first-file.ts`:

```ts
import { randomUUID } from 'node:crypto'
import { office, officeToken } from './office-token.ts'

const token = await officeToken({ id: 'user-7', name: 'Nia', email: 'nia@customer.example' })
async function act(action: string, input: object) {
  const answer = await fetch(`${office}/v1/${action}`, { method: 'POST', headers: { 'content-type': 'application/json', authorization: `Bearer ${token}` }, body: JSON.stringify(input) })
  if (!answer.ok) throw new Error(await answer.text())
  return answer.json()
}
const { id } = await act('create', { type: 'spreadsheet', title: 'Budget', changeId: `g1-${randomUUID()}` })
const { revision, request, seen } = await act('fetch', { id })
await act('edit', {
  id, changeId: `g1-${randomUUID()}`, baseRevision: revision, request, seen: [seen],
  edits: [{ edit: 'setCells', at: 'A1', values: [['Region', 'Budget'], ['North', 120], ['South', 80], ['Total', '=SUM(B2:B3)']] }],
})
console.log(`http://localhost:4310/?file=${id}`)
```

Run it, and keep the address that it prints:

```sh
bun first-file.ts
```

The file is private to Nia. Your administrator account does not see it, and an empty list there is right.

## Show the workspace

The page has an element that takes everything. Save this as `index.html`:

```html
<!doctype html>
<html lang="en">
  <head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <title>Customer app</title>
  </head>
  <body>
    <div id="page"></div>
    <script type="module" src="/page.tsx"></script>
  </body>
</html>
```

Save this as `page.tsx`:

```tsx
import { ArtifactCard, OfficeProvider, OfficeWorkspace } from '@office/react'
import '@office/react/look.css'
import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import { Ask } from './ask.tsx'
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
            <Ask send={(text) => { console.log(text) }} />
          </section>
          <OfficeWorkspace files={false} />
        </div>
      </OfficeProvider>
    </StrictMode>,
  )
}
```

Your chat wants to know what the person looks at. Inside `OfficeProvider` there are two hooks for that. Save this as `ask.tsx`:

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

Save this as `page.css`:

```css
body { margin: 0; }
.beside { display: grid; grid-template-columns: 320px 1fr; height: 100dvh; }
.chat { padding: 16px; font: 15px/1.5 system-ui, sans-serif; }
```

While you develop, the page has to reach your server. Save this as `vite.config.ts`:

```ts
import { defineConfig } from 'vite'

export default defineConfig({ server: { port: 4310, strictPort: true, proxy: { '/office-token': 'http://127.0.0.1:4311' } } })
```

See that the types fit:

```sh
bun --no-env-file --no-install check --no-script --all --no-pretty
```

Start the page in a terminal window of its own, and leave it running:

```sh
bun --bun run vite
```

Now open the address that `first-file.ts` has printed. Until a file is open, the workspace shows the files of the person. Click the card "Budget". The spreadsheet opens beside the chat, and you can type in it. **Ask about the selection** writes the chosen place to the console of the browser, where your own chat would get it. **Files** goes back to the files.

- `signIn` is called when there is no token yet and when the old one has ended. You can also give a first `token`. Without `token` the browser notes one refused request at the start. That is normal.
- The workspace fills the element around it. Give that element a height.
- `files={false}` leaves out the list of files at the side. Files open as tabs. `office.show({ at: 'files' })` shows the files in the workspace itself.
- `ArtifactCard` opens a file when it is clicked. `kind` is `spreadsheet`, `deck` or `document`, or one of the [previews](#boards-contact-tables-and-pdf-editing), and `place` goes to a range, a slide or a heading.
- Your page stays small. The editors load when a file is opened.
- `office.open(id, place)` opens a file. `office.offer(id, place)` is for a file that the agent has just changed: it opens the file, or only marks its tab while the person works in another one. `now.open` has the IDs of the open files, and `now.shown` is the one in front.

### Put it online

`bun --bun run vite build` makes the page as plain files in `dist`. It says that a module was externalized and that some parts are large. Both are normal.

The files above name `localhost`. Before you build, change these:

| File | What | To |
| --- | --- | --- |
| `page.tsx` | `server` | The public address of the Office server |
| `office.ts` | `address` | The same address |
| `office.ts` | `alsoFrom` | The public address of your page |
| `office-token.ts` | `office` | An address at which your own server reaches the Office server |

Serve `dist` with your own server, which also has to answer `/office-token` for the person who is signed in. Both addresses need `https`. [run-it.md](run-it.md) says how to put a web server with a certificate in front of ours.

The scripts of the page come from your server, so they do not count towards the limits of the Office server. Tokens do: one address can ask for 1,200 in a minute, and all your people share the address of your server. Above that, `/v1/sign-in` answers 429, and works again in the next minute.

To begin again from nothing, stop the three programs and remove the database with `docker rm --force customer-database` and `docker volume rm customer-database`. **This deletes every file in it.** Delete the folders `files` and `files-record` and the file `office-key.json` too.

### Boards, Contact tables and PDF editing

These three are previews. Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet. The PDF export of a spreadsheet, deck or document is not a preview.

They are off unless you turn them on in both places: the server and the page.

| Preview | `startServer` | `OfficeWorkspace` |
| --- | --- | --- |
| Boards | `boardFrames: true` | `boardFrames` |
| Contact tables | `contactTables: true` | `contactTables` |
| PDF editing | `pdfPages: true` | `pdfPages` |

The workspace marks them with the word "Preview", and says the known limits of each. `ArtifactCard` does the same for the kinds `board`, `records` and `pdf`. Your own code can ask `isPreview(kind)` from `@office/core`.

## Let your agent work in the files

Give the agent a key of its own for each person. Your server asks for it in the message that it signs, and keeps it. Name the agent, and say whether it may only read:

```ts
import { officeToken, type Person } from './office-token.ts'

const agentKey = (person: Person): Promise<string> => officeToken(person, { name: 'Assistant', onlyReads: false })
```

The key is good for 90 days. It ends at once when you end the signing key. Only your server can ask for it: the token of a person can neither make a key nor connect an app, so nobody in a browser can give themselves more time than you allowed.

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
OFFICE_PAGE=chat bun --bun run --filter @office/app build
bun app/src/server/start-example-chat.ts office-key.json http://localhost:4100
```

### Try the chat with OpenAI

Start Docker, set `OPENAI_API_KEY` in the shell or the ignored `.env` at the repository root, then run `bun run chat` there. Open [Office chat](http://localhost:4300). Try asking for a budget spreadsheet with monthly totals, a memo and two slides. Select a file card to edit the result. One undo covers the whole request.

The local server uses `gpt-6.2-sol` through the US OpenAI Responses API. Requests incur API charges. For new files it sends the prompt and up to six previous ordinary exchanges, including generated file titles. Files stay private by default.

To work on an existing file, open it and select cells, a paragraph, a slide or a text shape. Check the location above the message box. Choose **Read selection** to ask a question or **Edit selection** to change literal cell values or replace text in place. This sends the prompt and selected values to OpenAI for one turn. File IDs, formulas, speaker notes and Office credentials stay local. The selection and reply are excluded from later conversation history. Use only material you are allowed to share with OpenAI.

For example, select a cost and ask “Change this to 62”. The spreadsheet recalculates. **Undo all of this** restores the previous value. Changes use the signed-in agent’s permissions and the version read from Office. Select at most 200 cells or text items and 24,000 characters. Formula cells can be read by value only. With **Keep private** the exact command “Raise what I selected by 10%” runs locally on selected spreadsheet cells.

This is a single-user test app. Keep it on localhost. It signs you in automatically and uses a separate Office server on port 4101. Reloading clears the chat. Files persist in the local `office_chat` database and `.local/chat/`, which also holds private sign-in information. Press Ctrl+C to stop the servers. Run `bun run chat` again to reopen the workspace.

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
