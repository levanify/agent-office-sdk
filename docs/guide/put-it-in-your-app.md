# Put it in your app

Spreadsheets, documents and slide decks work and are tested here, but not every feature has been compared with Microsoft Office. Keep the original of every file that matters. [What version 1 has](../release-1.md) lists the rest.

The workspace is a React component. It shows files with tabs, editors, comments, history and sharing, next to whatever your app has, such as a chat. It talks to our server, which you run yourself. See [run-it.md](run-it.md).

The links on this page lead to files beside it in the source. If you only got this page and the archives, you can follow it without them. Ask us for the folder `docs` when you need more.

The example starts an Office server, a local sign-in service and a React app that shows a spreadsheet beside a chat. Install Bun 1.5.0 and Docker before you start.

Four ports must be free: 4200 for the Office server, 4310 for the page, 4311 for the sign-in service and 55433 for the database.

## Get the packages

If you downloaded the archives with a release, make an empty folder with a folder `archives` in it, put the twelve `.tgz` files there, and go on with `package.json` below. This page uses eleven of them. The twelfth, `office-office-addins`, is for a task pane inside Excel or PowerPoint. It is a preview, and you can leave it where it is.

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
    "@agent-access/client": "file:archives/agent-access-client-0.5.1.tgz",
    "@agent-kit/product": "file:archives/agent-kit-product-0.2.2.tgz",
    "@office/core": "file:archives/office-core-0.5.0.tgz",
    "@office/ooxml": "file:archives/office-ooxml-0.5.0.tgz",
    "@office/draw": "file:archives/office-draw-0.5.0.tgz",
    "@office/sheet": "file:archives/office-sheet-0.5.0.tgz",
    "@office/deck": "file:archives/office-deck-0.5.0.tgz",
    "@office/doc": "file:archives/office-doc-0.5.0.tgz",
    "@office/pdf": "file:archives/office-pdf-0.5.0.tgz"
  },
  "private": true,
  "type": "module",
  "dependencies": {
    "@agent-access/client": "file:archives/agent-access-client-0.5.1.tgz",
    "@office/react": "file:archives/office-react-0.5.0.tgz",
    "@office/server": "file:archives/office-server-0.5.0.tgz",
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

If you run our container, skip this part. In its `.env` set `OFFICE_OTHER_ADDRESSES=http://localhost:4310`, `HOST_APP_URL=http://localhost:4310` and `HOST_APP_SECRET` to the secret that you make below, and write the address of your container, such as `http://localhost:4100`, wherever this page has `http://localhost:4200`.

The server needs an empty Postgres 16 database. Choose your own password in place of `choose-a-password`, and write the same one here and in the `docker run` command. Use only letters, digits and `-`, because it becomes part of an address. `HOST_APP_SECRET` is shared by your own server and the Office server. It has at least 32 characters. `openssl rand -hex 32` makes a good one. Save this as `.env`:

```
DATABASE_PASSWORD=choose-a-password
HOST_APP_SECRET=choose-your-own-secret-of-32-characters-or-more
```

```sh
docker run --detach --name customer-database --env POSTGRES_USER=office_owner --env POSTGRES_DB=office --env POSTGRES_PASSWORD=choose-a-password --publish 127.0.0.1:55433:5432 --volume customer-database:/var/lib/postgresql/data postgres:16
```

This is the whole server. Save this as `office.ts`:

```ts
import { hostApp } from '@agent-access/client'
import { startServer } from '@office/server'

const password = process.env['DATABASE_PASSWORD'], secret = process.env['HOST_APP_SECRET']
if (password === undefined || secret === undefined) throw new Error('Set DATABASE_PASSWORD and HOST_APP_SECRET')

const { office, address } = await startServer({
  address: 'http://localhost:4200',
  port: 4200,
  files: './files',
  database: { owner: `postgres://office_owner:${password}@localhost:55433/office`, password },
  people: (project) => hostApp({ ...project, project: 'office', secret, signInUrl: 'http://localhost:4310/open-office' }),
  alsoFrom: ['http://localhost:4310'],
})
console.log(address)

process.once('SIGTERM', () => {
  void office.close()
})
```

Start it in a terminal window of its own, and leave it running:

```sh
bun --env-file=.env office.ts
```

`address` is what the browser uses. `alsoFrom` lists the addresses of your own pages. Without it the browser may not talk to the server from there. It serves our own app too, at its address. Who opens that without being signed in gets a button **Sign in**, which leads to `signInUrl`, a page of yours.

`people` says who people are. Here your own app does. With [Agent Access](run-it.md#who-your-people-are) in its place, people sign in there, and get its groups and its window for sharing.

You can leave out the other options of `startServer`. You need no `licence` unless we gave you one.

| Option | What it is for |
| --- | --- |
| `appFolder` | Another folder for the pages of our own app |
| `licence` | A licence file that came with your copy |
| `record` | Another folder for the record of changes. Without it: the name of `files` with `-record` |
| `report` | A function that gets each error of the server |

## Sign people in

Your users do not need another password. Your own server says who they are. It signs a short text about the person who is signed in to your app, and that is the token. Save this as `office-token.ts`:

```ts
import { signHostPerson } from '@agent-access/client'

export const office = 'http://localhost:4200'
export interface Person { id: string; name: string; email?: string; administrator?: boolean }
interface Agent { id: string; name: string; onlyReads: boolean }
const secret = process.env['HOST_APP_SECRET'] ?? ''
const customer = { id: 'customer', name: 'Customer' }

export const officeToken = ({ administrator = false, ...person }: Person, agent?: Agent): Promise<string> =>
  signHostPerson(secret, office, {
    ...person,
    organizations: [{ ...customer, role: administrator ? 'admin' : 'member' }],
    ...(agent === undefined ? {} : { agent: { id: agent.id, name: agent.name, scopes: agent.onlyReads ? ['read'] : ['read', 'write'], organization: customer.id } }),
  }, { seconds: 3600 })
```

Whoever has the secret can sign in as anybody. Keep it on your server. Keep `.env`, `files`, `files-record`, `node_modules` and `dist` out of your repository.

A person who comes for the first time gets a space for own files in the organisation that you name. `id` is your own ID of the person and must never change. A token is good for at most an hour, and only for this Office server. If your app has several customers, name the one of this person, and an ID of your own for each. The role `admin` makes a person an administrator of the organisation, here with `administrator: true`.

The page asks your server for that token. In your app, take the person from your own session. Here it is always Nia. Save this as `app-server.ts`:

```ts
import { randomUUID } from 'node:crypto'
import { createServer } from 'node:http'
import { office, officeToken } from './office-token.ts'

createServer((request, response) => {
  const signedIn = { id: 'user-7', name: 'Nia' }
  const asked = URL.parse(request.url ?? '/', 'http://localhost:4311'), does = `${request.method} ${asked?.pathname}`
  if (does !== 'POST /office-token' && does !== 'GET /open-office') { response.writeHead(404).end(); return }
  officeToken(signedIn).then(
    (token) => {
      if (does === 'POST /office-token') { response.writeHead(200, { 'content-type': 'text/plain', 'cache-control': 'no-store' }).end(token); return }
      const wished = URL.parse(asked?.searchParams.get('return') ?? '/', office)
      const place = wished?.origin === new URL(office).origin ? wished.pathname + wished.search + wished.hash : '/'
      const safe = place.replace(/[&<>"']/g, (sign) => `&#${sign.charCodeAt(0)};`), nonce = randomUUID()
      response.writeHead(200, {
        'content-type': 'text/html; charset=utf-8', 'cache-control': 'no-store', 'referrer-policy': 'origin',
        'content-security-policy': `default-src 'none'; script-src 'nonce-${nonce}'; form-action ${office}; frame-ancestors 'none'`,
      }).end(`<!doctype html><title>Office</title>
<form method="post" action="${office}/access/enter">
<input type="hidden" name="token" value="${token}"><input type="hidden" name="return" value="${safe}"><button>Open Office</button>
</form><script nonce="${nonce}">document.forms[0].submit()</script>`)
    },
    (error: unknown) => { console.error(error); response.writeHead(500).end() },
  )
}).listen(4311, '127.0.0.1')
```

Start it in a terminal window of its own, and leave it running:

```sh
bun --env-file=.env app-server.ts
```

`/open-office` is for people who open the site of the Office server itself, here `http://localhost:4200`. The button **Sign in** sends them there with `return`, the address that they wanted. Your server knows who they are and answers with a small page. Its form sends a `token` and the path of that address to `/access/enter` of the Office server at once, and the person sees Office. The button is for browsers without scripts. Anybody can write a link with a `return` of their own, so the example sends the token only to the address in `office`, and takes nothing from a `return` that names another site.

The token is good for one hour, as `office-token.ts` says with `seconds: 3600`, and until then it works more than once: whoever gets it can come in as that person. So never put it in an address, where the history of the browser and the logs of web servers keep it. Keep the headers of this answer, too. `no-store` keeps the page out of caches. `referrer-policy: origin` tells Office where the form comes from, and Office takes it only from an address in `alsoFrom`. The person stays signed in to the site for as long as the token is good. A smaller number of seconds makes both shorter.

To see what somebody else sees, put another person in place of Nia, such as `{ id: 'user-8', name: 'Omar' }`, start `app-server.ts` again and reload the page. `{ id: 'user-9', name: 'Ada', administrator: true }` is an administrator, who finds the settings of the organisation in the site of the Office server. Who is an administrator is for your own server to say, from its own records. Never take the person or `administrator` from what the browser sends.

To see both in one browser, put Ada in, start `app-server.ts` again and sign in at `http://localhost:4200`. Then put Nia back, start `app-server.ts` again and reload your page. The site of the Office server stays with Ada, and your page is Nia.

## Make the first spreadsheet

Usually an agent or a person makes files. Here a script does it for Nia. Save this as `first-file.ts`:

```ts
import { randomUUID } from 'node:crypto'
import { office, officeToken } from './office-token.ts'

const token = await officeToken({ id: 'user-7', name: 'Nia' })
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
bun --env-file=.env first-file.ts
```

The file is private to Nia. Nobody else sees it, not even an administrator.

On the site of the Office server a file has the address `http://localhost:4200/files/<id>`. To link to it from your app, use `/open-office?return=` and that address, encoded with `encodeURIComponent`. Then the person is signed in on the way.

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

export default defineConfig({ server: { port: 4310, strictPort: true, proxy: { '/office-token': 'http://127.0.0.1:4311', '/open-office': 'http://127.0.0.1:4311' } } })
```

See that the types fit. It ends with "No type errors":

```sh
bun --no-env-file --no-install check --no-script --all --no-pretty
```

Start the page in a terminal window of its own, and leave it running:

```sh
bun --bun run vite
```

Now open the address that `first-file.ts` has printed. Until a file is open, the workspace shows the files of the person. Click the card "Budget". The spreadsheet opens beside the chat, and you can type in it. **Ask about the selection** writes the chosen place to the console of the browser, where your own chat would get it. **Files** goes back to the files. The first file after each start of the server takes a few seconds to open, because the server loads what it needs then.

- `signIn` is called when there is no token yet and when the old one has ended. The workspace then works as the person it names, even if somebody else is signed in to the Office server in the same browser. You can also give a first `token`. Without `token` the browser notes one refused request at the start, and maybe one for `/favicon.ico` as long as your page has none. Both are normal.
- The workspace fills the element around it. Give that element a height.
- **Share** lists the people who have been in Office before, and everybody in the organisation. Your app knows the others.
- `files={false}` leaves out the list of files at the side. Files open as tabs. `office.show({ at: 'files' })` shows the files in the workspace itself.
- `ArtifactCard` opens a file when it is clicked. `kind` is `spreadsheet`, `deck` or `document`, or the preview [`pdf`](#pdf-editing), and `place` goes to a range, a slide or a heading.
- Your page stays small. The editors load when a file is opened.
- `office.open(id, place)` opens a file. `office.offer(id, place)` is for a file that the agent has just changed: it opens the file, or only marks its tab while the person works in another one. `now.open` has the IDs of the open files, and `now.shown` is the one in front.
- After a reload no file is open, even if the address of your page names one. Click the card again, or let your page call `office.open(id)`.

### Put it online

`bun --bun run vite build` makes the page as plain files in `dist`. It says that a module was externalized and that some parts are large. Both are normal. To try them here, stop the page and start `bun --bun run vite preview --port 4310 --strictPort` in its place. It serves `dist` and passes `/office-token` and `/open-office` on as before. The address stays the same, because the Office server only talks to pages that `alsoFrom` names.

The files above name `localhost`. Before you build, change these:

| File | What | To |
| --- | --- | --- |
| `page.tsx` | `server` | The public address of the Office server |
| `office.ts` | `address` | The same address |
| `office.ts` | `alsoFrom` | The public address of your page |
| `office.ts` | `signInUrl` | The public address of your page, with `/open-office` |
| `office-token.ts` | `office` | The public address of the Office server. A token for another one is refused |

Serve `dist` with your own server, which also has to answer `/office-token` and `/open-office` for the person who is signed in. Both addresses need `https`. [run-it.md](run-it.md) says how to put a web server with a certificate in front of ours.

To begin again from nothing, stop the three programs and remove the database with `docker rm --force customer-database` and `docker volume rm customer-database`. **This deletes every file in it.** Delete the folders `files` and `files-record` too.

### PDF editing

PDF editing is a preview. Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet. The PDF export of a spreadsheet, deck or document is not a preview.

It is off unless you turn it on in both places: the server and the page.

| Preview | `startServer` | `OfficeWorkspace` |
| --- | --- | --- |
| PDF editing | `pdfPages: true` | `pdfPages` |

The workspace marks it with the word "Preview", and says its known limits. `ArtifactCard` does the same for the kind `pdf`. Your own code can ask `isPreview(kind)` from `@office/core`.

## Let your agent work in the files

Give the agent a token of its own for each person. Your server signs it. Name the agent, and say whether it may only read:

```ts
import { officeToken, type Person } from './office-token.ts'

const agentToken = (person: Person): Promise<string> => officeToken(person, { id: 'assistant', name: 'Assistant', onlyReads: false })
```

It is good for an hour. Sign a new one whenever the agent begins to work. Only your server can: the token of a person cannot make one, so nobody in a browser can give themselves more time than you allowed.

The agent then works with the rights of that person, and the person sees each change as it happens. The history says "An agent for Nia" beside them. Do not give it the token of the person: its work would look like the person's own. An agent never shares anything and never deletes for good. [agents.md](agents.md) has the actions. The agent calls them as `first-file.ts` does, with its own token in place of the token of Nia.

Answers of the server to the agent carry a `request`. Send it along with the next changes of the same request. Then one button takes back everything the agent did for it, over several files:

```ts
const done = await office.takeBack(request)
```

Here `office` is what `useOffice()` gives inside `OfficeProvider`, and not the address of the same name in `office-token.ts`. Your server sends the `request` of the agent to the page.

It gives `done`, `needs_review` when somebody has worked on the same places since and the workspace shows the choice, or `left` when the person said no.

To talk about what the person has selected, send `now.selection()` with the message. The agent reads it with `fetch`, the same `place` and the same `revision`, and finds the right cells even when somebody has added a row above them. For a chart, ask for `"what": "outline"`.

## See all of it work

This part needs the source. The archives do not have it.

`app/src/web/chat` is a small chat beside the workspace, and `app/src/server/example-agent.ts` is a script that plays its agent, so it needs no model. Start the server with `OFFICE_OTHER_ADDRESSES=http://localhost:4300`, `HOST_APP_URL=http://localhost:4300` and your `HOST_APP_SECRET`, then with the same secret:

```sh
OFFICE_PAGE=chat bun --bun run --filter @office/app build
HOST_APP_SECRET=the-same-secret bun app/src/server/start-example-chat.ts http://localhost:4100
```

### Try the chat with OpenAI

Start Docker, set `OPENAI_API_KEY` in the shell or the ignored `.env` at the repository root, then run `bun run chat` there. Open [Office chat](http://localhost:4300). Try asking for a budget spreadsheet with monthly totals, a memo and two slides. Select a file card to edit the result. One undo covers the whole request.

The local server uses `gpt-6.2-sol` through the US OpenAI Responses API. Requests incur API charges. For new files it sends the prompt and up to six previous ordinary exchanges, including generated file titles. Files stay private by default.

To work on an existing file, open it and select cells, a paragraph, a slide or a text shape. Check the location above the message box. Choose **Read selection** to ask a question or **Edit selection** to change literal cell values or replace text in place. This sends the prompt and selected values to OpenAI for one turn. File IDs, formulas, speaker notes and Office credentials stay local. The selection and reply are excluded from later conversation history. Use only material you are allowed to share with OpenAI.

For example, select a cost and ask “Change this to 62”. The spreadsheet recalculates. **Undo all of this** restores the previous value. Changes use the signed-in agent’s permissions and the version read from Office. Select at most 200 cells or text items and 24,000 characters. Formula cells can be read by value only. With **Keep private** the exact command “Raise what I selected by 10%” runs locally on selected spreadsheet cells.

This is a single-user test app. Keep it on localhost. It signs you in automatically and uses a separate Office server on port 4101. Reloading clears the chat. Files persist in the local `office_chat` database and `.local/chat/`, which also holds the secret that signs you in. Press Ctrl+C to stop the servers. Run `bun run chat` again to reopen the workspace.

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
