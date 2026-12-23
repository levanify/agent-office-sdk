# core

What every file type shares: IDs, edits, changes, undo, the conflict rule, the 13 actions and the live messages.

- `define/` makes edits, actions, types and IDs. Only this folder may create something that lives as long as the program
- `changes/` applies, replays and takes back changes. `OpenArtifact` is a file on the server, `LocalCopy` the same file in a browser
- `actions/` is the public contract, one file for each action
- `messages/` is what browser and server say to each other, and `FileHost`, the one thing an editor gets

It knows no file type, no database, no page and no clock.

## Typed server calls

Import `actionClient` and `isRefusal` from `@office/core`. The transport below uses an authorized server instance supplied by the host. Keep the key in the server process. The client stores no credentials.

```ts
const client = actionClient((name, input) => office.act(key, name, input))
const read = await client.act('fetch', { id, what: 'content', place: 'Sheet1!A1' })
if (isRefusal(read)) return read

const change = client.prepare('edit', {
  id,
  baseRevision: read.revision,
  request: read.request,
  seen: [read.seen],
  changeId: read.generation + '-' + uniqueOperationId,
  exactRevision: true,
  edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[3]] }],
})
if (isRefusal(change)) return change
return change.send()
```

Use a unique operation ID for each new decision. Keep the prepared change if the reply is lost. Send that same change to retry. After a conflict, inspect the latest file and decide whether the change is still appropriate. The client never rewrites a request or sends it automatically.

A transport returns the service reply or a `Refusal`. HTTP and MCP adapters must unwrap the protocol response and return an explicit refusal for service errors. An exception from a transport propagates to the host. Request preparation validates the action envelope and JSON data. The server checks individual edits against the installed file types and the caller's permissions.
